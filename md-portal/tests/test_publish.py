"""Run from the md-portal folder: python -m unittest discover tests"""
import sys
import tempfile
import unittest
import unittest.mock
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import publish  # noqa: E402

STAGING, BACKUP = '.job-staging-', '.job-backup-'


class PublishTest(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name) / 'Output with spaces & é'
        self.folder.mkdir()
        self.staging = publish.make_staging(self.folder, STAGING)

    def write(self, path, text):
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(text, encoding='utf-8')

    def old_set(self):
        self.write(self.folder / 'doc.md', 'old md')
        self.write(self.folder / 'doc.review.yaml', 'old yaml')
        self.write(self.folder / 'doc_media' / 'old.png', 'old picture')
        self.write(self.folder / 'unrelated.txt', 'keep me')

    def new_set(self, media=True):
        self.write(self.staging / 'doc.md', 'new md')
        self.write(self.staging / 'doc.review.yaml', 'new yaml')
        if media:
            self.write(self.staging / 'doc_media' / 'new.png', 'new picture')

    def names(self):
        return sorted(path.relative_to(self.folder).as_posix() for path in self.folder.rglob('*') if self.staging not in path.parents and path != self.staging)

    def test_staging_folder_is_new_and_inside_the_folder(self):
        other = publish.make_staging(self.folder, STAGING)
        self.assertNotEqual(other, self.staging)
        self.assertEqual(self.staging.parent, self.folder)
        self.assertTrue(self.staging.name.startswith(STAGING))

    def test_adds_a_new_set(self):
        self.new_set()
        publish.publish(self.staging, self.folder, ['doc.md', 'doc.review.yaml', 'doc_media'], BACKUP, 'doc')
        self.assertEqual(self.names(), ['doc.md', 'doc.review.yaml', 'doc_media', 'doc_media/new.png'])

    def test_replaces_the_whole_set_and_leaves_other_files_alone(self):
        self.old_set()
        self.new_set()
        publish.publish(self.staging, self.folder, ['doc.md', 'doc.review.yaml', 'doc_media'], BACKUP, 'doc')
        self.assertEqual(self.names(), ['doc.md', 'doc.review.yaml', 'doc_media', 'doc_media/new.png', 'unrelated.txt'])
        self.assertEqual((self.folder / 'doc.md').read_text(encoding='utf-8'), 'new md')

    def test_removes_an_item_the_new_set_does_not_have(self):
        self.old_set()
        self.new_set(media=False)
        publish.publish(self.staging, self.folder, ['doc.md', 'doc.review.yaml', 'doc_media'], BACKUP, 'doc')
        self.assertEqual(self.names(), ['doc.md', 'doc.review.yaml', 'unrelated.txt'])

    def test_leaves_alone_an_item_outside_the_set(self):
        self.old_set()
        self.new_set(media=False)
        publish.publish(self.staging, self.folder, ['doc.md', 'doc.review.yaml'], BACKUP, 'doc')
        self.assertIn('doc_media/old.png', self.names())

    def test_puts_the_old_set_back_when_a_move_fails(self):
        self.old_set()
        self.new_set()
        real = publish.move
        calls = []

        def failing(source, target):
            calls.append(source)
            if len(calls) == 5:  # Three moves into the backup, one new item placed, then a failure.
                raise PermissionError(13, 'Access is denied', str(target))
            real(source, target)

        with unittest.mock.patch.object(publish, 'move', failing):
            with self.assertRaises(publish.PublishError) as caught:
                publish.publish(self.staging, self.folder, ['doc.md', 'doc.review.yaml', 'doc_media'], BACKUP, 'doc')
        self.assertIsNone(caught.exception.backup)
        self.assertIn('old ones were left as they were', str(caught.exception))
        self.assertEqual(self.names(), ['doc.md', 'doc.review.yaml', 'doc_media', 'doc_media/old.png', 'unrelated.txt'])
        self.assertEqual((self.folder / 'doc.md').read_text(encoding='utf-8'), 'old md')

    def test_keeps_the_backup_when_putting_back_fails(self):
        self.old_set()
        self.new_set()
        real = publish.move
        calls = []

        def failing(source, target):
            calls.append(source)
            if len(calls) >= 5:  # The failure, and every move back after it.
                raise PermissionError(13, 'Access is denied', str(target))
            real(source, target)

        with unittest.mock.patch.object(publish, 'move', failing):
            with self.assertRaises(publish.PublishError) as caught:
                publish.publish(self.staging, self.folder, ['doc.md', 'doc.review.yaml', 'doc_media'], BACKUP, 'doc')
        backup = caught.exception.backup
        self.assertIsNotNone(backup)
        self.assertIn(str(backup), str(caught.exception))
        self.assertTrue(backup.name.startswith(BACKUP + 'doc-'))
        self.assertEqual((backup / 'doc.md').read_text(encoding='utf-8'), 'old md')
        self.assertTrue((backup / 'doc_media' / 'old.png').is_file())

    def test_finds_leftover_staging_and_backup_folders(self):
        (self.folder / (BACKUP + 'doc-20261216-101500')).mkdir()
        self.write(self.folder / (STAGING + 'file-not-folder'), 'not a folder')
        staging, backups = publish.leftovers(self.folder, STAGING, BACKUP)
        self.assertEqual(staging, [self.staging])
        self.assertEqual([path.name for path in backups], [BACKUP + 'doc-20261216-101500'])

    def test_no_leftovers_in_a_missing_folder(self):
        self.assertEqual(publish.leftovers(self.folder / 'gone', STAGING, BACKUP), ([], []))


if __name__ == '__main__':
    unittest.main()
