"""The Word to Markdown tab. Run from the md-portal folder: python -m unittest discover tests

Uses the real md-word and word-md converters. Only the file windows, and the programs that open files, are
replaced.
"""
import base64
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import unittest
import unittest.mock
import urllib.request
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
REPOSITORY = HERE.parent
MD_WORD = REPOSITORY / 'md-word' / 'Convert-MarkdownToWord.ps1'
WORD_MD = REPOSITORY / 'word-md' / 'Convert-WordDocumentToMarkdown.ps1'
TEMPLATE = HERE.parent / 'testdocs' / 'templates' / 'operations-report' / 'template.json'
sys.path.insert(0, str(HERE))
import publish  # noqa: E402
import server as portal_server  # noqa: E402

FIXTURES = None  # Word documents made once for every test: {'simple', 'pictures', 'comments'}.

COMMENTED = r'''
. (Join-Path $args[0] 'word-md/tests/TestDocx.ps1')
$body = '<w:p><w:r><w:t>Read </w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:t>this section</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/><w:t xml:space="preserve"> carefully.</w:t></w:r></w:p><w:p><w:r><w:t>A point comment.</w:t></w:r><w:r><w:commentReference w:id="1"/></w:r></w:p>'
$comments = '<w:comment w:id="0" w:author="Morgan Lee" w:initials="ML" w:date="2026-12-16T15:30:00Z"><w:p><w:r><w:t>Move this after the intake section.</w:t></w:r></w:p></w:comment>' +
    '<w:comment w:id="1" w:author="Morgan Lee" w:initials="ML" w:date="2026-12-16T15:31:00Z"><w:p><w:r><w:t>No range.</w:t></w:r></w:p></w:comment>'
[void] (New-TestDocx -Path $args[1] -Body $body -Comments $comments)
'''


def setUpModule():
    global FIXTURES
    powershell = portal_server.find_powershell()
    if not powershell:
        return
    folder = Path(tempfile.mkdtemp(prefix='word-md-portal-'))
    FIXTURES = {'folder': folder}
    for key, source in (('simple', 'minimal'), ('pictures', 'technical-report')):
        target = folder / f'{key} document.docx'
        subprocess.run([powershell, '-NoProfile', '-File', str(MD_WORD), str(REPOSITORY / 'testdocs' / f'{source}.md'), str(TEMPLATE),
                        '-NoReviewFile', '-Output', str(target)], check=True, capture_output=True)
        FIXTURES[key] = target
    FIXTURES['comments'] = folder / 'comments.docx'
    script = folder / 'make-commented.ps1'
    script.write_text(COMMENTED, encoding='utf-8')
    subprocess.run([powershell, '-NoProfile', '-File', str(script), str(REPOSITORY), str(FIXTURES['comments'])],
                   check=True, capture_output=True)


def tearDownModule():
    if FIXTURES:
        shutil.rmtree(FIXTURES['folder'], ignore_errors=True)


@unittest.skipUnless(portal_server.find_powershell(), 'PowerShell 7 is not installed')
class WordToMarkdownTest(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(os.path.abspath(temporary.name))
        self.source = self.root / 'Word files'
        self.source.mkdir()
        self.output = self.root / 'Markdown output & é'
        self.output.mkdir()
        self.settings = self.root / 'settings'
        self.picks = []
        original = portal_server.ask
        portal_server.ask = lambda *_: self.picks.pop(0)
        self.addCleanup(setattr, portal_server, 'ask', original)
        self.portal = self.new_portal()
        self.server = portal_server.Server(self.portal)
        threading.Thread(target=self.server.serve_forever, daemon=True).start()
        self.addCleanup(self.server.server_close)
        self.addCleanup(self.server.shutdown)

    def new_portal(self):
        return portal_server.Portal(REPOSITORY / 'md-word' / 'Convert-MarkdownToWord.ps1', HERE.parent / 'testdocs' / 'templates',
                                    REPOSITORY / 'testdocs' / 'sample.md', self.settings, WORD_MD)

    def call(self, action, **values):
        request = urllib.request.Request(f'http://{self.server.host}/api/{action}', json.dumps(values).encode(),
                                         {'X-Portal-Key': self.server.key})
        with urllib.request.urlopen(request) as reply:
            return json.loads(reply.read())

    def choose(self, fixture='simple', name=None, folder=None):
        """Copies a fixture into the source folder, picks it and the output folder, and returns the job."""
        document = self.source / (name or FIXTURES[fixture].name)
        shutil.copy(FIXTURES[fixture], document)
        self.picks.append(document)
        file = self.call('chooseWordFile')['result']
        self.picks.append(folder or self.output)
        chosen = self.call('chooseMarkdownFolder')['result']
        return {'file': file['path'], 'folder': chosen}

    def convert(self, job, **options):
        return self.call('convertToMarkdown', **job, **options)

    def listing(self, folder=None):
        folder = folder or self.output
        return sorted(path.relative_to(folder).as_posix() for path in folder.rglob('*'))

    # Setup

    def test_setup_check_finds_the_converter(self):
        self.assertEqual(self.call('checkWordMdSetup'), {'result': {'ok': True}})

    def test_setup_check_reports_a_missing_or_outdated_converter(self):
        self.portal.word_md_converter = self.root / 'missing.ps1'
        self.assertIn('was not found', self.call('checkWordMdSetup')['error'])
        old = self.root / 'old converter.ps1'
        old.write_text('param($InputPath, $OutputPath)\n', encoding='utf-8')
        self.portal.word_md_converter = old
        self.assertIn('out of date', self.call('checkWordMdSetup')['error'])

    # Converting

    def test_converts_a_simple_document_like_the_command_line(self):
        job = self.choose()
        result = self.convert(job)['result']
        self.assertTrue(result['ok'])
        self.assertEqual((result['markdown'], result['reviewFile'], result['media']),
                         ('simple document.md', 'simple document.review.yaml', None))
        self.assertEqual(self.listing(), ['simple document.md', 'simple document.review.yaml'])
        self.assertIn('comments: []', (self.output / 'simple document.review.yaml').read_text(encoding='utf-8'))
        # The same Markdown as the converter writes from the command line.
        cli = self.root / 'cli'
        cli.mkdir()
        subprocess.run([portal_server.find_powershell(), '-NoProfile', '-File', str(WORD_MD), job['file'],
                        str(cli / 'simple document.md'), '-ExtractImages'], check=True, capture_output=True)
        self.assertEqual((self.output / 'simple document.md').read_bytes(), (cli / 'simple document.md').read_bytes())

    def test_reads_a_document_typed_into_a_posted_template_with_that_template(self):
        self.portal.templates_folder = HERE / 'templates'
        templates = {t['id']: t for t in self.call('start')['result']['templates']}
        self.assertTrue(templates['cdrl']['posted'])
        # The CDRL template as posted, with a title typed over its placeholder, as an engineer would in Word.
        typed = self.root / 'typed.docx'
        with zipfile.ZipFile(HERE / 'templates' / 'cdrl' / 'posted.docx') as original, zipfile.ZipFile(typed, 'w') as copy:
            for item in original.infolist():
                data = original.read(item.filename)
                if item.filename == 'word/document.xml':
                    data = data.replace(b'[TITLE]', b'Pump Station Upgrade', 1)
                copy.writestr(item, data)
        FIXTURES['typed'] = typed
        job = self.choose('typed')
        self.assertIn('error', self.call('convertToMarkdown', **job, templateId='no-such-template'))
        result = self.convert(job, templateId='cdrl')['result']
        self.assertTrue(result['ok'])
        markdown = (self.output / 'typed.md').read_text(encoding='utf-8')
        self.assertTrue(markdown.startswith("---\ntitle: 'Pump Station Upgrade'\n"), markdown[:200])
        self.assertTrue(any('highlighted' in warning for warning in result['warnings']))

    def test_pictures_are_extracted_and_their_links_still_work_after_publishing(self):
        result = self.convert(self.choose('pictures'))['result']
        self.assertEqual(result['media'], 'pictures document_media')
        markdown = (self.output / 'pictures document.md').read_text(encoding='utf-8')
        links = re.findall(r'!\[[^\]]*\]\(([^)]+)\)', markdown)
        self.assertEqual(len(links), 2)
        for link in links:
            self.assertTrue((self.output / urllib.request.url2pathname(link)).is_file(), link)
        self.assertIn('Figure: Handover sequence', markdown)

    def test_comments_go_to_the_sidecar_and_warnings_are_not_failures(self):
        result = self.convert(self.choose('comments'))['result']
        self.assertTrue(result['ok'])
        self.assertNotIn('Move this after', (self.output / 'comments.md').read_text(encoding='utf-8'))
        self.assertIn('Move this after the intake section.', (self.output / 'comments.review.yaml').read_text(encoding='utf-8'))
        # A comment with no text range is kept without an anchor, and the converter warns about it.
        self.assertTrue(result['warnings'], 'expected a warning about the comment with no range')
        self.assertTrue(any('comment' in warning.lower() for warning in result['warnings']), result['warnings'])

    def test_a_converter_failure_changes_nothing(self):
        job = self.choose()
        Path(job['file']).write_bytes(b'not a Word document')
        (self.output / 'simple document.md').write_text('mine', encoding='utf-8')
        reply = self.convert(job, replace=True, confirmed=['simple document.md'])
        self.assertIn('error', reply)
        self.assertEqual(self.listing(), ['simple document.md'])
        self.assertEqual((self.output / 'simple document.md').read_text(encoding='utf-8'), 'mine')

    def test_a_timeout_deletes_staging_and_changes_nothing(self):
        job = self.choose()
        stop = unittest.mock.patch.object(portal_server, 'run_powershell', side_effect=portal_server.Problem(
            'The converter was stopped because it took longer than 30 minutes.'))
        self.portal.word_md_parameters = ['ExtractImages', 'MediaDirectory', 'ReviewFile']
        with stop:
            self.assertIn('30 minutes', self.convert(job)['error'])
        self.assertEqual(self.listing(), [])

    # Replacing

    def test_asks_before_replacing_and_cancel_writes_nothing(self):
        job = self.choose('pictures')
        for name in ('pictures document.md', 'unrelated.txt'):
            (self.output / name).write_text('mine', encoding='utf-8')
        (self.output / 'pictures document_media').mkdir()
        (self.output / 'pictures document_media' / 'stale.png').write_bytes(b'old')
        reply = self.convert(job)['result']
        self.assertEqual(reply['exists'], True)
        self.assertEqual(reply['items'], [{'name': 'pictures document.md', 'folder': False},
                                          {'name': 'pictures document_media', 'folder': True}])
        # Nothing was converted, so cancelling leaves the folder exactly as it was.
        self.assertEqual(self.listing(), ['pictures document.md', 'pictures document_media', 'pictures document_media/stale.png', 'unrelated.txt'])
        result = self.convert(job, replace=True, confirmed=[item['name'] for item in reply['items']])['result']
        self.assertTrue(result['ok'])
        listing = self.listing()
        self.assertIn('unrelated.txt', listing)
        self.assertNotIn('pictures document_media/stale.png', listing)
        self.assertIn('pictures document.review.yaml', listing)
        self.assertFalse([name for name in listing if name.startswith('.word-md-')])
        self.assertEqual((self.output / 'unrelated.txt').read_text(encoding='utf-8'), 'mine')

    def test_asks_again_when_something_appears_before_converting(self):
        job = self.choose()
        (self.output / 'simple document.md').write_text('mine', encoding='utf-8')
        (self.output / 'simple document.review.yaml').write_text('appeared', encoding='utf-8')
        reply = self.convert(job, replace=True, confirmed=['simple document.md'])['result']
        self.assertTrue(reply['exists'])
        self.assertEqual((self.output / 'simple document.md').read_text(encoding='utf-8'), 'mine')

    def test_asks_again_when_something_appears_while_converting(self):
        job = self.choose()
        real = portal_server.run_powershell

        def converting(script, parameters=None, modules=()):
            reply = real(script, parameters, modules)
            if parameters:
                (self.output / 'simple document.md').write_text('appeared', encoding='utf-8')
            return reply

        with unittest.mock.patch.object(portal_server, 'run_powershell', converting):
            reply = self.convert(job)['result']
        self.assertTrue(reply['exists'])
        self.assertEqual(self.listing(), ['simple document.md'])
        self.assertEqual((self.output / 'simple document.md').read_text(encoding='utf-8'), 'appeared')

    def test_a_document_without_pictures_removes_the_old_picture_folder(self):
        job = self.choose()
        (self.output / 'simple document_media').mkdir()
        (self.output / 'simple document_media' / 'old.png').write_bytes(b'old')
        reply = self.convert(job)['result']
        self.assertEqual(reply['items'], [{'name': 'simple document_media', 'folder': True}])
        self.convert(job, replace=True, confirmed=['simple document_media'])
        self.assertEqual(self.listing(), ['simple document.md', 'simple document.review.yaml'])

    def test_without_extract_images_the_picture_folder_is_left_alone(self):
        job = self.choose('pictures')
        (self.output / 'pictures document_media').mkdir()
        (self.output / 'pictures document_media' / 'old.png').write_bytes(b'old')
        result = self.convert(job, extractImages=False)['result']
        self.assertTrue(result['ok'])
        self.assertTrue(result['mediaLeftInPlace'])
        self.assertIsNone(result['media'])
        self.assertEqual(self.listing(), ['pictures document.md', 'pictures document.review.yaml',
                                          'pictures document_media', 'pictures document_media/old.png'])

    def test_a_failed_publish_puts_the_old_set_back(self):
        job = self.choose()
        (self.output / 'simple document.md').write_text('mine', encoding='utf-8')
        real, calls = publish.move, []

        def failing(source, target):
            calls.append(source)
            if len(calls) == 3:  # The old file into the backup, the new Markdown in, then the sidecar fails.
                raise PermissionError(13, 'Access is denied', str(target))
            real(source, target)

        with unittest.mock.patch.object(publish, 'move', failing):
            reply = self.convert(job, replace=True, confirmed=['simple document.md', 'simple document_media'])
        self.assertIn('old ones were left as they were', reply['error'])
        self.assertEqual(self.listing(), ['simple document.md'])
        self.assertEqual((self.output / 'simple document.md').read_text(encoding='utf-8'), 'mine')

    def test_a_failed_roll_back_keeps_the_backup_and_says_where(self):
        job = self.choose()
        (self.output / 'simple document.md').write_text('mine', encoding='utf-8')
        real, calls = publish.move, []

        def failing(source, target):
            calls.append(source)
            if len(calls) >= 3:
                raise PermissionError(13, 'Access is denied', str(target))
            real(source, target)

        with unittest.mock.patch.object(publish, 'move', failing):
            reply = self.convert(job, replace=True, confirmed=['simple document.md'])
        backups = [path for path in self.output.iterdir() if path.name.startswith('.word-md-backup-simple document-')]
        self.assertEqual(len(backups), 1)
        self.assertIn(str(backups[0]), reply['error'])
        self.assertEqual((backups[0] / 'simple document.md').read_text(encoding='utf-8'), 'mine')

    def test_leftover_staging_is_deleted_and_a_backup_is_reported(self):
        job = self.choose()
        (self.output / '.word-md-staging-0123abcd').mkdir()
        backup = self.output / '.word-md-backup-report-20261216-101500'
        (backup / 'report.md').parent.mkdir()
        (backup / 'report.md').write_text('only copy', encoding='utf-8')
        result = self.convert(job)['result']
        self.assertFalse((self.output / '.word-md-staging-0123abcd').exists())
        self.assertEqual([(b['name'], b['path']) for b in result['backups']], [(backup.name, str(backup))])
        self.assertTrue(backup.is_dir())
        self.assertEqual(self.call('removeBackup', backupId=result['backups'][0]['id']), {'result': {'ok': True}})
        self.assertFalse(backup.exists())
        self.assertIn('out of date', self.call('removeBackup', backupId=result['backups'][0]['id'])['error'])

    # Checking what the page sends

    def test_uses_only_documents_and_folders_chosen_in_a_window(self):
        job = self.choose()
        other = self.root / 'other.docx'
        shutil.copy(FIXTURES['simple'], other)
        self.assertIn('Browse', self.convert({**job, 'file': str(other)})['error'])
        self.assertIn('Browse', self.convert({**job, 'folder': str(self.root)})['error'])
        self.assertIn('Browse', self.call('useSourceFolder', file=str(other))['error'])

    def test_refuses_a_folder_or_file_in_the_way(self):
        job = self.choose()
        (self.output / 'simple document.review.yaml').mkdir()
        self.assertIn('folder called simple document.review.yaml is in the way', self.convert(job)['error'])
        (self.output / 'simple document.review.yaml').rmdir()
        (self.output / 'simple document_media').write_text('a file', encoding='utf-8')
        self.assertIn('in the way of the picture folder', self.convert(job)['error'])
        self.assertTrue(self.convert(job, extractImages=False)['result']['ok'])

    def test_says_when_the_document_or_folder_has_gone(self):
        job = self.choose()
        os.remove(job['file'])
        self.assertIn('no longer there', self.convert(job)['error'])

    # Remembered folder

    def test_remembers_the_output_folder_across_restarts(self):
        self.choose()
        self.assertEqual(self.new_portal().start()['wordMd'], {'folder': str(self.output)})

    def test_a_missing_remembered_folder_is_not_offered_or_overwritten(self):
        self.choose()
        shutil.rmtree(self.output)
        portal = self.new_portal()
        self.assertEqual(portal.start()['wordMd'], {'folder': None})
        self.assertEqual(portal.settings['lastWordMdOutputFolder'], str(self.output))

    def test_choosing_another_document_keeps_the_folder_and_source_folder_is_remembered(self):
        self.choose()
        self.picks.append(self.source / 'simple document.docx')
        file = self.call('chooseWordFile')['result']
        self.assertEqual(self.portal.settings['lastWordMdOutputFolder'], str(self.output))
        self.assertEqual(self.call('useSourceFolder', file=file['path'])['result'], str(self.source))
        self.assertEqual(self.new_portal().start()['wordMd'], {'folder': str(self.source)})

    def test_keeps_its_own_folder_apart_from_the_word_save_folder(self):
        self.choose()
        self.assertNotIn('lastSaveFolder', self.portal.settings)

    # One at a time, and separate results

    def test_a_second_conversion_of_either_kind_is_refused(self):
        job = self.choose()
        held, release = threading.Event(), threading.Event()

        def hold():
            with self.portal.converting:
                held.set()
                release.wait(10)

        threading.Thread(target=hold, daemon=True).start()
        held.wait(5)
        try:
            self.assertEqual(self.convert(job)['error'], portal_server.ANOTHER_CONVERSION)
            self.assertEqual(self.call('checkMarkdown', templateId='operations-report', file='x', folder='y')['error'],
                             portal_server.ANOTHER_CONVERSION)
        finally:
            release.set()

    def test_open_actions_use_the_markdown_result_and_leave_the_word_result_alone(self):
        self.portal.result, self.portal.result_id = self.root / 'earlier.docx', 'word-result'
        self.portal.result.write_bytes(b'')
        result = self.convert(self.choose())['result']
        with unittest.mock.patch.object(portal_server, 'show_in_folder') as shown, \
                unittest.mock.patch.object(portal_server, 'find_vscode', return_value='/Applications/Code'), \
                unittest.mock.patch.object(portal_server.subprocess, 'Popen') as launched:
            self.call('openMarkdownFolder', resultId=result['resultId'])
            shown.assert_called_once_with(self.output / 'simple document.md')
            self.call('openMarkdown', resultId=result['resultId'])
            launched.assert_called_once_with(['/Applications/Code', str(self.output / 'simple document.md')],
                                             creationflags=portal_server.NO_WINDOW)
            shown.reset_mock()
            self.call('openFolder', resultId='word-result')
            shown.assert_called_once_with(self.root / 'earlier.docx')
        self.assertIn('replaced', self.call('openMarkdown', resultId='old')['error'])

    # Splitting

    def test_split_writes_the_main_file_and_its_parts_and_md_word_reads_them(self):
        self.call('start')
        self.call('checkSetup')
        result = self.convert(self.choose('pictures'), split=True)['result']
        self.assertTrue(result['ok'], result)
        self.assertEqual((result['parts'], result['partsLeftInPlace'], result['media']),
                         ('pictures document_parts', False, 'pictures document_media'))
        self.assertEqual([name for name in self.listing() if name.startswith('pictures document_parts/')], [
            'pictures document_parts/01-decision.md', 'pictures document_parts/02-shift-procedure.md',
            'pictures document_parts/appendix-01-coverage-record.md', 'pictures document_parts/appendix-02-exception-handling.md'])
        main = (self.output / 'pictures document.md').read_text(encoding='utf-8')
        self.assertIn("sections:\n  - 'pictures document_parts/01-decision.md'", main)
        self.assertIn('](../pictures%20document_media/', (self.output / 'pictures document_parts' / '01-decision.md').read_text(encoding='utf-8'))
        chosen = self.call('useMarkdownResult', resultId=result['resultId'])['result']
        check = self.call('checkMarkdown', templateId='operations-report', file=chosen['path'], folder=chosen['folder'])['result']
        self.assertTrue(check['ok'], check)

    def test_split_asks_before_replacing_the_parts_folder_as_a_whole(self):
        job = self.choose('pictures')
        self.assertTrue(self.convert(job, split=True)['result']['ok'])
        (self.output / 'pictures document_parts' / 'my notes.md').write_text('mine', encoding='utf-8')
        reply = self.convert(job, split=True)['result']
        self.assertIn({'name': 'pictures document_parts', 'folder': True}, reply['items'])
        result = self.convert(job, split=True, replace=True, confirmed=[item['name'] for item in reply['items']])['result']
        self.assertTrue(result['ok'])
        self.assertNotIn('pictures document_parts/my notes.md', self.listing())

    def test_without_split_the_parts_folder_is_left_alone(self):
        job = self.choose('pictures')
        self.assertTrue(self.convert(job, split=True)['result']['ok'])
        reply = self.convert(job)['result']
        self.assertNotIn('pictures document_parts', [item['name'] for item in reply['items']])
        result = self.convert(job, replace=True, confirmed=[item['name'] for item in reply['items']])['result']
        self.assertEqual((result['parts'], result['partsLeftInPlace']), (None, True))
        self.assertIn('pictures document_parts/01-decision.md', self.listing())
        self.assertNotIn('sections:', (self.output / 'pictures document.md').read_text(encoding='utf-8'))

    def test_split_refuses_a_file_in_the_way_and_an_old_converter(self):
        job = self.choose('pictures')
        (self.output / 'pictures document_parts').write_text('in the way', encoding='utf-8')
        self.assertIn('in the way of the parts folder', self.convert(job, split=True)['error'])
        (self.output / 'pictures document_parts').unlink()
        self.portal.word_md_parameters = ['InputPath', 'OutputPath', 'ExtractImages', 'MediaDirectory', 'ReviewFile']
        self.assertIn('cannot split', self.convert(job, split=True)['error'])
        self.assertEqual(self.listing(), [])

    # Convert back to Word

    def test_convert_back_selects_the_markdown_for_the_word_tab(self):
        self.portal.remember(lastFileFolder=str(self.source))
        self.call('start')
        self.call('checkSetup')
        result = self.convert(self.choose())['result']
        chosen = self.call('useMarkdownResult', resultId=result['resultId'])['result']
        markdown = self.output / 'simple document.md'
        self.assertEqual(chosen, {'name': markdown.name, 'folder': str(self.output), 'path': str(markdown)})
        self.assertEqual(self.portal.settings['lastFileFolder'], str(self.source))
        check = self.call('checkMarkdown', templateId='operations-report', file=chosen['path'], folder=chosen['folder'])['result']
        self.assertTrue(check['ok'], check)
        self.assertIn('simple document.review.yaml', check['review'])
        created = self.call('createWord', templateId='operations-report', file=chosen['path'], folder=chosen['folder'])['result']
        self.assertTrue(created['ok'], created)
        self.assertTrue((self.output / 'simple document.docx').is_file())

    def test_convert_back_needs_the_latest_result_and_its_file(self):
        self.assertIn('replaced', self.call('useMarkdownResult', resultId=None)['error'])
        result = self.convert(self.choose())['result']
        self.assertIn('replaced', self.call('useMarkdownResult', resultId='old')['error'])
        (self.output / 'simple document.md').unlink()
        self.assertIn('no longer there', self.call('useMarkdownResult', resultId=result['resultId'])['error'])
        self.assertNotIn(str(self.output / 'simple document.md'), self.portal.files)


if __name__ == '__main__':
    unittest.main()
