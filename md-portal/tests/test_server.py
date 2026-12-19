"""Run from the md-portal folder: python -m unittest discover tests

Uses the real converter. Only the file windows are replaced.
"""
import json
import os
import shutil
import sys
import tempfile
import threading
import unittest
import unittest.mock
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
MD_WORD = HERE.parent / 'md-word'
sys.path.insert(0, str(HERE))
import server as portal_server  # noqa: E402


class EditorSelectionTest(unittest.TestCase):
    def test_windows_problem_link_prefers_user_then_system(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            user = root / 'Local' / 'Programs' / 'Microsoft VS Code' / 'Code.exe'
            system = root / 'Program Files' / 'Microsoft VS Code' / 'Code.exe'
            for editor in (system, user):
                editor.parent.mkdir(parents=True)
                editor.touch()
            source = root / 'sample & notes.md'
            portal = unittest.mock.Mock(problems=[{'path': source, 'line': 42}])
            env = {'LOCALAPPDATA': str(root / 'Local'), 'ProgramFiles': str(root / 'Program Files')}
            with (unittest.mock.patch.dict(os.environ, env),
                  unittest.mock.patch.object(sys, 'platform', 'win32'),
                  unittest.mock.patch.object(portal_server, 'windows_now', return_value={}),
                  unittest.mock.patch.object(portal_server, 'bring_to_front'),
                  unittest.mock.patch.object(portal_server.subprocess, 'Popen') as launch):
                for editor in (user, system):
                    portal_server.Portal.openProblem(portal, 0)
                    launch.assert_called_once_with([str(editor), '--goto', f'{source}:42'],
                                                   creationflags=portal_server.NO_WINDOW)
                    launch.reset_mock()
                    editor.unlink()
                with self.assertRaises(portal_server.Problem):
                    portal_server.Portal.openProblem(portal, 0)
                launch.assert_not_called()


@unittest.skipUnless(portal_server.find_powershell(), 'PowerShell 7 is not installed')
class PortalTest(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(os.path.abspath(temporary.name)) / 'Documents with spaces & é'
        self.folder.mkdir()
        shutil.copytree(HERE.parent / 'testdocs' / 'assets', self.folder / 'assets')
        shutil.copy(HERE.parent / 'testdocs' / 'sample.md', self.folder / 'my sample (1).md')
        self.markdown = self.folder / 'my sample (1).md'
        self.markdown.with_suffix('.review.yaml').write_text('version: 1\nexclusions: []\n', encoding='utf-8')
        self.word = self.folder / 'my sample (1).docx'

        self.picks = []
        original = portal_server.ask
        portal_server.ask = lambda *_: self.picks.pop(0)
        self.addCleanup(setattr, portal_server, 'ask', original)

        self.portal = portal_server.Portal(MD_WORD / 'Convert-MarkdownToWord.ps1', HERE.parent / 'testdocs' / 'templates',
                                           HERE.parent / 'testdocs' / 'sample.md', Path(temporary.name) / 'settings')
        self.server = portal_server.Server(self.portal)
        threading.Thread(target=self.server.serve_forever, daemon=True).start()
        self.addCleanup(self.server.server_close)
        self.addCleanup(self.server.shutdown)

    def send(self, path, values=None, headers=None, method='POST'):
        headers = {'X-Portal-Key': self.server.key, **(headers or {})}
        data = json.dumps(values or {}).encode() if method == 'POST' else None
        request = urllib.request.Request(f'http://{self.server.host}{path}', data, headers, method=method)
        try:
            with urllib.request.urlopen(request) as reply:
                return reply.status, reply.read()
        except urllib.error.HTTPError as error:
            with error:
                return error.code, error.read()

    def call(self, action, **values):
        status, body = self.send(f'/api/{action}', values)
        self.assertEqual(status, 200)
        return json.loads(body)

    def choose(self, path=None):
        self.call('start')
        self.picks.append(path or self.markdown)
        file = self.call('chooseFile')['result']
        self.assertEqual(self.call('checkSetup')['result'], {'ok': True})
        return {'templateId': 'operations-report', 'file': file['path'], 'folder': file['folder']}

    def test_draft_watermark(self):
        job = self.choose()
        original = self.markdown.read_text(encoding='utf-8')
        for source_draft in (False, True):
            text = original.replace('---', '---\nstatus: draft', 1) if source_draft else original
            self.markdown.write_text(text, encoding='utf-8')
            for requested in (False, True):
                with self.subTest(source_draft=source_draft, requested=requested):
                    result = self.call('createWord', **job, draft=requested, replace=self.word.exists())
                    self.assertTrue(result['result']['ok'])
                    with zipfile.ZipFile(self.word) as doc:
                        headers = [doc.read(name) for name in doc.namelist() if name.startswith('word/header')]
                        self.assertEqual(any(b'DraftWatermark' in h for h in headers), source_draft or requested)

    def test_unsupported_draft_fails_before_writing(self):
        job = self.choose()
        self.portal.parameters.remove('Draft')
        with self.assertRaisesRegex(portal_server.Problem, 'cannot add a DRAFT watermark'):
            self.portal.createWord(**job, draft=True)
        self.assertFalse(self.word.exists())

    def test_diagram_jobs(self):
        job = self.choose()
        self.addCleanup(self.portal.close_diagrams)
        folders = []

        def convert(script, params):
            directory = params.get('DiagramFolder')
            if params.get('Check'):
                if directory:
                    folders.append(Path(directory))
                    (folders[-1] / 'sample.json').write_text('{}')
                return {'ok': True, 'output': '{"problems":[],"warnings":["Skipped lint"]}'}
            self.assertEqual(directory, str(folders[0]))
            Path(params['Output']).touch()
            return {'ok': True}

        with unittest.mock.patch.object(portal_server, 'run_powershell', convert):
            self.assertEqual(self.portal.checkMarkdown(**job)['warnings'], ['Skipped lint'])
            self.assertFalse(folders)
            first, second = [self.portal.checkMarkdown(**job, forConversion=True)['diagramId'] for _ in range(2)]
            self.assertNotEqual(first, second)
            self.assertNotEqual(*folders)
            self.word.touch()
            self.assertTrue(self.portal.createWord(**job, diagramId=first)['exists'])
            self.assertTrue(folders[0].exists())
            self.assertTrue(self.portal.createWord(**job, diagramId=first, replace=True)['ok'])
            self.assertFalse(folders[0].exists())
            self.assertTrue(folders[1].exists())
            self.portal.releaseDiagrams(second)
            self.assertFalse(folders[1].exists())
            failed = self.portal.checkMarkdown(**job, forConversion=True)['diagramId']
            with unittest.mock.patch.object(portal_server, 'run_powershell', side_effect=portal_server.Problem('failed')):
                with self.assertRaises(portal_server.Problem):
                    self.portal.createWord(**job, diagramId=failed, replace=True)
            self.assertFalse(folders[-1].exists())
            self.portal.parameters.remove('DiagramFolder')
            self.assertNotIn('diagramId', self.portal.checkMarkdown(**job, forConversion=True))

    def test_converts_with_every_template(self):
        job = self.choose()
        for template in ('operations-report', 'procedure-guide', 'technical-memo'):
            with self.subTest(template):
                job['templateId'] = template
                checked = self.call('checkMarkdown', **job)['result']
                self.assertTrue(checked['ok'], checked)
                self.assertIn('review', checked)
                result = self.call('createWord', **job, replace=True)['result']
                self.assertTrue(result.pop('resultId'))
                self.assertEqual(result, {'ok': True, 'name': self.word.name, 'folder': str(self.folder)})
                with zipfile.ZipFile(self.word) as document:
                    self.assertIn(b'Service Request Intake', document.read('word/document.xml'))

    def test_finishing_the_saved_document(self):
        job = self.choose()
        first = self.call('createWord', **job)['result']['resultId']
        saved = self.word.read_bytes()
        with unittest.mock.patch.object(portal_server, 'run_powershell') as disabled:
            fallback = self.call('updatePages', resultId=first)['result']
            disabled.assert_not_called()
        self.assertFalse(fallback['ok'])
        self.assertIn('Update the fields in Word', fallback['message'])
        self.assertEqual(self.word.read_bytes(), saved)
        second = self.call('createWord', **job, replace=True)['result']['resultId']
        with unittest.mock.patch.object(portal_server, 'run_powershell') as run:
            self.assertTrue(self.portal.updatePages(first)['unavailable'])
            run.assert_not_called()
            self.enterContext(unittest.mock.patch.object(portal_server, 'WORD_FINISH_ENABLED', True))
            run.return_value = {'ok': True, 'output': '{"status":"updated","issues":[]}'}
            self.assertTrue(self.portal.updatePages(second)['ok'])
            run.assert_called_once_with(self.portal.converter, {'Finish': True, 'Document': str(self.word)})
            run.return_value['output'] = '{"status":"review","issues":["Broken bookmark"]}'
            self.assertEqual(self.portal.updatePages(second)['message'], 'Broken bookmark')
            run.return_value['output'] = 'bad JSON'
            with self.assertRaisesRegex(portal_server.Problem, 'unreadable'):
                self.portal.updatePages(second)
            self.portal.parameters.remove('Finish')
            with self.assertRaisesRegex(portal_server.Problem, 'cannot finish'):
                self.portal.updatePages(second)
            self.word.unlink()
            self.assertTrue(self.portal.updatePages(second)['unavailable'])

    def test_check_creates_nothing_beside_the_document(self):
        before = sorted(self.folder.rglob('*'))
        self.call('checkMarkdown', **self.choose())
        self.assertEqual(sorted(self.folder.rglob('*')), before)

    def test_missing_review_sidecar_requires_an_explicit_choice(self):
        job = self.choose()
        sidecar = self.markdown.with_suffix('.review.yaml')
        sidecar.unlink()
        result = self.call('checkMarkdown', **job)['result']
        self.assertTrue(result['reviewFileMissing'])
        self.assertIn(sidecar.name, result['message'])
        accepted = self.call('checkMarkdown', **job, noReviewFile=True)['result']
        self.assertTrue(accepted['ok'])

    def test_asks_before_replacing(self):
        job = self.choose()
        self.word.write_bytes(b'signed copy')
        self.assertTrue(self.call('createWord', **job)['result']['exists'])
        self.assertEqual(self.word.read_bytes(), b'signed copy')
        self.assertTrue(self.call('createWord', **job, replace=True)['result']['ok'])
        self.assertTrue(zipfile.is_zipfile(self.word))

    def test_reports_the_line_of_a_problem(self):
        details = '---\ntitle: A\nrelease: 1\nmarking: B\n---\n'
        self.markdown.write_text(details + '# Title\n\nText.\n\n######## Deep\n', encoding='utf-8')
        result = self.call('checkMarkdown', **self.choose())['result']
        self.assertFalse(result['ok'])
        self.assertEqual([(p['file'], p['line']) for p in result['problems']], [(self.markdown.name, 10)])
        self.assertNotIn('\x1b', result['problems'][0]['message'])

    def test_lists_a_problem_with_the_whole_file(self):
        self.markdown.write_text('# Title\n\nNo frontmatter and no metadata file.\n', encoding='utf-8')
        result = self.call('checkMarkdown', **self.choose())['result']
        self.assertEqual(len(result['problems']), 1)
        self.assertIsNone(result['problems'][0]['line'])
        self.assertIn('no frontmatter', result['problems'][0]['message'])

    def test_lists_every_problem_at_once(self):
        details = '---\ntitle: A\nrelease: 1\nmarking: B\nauthor: C\n---\n'
        self.markdown.write_text(details + '# Title\n\n######## Too deep\n\n![Missing](assets/none.png)\n\n######## Deep\n', encoding='utf-8')
        result = self.call('checkMarkdown', **self.choose())['result']
        self.assertEqual([p['line'] for p in result['problems']], [5, 9, 11, 13])

    def test_finds_a_problem_in_a_part_of_a_split_document(self):
        details = '---\ntitle: A\nrelease: 1\nmarking: B\nsections:\n  - parts/two.md\n---\n'
        self.markdown.write_text(details, encoding='utf-8')
        (self.folder / 'parts').mkdir()
        (self.folder / 'parts' / 'two.md').write_text('# Two\n\n######## Too deep\n', encoding='utf-8')
        result = self.call('checkMarkdown', **self.choose())['result']
        self.assertEqual([(p['file'], p['line']) for p in result['problems']], [('parts/two.md', 3)])
        self.assertEqual(Path(self.portal.problems[0]['path']).resolve(), (self.folder / 'parts' / 'two.md').resolve())

    def test_explains_when_the_check_cannot_run(self):
        templates = self.folder / 'templates'
        shutil.copytree(HERE.parent / 'testdocs' / 'templates', templates)
        (templates / 'operations-report' / 'template.json').write_text('{ "template": "missing.docx" }', encoding='utf-8')
        self.portal.templates_folder = templates
        self.assertIn('missing.docx', self.call('checkMarkdown', **self.choose())['error'])

    def test_reports_a_frontmatter_problem_on_its_line(self):
        self.markdown.write_text(self.markdown.read_text(encoding='utf-8').replace('marking:', 'author: Someone\nmarking:'), encoding='utf-8')
        result = self.call('checkMarkdown', **self.choose())['result']
        self.assertEqual([p['line'] for p in result['problems']], [4])
        self.assertIn("Unknown field 'author'", result['problems'][0]['message'])

    def test_setup_says_when_the_yaml_module_is_missing(self):
        original = portal_server.run_powershell
        portal_server.run_powershell = lambda *a, **k: {'ok': True, 'parameters': [], 'modules': []}
        self.addCleanup(setattr, portal_server, 'run_powershell', original)
        self.assertIn('Install-Module -Name powershell-yaml', self.call('checkSetup')['error'])

    def test_reads_the_list_from_a_converter_with_a_check_mode(self):
        script = self.folder / 'newer converter.ps1'
        script.write_text('param($Markdown, $TemplateConfig, $ReviewFile, [switch] $NoReviewFile, [switch] $Check)\n'
                          '\'{"problems":[{"line":3,"message":"First"},{"file":"part.md","line":9,"message":"Second"}]}\'\n'
                          'exit 2\n', encoding='utf-8')
        self.portal.converter = script
        result = self.call('checkMarkdown', **self.choose())['result']
        self.assertEqual([(p['file'], p['line'], p['message']) for p in result['problems']],
                         [(None, 3, 'First'), ('part.md', 9, 'Second')])

    def test_uses_only_files_chosen_in_a_window(self):
        job = self.choose()
        other = self.folder / 'other.md'
        other.write_text('# Other\n', encoding='utf-8')
        self.assertIn('Browse', self.call('checkMarkdown', **{**job, 'file': str(other)})['error'])
        self.assertIn('Browse', self.call('createWord', **{**job, 'folder': str(self.folder.parent)})['error'])

    def test_selects_an_example_that_converts(self):
        self.portal.example = self.markdown
        self.call('start')
        file = self.call('useExample')['result']  # Opens no window, so nothing is in self.picks.
        self.assertEqual(file['path'], str(self.markdown))
        self.call('checkSetup')
        job = {'templateId': 'operations-report', 'file': file['path'], 'folder': file['folder']}
        checked = self.call('checkMarkdown', **job)['result']
        self.assertTrue(checked['ok'], checked)
        self.assertIn('review', checked)
        self.assertNotIn('lastFileFolder', self.portal.settings)

    def test_says_when_the_example_is_missing(self):
        self.portal.example = self.folder / 'missing.md'
        self.assertIn('not found', self.call('useExample')['error'])

    def test_cancelling_a_window_returns_nothing(self):
        self.picks += [None, None]
        self.assertIsNone(self.call('chooseFile')['result'])
        self.assertIsNone(self.call('chooseFolder')['result'])

    def test_remembers_a_template_only_when_asked(self):
        self.call('checkMarkdown', **self.choose())
        self.assertIsNone(self.call('start')['result']['rememberedTemplateId'])
        self.call('rememberTemplate', templateId='technical-memo')
        self.assertEqual(self.call('start')['result']['rememberedTemplateId'], 'technical-memo')
        self.call('rememberTemplate', templateId=None)
        self.assertIsNone(self.call('start')['result']['rememberedTemplateId'])
        self.assertIn('no longer available', self.call('rememberTemplate', templateId='other')['error'])

    def test_skips_a_broken_template_and_keeps_the_rest(self):
        templates = self.folder / 'templates'
        shutil.copytree(HERE.parent / 'testdocs' / 'templates', templates)
        (templates / 'technical-memo' / 'template.json').unlink()
        self.portal.templates_folder = templates
        setup = self.call('start')['result']
        self.assertEqual([t['id'] for t in setup['templates']], ['operations-report', 'procedure-guide'])
        self.assertIn('technical-memo', setup['warnings'][0])

    def test_stays_on_this_computer(self):
        self.assertEqual(self.server.server_address[0], '127.0.0.1')
        with unittest.mock.patch('socket.getfqdn', side_effect=AssertionError('looked up a network name')):
            portal_server.Server(self.portal).server_close()

    def test_turns_away_other_web_pages_and_programs(self):
        for headers in ({'X-Portal-Key': 'wrong'}, {'Origin': 'https://example.com'}, {'Host': 'example.com'}):
            with self.subTest(headers):
                self.assertEqual(self.send('/api/start', headers=headers)[0], 403)
        self.assertEqual(self.send('/', headers={'Host': 'example.com'}, method='GET')[0], 403)
        self.call('start')
        self.assertEqual(self.send('/covers/technical-memo', method='GET')[0], 404)
        self.assertEqual(self.send(f'/covers/technical-memo?key={self.server.key}', method='GET')[0], 200)
        self.assertEqual(self.send('/../server.py', method='GET')[0], 404)
        self.assertEqual(self.send('/api/remember')[0], 404)


class PythonChoiceTest(unittest.TestCase):
    """The portal runs on the project's own Python, and says so when it is missing."""

    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.project = Path(temporary.name) / 'runtime' / 'python' / 'python3'
        self.other = Path(temporary.name) / 'other' / 'python3'

    def test_missing_project_python_stops(self):
        self.assertEqual(portal_server.python_to_use(self.other, self.project), 'missing')

    def test_other_python_starts_again_on_the_project_python(self):
        self.project.parent.mkdir(parents=True)
        self.project.touch()
        self.assertEqual(portal_server.python_to_use(self.other, self.project), 'restart')

    def test_project_python_carries_on(self):
        self.project.parent.mkdir(parents=True)
        self.project.touch()
        self.assertEqual(portal_server.python_to_use(self.project, self.project), 'ok')

    def test_windowless_python_beside_it_carries_on(self):
        self.project.parent.mkdir(parents=True)
        self.project.touch()
        windowless = self.project.parent / 'pythonw.exe'
        windowless.touch()
        self.assertEqual(portal_server.python_to_use(windowless, self.project), 'ok')

    def test_project_python_path_is_beside_the_portal(self):
        portal_server.PROJECT_PYTHON.relative_to(HERE.parent / 'runtime' / 'python')



class StartFolderTest(unittest.TestCase):
    """File windows start in Documents until something has been chosen."""

    def test_documents_folder_exists(self):
        folder = portal_server.documents_folder()
        self.assertTrue(folder.is_dir())
        if sys.platform == 'darwin':
            self.assertEqual(folder, Path.home() / 'Documents')

    def ask_start(self, start):
        reply = unittest.mock.Mock(returncode=0, stdout='{"path": null}', stderr='')
        with unittest.mock.patch.object(portal_server.subprocess, 'run', return_value=reply) as run:
            portal_server.ask('file', 'Title', start)
        return run.call_args.args[0][-2]

    def test_window_is_told_which_files_to_offer(self):
        reply = unittest.mock.Mock(returncode=0, stdout='{"path": null}', stderr='')
        with unittest.mock.patch.object(portal_server.subprocess, 'run', return_value=reply) as run:
            portal_server.ask('file', 'Title')
            self.assertEqual(run.call_args.args[0][-1], 'markdown')
            portal_server.ask('file', 'Title', '', 'docx')
            self.assertEqual(run.call_args.args[0][-1], 'docx')

    def test_nothing_chosen_starts_in_documents(self):
        self.assertEqual(self.ask_start(''), str(portal_server.documents_folder()))

    def test_missing_folder_starts_in_documents(self):
        self.assertEqual(self.ask_start('/no/such/folder'), str(portal_server.documents_folder()))

    def test_remembered_folder_comes_first(self):
        with tempfile.TemporaryDirectory() as folder:
            self.assertEqual(self.ask_start(folder), folder)

    def test_windows_only_helpers_do_nothing_elsewhere(self):
        if sys.platform != 'win32':
            self.assertEqual(portal_server.windows_now(), {})
            portal_server.bring_to_front({}, lambda kind, title: True)



class SupplementTest(unittest.TestCase):
    """A template supplement shows on its tile and in the check result. See "Template supplements" in ../md-word/CLAUDE.md."""

    def test_note_names_what_changes(self):
        output = json.dumps({'problems': [], 'supplement': {'overridesStyles': ['Note'], 'addsStyles': ['GroupDivider'],
                                                            'overridesFeatures': [], 'addsFeatures': ['horizontalLine']}})
        self.assertEqual(portal_server.supplement_note(output), 'Uses the template supplement, which overrides the styles Note; '
                         'adds the styles GroupDivider; adds a style for horizontalLine.')

    def test_no_supplement_no_note(self):
        self.assertIsNone(portal_server.supplement_note('{"problems":[]}'))
        self.assertIsNone(portal_server.supplement_note('not JSON'))

    def test_tile_knows_about_a_supplement(self):
        with tempfile.TemporaryDirectory() as folder:
            shutil.copytree(HERE.parent / 'testdocs' / 'templates', Path(folder) / 'templates')
            report = Path(folder) / 'templates' / 'operations-report'
            shutil.copy(MD_WORD / 'supplement-sample' / 'supplement.json', report)
            shutil.copy(MD_WORD / 'supplement-sample' / 'supplement.docx', report)
            templates, _ = portal_server.load_templates(Path(folder) / 'templates')
        self.assertTrue(templates['operations-report']['supplement'])
        self.assertFalse(templates['procedure-guide']['supplement'])


@unittest.skipUnless(portal_server.find_powershell(), 'PowerShell 7 is not installed')
class SupplementCheckTest(unittest.TestCase):
    def test_check_result_says_what_the_supplement_changes(self):
        with tempfile.TemporaryDirectory() as folder:
            templates = Path(folder) / 'templates'
            shutil.copytree(HERE.parent / 'testdocs' / 'templates', templates)
            for name in ('supplement.json', 'supplement.docx'):
                shutil.copy(MD_WORD / 'supplement-sample' / name, templates / 'operations-report')
            document = Path(folder) / 'doc.md'
            document.write_text('---\ntitle: A\nrelease: 1.0\nmarking: B\n---\n\nText.\n\n---\n', encoding='utf-8')
            document.with_suffix('.review.yaml').write_text('version: 1\nexclusions: []\n', encoding='utf-8')
            portal = portal_server.Portal(MD_WORD / 'Convert-MarkdownToWord.ps1', templates, HERE.parent / 'testdocs' / 'sample.md',
                                          Path(folder) / 'settings')
            portal.start()
            portal.checkSetup()
            chosen = portal.use_file(document, remember=False)
            result = portal.checkMarkdown('operations-report', chosen['path'], chosen['folder'])
        self.assertTrue(result['ok'], result)
        self.assertIn('adds a style for horizontalLine', result['supplement'])

    def test_clearing_use_supplement_leaves_it_out(self):
        with tempfile.TemporaryDirectory() as folder:
            templates = Path(folder) / 'templates'
            shutil.copytree(HERE.parent / 'testdocs' / 'templates', templates)
            for name in ('supplement.json', 'supplement.docx'):
                shutil.copy(MD_WORD / 'supplement-sample' / name, templates / 'operations-report')
            document = Path(folder) / 'doc.md'
            document.write_text('---\ntitle: A\nrelease: 1.0\nmarking: B\n---\n\nText.\n\n---\n', encoding='utf-8')
            document.with_suffix('.review.yaml').write_text('version: 1\nexclusions: []\n', encoding='utf-8')
            portal = portal_server.Portal(MD_WORD / 'Convert-MarkdownToWord.ps1', templates, HERE.parent / 'testdocs' / 'sample.md',
                                          Path(folder) / 'settings')
            portal.start()
            portal.checkSetup()
            chosen = portal.use_file(document, remember=False)
            result = portal.checkMarkdown('operations-report', chosen['path'], chosen['folder'], supplement=False)
            # Without the supplement there is no style for the horizontal line, so the check finds it.
            self.assertFalse(result['ok'], result)
            self.assertNotIn('supplement', result)
            self.assertIn('Horizontal lines are not supported', result['problems'][0]['message'])
            # A template with no supplement ignores the box.
            plain = portal.job('procedure-guide', chosen['path'], chosen['folder'], supplement=False)
            self.assertNotIn('NoSupplement', plain)

    def test_a_converter_without_the_switch_says_so(self):
        portal = portal_server.Portal(MD_WORD / 'Convert-MarkdownToWord.ps1', HERE.parent / 'testdocs' / 'templates', HERE.parent / 'testdocs' / 'sample.md', Path('unused'))
        portal.templates = {'t': {'supplement': True, 'config': Path('template.json')}}
        portal.parameters = ['Check']
        with self.assertRaisesRegex(portal_server.Problem, 'cannot leave out the template supplement'):
            portal.job('t', 'file.md', 'folder', supplement=False)


if __name__ == '__main__':
    unittest.main()


@unittest.skipUnless(portal_server.find_powershell(), 'PowerShell 7 is not installed')
class ConverterWrapperTest(unittest.TestCase):
    """run-converter.ps1, which runs every converter for the server."""

    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)

    def script(self, text):
        path = self.folder / 'converter with spaces.ps1'
        path.write_text(text, encoding='utf-8')
        return path

    def test_warnings_come_back_apart_from_the_output(self):
        path = self.script("param([string] $Name)\nWrite-Warning \"Check $Name.\"\n'done'\nWrite-Warning 'Second.'\nWrite-Host 'noise'\n")
        result = portal_server.run_powershell(path, {'Name': 'the title'})
        self.assertTrue(result['ok'])
        self.assertEqual(result['output'], 'done')
        self.assertEqual(result['warnings'], ['Check the title.', 'Second.'])

    def test_a_converter_that_throws_fails_and_keeps_its_warnings_out_of_the_message(self):
        path = self.script("Write-Warning 'Before.'\nthrow 'The Word file could not be read.'\n")
        result = portal_server.run_powershell(path, {})
        self.assertFalse(result['ok'])
        self.assertEqual(result['message'], 'The Word file could not be read.')

    def test_reports_only_the_modules_asked_for(self):
        path = self.script('param([switch] $ExtractImages)\n')
        self.assertEqual(portal_server.run_powershell(path)['modules'], [])
        result = portal_server.run_powershell(path, modules=['no-such-module-here'])
        self.assertIn('ExtractImages', result['parameters'])
        self.assertEqual(result['modules'], [])
