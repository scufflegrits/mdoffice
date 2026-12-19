"""The local server behind the md-portal page.

Runs only on this PC. It opens file windows, runs the md-word and word-md
converters and reports what happened. It has no conversion rules of its own.

Usage: python server.py [--no-browser] [--converter FILE] [--word-md-converter FILE] [--templates FOLDER]
                        [--example FILE] [--any-python]

It runs on the project's own Python, which ../runtime/Get-Python.ps1 puts in ../runtime/python/.
Started with any other Python, it starts again on that one.
"""
import argparse
import base64
import contextlib
import hmac
import json
import os
import re
import secrets
import shutil
import socketserver
import subprocess
import sys
import tempfile
import threading
import urllib.request
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlsplit

import publish

HERE = Path(__file__).resolve().parent
PROJECT_PYTHON = HERE.parent / 'runtime' / 'python' / ('python.exe' if os.name == 'nt' else 'bin/python3')
MISSING_PYTHON = ("md-portal runs on the project's own Python, which is not set up on this PC yet.\n"
                  'In PowerShell 7, from the project folder, run:  pwsh runtime/Get-Python.ps1\n'
                  'Then start the portal again. See runtime/README.md.')
PAGES = {'/': 'index.html', '/index.html': 'index.html', '/style.css': 'style.css',
         '/app.js': 'app.js', '/portal.js': 'portal.js', '/word-md.js': 'word-md.js'}
TYPES = {'.html': 'text/html; charset=utf-8', '.css': 'text/css; charset=utf-8',
         '.js': 'text/javascript; charset=utf-8', '.svg': 'image/svg+xml',
         '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg'}
NO_WINDOW = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
CONVERTER_TIMEOUT = 30 * 60
# Enable only when the converter ships its desktop Word worker.
WORD_FINISH_ENABLED = False
# Folders the Word to Markdown tab makes inside the chosen output folder. See publish.py.
WORD_MD_STAGING = '.word-md-staging-'
WORD_MD_BACKUP = '.word-md-backup-'
ANOTHER_CONVERSION = 'Another conversion is running. Wait for it to finish, then try again.'


class Problem(Exception):
    """Something the engineer should be told about, in plain words."""


class ReviewFileMissing(Problem):
    """The page must ask before converting without the Markdown review sidecar."""


class ReviewFileChanged(Problem):
    """A sidecar appeared after the user chose to continue without one."""


def say(text):
    if sys.stdout:
        print(text, flush=True)


def settings_folder():
    if os.environ.get('MD_PORTAL_SETTINGS'):
        return Path(os.environ['MD_PORTAL_SETTINGS'])
    if sys.platform == 'win32':
        return Path(os.environ['LOCALAPPDATA']) / 'md-portal'
    if sys.platform == 'darwin':
        return Path.home() / 'Library' / 'Application Support' / 'md-portal'
    return Path.home() / '.config' / 'md-portal'


def read_json(path):
    try:
        return json.loads(Path(path).read_text(encoding='utf-8-sig'))
    except (OSError, ValueError):
        return {}


def write_private_json(path, data):
    """Only this person can read the file, because it can hold the portal's key."""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.unlink(missing_ok=True)
    with os.fdopen(os.open(path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600), 'w', encoding='utf-8') as file:
        json.dump(data, file)


# ---------------------------------------------------------------- Choosing files

def documents_folder():
    """The user's Documents folder, wherever this PC keeps it, or the home folder."""
    home = Path.home()
    found = None
    if sys.platform == 'win32':
        found = windows_documents_folder()
    elif sys.platform == 'darwin':
        found = home / 'Documents'
    elif shutil.which('xdg-user-dir'):
        try:
            done = subprocess.run(['xdg-user-dir', 'DOCUMENTS'], capture_output=True, text=True, timeout=5)
            found = Path(done.stdout.strip()) if done.returncode == 0 and done.stdout.strip() else None
        except (OSError, subprocess.SubprocessError):
            found = None
    return found if found and found.is_dir() else home


def windows_documents_folder():
    """Asks Windows, because work PCs often move Documents to OneDrive or a file share."""
    import ctypes
    from ctypes import wintypes

    class GUID(ctypes.Structure):
        _fields_ = [('Data1', wintypes.DWORD), ('Data2', wintypes.WORD), ('Data3', wintypes.WORD),
                    ('Data4', ctypes.c_ubyte * 8)]

    # FOLDERID_Documents, {FDD39AD0-238F-46AF-ADB4-6C85480369C7}
    documents = GUID(0xFDD39AD0, 0x238F, 0x46AF, (ctypes.c_ubyte * 8)(0xAD, 0xB4, 0x6C, 0x85, 0x48, 0x03, 0x69, 0xC7))
    path = ctypes.c_wchar_p()
    try:
        if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(documents), 0, None, ctypes.byref(path)) != 0:
            return None
        return Path(path.value)
    except (AttributeError, OSError):
        return None
    finally:
        if path:
            ctypes.windll.ole32.CoTaskMemFree(path)


def ask(kind, title, start='', file_type='markdown'):
    """Shows a file or folder window. Returns a Path, or None if cancelled. file_type is markdown or docx."""
    start = start if start and Path(start).is_dir() else str(documents_folder())
    done = subprocess.run([sys.executable, str(HERE / 'dialogs.py'), kind, title, start, file_type],
                          capture_output=True, text=True, creationflags=NO_WINDOW)
    if done.returncode != 0:
        raise Problem('The file window could not be opened. ' + (done.stderr.strip().splitlines() or [''])[-1])
    path = json.loads(done.stdout)['path']
    return Path(path) if path else None


# ---------------------------------------------------------------- Templates

def load_templates(folder):
    """Returns the usable templates by id, and a message for each one skipped."""
    templates, skipped = {}, []
    if not folder.is_dir():
        return templates, [f'The template folder was not found: {folder}']
    for item in sorted(folder.iterdir()):
        if not item.is_dir() or item.name.startswith('.'):
            continue
        info = read_json(item / 'portal.json')
        if not isinstance(info, dict) or not all(isinstance(info.get(k), str) for k in ('name', 'converter', 'config', 'cover')):
            skipped.append(f"Template '{item.name}' was skipped: portal.json is missing or incomplete.")
        elif info['converter'] != 'md-word':
            skipped.append(f"Template '{item.name}' was skipped: there is no converter named '{info['converter']}'.")
        elif not (item / info['config']).is_file():
            skipped.append(f"Template '{item.name}' was skipped: {info['config']} was not found.")
        elif not (item / info['cover']).is_file() or (item / info['cover']).suffix.lower() not in TYPES:
            skipped.append(f"Template '{item.name}' was skipped: the cover image was not found.")
        else:
            config = item / info['config']
            # A template supplement sits beside the template JSON. See "Template supplements" in ../md-word/CLAUDE.md.
            settings = read_json(config)
            templates[item.name] = {'name': info['name'], 'config': config, 'cover': item / info['cover'],
                                    'supplement': (config.parent / 'supplement.json').is_file(),
                                    # A template prepared from one as posted. word-md reads a document typed into
                                    # it by hand with its config.
                                    'posted': isinstance(settings, dict) and settings.get('layout') == 'posted'}
    return templates, skipped


# ---------------------------------------------------------------- Running the converter

def find_powershell():
    found = shutil.which('pwsh')
    if not found and sys.platform == 'win32':
        usual = Path(os.environ.get('ProgramFiles', r'C:\Program Files')) / 'PowerShell' / '7' / 'pwsh.exe'
        found = str(usual) if usual.is_file() else None
    return found


def run_powershell(script, parameters=None, modules=()):
    """Runs a converter through run-converter.ps1. Without parameters, it reports the converter's parameters
    and which of the named modules are installed. The reply's 'warnings' holds the converter's Write-Warning
    messages, apart from its output."""
    powershell = find_powershell()
    if not powershell:
        raise Problem('PowerShell 7 was not found on this PC. Install it, then try again.')
    job = {'script': str(script)}
    if parameters is not None:
        job['parameters'] = parameters
    if modules:
        job['modules'] = list(modules)
    request = base64.b64encode(json.dumps(job).encode('utf-8')).decode('ascii')
    try:
        done = subprocess.run([powershell, '-NoProfile', '-NonInteractive', '-File', str(HERE / 'run-converter.ps1'), request],
                              capture_output=True, text=True, encoding='utf-8', errors='replace',
                              stdin=subprocess.DEVNULL, timeout=CONVERTER_TIMEOUT, creationflags=NO_WINDOW)
    except subprocess.TimeoutExpired:
        raise Problem('The converter was stopped because it took longer than 30 minutes.')
    try:
        return json.loads(done.stdout.strip().splitlines()[-1])
    except (IndexError, ValueError):
        detail = re.sub(r'\x1b\[[0-9;]*m', '', done.stderr).strip()
        raise Problem('PowerShell could not run the converter. ' + detail[-500:])


def line_in(message):
    match = re.search(r'\bline (\d+)\b', message)
    return int(match.group(1)) if match else None


def listed_problems(output):
    """Reads the converter's check result: a list, or an object with a 'problems' list."""
    try:
        data = json.loads(output)
    except ValueError:
        return None
    if isinstance(data, dict):
        data = data.get('problems')
    if not isinstance(data, list) or not all(isinstance(p, dict) and p.get('message') for p in data):
        return None
    return [{'file': p.get('file'), 'line': p.get('line'), 'message': p['message']} for p in data]


def supplement_note(output):
    """Says what the template supplement changes, from the converter's check result, or None if there is none."""
    try:
        data = json.loads(output)
    except ValueError:
        return None
    found = data.get('supplement') if isinstance(data, dict) else None
    if not isinstance(found, dict):
        return None
    def names(key):
        return ', '.join(str(name) for name in found.get(key) or [])
    parts = [text for key, text in (('overridesStyles', 'overrides the styles '), ('addsStyles', 'adds the styles '),
                                    ('overridesFeatures', 'changes the style used for '), ('addsFeatures', 'adds a style for '))
             if names(key) for text in [text + names(key)]]
    return f"Uses the template supplement, which {'; '.join(parts)}." if parts else 'Uses the template supplement, which changes nothing.'


# ---------------------------------------------------------------- Opening things

def find_vscode():
    if sys.platform == 'win32':
        places = [(os.environ.get('LOCALAPPDATA'), 'Programs'), (os.environ.get('ProgramFiles'), '')]
        options = [Path(root) / sub / 'Microsoft VS Code' / 'Code.exe' for root, sub in places if root]
    else:
        options = [Path('/Applications/Visual Studio Code.app/Contents/Resources/app/bin/code')]
        if shutil.which('code'):
            options.append(Path(shutil.which('code')))
    return next((str(path) for path in options if path.is_file()), None)


def windows_now():
    """Visible top-level windows on Windows, as {handle: (class, title)}. Empty elsewhere."""
    if sys.platform != 'win32':
        return {}
    import ctypes
    from ctypes import wintypes
    user32 = ctypes.windll.user32
    user32.IsWindowVisible.argtypes = (wintypes.HWND,)
    user32.GetClassNameW.argtypes = user32.GetWindowTextW.argtypes = (wintypes.HWND, wintypes.LPWSTR, ctypes.c_int)
    found = {}

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def each(hwnd, _):
        if user32.IsWindowVisible(hwnd):
            kind, title = ctypes.create_unicode_buffer(256), ctypes.create_unicode_buffer(512)
            user32.GetClassNameW(hwnd, kind, 256)
            user32.GetWindowTextW(hwnd, title, 512)
            found[hwnd] = (kind.value, title.value)
        return True

    user32.EnumWindows(each, 0)
    return found


def bring_to_front(before, wanted, seconds=10):
    """Windows keeps a window opened by a background program, like this server, behind the browser,
    and flashes its taskbar button instead. This waits for the window that wanted(class, title)
    accepts, new or retitled since before, and brings it to the front. Runs in the background."""
    if sys.platform != 'win32':
        return

    def wait():
        import time
        deadline = time.monotonic() + seconds
        while time.monotonic() < deadline:
            for hwnd, (kind, title) in windows_now().items():
                if before.get(hwnd) != (kind, title) and wanted(kind, title):
                    show_in_front(hwnd)
                    return
            time.sleep(0.2)

    threading.Thread(target=wait, daemon=True).start()


def show_in_front(hwnd):
    import ctypes
    from ctypes import wintypes
    user32, kernel32 = ctypes.windll.user32, ctypes.windll.kernel32
    user32.GetForegroundWindow.restype = wintypes.HWND
    user32.GetWindowThreadProcessId.argtypes = (wintypes.HWND, ctypes.c_void_p)
    for name in ('IsIconic', 'BringWindowToTop', 'SetForegroundWindow'):
        getattr(user32, name).argtypes = (wintypes.HWND,)
    user32.ShowWindow.argtypes = (wintypes.HWND, ctypes.c_int)
    # Windows lets this thread move the focus only while it shares input with the window in front.
    front = user32.GetWindowThreadProcessId(user32.GetForegroundWindow(), None)
    mine = kernel32.GetCurrentThreadId()
    attached = bool(front) and front != mine and user32.AttachThreadInput(mine, front, True)
    try:
        if user32.IsIconic(hwnd):
            user32.ShowWindow(hwnd, 9)  # SW_RESTORE
        user32.BringWindowToTop(hwnd)
        user32.SetForegroundWindow(hwnd)
    finally:
        if attached:
            user32.AttachThreadInput(mine, front, False)


def open_file(path):
    if sys.platform == 'win32':
        before = windows_now()
        os.startfile(path)
        bring_to_front(before, lambda kind, title: kind == 'OpusApp' and path.stem in title)
    else:
        subprocess.run(['open' if sys.platform == 'darwin' else 'xdg-open', str(path)], check=True)


def show_in_folder(path):
    if sys.platform == 'win32':
        before = windows_now()
        subprocess.Popen(f'explorer /select,"{path}"')
        bring_to_front(before, lambda kind, title: kind == 'CabinetWClass')
    elif sys.platform == 'darwin':
        subprocess.run(['open', '-R', str(path)], check=True)
    else:
        subprocess.run(['xdg-open', str(path.parent)], check=True)


# ---------------------------------------------------------------- The portal

class Portal:
    """One method for each function the page calls. See ui/README.md."""

    ACTIONS = ('start', 'rememberTemplate', 'chooseFile', 'useExample', 'chooseFolder', 'checkSetup', 'checkMarkdown',
               'releaseDiagrams', 'createWord', 'updatePages', 'openInWord', 'openFolder', 'openProblem',
               'chooseWordFile', 'chooseMarkdownFolder', 'useSourceFolder', 'checkWordMdSetup', 'convertToMarkdown',
               'removeBackup', 'openMarkdown', 'openMarkdownFolder', 'useMarkdownResult')

    def __init__(self, converter, templates_folder, example, settings, word_md_converter=None):
        self.converter = Path(converter)
        self.word_md_converter = Path(word_md_converter or HERE.parent / 'word-md' / 'Convert-WordDocumentToMarkdown.ps1')
        self.word_md_parameters = []
        self.word_files = set()  # Word documents picked in a window, apart from Markdown files.
        self.markdown_result = None  # The Word to Markdown result, apart from md-word's self.result.
        self.markdown_result_id = None
        self.backups = {}  # Leftover backup folders reported to the page, by an ID the page sends back.
        self.templates_folder = Path(templates_folder)
        self.example = Path(example)
        self.settings_file = Path(settings) / 'settings.json'
        self.settings = read_json(self.settings_file)
        self.templates = {}
        self.parameters = []
        self.files, self.folders = set(), set()  # Only what the person picked in a window may be used.
        self.problems = []
        self.result = None
        self.result_id = None
        self.window_open = threading.Lock()
        self.converting = threading.RLock()  # Held by whatever is converting. See one_at_a_time().
        self.diagram_jobs = {}
        self.diagram_root = Path(settings) / 'temporary-diagrams'

    def releaseDiagrams(self, diagramId):
        with self.converting:
            entry = self.diagram_jobs.pop(diagramId, None)
            if entry:
                _, directory, timer = entry
                timer.cancel()
                directory.cleanup()
        return {'ok': True}

    def close_diagrams(self):
        with self.converting:
            for key in list(self.diagram_jobs):
                self.releaseDiagrams(key)

    def hold_diagrams(self, directory, identity):
        key = secrets.token_urlsafe(24)
        timer = threading.Timer(15 * 60, self.releaseDiagrams, args=(key,))
        timer.daemon = True
        self.diagram_jobs[key] = (identity, directory, timer)
        timer.start()
        return key

    @contextlib.contextmanager
    def one_at_a_time(self):
        """Refuses to start a check or conversion of either kind while another is running, instead of waiting.
        The lock is re-entrant, so a conversion can call its own check."""
        if not self.converting.acquire(blocking=False):
            raise Problem(ANOTHER_CONVERSION)
        try:
            yield
        finally:
            self.converting.release()

    def remember(self, **values):
        self.settings.update(values)
        try:
            write_private_json(self.settings_file, self.settings)
        except OSError as error:
            say(f'Settings were not saved: {error}')

    # Setting up the page

    def start(self):
        self.templates, skipped = load_templates(self.templates_folder)
        for message in skipped:
            say(message)
        return {
            'templates': [{'id': key, 'name': t['name'], 'cover': f'/covers/{quote(key)}', 'supplement': t['supplement'],
                           'posted': t['posted']}
                          for key, t in self.templates.items()],
            'rememberedTemplateId': self.settings.get('rememberedTemplateId'),
            'editor': 'VS Code' if find_vscode() else None,
            'warnings': skipped,
            'wordMd': {'folder': self.remembered_markdown_folder()},
        }

    def remembered_markdown_folder(self):
        """The Word to Markdown output folder chosen last time, if it is still there. The page may use it,
        so it is trusted like a folder chosen in a window."""
        folder = self.settings.get('lastWordMdOutputFolder')
        if not isinstance(folder, str) or not Path(folder).is_dir():
            return None
        self.folders.add(folder)
        return folder

    def rememberTemplate(self, templateId):
        """Selects this template the next time the page opens. None forgets it."""
        if templateId is not None and templateId not in self.templates:
            raise Problem('That template is no longer available. Reload the page.')
        self.remember(rememberedTemplateId=templateId)

    # Choosing the input

    def ask_once(self, kind, title, start='', file_type='markdown'):
        if not self.window_open.acquire(blocking=False):
            return None  # A window is already open.
        try:
            return ask(kind, title, start, file_type)
        finally:
            self.window_open.release()

    def use_file(self, path, remember=True):
        path = Path(os.path.abspath(path))  # Not resolve(), which turns mapped drives into server paths.
        self.files.add(str(path))
        self.folders.add(str(path.parent))
        if remember:
            self.remember(lastFileFolder=str(path.parent))
        return {'name': path.name, 'folder': str(path.parent), 'path': str(path)}

    def chooseFile(self):
        path = self.ask_once('file', 'Choose a Markdown file', self.settings.get('lastFileFolder', ''))
        return self.use_file(path) if path else None

    def useExample(self):
        if not self.example.is_file():
            raise Problem(f'The example document was not found: {self.example}')
        return self.use_file(self.example, remember=False)

    def chooseFolder(self):
        start = self.settings.get('lastSaveFolder') or self.settings.get('lastFileFolder', '')
        path = self.ask_once('folder', 'Choose where to save the Word file', start)
        if not path:
            return None
        folder = os.path.abspath(path)
        self.folders.add(folder)
        self.remember(lastSaveFolder=folder)
        return folder

    # The four steps

    def checkSetup(self):
        if not self.converter.is_file():
            raise Problem(f'The converter was not found: {self.converter}')
        found = run_powershell(self.converter, modules=['powershell-yaml'])
        if not found['ok']:
            raise Problem('The converter could not be read. ' + found['message'])
        if 'powershell-yaml' not in found.get('modules', []):
            raise Problem('The powershell-yaml module is not installed. In PowerShell 7, run: '
                          'Install-Module -Name powershell-yaml -Scope CurrentUser')
        self.parameters = found['parameters']
        if not {'ReviewFile', 'NoReviewFile'}.issubset(self.parameters):
            raise Problem('The md-word converter is out of date. Update the project before using the portal.')
        return {'ok': True}

    def job(self, templateId, file, folder, supplement=True, noReviewFile=False):
        if templateId not in self.templates:
            raise Problem('That template is no longer available. Reload the page.')
        # The page's Use supplement box. Leaving the supplement out needs the converter's -NoSupplement.
        leave_out = not supplement and self.templates[templateId]['supplement']
        if leave_out and 'NoSupplement' not in self.parameters:
            raise Problem('This converter cannot leave out the template supplement. Tick Use supplement, '
                          'or remove the supplement from the template folder.')
        if file not in self.files or folder not in self.folders:
            raise Problem('Choose the file and folder again with the Browse buttons.')
        if not Path(file).is_file():
            raise Problem(f'{Path(file).name} is no longer there. Choose the file again.')
        if not Path(folder).is_dir():
            raise Problem(f'The folder is no longer there: {folder}')
        review_file = Path(file).with_suffix('.review.yaml')
        if review_file.is_file():
            if noReviewFile:
                raise ReviewFileChanged(f'{review_file.name} appeared after you chose to proceed without it.')
            if 'ReviewFile' not in self.parameters:
                raise Problem('The md-word converter cannot read review sidecars. Update the project.')
            review = {'ReviewFile': str(review_file)}
        else:
            if not noReviewFile:
                raise ReviewFileMissing(f'No review sidecar was found: {review_file.name}.')
            if 'NoReviewFile' not in self.parameters:
                raise Problem('The md-word converter cannot proceed without a review sidecar. Update the project.')
            review = {'NoReviewFile': True}
        return {'Markdown': file, 'TemplateConfig': str(self.templates[templateId]['config']),
                **({'NoSupplement': True} if leave_out else {}), **review}

    def checkMarkdown(self, templateId, file, folder, supplement=True, forConversion=False, noReviewFile=False):
        with self.one_at_a_time():
            directory = None
            try:
                # Validate the selected paths before probing their companion sidecar.
                self.job(templateId, file, folder, supplement, noReviewFile)
                if forConversion and 'DiagramFolder' in self.parameters and 'Check' in self.parameters:
                    self.diagram_root.mkdir(mode=0o700, parents=True, exist_ok=True)
                    directory = tempfile.TemporaryDirectory(dir=self.diagram_root, prefix='job-')
                result = self._check(templateId, file, folder, supplement, directory, noReviewFile)
                if directory and result['ok'] and any(Path(directory.name).glob('*.json')):
                    identity = (templateId, file, folder, supplement, noReviewFile)
                    result['diagramId'] = self.hold_diagrams(directory, identity)
                    directory = None
                return result
            except ReviewFileMissing as error:
                return {'ok': False, 'reviewFileMissing': True, 'message': str(error)}
            except ReviewFileChanged as error:
                return {'ok': False, 'reviewFileChanged': True, 'message': str(error)}
            finally:
                if directory:
                    directory.cleanup()

    def _check(self, templateId, file, folder, supplement, directory, noReviewFile=False):
        job = self.job(templateId, file, folder, supplement, noReviewFile)
        if directory:
            job['DiagramFolder'] = directory.name
        notes = {}
        self.problems, name, supplement = [], Path(file).name, None
        with self.converting:
            if 'Check' in self.parameters:
                result = run_powershell(self.converter, {**job, 'Check': True})
                found = listed_problems(result['output'])
                supplement = supplement_note(result['output'])
                if found is not None:
                    report = json.loads(result['output'])
                    if isinstance(report, dict) and report.get('warnings'):
                        notes['warnings'] = report['warnings']
                    review = report.get('review') if isinstance(report, dict) else None
                    if isinstance(review, dict):
                        notes['review'] = f"Using {review.get('file', 'review sidecar')}; excluding {review.get('exclusions', 0)} span(s)."
                    self.problems = found
                elif result['ok']:
                    raise Problem('The converter\'s check did not return a list the portal can read.')
            else:
                # This converter has no check of its own, so do a trial conversion and throw it away.
                # It stops at the first problem.
                with tempfile.TemporaryDirectory(prefix='md-portal-') as trial:
                    result = run_powershell(self.converter, {**job, 'Output': str(Path(trial) / 'check.docx')})
                if not result['ok'] and line_in(result['message']):
                    self.problems = [{'file': name, 'line': line_in(result['message']), 'message': result['message']}]
        if supplement:
            notes['supplement'] = supplement
        if self.problems:
            for problem in self.problems:
                problem['path'] = os.path.abspath(Path(file).parent / (problem['file'] or name))
            found = {'ok': False, 'problems': [{k: p[k] for k in ('file', 'line', 'message')} for p in self.problems]}
            return {**found, **notes}
        if not result['ok']:
            raise Problem(result['message'] or 'The converter stopped without giving a reason.')
        return {'ok': True, **notes}

    def createWord(self, templateId, file, folder, replace=False, supplement=True, diagramId=None, draft=False, noReviewFile=False):
        with self.one_at_a_time():
            identity = (templateId, file, folder, supplement, noReviewFile)
            entry = self.diagram_jobs.get(diagramId)
            if entry and entry[0] != identity:
                raise Problem('The selected document changed. Check it again.')
            if diagramId and not entry:
                # The overwrite prompt may have outlived its temporary directory.
                checked = self.checkMarkdown(*identity[:4], forConversion=True, noReviewFile=noReviewFile)
                if not checked['ok']:
                    raise Problem('The document changed. Check it again to see the problems.')
                diagramId = checked.get('diagramId')
                entry = self.diagram_jobs.get(diagramId)
            waiting = False
            try:
                result = self._create(templateId, file, folder, replace, supplement, entry, draft, noReviewFile)
                waiting = result.get('exists', False)
                if waiting and entry:
                    result['diagramId'] = diagramId
                return result
            finally:
                if entry and not waiting:
                    self.releaseDiagrams(diagramId)

    def _create(self, templateId, file, folder, replace, supplement, entry, draft, noReviewFile=False):
        job = self.job(templateId, file, folder, supplement, noReviewFile)
        if draft:
            if 'Draft' not in self.parameters:
                raise Problem('This converter cannot add a DRAFT watermark. Use a converter that supports -Draft.')
            job['Draft'] = True
        if entry:
            job['DiagramFolder'] = entry[1].name
        target = Path(folder) / (Path(file).stem + '.docx')
        about = {'name': target.name, 'folder': folder}
        if target.exists():
            if not replace:
                return {'ok': False, 'exists': True, **about}
            try:
                with open(target, 'r+b'):
                    pass
            except PermissionError:
                raise Problem(f'{target.name} cannot be replaced. If it is open in Word, close it, then convert again.')
        with self.converting:
            self.result = None
            result = run_powershell(self.converter, {**job, 'Output': str(target), **({'Force': True} if replace else {})})
        if not result['ok']:
            raise Problem(result['message'] or 'The converter stopped without giving a reason.')
        if not target.is_file():
            raise Problem('The converter finished, but the Word file is not there.')
        self.result = target
        self.result_id = secrets.token_urlsafe(24)
        return {'ok': True, 'resultId': self.result_id, **about}

    def updatePages(self, resultId):
        with self.one_at_a_time():
            try:
                path = self.latest(resultId)
            except Problem as error:
                return {'ok': False, 'unavailable': True, 'message': str(error)}
            if not WORD_FINISH_ENABLED:
                return {'ok': False, 'message': 'Update the fields in Word before you print or send the document.'}
            if not {'Finish', 'Document'}.issubset(self.parameters):
                raise Problem('This converter cannot finish an existing Word file.')
            reply = run_powershell(self.converter, {'Finish': True, 'Document': str(path)})
            if not reply['ok']:
                raise Problem(reply.get('message') or 'Word finishing failed.')
            try:
                report = json.loads(reply['output'])
            except (KeyError, ValueError, TypeError):
                report = None
            if isinstance(report, dict):
                issues = report.get('issues')
                if report.get('status') == 'updated' and issues == []:
                    return {'ok': True}
                if (report.get('status') in ('manual', 'review') and isinstance(issues, list)
                        and issues and all(isinstance(issue, str) for issue in issues)):
                    return {'ok': False, 'message': ' '.join(issues)}
            raise Problem('The converter returned an unreadable finishing result.')

    def latest(self, result_id):
        if not result_id or result_id != self.result_id:
            raise Problem('Another conversion has replaced this result. Check the output folder.')
        if not self.result or not self.result.is_file():
            raise Problem('The Word file is no longer there. Convert again.')
        return self.result

    def openInWord(self, resultId):
        open_file(self.latest(resultId))

    def openFolder(self, resultId):
        show_in_folder(self.latest(resultId))

    def openProblem(self, index):
        if not isinstance(index, int) or not 0 <= index < len(self.problems):
            raise Problem('That problem is out of date. Check the file again.')
        problem, editor = self.problems[index], find_vscode()
        if not editor:
            raise Problem('VS Code was not found on this PC.')
        before = windows_now()
        subprocess.Popen([editor, '--goto', f"{problem['path']}:{problem['line'] or 1}"], creationflags=NO_WINDOW)
        name = Path(problem['path']).name
        bring_to_front(before, lambda kind, title: 'Visual Studio Code' in title and name in title)


    # Word to Markdown. See "Word to Markdown" in ui/README.md.

    def chooseWordFile(self):
        path = self.ask_once('file', 'Choose a Word document', self.settings.get('lastWordFileFolder', ''), 'docx')
        if not path:
            return None
        path = Path(os.path.abspath(path))
        if path.suffix.lower() != '.docx':
            raise Problem('Choose a Word document whose name ends in .docx.')
        self.word_files.add(str(path))
        self.folders.add(str(path.parent))
        self.remember(lastWordFileFolder=str(path.parent))
        return {'name': path.name, 'folder': str(path.parent), 'path': str(path)}

    def chooseMarkdownFolder(self):
        start = self.settings.get('lastWordMdOutputFolder') or self.settings.get('lastWordFileFolder', '')
        path = self.ask_once('folder', 'Choose where to save the Markdown files', start)
        if not path:
            return None
        return self.use_markdown_folder(os.path.abspath(path))

    def useSourceFolder(self, file):
        """Saves next to the Word document, and remembers that choice like a folder chosen with Browse."""
        if file not in self.word_files:
            raise Problem('Choose the Word document again with the Browse button.')
        return self.use_markdown_folder(str(Path(file).parent))

    def use_markdown_folder(self, folder):
        self.folders.add(folder)
        self.remember(lastWordMdOutputFolder=folder)
        return folder

    def checkWordMdSetup(self):
        if not self.word_md_converter.is_file():
            raise Problem(f'The Word to Markdown converter was not found: {self.word_md_converter}')
        found = run_powershell(self.word_md_converter)
        if not found['ok']:
            raise Problem('The Word to Markdown converter could not be read. ' + found['message'])
        if not {'ExtractImages', 'MediaDirectory', 'ReviewFile'}.issubset(found['parameters']):
            raise Problem('The Word to Markdown converter is out of date. Update the project before using this tab.')
        self.word_md_parameters = found['parameters']
        return {'ok': True}

    def convertToMarkdown(self, file, folder, extractImages=True, replace=False, confirmed=None, split=False, templateId=None):
        """Converts into a staging folder, then puts the Markdown, its review sidecar and, with Extract images,
        its picture folder, and with split, its parts folder, in place as one set. An existing item is replaced only
        if the page confirmed it."""
        with self.one_at_a_time():
            if file not in self.word_files or folder not in self.folders:
                raise Problem('Choose the Word document and folder again with the Browse buttons.')
            source, target = Path(file), Path(folder)
            if not source.is_file():
                raise Problem(f'{source.name} is no longer there. Choose the Word document again.')
            if not target.is_dir():
                raise Problem(f'The folder is no longer there: {folder}')
            if not self.word_md_parameters:
                self.checkWordMdSetup()
            template = None
            if templateId is not None:
                template = self.templates.get(templateId)
                if not template or not template['posted']:
                    raise Problem('Choose the template the Word document was made from again.')
                if 'TemplateConfig' not in self.word_md_parameters:
                    raise Problem('This Word to Markdown converter cannot read a document made from a posted '
                                  'template. Update the project, or choose None.')
            if split and not {'Split', 'PartsDirectory'}.issubset(self.word_md_parameters):
                raise Problem('This Word to Markdown converter cannot split documents. Update the project, '
                              'or clear Split into one file per section.')
            names = markdown_output_set(source, bool(extractImages), bool(split))
            media_name, parts_name = source.stem + '_media', source.stem + '_parts'
            refuse_wrong_kinds(target, names)
            backups = self.tidy_leftovers(target)
            accepted = {name for name in (confirmed or []) if isinstance(name, str)} if replace else set()
            about = {'folder': folder, 'backups': backups}
            waiting = self.unconfirmed(target, names, accepted, about)
            if waiting:
                return waiting
            staging = publish.make_staging(target, WORD_MD_STAGING)
            try:
                parameters = {'InputPath': str(source), 'OutputPath': str(staging / names[0]), 'ReviewFile': str(staging / names[1])}
                if extractImages:
                    parameters.update(ExtractImages=True, MediaDirectory=str(staging / media_name))
                if split:
                    parameters.update(Split=True, PartsDirectory=str(staging / parts_name))
                if template:
                    parameters.update(TemplateConfig=str(template['config']))
                self.markdown_result = None
                result = run_powershell(self.word_md_converter, parameters)
                if not result['ok']:
                    raise Problem(result['message'] or 'The converter stopped without giving a reason.')
                if not (staging / names[0]).is_file():
                    raise Problem('The converter finished, but the Markdown file is not there.')
                # Something may have appeared while the question was open or while converting.
                waiting = self.unconfirmed(target, names, accepted, about)
                if waiting:
                    return waiting
                try:
                    publish.publish(staging, target, names, WORD_MD_BACKUP, source.stem)
                except publish.PublishError as error:
                    raise Problem(str(error)) from error
            finally:
                shutil.rmtree(staging, ignore_errors=True)
            self.markdown_result = target / names[0]
            self.markdown_result_id = secrets.token_urlsafe(24)
            media = extractImages and (target / media_name).is_dir()
            parts = split and (target / parts_name).is_dir()
            return {'ok': True, 'resultId': self.markdown_result_id, 'folder': folder, 'markdown': names[0],
                    'reviewFile': names[1], 'media': media_name if media else None,
                    'mediaLeftInPlace': not extractImages and (target / media_name).is_dir(),
                    'parts': parts_name if parts else None,
                    'partsLeftInPlace': not split and (target / parts_name).is_dir(),
                    'warnings': [str(text) for text in result.get('warnings') or []], 'backups': backups}

    def unconfirmed(self, target, names, accepted, about):
        """The exists answer, if an item of the set is there and the page has not confirmed replacing it."""
        existing = [name for name in names if (target / name).exists()]
        if not set(existing) - accepted:
            return None
        items = [{'name': name, 'folder': name.endswith(FOLDER_SUFFIXES)} for name in existing]
        return {'ok': False, 'exists': True, 'items': items, **about}

    def tidy_leftovers(self, folder):
        """Deletes staging folders a crash left in folder, and lists its backup folders for the page."""
        staging, backups = publish.leftovers(folder, WORD_MD_STAGING, WORD_MD_BACKUP)
        for stale in staging:
            shutil.rmtree(stale, ignore_errors=True)
        found = []
        for backup in backups:
            key = next((k for k, v in self.backups.items() if v == backup), None) or secrets.token_urlsafe(16)
            self.backups[key] = backup
            found.append({'id': key, 'name': backup.name, 'path': str(backup)})
        return found

    def removeBackup(self, backupId):
        backup = self.backups.pop(backupId, None) if isinstance(backupId, str) else None
        if not backup:
            raise Problem('That folder is out of date. Convert again to see the current list.')
        shutil.rmtree(backup, ignore_errors=True)
        if backup.exists():
            raise Problem(f'The folder could not be removed: {backup}')
        return {'ok': True}

    def latest_markdown(self, result_id):
        if not result_id or result_id != self.markdown_result_id:
            raise Problem('Another conversion has replaced this result. Check the output folder.')
        if not self.markdown_result or not self.markdown_result.is_file():
            raise Problem('The Markdown file is no longer there. Convert again.')
        return self.markdown_result

    def openMarkdown(self, resultId):
        path, editor = self.latest_markdown(resultId), find_vscode()
        if not editor:
            raise Problem('VS Code was not found on this PC.')
        before = windows_now()
        subprocess.Popen([editor, str(path)], creationflags=NO_WINDOW)
        bring_to_front(before, lambda kind, title: 'Visual Studio Code' in title and path.name in title)

    def openMarkdownFolder(self, resultId):
        show_in_folder(self.latest_markdown(resultId))

    def useMarkdownResult(self, resultId):
        """Convert back to Word: selects the Markdown just made for the Markdown to Word tab, as if it had been
        chosen with Browse. It converts nothing, and the remembered Markdown folder stays as it was."""
        return self.use_file(self.latest_markdown(resultId), remember=False)


FOLDER_SUFFIXES = ('_media', '_parts')  # The items of a Word to Markdown set that are folders.


def markdown_output_set(source, extract_images, split=False):
    """The converter's own output names for a Word document: Markdown, review sidecar, picture folder and parts
    folder. A folder is in the set only when its option is on; otherwise one already there is left alone."""
    names = [source.stem + '.md', source.stem + '.review.yaml']
    if extract_images:
        names.append(source.stem + '_media')
    if split:
        names.append(source.stem + '_parts')
    return names


def refuse_wrong_kinds(folder, names):
    """A folder where a file goes, or a file where the picture or parts folder goes, cannot be replaced safely."""
    for name in names:
        path = folder / name
        if name.endswith(FOLDER_SUFFIXES) and path.exists() and not path.is_dir():
            kind = 'picture' if name.endswith('_media') else 'parts'
            raise Problem(f'A file called {name} is in the way of the {kind} folder. Move or rename it, then convert again.')
        if not name.endswith(FOLDER_SUFFIXES) and path.is_dir():
            raise Problem(f'A folder called {name} is in the way. Move or rename it, then convert again.')


# ---------------------------------------------------------------- Web server

class Server(ThreadingHTTPServer):
    daemon_threads = True

    def __init__(self, portal, port=0):
        super().__init__(('127.0.0.1', port), Handler)
        self.portal = portal
        self.key = secrets.token_urlsafe(32)
        self.host = f'127.0.0.1:{self.server_port}'
        self.address = f'http://{self.host}/?key={self.key}'

    def server_bind(self):
        # HTTPServer also looks up this computer's network name here. That is slow, and makes
        # macOS ask for permission to find devices on the local network. The portal never needs it.
        socketserver.TCPServer.server_bind(self)
        self.server_name, self.server_port = self.server_address[:2]


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *_):
        pass  # Requests can contain file names. Do not record them.

    def reply(self, status, body=b'', kind='text/plain; charset=utf-8'):
        self.send_response(status)
        for name, value in {
            'Content-Type': kind, 'Content-Length': str(len(body)), 'Cache-Control': 'no-store',
            'Content-Security-Policy': "default-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'",
            'Referrer-Policy': 'no-referrer', 'X-Content-Type-Options': 'nosniff',
        }.items():
            self.send_header(name, value)
        self.end_headers()
        self.wfile.write(body)

    def reply_json(self, status, data):
        self.reply(status, json.dumps(data).encode('utf-8'), 'application/json')

    def allowed(self, key):
        return hmac.compare_digest((key or '').encode('utf-8'), self.server.key.encode('utf-8'))

    def do_GET(self):
        if self.headers.get('Host') != self.server.host:
            return self.reply(403, b'Forbidden')
        address = urlsplit(self.path)
        if address.path in PAGES:
            file = HERE / 'ui' / PAGES[address.path]
            return self.reply(200, file.read_bytes(), TYPES[file.suffix])
        if address.path.startswith('/covers/') and self.allowed(parse_qs(address.query).get('key', [''])[0]):
            template = self.server.portal.templates.get(unquote(address.path[len('/covers/'):]))
            if template:
                return self.reply(200, template['cover'].read_bytes(), TYPES[template['cover'].suffix.lower()])
        return self.reply(404, b'Not found')

    def do_POST(self):
        origin = self.headers.get('Origin')
        if (self.headers.get('Host') != self.server.host or origin not in (None, f'http://{self.server.host}')
                or not self.allowed(self.headers.get('X-Portal-Key'))):
            return self.reply_json(403, {'error': 'Start the portal again from the shortcut.'})
        try:
            size = int(self.headers.get('Content-Length', 0))
            if not 0 <= size <= 65536:
                raise ValueError
            values = json.loads(self.rfile.read(size) or b'{}')
            if not isinstance(values, dict):
                raise ValueError
        except ValueError:
            return self.reply_json(400, {'error': 'The request could not be read.'})
        action = self.path[len('/api/'):] if self.path.startswith('/api/') else ''
        if action == 'ping':
            return self.reply_json(200, {'result': 'md-portal'})
        if action == 'quit':
            self.reply_json(200, {'result': None})
            threading.Thread(target=self.server.shutdown).start()
            return None
        if action not in Portal.ACTIONS:
            return self.reply_json(404, {'error': 'Unknown action.'})
        try:
            return self.reply_json(200, {'result': getattr(self.server.portal, action)(**values)})
        except Problem as problem:
            return self.reply_json(200, {'error': str(problem)})
        except Exception as error:  # The page should always get an answer it can show.
            say(f'{action} failed: {type(error).__name__}')
            return self.reply_json(200, {'error': f'Something went wrong in the portal. ({type(error).__name__}: {error})'})


def already_running(file):
    """Returns the address of a portal that is already running, if there is one."""
    info = read_json(file)
    if not info.get('host') or not info.get('key'):
        return None
    request = urllib.request.Request(f"http://{info['host']}/api/ping", data=b'{}', headers={'X-Portal-Key': info['key']})
    try:
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))  # Never through a company proxy.
        with opener.open(request, timeout=2) as reply:
            if json.load(reply).get('result') == 'md-portal':
                return f"http://{info['host']}/?key={info['key']}"
    except (OSError, ValueError):
        pass
    return None


def python_to_use(current, project):
    """Says whether to carry on, start again on the project's Python, or stop because it is missing.
    Any Python in the project's folder will do, such as pythonw.exe, which runs with no window."""
    if not project.is_file():
        return 'missing'
    return 'ok' if Path(current).resolve().parent == project.resolve().parent else 'restart'


def main():
    if '--any-python' in sys.argv[1:]:
        say(f'Running on {sys.executable}, not the project\'s own Python, because of --any-python.')
    else:
        choice = python_to_use(sys.executable, PROJECT_PYTHON)
        if choice == 'missing':
            say(MISSING_PYTHON)
            raise SystemExit(1)
        if choice == 'restart':
            say(f"Starting again on the project's own Python, {PROJECT_PYTHON}.")
            raise SystemExit(subprocess.call([str(PROJECT_PYTHON), str(Path(__file__).resolve()), *sys.argv[1:]]))

    config = read_json(HERE / 'config.json')
    parser = argparse.ArgumentParser(description='Convert between Markdown and Word from a web page on this PC.')
    parser.add_argument('--converter', default=config.get('converter', '../md-word/Convert-MarkdownToWord.ps1'))
    parser.add_argument('--word-md-converter', default=config.get('wordMdConverter', '../word-md/Convert-WordDocumentToMarkdown.ps1'))
    parser.add_argument('--templates', default=config.get('templates', 'templates'))
    parser.add_argument('--example', default=config.get('example', '../testdocs/posted/example.md'))
    parser.add_argument('--no-browser', action='store_true', help='print the address instead of opening it')
    parser.add_argument('--any-python', action='store_true', help="run on this Python, not the project's own")
    options = parser.parse_args()

    running = settings_folder() / 'running.json'
    address = already_running(running)
    if address:
        say('The portal is already running.')
        say(address) if options.no_browser else webbrowser.open(address)
        return

    # Relative paths start from this folder, wherever the portal is started from.
    portal = Portal(HERE / options.converter, HERE / options.templates, HERE / options.example, settings_folder(),
                    HERE / options.word_md_converter)
    # The single-instance check above excludes a live portal using this settings directory.
    for stale in portal.diagram_root.glob('job-*'):
        if stale.is_dir() and not stale.is_symlink():
            shutil.rmtree(stale, ignore_errors=True)
    server = Server(portal)
    write_private_json(running, {'host': server.host, 'key': server.key})
    say('The portal is running. Click Quit on the page, or press Ctrl+C here, to stop it.')
    say(server.address) if options.no_browser else webbrowser.open(server.address)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
        portal.close_diagrams()
        running.unlink(missing_ok=True)


if __name__ == '__main__':
    main()
