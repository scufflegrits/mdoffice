"""Opens a normal file or folder window and prints the choice as JSON.

server.py runs this as a separate process, because tkinter windows are
unreliable outside a program's main thread.

Usage: dialogs.py file|folder TITLE [START_FOLDER]
"""
import json
import subprocess
import sys
from pathlib import Path

ICONS = Path(__file__).resolve().parent / 'icons'

MAC_SCRIPT = '''
on run argv
    set pickType to item 1 of argv
    set windowTitle to item 2 of argv
    set startFolder to item 3 of argv
    tell current application to activate
    if pickType is "file" then
        if startFolder is "" then
            set picked to choose file with prompt windowTitle of type {"md", "markdown"}
        else
            set picked to choose file with prompt windowTitle of type {"md", "markdown"} default location (POSIX file startFolder)
        end if
    else
        if startFolder is "" then
            set picked to choose folder with prompt windowTitle
        else
            set picked to choose folder with prompt windowTitle default location (POSIX file startFolder)
        end if
    end if
    return POSIX path of picked
end run
'''


def pick_on_mac(kind, title, start):
    done = subprocess.run(['osascript', '-', kind, title, start], input=MAC_SCRIPT,
                          capture_output=True, text=True, encoding='utf-8')
    if done.returncode == 0:
        return done.stdout.rstrip('\n')
    if '-128' in done.stderr:  # The person clicked Cancel.
        return None
    raise RuntimeError(done.stderr.strip())


def pick_with_tkinter(kind, title, start):
    import tkinter
    from tkinter import filedialog
    if sys.platform == 'win32':
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # Sharp text on high-resolution screens.
        except (AttributeError, OSError):
            pass
    root = tkinter.Tk()
    root.withdraw()
    set_icon(root)
    root.attributes('-topmost', True)  # Otherwise the window can open behind the browser.
    root.update()
    options = {'parent': root, 'title': title, 'initialdir': start or None}
    if kind == 'file':
        return filedialog.askopenfilename(filetypes=[('Markdown files', '*.md *.markdown')], **options) or None
    return filedialog.askdirectory(mustexist=True, **options) or None


def set_icon(root):
    """Shows the portal's icon instead of tkinter's feather. A missing icon is not worth failing for."""
    import tkinter
    try:
        images = [tkinter.PhotoImage(master=root, file=str(ICONS / f'portal-{size}.png')) for size in (16, 24, 32, 48, 64)]
        root.iconphoto(True, *images)
        root.icon_images = images  # Keep them alive while the window is open.
    except tkinter.TclError:
        pass


if __name__ == '__main__':
    kind, title = sys.argv[1:3]
    start = sys.argv[3] if len(sys.argv) > 3 else ''
    pick = pick_on_mac if sys.platform == 'darwin' else pick_with_tkinter
    # ASCII-only JSON, so accented file names survive any console encoding.
    print(json.dumps({'path': pick(kind, title, start)}))
