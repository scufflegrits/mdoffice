# md-portal

A small web page, running on the engineer's own PC, that converts a Markdown file into a Word document, or a Word document back into Markdown, without the engineer touching PowerShell.

## Read this first

- **This is a proof of concept. Keep it small.** Build only what is under "Proof of concept". Everything else belongs in `md-portal-roadmap.md`.
- **Do not build roadmap items** unless the user asks for one by name. If a new idea comes up, suggest a roadmap entry and carry on.
- **The portal is a front end, not a converter.** It runs the existing md-word and word-md PowerShell scripts. Never copy or rewrite conversion logic in Python.
- The md-word code in this repository is an older snapshot. Read the script you actually have for its real parameters and behavior.
- **This repository is public and one-way.** Never push from the development copy to it, and never put real templates, documents, names or server paths in it.
- The user's current instruction beats this file.

**Decided** means the user stated or approved it. **Default** is a suggestion: use it unless the user says otherwise, and mention it when you build it.

## Why it exists

The converter saves time, but opening PowerShell and typing commands feels like extra work, especially to administrators and new engineers. The portal removes that hurdle: pick a template by its picture, pick a file, click Convert.

## Proof of concept

**Decided**

1. Start the portal from a desktop shortcut or the command line. The page opens in the default browser.
2. Choose the Markdown file with a Browse button, or click **Try the example document** to select the one included with the portal. This comes first, because nothing else is useful without a document.
3. Choose a template by clicking an image of its cover page. None is selected at first, so nobody converts with the wrong one by accident. Ticking **Remember my selection** selects the same one next time. The document is checked as soon as both are chosen, and again if either changes.
4. Choose where to save with a Browse button. The default is the Markdown file's folder.
5. Click Convert. Four steps along the bottom of the page light up in order, with arrows between them:

   PowerShell → Markdown → Word file → Page numbers

   Each step turns green when it passes. If one fails, it turns red, the rest do not run, and the details appear underneath. These steps have no numbers, because the engineer's own steps are numbered 1 to 3. PowerShell is checked when the page opens.
6. See either the saved file, with **Open in Word** and **Open folder** buttons, or the problems to fix.

The Markdown file is **always checked before it is converted**, and every problem is listed, so the engineer can fix them all in one go.

- Convert always checks again, because the file may have changed since the last check. It stays clickable when there are problems.
- **Check again** checks the document and creates nothing. It is for engineers who are still writing.
- A running step shows a spinner, and the time so far after 5 seconds. The older converter took 2 seconds for 80,000 words and 57 seconds for 800,000 on a Mac. Measure the development copy on a work PC.
- Each problem has an **Open in VS Code** button that opens the file at that line.

Nothing is uploaded, zipped or downloaded. The Markdown file and its images stay where they are, and the result is saved straight to the chosen folder.

The title, signers and revision history come from the frontmatter the engineer types in the Markdown file. The page does not edit them.

### Done when

- An engineer who has never used PowerShell can convert a document without help.
- The result is identical to running the converter from the command line with the same inputs.
- A document with images in nearby folders converts correctly.
- A mistake in the Markdown shows the converter's message, including the file and line number.
- An existing Word file is never replaced without asking.

## What exists

The page, the server and the sample templates are built and work on a Mac with the older converter in this repository. See `README.md` and `ui/README.md`. Keep the structure, and extend it instead of starting again.

**Not done or not tested:**

- **Windows.** Tried by hand on a Windows 11 lab VM on 2026-12-13, without Word. See `../test-matrix.md`. Everything worked after four fixes, agreed with the user and checked there:
  1. With nothing chosen yet, a file window starts in the user's Documents folder. Windows is asked where that is (`SHGetKnownFolderPath`), because work PCs often move it to OneDrive or a share. A Mac uses `~/Documents`, Linux `xdg-user-dir`, and the home folder is the fallback. A remembered folder still comes first; the save folder falls back to the Markdown file's folder.
  2. The file windows show the portal's icon from `icons/`, not tkinter's feather.
  3. Windows keeps a window opened by a background program behind the browser, and flashes its taskbar button. **Open folder**, **Open in VS Code** and **Open in Word** now wait up to 10 seconds for their window and bring it to the front. See `bring_to_front` in `server.py`.
  4. `start-portal.cmd` needs a console, which on Windows 11 can open Windows Terminal, with the engineer's restored tabs, and leaves a window in the taskbar. `New-PortalShortcut.ps1` makes a desktop shortcut that runs `server.py` with `pythonw.exe` instead, with no window. `start-portal.cmd` stays, for seeing the server's messages.

  Still to check on a work PC: **Open in Word** with Word installed, and a Word file that is already open.
- **Proxy.** Work PCs use a proxy with a PAC file. The portal needs no proxy setting. Edge never sends `127.0.0.1` through a proxy, whatever the PAC file says, and the server's one request of its own, in `already_running`, skips the proxy on purpose. Only an IT policy that adds `<-loopback>` to `ProxyBypassList` could change that: check `edge://policy` on a work PC. If it is there, the page will not load, and IT has to allow `127.0.0.1`.
- **Page numbers.** `updatePages(resultId)` validates the saved result and returns manual guidance directly. Keep `WORD_FINISH_ENABLED` false until the converter ships its desktop Word worker.
- **Full check.** The portal uses the converter's `-Check` parameter if it has one, and expects JSON: `{"problems": [{"file": "...", "line": 1, "message": "..."}]}`. The converter in this repository has it. If the development copy does not, the portal does a trial conversion in a temporary folder, which finds only the first problem.
- **Template supplements.** Built on 2026-12-13. A template with a `supplement.json` beside its JSON shows a **Use supplement** tick box under its cover, ticked each time the page opens. Clearing it passes the converter's `-NoSupplement`; a converter without that parameter gets a clear message instead. A passed check says what the supplement changes. The portal only reads that from the converter's `-Check` JSON. See "Template supplements" in `../md-word/CLAUDE.md`.
- **Real templates.** The templates here are sanitized copies of the CDRL and Misc posted templates, with one fix the posted ones do not have yet: appendix titles are in the contents, with each appendix heading style one outline level below them, as the template owners have been asked to do. See "Appendix outline levels" in `../md-word/CLAUDE.md`. Never commit an unsanitized one: keep real ones outside the repository and point `config.json` at them.
- **Word to Markdown tab.** Built on 2026-12-16 at the user's request. It runs `../word-md/Convert-WordDocumentToMarkdown.ps1`. The output folder is remembered apart from the Word save folder; the Markdown, review sidecar and picture folder are one set, checked and confirmed before converting, converted into a staging folder and put in place by `publish.py`. See "Word to Markdown" in `ui/README.md`. Tested on a Mac with the real converters and in headless Brave. Still to check on Windows: Explorer's **Open folder** with spaces in the path, a locked file during replacement, and an output folder in OneDrive.
- **Convert back to Word.** Built on 2026-12-16 at the user's request. A button on the Word to Markdown result selects the new Markdown on the Markdown to Word tab (`useMarkdownResult`, latest result only). It converts nothing by itself; the template, save folder, check and replacement question work as usual.
- **Split into one file per section.** Built on 2026-12-16 at the user's request. A tick box on the Word to Markdown tab passes word-md's `-Split` and `-PartsDirectory`; `<stem>_parts` joins the output set and is replaced as a whole, like the picture folder.
- **One conversion at a time.** A check or conversion of either kind is refused, not queued, while another runs. The two tabs share the lock.

**To connect the development converter:** set its path in `config.json`, then run `python -m unittest discover tests` on the project's Python. The tests use the converter in `../md-word/`, so expect to update them as it changes.

**Do not remove `server_bind` from `server.py`.** Python's web server otherwise looks up the computer's network name, which is slow and made macOS ask for permission to search the local network.

## How it works

**Decided**

- A Python web server runs on the engineer's PC, on the project's own Python 3.12.16. See `../python-runtime.md`. `server.py` starts itself again on that Python when started with another, and stops with the setup command when it is missing. Any Python in that folder counts, so `pythonw.exe` does not restart. The desktop shortcut and `start-portal.cmd` use it directly. `--any-python` skips this, for a quick try.
- It runs the PowerShell converter in the background and shows the outcome.
- Files never leave the PC.
- Templates are a local folder for now.

**Default**

- Use only the Python standard library and plain HTML, CSS and JavaScript. There is then nothing else to install or get approved. No build step and no database.

### Browse buttons

Browsers do not tell a page the real location of a chosen or dropped file, so a normal web file picker cannot work here. Without the location, the converter cannot find the images. The Python side must open a native Windows file or folder window and return the path.

`tkinter` can do this. It is unreliable outside a program's main thread, so open the window from a short separate Python process. Bring it to the front, because it can otherwise appear behind the browser.

Do not add drag and drop. It has the same missing-location problem.

### Templates

**Default.** One folder per template:

~~~text
templates/
  misc/
    portal.json      display name, converter, and the names of the files below
    template.docx
    template.json    made by the md-word extractor
    cover.png        picture of the cover page
~~~

- Adding a folder adds a template to the page. No code change is needed.
- `portal.json` says which converter to use. Only `md-word` exists today, but PowerPoint is planned.
- The template folder's location is a setting, because it is expected to move to a shared place later.
- Skip a broken template folder with a clear message and keep the others working.
- `cover.png` can be made by hand for now.

### Running the converter

**Built in this repository, for comparison.** When the converter advertises `DiagramFolder`, a conversion check can return an opaque `diagramId`. The server binds it to the document, template, output folder and supplement choice. Keep the ID through overwrite confirmation. Release it on completion or cancellation. Idle jobs expire after 15 minutes. Standalone checks keep no pictures. Show optional check warnings even when the document passes.

- The PowerShell step checks that PowerShell 7 (`pwsh`), the `powershell-yaml` module, the converter script and the template can be found. If not, say what is missing.
- Pass arguments as a list, never as one command string. File names contain spaces and symbols.
- The Markdown step needs a check mode in the converter that lists every problem without creating a file. `../md-word/CLAUDE.md` describes it. Never write those checks in Python, or the two will disagree. Until it exists, show the first problem the converter reports.
- Use the exit code to decide whether it worked. Show the converter's message, without PowerShell's formatting noise.
- Run one conversion at a time, and show that it is working. Long documents take time.
- If the output file exists, ask first, then pass `-Force`. If it is open in Word, say so and ask the engineer to close it.
- When enabled, the page numbers step runs the converter's `-Finish` work on the file just saved. If that is missing or fails, the step turns amber, not red, and shows the manual instructions: press Ctrl+A then F9 in Word, update each list and the fields in each header and footer, and save.

### VS Code and the example

- Prefer the user installation under LOCALAPPDATA, then the system installation under Program Files. On the managed PC both existed and PATH selected the system copy. Tests simulate both locations, fallback, missing executables and the exact file and line. Verify foreground focus and line 42 on Windows with the [acceptance case](../testdocs/README.md#portal-and-editor).
- Open a problem with VS Code's `--goto file:line` option. Run `Code.exe` itself. The `code` command on Windows is a batch file, which is harder to call safely.
- The page sends only the number of the problem. The server looks up the file from its latest check, so the page cannot ask for any other file.
- **Decided.** **Try the example document** selects the included example straight away, without opening a window. Every release must include the example and its images.
- The example must always convert with the converter it ships with, because it is the first thing a new engineer tries. That is `../testdocs/posted/example.md`, which fits both templates.
- Saving to the example's own folder needs permission to write there. If the portal is installed somewhere engineers cannot write to, ask the user where its Word file should go.

### Starting and stopping

**Default**

- The shortcut starts the server and opens the page. If the portal is already running, it only opens the page. Closing the browser does not stop it.
- A Quit button on the page stops the server.
- Remember the last folders used, and the template if asked to, in a small settings file in the user's profile, not in the program folder.

### Safety

The server can read and write files as the engineer, so other programs and web pages must not be able to use it.

- Listen on `127.0.0.1` only, never on the network.
- Create a random token at each start and require it on every request that does something.
- Reject requests whose `Host` or `Origin` is not the portal's own address.
- **Open in Word** and **Open folder** work only on the result of the latest conversion, not on any path sent by the page.
- Do not write document content to logs.

## Converter contract

Every converter the portal runs goes through `run-converter.ps1`, so a new one (the template extractor, PowerPoint) fits without changing the wrapper. A converter must:

- Take named parameters, with explicit output paths. The portal chooses every path; nothing is written beside the input unless the portal asks.
- Fail by throwing, or with a non-zero exit code. The wrapper turns either into `ok: false` with the message.
- Give guidance with `Write-Warning`. The wrapper returns warnings in `warnings`, apart from the output, and a warning is never a failure.
- Never prompt. The portal runs PowerShell with `-NonInteractive`.
- Name the modules it needs. The portal's setup check sends them in the request (`modules`), and the wrapper reports which are installed.
- Own any Office application it starts. Word or PowerPoint started through COM is not a child of PowerShell, so the portal's 30-minute timeout cannot stop it. The converter records the instance it started, closes only that one, and has its own time limit shorter than the portal's. See `../md-word/docs/finish.md`.

## Keep the future possible, without building it

Keep three jobs in separate functions or files: choosing the input, running the converter, and saving the result. If the portal moves to a server, the first and last change, and the middle one stays.

## Ask the user

1. Where does the md-word converter live on the PC, relative to the portal?
2. Which template should be the first tile?
3. Who will be the first person to try it, other than the user?

## Working on the code

- Build the shortest path first: one template, one file, one Convert button. Then add saving choices and error display.
- Test file names with spaces, a missing image, an output file that exists, and an output file open in Word.
- Record what was tested, and how, in `../test-matrix.md`.
- The portal runs on the project's own Python, 3.12.16. Run its tests on it too. See `../python-runtime.md`.
- Use made-up content in tests and samples.
- Keep progress notes in a separate file. New versions of this file come from the public repository, and local edits would conflict.
