# md-portal

A small web page that turns a Markdown file into a Word document matching an approved template, or a Word document back into Markdown. Pick a template by its cover, pick your file, and click Convert.

It is the front end for [md-word](../md-word/README.md) and [word-md](../word-md/README.md), the PowerShell converters that do the actual work.

**Status:** proof of concept. The portal server and converter have been tested together on a Mac and a Windows 11 lab VM. Managed Windows validation is pending.

## Why

md-word lets engineers write in Markdown and leave the Word formatting to the template. That saves hours of fixing styles, footers and lists by hand. But opening PowerShell and typing commands feels like extra work, especially to administrators and new engineers.

md-portal removes that step.

## Goals

- **Easy for a first-time user.** No PowerShell, no commands and no training.
- **Same result as the command line.** The portal runs the md-word converter and has no conversion rules of its own.
- **Files stay on the PC.** Nothing is uploaded. The Word file is saved straight to the folder you choose.
- **Clear problems.** If something in the Markdown needs fixing, the page shows the file, the line and what to do.
- **Safe.** An existing Word file is never replaced without asking.

## How it works

1. Start the portal from a desktop shortcut or the command line. It opens in your browser.
2. Browse to your Markdown file, or click **Try the example document** to select the one that comes with the portal. Images are found where they already are.
3. Click the cover of the template you want. The document is checked as soon as both are chosen.
4. Choose where to save, or keep the same folder as the Markdown file.
5. For a review copy, select **Add DRAFT watermark**. This leaves the Markdown untouched. Choosing a different file clears the checkbox. A file marked `status: draft` always gets the watermark.
6. Click Convert. The page shows each step as it happens: PowerShell, Markdown, Word file, page numbers. The Markdown is always checked first, and every problem is listed with a button to open it in VS Code. **Check again** checks your fixes without converting.
7. Open the result in Word.

On Windows, **Open in VS Code** uses the user installation first, then the system installation. The terminal command `code` can select a different copy. See the [installation checks](../SETUP.md#2-install-vs-code) and [line 42 navigation test](../testdocs/README.md#portal-and-editor).

Use the [manual Word steps](../md-word/docs/finish.md#manual-steps) before sending a document. The experimental Word trial has not yet demonstrated reliable page numbers or shutdown on the work PC.

Behind the page, a Python server running only on your PC opens the file windows and runs the converter. It runs on the project's own Python, 3.12.16, which is set up once per PC; see the next section. It also needs PowerShell 7 with the `powershell-yaml` module, and md-word. See [md-word's requirements](../md-word/README.md#requirements) for the install command. Word is needed to open the result and update its page numbers.

The server accepts connections only from your own PC, and only from the page it opened.

### Word to Markdown

The **Word to Markdown** tab turns a `.docx` back into Markdown with word-md.

1. Browse to the Word document.
2. Choose where to save. The portal remembers the folder you chose last time, even after a restart; until you choose one, it saves beside the Word document. **Use the Word document's folder** switches back and remembers that choice.
3. If the document was typed into one of the posted templates, choose it under **Made from template**, so its cover values reach the frontmatter. Leave **Extract images** on to save the pictures beside the Markdown, then click Convert.

The result is `<name>.md`, its review sidecar `<name>.review.yaml` with any Word comments, and the pictures in `<name>_media`: the names the Markdown to Word tab expects, so the files can go straight back. Nothing else in the folder is touched.

- **Nothing is replaced without asking.** If any of those files is already there, the page lists them before converting. The picture folder is replaced as a whole, or removed if the new document has no pictures. With **Extract images** off, an existing picture folder is left as it is.
- **Safe replacement.** The portal converts into a hidden `.word-md-staging-…` folder first, moves the old files into a `.word-md-backup-…` folder, moves the new ones in, and only then deletes the backup. If something fails, the old files are put back. If even that fails, the page says where the backup is. A backup left by a crash is listed on the next conversion in that folder, with an offer to remove it.
- **Notes from the converter** are listed under the result, for example a cover field that still shows its placeholder or a comment it could not place. They do not mean the conversion failed.
- **Open in VS Code** opens the Markdown file; **Open folder** shows it in the folder.
- **Split into one file per section** saves `<name>.md` with the list of parts and one file per top-level heading in `<name>_parts`, the split form the Markdown to Word tab reads. An existing `<name>_parts` folder is replaced as a whole, after asking; with the box clear, it is left alone. See [the word-md guide](../word-md/README.md#split-into-one-file-per-section).
- **Convert back to Word** switches to the Markdown to Word tab with the new Markdown file selected, as if you had browsed to it. Choose the template and where to save, then click Convert as usual. The review sidecar beside the Markdown is used. If the Word file is going to the folder the original came from, the page asks before replacing it.

### Mermaid diagrams

Use the [converter templates and instructions](../md-word/README.md#running-mermaid-checks). A standalone check discards the pictures. During conversion the portal holds them for the save step, including the overwrite prompt. The converter redraws changed diagrams. Cancelling releases the job, and abandoned jobs expire after 15 minutes. A warning about missing project Python means the diagram style rules were skipped.

## Start it

To set up a new Windows PC from the project's ZIP file, follow the checklist in [`../SETUP.md`](../SETUP.md).

The first time on a PC, set up the project's Python. In PowerShell 7, from the project folder, run `pwsh runtime/Get-Python.ps1`. See [`../runtime/README.md`](../runtime/README.md). If it is missing, the portal says so and does not start.

- **Windows:** run `pwsh New-PortalShortcut.ps1` once, then double-click **Markdown to Word** on the desktop. The shortcut opens both tabs. The shortcut starts the portal with the project's `pythonw.exe`, which has no window, so nothing extra appears on screen or in the taskbar. To see the portal's messages instead, for example when something goes wrong, double-click `start-portal.cmd`.
- **Command line:** `python server.py` (`python3` on a Mac). Started with any other Python, it starts again on the project's own. For a quick try without it, add `--any-python`.

Click **Quit** on the page to stop it. Closing the browser leaves it running. Starting it again only opens the page again.

To try it with the converter in this repository, click **Try the example document**. It selects [`../testdocs/posted/example.md`](../testdocs/posted/example.md), which converts with both templates.

To see every outcome without converting anything, open [`ui/index.html`](ui/index.html) straight from disk. The dark bar at the top chooses which outcome to pretend happened.

## Settings

The portal looks for `../md-word/Convert-MarkdownToWord.ps1`, `../word-md/Convert-WordDocumentToMarkdown.ps1`, `templates/` and `../testdocs/posted/example.md`, the example document. To use others, create `config.json` beside `server.py`. Git ignores it.

~~~json
{
  "converter": "C:/Tools/md-word/Convert-MarkdownToWord.ps1",
  "wordMdConverter": "C:/Tools/word-md/Convert-WordDocumentToMarkdown.ps1",
  "templates": "C:/Tools/templates",
  "example": "C:/Tools/testdocs/example.md"
}
~~~

### Add a template

Add a folder to `templates/` with the Word template, its JSON from the md-word extractor, a picture of its cover, and a `portal.json`. For a template as posted, make the folder with `Initialize-PostedTemplate.ps1`; see "Use a posted template" in the [md-word README](../md-word/README.md#use-a-posted-template).

~~~json
{
  "name": "CDRL Document",
  "converter": "md-word",
  "config": "template.json",
  "cover": "cover.svg"
}
~~~

The cover can be PNG, JPG or SVG. To add a group's own styles, put a template supplement beside the template's JSON; the page then shows a **Use supplement** tick box under its cover. Restart the portal after adding one. See [`../md-word/supplement-sample/README.md`](../md-word/supplement-sample/README.md). Check that the `template` path inside the md-word JSON is correct from its new folder. Reload the page to see the template.

## What is not included

The first version is a proof of concept for one person's PC, with templates stored locally. Ideas such as shared templates, filling in document details on the page, PowerPoint and running on a server are in the [roadmap](md-portal-roadmap.md).

## Files

| File | Purpose |
| --- | --- |
| `server.py` | The local server |
| `dialogs.py` | Opens the file and folder windows |
| `publish.py` | Puts the Word to Markdown results in place as one set, with a backup and rollback |
| `New-PortalShortcut.ps1` | Puts a **Markdown to Word** shortcut on the Windows desktop |
| `start-portal.cmd` | Starts the portal with a window that shows its messages |
| `icons/` | The portal's icon, and `make_icons.py`, which draws it |
| `run-converter.ps1` | Runs the converter and returns its result to the server |
| `templates/` | The templates shown on the page: sanitized copies of the CDRL and Misc posted templates, with made-up program, agency, contract, CAGE, place and marking details. Their appendix titles are in the contents, with the appendix heading styles one outline level below, a fix asked of the template owners. The tests use the made-up templates in `../testdocs/templates/`. |
| `tests/` | Run with the project's Python: `../runtime/python/python.exe -m unittest discover tests` on Windows, `../runtime/python/bin/python3 …` on a Mac |
| [`ui/`](ui/README.md) | The page, and how to connect it to the server |
| [`md-portal-roadmap.md`](md-portal-roadmap.md) | Ideas for later |
| [`CLAUDE.md`](CLAUDE.md) | Requirements and decisions, for Claude Code |
| [`prompt.md`](prompt.md) | First message for Claude Code when starting development |
