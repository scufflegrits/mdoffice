# Setting up on a Windows PC

A checklist for getting md-word and md-portal working, from the project's ZIP file to a converted test document. Each step has a command to run and a check that it worked. Tick each box before moving on.

Setting up a work PC for the first time? Record each result in [`work-pc-checks.md`](work-pc-checks.md) as you go, so Claude Code at work can see what happened.

You need about 15 minutes and an internet connection. No administrator rights are needed, except possibly for PowerShell 7 in step 1.

For an IT review before installation, see [How conversion works on Windows](#how-conversion-works-on-windows).

## 1. Install PowerShell 7

PowerShell 7 runs the converter and the setup scripts. It is not the "Windows PowerShell" that comes with Windows. Both are on the approved software list, along with VS Code.

Many PCs already have it. Check first:

- [ ] Open **Windows PowerShell** from the Start menu, and run:

  ~~~powershell
  pwsh -Version
  ~~~

  If it says `pwsh` is not recognised, PowerShell 7 is not installed. If it prints `PowerShell 7.4` or later, it is ready: skip to "Open PowerShell 7" below. If PowerShell 7 is managed by IT on your PC, leave its version to them.
- [ ] Otherwise, install or update it:

  ~~~powershell
  winget install --id Microsoft.PowerShell --source winget --accept-package-agreements --accept-source-agreements
  ~~~

  The same command installs PowerShell 7 if it is missing, and updates it if it is older. Use `install`, not `upgrade`: `upgrade` fails when nothing is installed yet. If the newest version is already there, winget says "No available upgrade found", which is fine.

  If Windows asks for permission to make changes, allow it. If you are not allowed to, ask IT to install PowerShell 7 for you.
- [ ] Close that window, and open **PowerShell 7** from the Start menu (its icon is black). Use it for every step from here on.
- [ ] **Check:** this prints 7.4 or later.

  ~~~powershell
  $PSVersionTable.PSVersion.ToString()
  ~~~

## 2. Install VS Code

VS Code is where you write Markdown and see its preview. The portal's **Open in VS Code** button needs it.

Many PCs already have it. Check first:

- [ ] Run:

  ~~~powershell
  code --version
  ~~~

  If it prints a version number on its first line, VS Code is ready: go on to step 3. If it says `code` is not recognised, install it.
- [ ] Install it for your account only:

  ~~~powershell
  winget install --id Microsoft.VisualStudioCode --source winget --scope user --accept-package-agreements --accept-source-agreements
  ~~~

  Do not run this if VS Code is already installed: a copy installed for everyone on the PC may not be recognised, and you would end up with two.
- [ ] Close PowerShell 7 and open it again, so it finds the `code` command.
- [ ] **Check:** `code --version` now prints a version number on its first line.

## 3. Unpack the project

These commands put the project in an `mdoffice` folder in your user folder. Change `$zip` if the ZIP file is somewhere else, or has another name.

- [ ] Run:

  ~~~powershell
  $zip = "$HOME\Downloads\mdoffice.zip"
  Unblock-File $zip
  Expand-Archive $zip -DestinationPath "$HOME\mdoffice"
  Set-Location "$HOME\mdoffice"
  ~~~

  `Unblock-File` tells Windows the file is trusted. Without it, Windows marks every script in the ZIP as downloaded from the internet, and PowerShell refuses to run them.
- [ ] **Check:** this lists `md-portal`, `md-word`, `runtime` and `SETUP.md`.

  ~~~powershell
  Get-ChildItem -Name
  ~~~

  If you see a single folder instead, such as `mdoffice-main`, the files are one level down. Go into it with `Set-Location mdoffice-main` and check again. Use that folder as the project folder from here on.
- [ ] **Check:** this prints `RemoteSigned`, `Unrestricted` or `Bypass`.

  ~~~powershell
  Get-ExecutionPolicy
  ~~~

  If it prints `Restricted` or `AllSigned`, PowerShell will not run the project's scripts. Ask IT, and mention that the scripts are unsigned.

## 4. Install the YAML module

The converter needs the `powershell-yaml` module to read the details at the top of each Markdown file. It installs for your account only.

- [ ] Run, and answer **Y** if PowerShell asks whether to trust the PowerShell Gallery:

  ~~~powershell
  Install-Module -Name powershell-yaml -Scope CurrentUser
  ~~~

- [ ] **Check:** this prints a version number, such as `0.4.12`.

  ~~~powershell
  (Get-Module -ListAvailable powershell-yaml).Version.ToString()
  ~~~

If the PowerShell Gallery is blocked at work, ask IT how modules are installed there.

## 5. Get the project's Python

md-portal runs on its own copy of Python, 3.12.16, which this script downloads into the project folder. It installs nothing on the PC. See [`runtime/README.md`](runtime/README.md).

- [ ] From the project folder, run:

  ~~~powershell
  pwsh runtime/Get-Python.ps1
  ~~~

  It ends with `Python 3.12.16 is ready.` and the path of `python.exe`.

  If the download is blocked, the message names the file to get another way. Then run the script with that file:

  ~~~powershell
  pwsh runtime/Get-Python.ps1 -Archive "$HOME\Downloads\cpython-3.12.16+20261211-x86_64-pc-windows-msvc-install_only_stripped.tar.gz"
  ~~~

- [ ] **Check:** this prints `3.12.16 tkinter ok`. The portal's file windows need `tkinter`.

  ~~~powershell
  .\runtime\python\python.exe -c "import platform, tkinter; print(platform.python_version(), 'tkinter ok')"
  ~~~

## 6. Check the converter

- [ ] **Check:** the converter reads the sample document and finds nothing wrong. It prints `{"problems":[]}`.

  ~~~powershell
  pwsh md-word/Convert-MarkdownToWord.ps1 -Check -Markdown md-word/sample.md -TemplateConfig md-portal/templates/operations-report/template.json
  ~~~

- [ ] **Check:** the converter makes a Word file from it. It prints `Created` and the file's path.

  ~~~powershell
  pwsh md-word/Convert-MarkdownToWord.ps1 -Markdown md-word/sample.md -TemplateConfig md-portal/templates/operations-report/template.json -Output "$env:TEMP\mdoffice-check.docx" -Force
  ~~~

- [ ] If Word is installed, open that file. Press Ctrl+A, then F9, to update its page numbers. Then delete it.

## 7. Start the portal

- [ ] Put a **Markdown to Word** shortcut on your desktop:

  ~~~powershell
  pwsh md-portal/New-PortalShortcut.ps1
  ~~~

  It prints `Made the shortcut` and its path. The shortcut starts the portal with no window of its own, so nothing extra appears on screen or in the taskbar. If you move the project folder, run this again.
- [ ] Double-click **Markdown to Word** on the desktop.
- [ ] **Check:** the page opens in your browser, and **PowerShell** at the bottom shows a green tick.
- [ ] Click **Try the example document**, then a template cover. **Markdown** turns green with "No problems".
- [ ] Click **Quit** on the page when you are done. Closing the browser does not stop the portal: double-clicking the shortcut again brings the page back, and **Quit** there stops it.

If the portal will not start from the shortcut, double-click `md-portal\start-portal.cmd` instead. It shows the portal's messages in a window, which helps when something goes wrong.

## How conversion works on Windows

**PowerShell creates the DOCX locally.** You can start the same converter from the portal or the command line. Microsoft Word is optional for conversion. Use it afterward to update fields and check pagination. Setup downloads dependencies, but conversion uses local files and sends no document or diagram content to an external rendering service.

| Component | Responsibility |
| --- | --- |
| Project Python | Runs the optional portal and checks diagram source against the Mermaid standard when the converter calls the linter. |
| PowerShell 7 | Reads Markdown, resolves references and coordinates diagram rendering. |
| Microsoft Edge | Runs the diagram code headlessly in a separate temporary profile. |
| Mermaid 12.3.0, bundled with md-word | Lays out each diagram and produces an SVG drawing. |
| HTML Canvas in Edge | Renders the SVG as a high-resolution PNG on a white background. |
| PowerShell and .NET | Copy the Word template, embed the PNGs and write captions, references and lists directly into the DOCX using Office Open XML. |

### Workflow for a document with diagrams

```text
Markdown
    ↓
PowerShell converter
    ↓
Python linter
    ↓
Headless Microsoft Edge
    ├── Mermaid → SVG
    └── Canvas → PNG
    ↓
PowerShell and .NET → Word template
    ↓
Finished DOCX
```

Documents without included Mermaid blocks skip diagram linting and rendering. If the project Python is missing, the command-line converter warns and skips linting. The portal itself needs Python. The rendering step uses the installed Edge browser and the bundled JavaScript. It requires no Node.js, npm, Puppeteer, Mermaid CLI or separate browser installation.

### What IT should check

PowerShell connects to the temporary Edge process through the DevTools protocol on the local loopback address (`127.0.0.1`). The converter closes its browser and removes its temporary profile after drawing. The portal keeps rendered pictures for one conversion job, including any overwrite prompt, then removes them. Abandoned jobs expire after 15 minutes.

On a managed PC, coordinate with IT security before the first diagram test. Edge policies or endpoint protection may restrict headless operation or remote debugging. The sample in step 6 tests the basic converter. Use the [working Mermaid example](md-word/README.md#how-mermaid-diagrams-become-word-figures) to test the browser path and record the result in [work-PC checks](work-pc-checks.md).

## If something goes wrong

| What you see | What to do |
| --- | --- |
| `winget` is not recognised | Install **App Installer** from the Microsoft Store, or ask IT to install PowerShell 7 and VS Code. |
| `code` is not recognised after step 2 | Close and reopen PowerShell 7. If it still fails, sign out of Windows and back in. |
| A script "cannot be loaded because running scripts is disabled", or "is not digitally signed" | Step 3: run `Get-ChildItem -Recurse | Unblock-File` in the project folder, and check the execution policy. |
| `Reading frontmatter needs the powershell-yaml module` | Step 4 |
| `md-portal runs on the project's own Python, which is not set up on this PC yet` | Step 5 |
| Anything from `Get-Python.ps1` | See "Problems" in [`runtime/README.md`](runtime/README.md). |
