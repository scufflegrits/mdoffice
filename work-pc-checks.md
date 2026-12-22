# Work PC checks

A form to fill in at work while setting up and trying md-word and md-portal on a work PC. Write each result into this file as you go. Claude Code at work then reads it to learn what works on a work PC and what needs fixing.

## For Claude Code at work

- The user fills this in on a work PC. Read it before changing anything about setup, the project's Python, the portal on Windows, Edge, the proxy or Word.
- See the [test matrix](test-matrix.md) for the 14 December work PC baseline. Keep new machine-specific results in a local copy of this form.
- For each **Fail**, or a result that differs from **Expected**, tell the user what you think caused it and suggest a fix. Ask before changing code.
- Record results where the development copy keeps them, such as its own `test-matrix.md`.
- This file may contain work details, such as policy values and proxy addresses. Like everything at work, it never goes to the public repository.

## How to fill it in

- Tick each box when done: `- [x]`.
- After **Result:**, write **Pass**, **Fail** or **Skipped**, and why if not Pass.
- Paste messages and command output in full, between the `~~~text` lines under **Output:**. A wrong result is useful; an empty one is not.
- Leave out anything you would not want Claude at work to read.

Date tried:

## 1. About this PC

- [ ] In **Windows PowerShell** or **PowerShell 7**, run this and paste what it prints. It only reads; it changes nothing.

  ~~~powershell
  $edge = Get-Item "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe" -ErrorAction SilentlyContinue | Select-Object -First 1
  $word = Get-ItemProperty 'Registry::HKEY_CLASSES_ROOT\Word.Application\CurVer' -ErrorAction SilentlyContinue
  $inet = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings' -ErrorAction SilentlyContinue
  [ordered]@{
      Windows       = (Get-CimInstance Win32_OperatingSystem).Caption + ' ' + [Environment]::OSVersion.Version
      PowerShell7   = if (Get-Command pwsh -ErrorAction SilentlyContinue) { pwsh -NoProfile -Command '$PSVersionTable.PSVersion.ToString()' }
      Edge          = $edge.VersionInfo.ProductVersion
      VSCodeUser    = (Get-Item "$env:LOCALAPPDATA\Programs\Microsoft VS Code\Code.exe" -ErrorAction SilentlyContinue).FullName
      VSCodeSystem  = (Get-Item "$env:ProgramFiles\Microsoft VS Code\Code.exe" -ErrorAction SilentlyContinue).FullName
      VSCodeOnPath  = (Get-Command code -ErrorAction SilentlyContinue).Source
      Word          = $word.'(default)'
      Documents     = [Environment]::GetFolderPath('MyDocuments')
      Desktop       = [Environment]::GetFolderPath('Desktop')
      ProxyPacFile  = [bool] $inet.AutoConfigURL
      ProxyServer   = [bool] $inet.ProxyEnable
  } | Format-Table -AutoSize | Out-String -Width 200
  ~~~

  **Output:**

  ~~~text

  ~~~

## 2. Setup checklist

Follow [`SETUP.md`](SETUP.md) step by step, and record each step here.

| Step | Expected | Result | Notes |
| --- | --- | --- | --- |
| 1. PowerShell 7 | Already there, or installed by winget. `$PSVersionTable` shows 7.4 or later. | | |
| 2. VS Code | Record both executable paths and the PATH command separately. Either standard installation is sufficient. | | |
| 3. Unpack the project | The listing shows `md-portal`, `md-word`, `runtime`, `testdocs`, `SETUP.md`. `Get-ExecutionPolicy` prints `RemoteSigned`, `Unrestricted` or `Bypass`. | | |
| 4. `powershell-yaml` | Installs from the PowerShell Gallery, and prints its version | | |
| 5. The project's Python | `Get-Python.ps1` downloads through the proxy, and prints `3.12.16 tkinter ok` | | |
| 6. The converter | `{"problems":[]}`, then `Created` | | |
| 7. The portal | The shortcut is made. The page opens, **PowerShell** is green, and the example document checks with no problems. | | |

Paste any message from a step that did not go as expected, with its step number:

~~~text

~~~

If step 5's download failed: did the `-Archive` route work, with the file downloaded in a browser? **Result:**

## 3. The portal on Windows

Start the portal from the **Markdown to Word** desktop shortcut.

| Check | Expected | Result | Notes |
| --- | --- | --- | --- |
| No window from the shortcut | No console or Terminal window opens, even briefly, and nothing new appears in the taskbar | | |
| **Browse...** for the Markdown file | Opens in front of the browser, starts in your Documents folder, shows the portal's blue page icon | | |
| Documents in OneDrive | If the Documents line in section 1 is in OneDrive or on a share, the file window starts there | | |
| **Cancel** | The page stays as it was, with no error | | |
| Check and Convert | **Markdown** and **Word file** go green; page numbers amber | | |
| **Open in Word** | Word opens the file, in front of the browser | | |
| **Open folder** | File Explorer opens in front, with the Word file selected | | |
| **Open in VS Code** on a problem | Opens testdocs/should-stop.md at line 42 for the level-eight error. Prefer the user install, then the system install, regardless of PATH | | |
| Convert while the Word file is open in Word | The page says the file is open and asks you to close it | | |
| Close the browser, then double-click the shortcut again | The page comes back | | |
| **Quit** | The page says the portal has stopped. In Task Manager, no `pythonw.exe` is left. | | |
| Security software | No alert or block from the security software at any point | | |

The portal's converter wrapper changed on 2026-12-16 (it now returns converter warnings), so run the checks above again even if they passed before.

Then the **Word to Markdown** tab, with a Word document made above and an output folder whose path has spaces:

| Check | Expected | Result | Notes |
| --- | --- | --- | --- |
| **PowerShell** step | Green when the tab first opens | | |
| **Browse...** for the Word document | Offers only Word documents (`.docx`), in front of the browser | | |
| Convert | **Markdown files** goes green; the `.md`, `.review.yaml` and `_media` folder are in the chosen folder, and the pictures show in VS Code's preview | | |
| Convert again | The page lists the three items and asks first. **Keep them** changes nothing. **Replace** replaces them | | |
| Replace while the `.md` is open in an editor that locks it, or read-only | The page says the files could not be put in place and the old ones were kept. No `.word-md-` folder is left | | |
| **Open folder** | File Explorer opens in front, with the Markdown file selected, also with spaces in the path | | |
| **Open in VS Code** | VS Code opens the Markdown file, in front | | |
| Restart the portal | The tab shows the output folder chosen last time | | |
| Output folder in OneDrive | Converting and replacing work; no `.word-md-` folder is left afterwards | | |
| **Markdown to Word** after it | Converting the new Markdown back to Word works, and that tab's **Open in Word** opens the Word file | | |
| **Split into one file per section** | Tick it and convert a document with appendices. `<name>_parts` holds one file per section and appendix, and the Markdown to Word tab converts `<name>.md`. Converting again asks before replacing the parts folder | | |
| **Convert back to Word** | The Markdown to Word tab opens with the new Markdown selected. Choose a template; the check passes and names the review sidecar. Saved beside the original Word file, it asks before replacing it | | |

## 4. Word

Open the Word file made in section 3. Follow the [manual field update steps](md-word/docs/finish.md#manual-steps), including the headers and footers, and compare it with the template.

| Check | Expected | Result | Notes |
| --- | --- | --- | --- |
| Opens cleanly | No repair message | | |
| Table wrapping | In portrait and landscape, check a table with short IDs, inline code and long descriptions. Record any address or code that breaks mid-word and whether the table crosses a margin. | | |
| Long tables | In `testdocs/formatting.md`, find a table that runs onto a second page, or add rows until one does. The header row repeats on the new page, no row is split, and the caption is on the same page as the table's first rows. | | |
| Fields update | The Table of Contents, List of Tables and List of Figures fill in with page numbers | | |
| Cross-references | Such as "Table 2" and "Section 3.2", correct after F9 | | |
| Cover and first contents page | The cover shows no page number. Open the first Table of Contents page and verify its footer shows i. If it shows ii, the cover may be counted even though its number is hidden. | | |
| Page numbering | Both lists continue in Roman numerals. Body starts at 1 without an extra blank page. Landscape pages continue the count. Each appendix restarts at 1 with its own letter (A-1, A-2, then B-1, B-2). | | |
| Headers and footers | Match the template, with the right page numbers | | |
| Styles | Headings, steps, notes, code and tables look like the template | | |

Then try the sample template supplement. Copy `supplement.json` and `supplement.docx` from `md-word\supplement-sample` into the operations report's template folder, beside `template.json`. Convert a document with a `---` line after a blank line, and a `Note:` line, and open it in Word. Remove the two files afterwards. See `md-word\supplement-sample\README.md`.

| Check | Expected | Result | Notes |
| --- | --- | --- | --- |
| Supplement: opens cleanly | No repair message | | |
| Supplement: horizontal line | A thin grey line, with the **Group Divider** style in Word's Styles pane | | |
| Supplement: note | A blue bar on the left and light-blue shading | | |
| Supplement: in the portal | After a restart, **Use supplement** under the cover, ticked, and a sentence saying what it changes after a check | | |
| Supplement: box cleared | The check reports the `---` line again, and a converted file has the template's own Note style | | |

### Run the acceptance documents

Run the [acceptance suite](testdocs/README.md). Record the total out of 51 and any failed rows from `results.csv`. Keep the results directory locally. Compare `technical-report.docx` across all three templates. Record any clipped columns, missing labels or incorrect page orientation.

For the Word trial use the `operations-report` subfolder. Expect 20 problems without the supplement and 19 with it. Inspect `draft.docx` separately for watermark placement.

| File | Contents and exhibit labels before save / reopened | Destinations and footers agree | Trial PID exited | Unrelated document unchanged |
| --- | --- | --- | --- | --- |
| operations-5.docx | | | | |
| swapped-5.docx | | | | |
| operations-7.docx | | | | |
| swapped-7.docx | | | | |

An unchanged page count did not catch all entries showing 1 in the first trial. Inspect the saved copy before manually refreshing fields. Record any changes after manual refresh separately.

### Prepare the appendix example

From `md-word`, create a fresh example. Keep it closed and unedited for the trial. If the output already exists, move it aside first.

~~~powershell
./Convert-MarkdownToWord.ps1 -Markdown ../testdocs/appendix-order.md -TemplateConfig ../testdocs/templates/operations-report/template.json -NoReviewFile -Output ./appendices.docx
~~~

### Word finishing trial

- [ ] Keep an unrelated unsaved document open. Follow the [separate Word instance trial](md-word/docs/finish.md#first-windows-trial). From `md-word`, run `./research/word-finish-trial.ps1 ./appendices.docx`. Confirm the copy saved and reopened, the new process exited and existing documents stayed open and unchanged.
- [ ] Repeat during normal work. Record each startup mode separately. Switch ___, attempts ___, successes ___, startup conflicts ___, other failures ___. The default is `/a`. Use `-StartupSwitch /w` only for a separate comparison with normal add-ins.
- [ ] Run the [Print Preview experiment](md-word/docs/finish.md#print-preview-experiment) on a fresh copy. Record which stale fields changed after saving and reopening. Restore the original printing preference.

### Appendix checks in desktop Word

- [ ] Inspect the saved trial copy before updating any fields manually. Confirm Word opens it without repair. Follow the [reordering checks](testdocs/README.md#appendix-ordermd) and repeat the trial on the reordered output.
- [ ] Record any unstable pagination warning and both page counts. Even if the count stays the same, compare page numbers in the contents, both exhibit lists and body page references against their destinations.
- [ ] Compare references in the overview with later captions. Record chapter labels, page numbers and refreshed references in the contents, lists, body and footer. Check for duplicated “Appendix”, missing letters and stale bookmark-based totals.
- [ ] Close and delete the generated `word-trial-<guid>.docx` copies after recording results.

### Posted-template trial in desktop Word

From `md-word`, prepare the real template you downloaded and convert `../testdocs/posted/example.md` with it. Keep the prepared folder on the work PC only. The example uses the sample's field and heading names, so first change them to the real template's: `-Check` names any that do not fit.

This was tried in Word for Mac 16.118 on 2026-12-18, with copies of both real templates built from their parts. Captions, appendix headings and footers were right. The contents showed appendix pages as "1", while the templates' own saved contents show "A1". Desktop Word on the lab VM did the same on 2026-12-22 when it updated the templates' own contents, so expect "1"; the fault is reported to the template owners. Until they post fixed templates, expect preparation to warn about appendix heading styles with the wrong outline level, and the contents to put appendix sections at the wrong level or leave them out. Check each point here.

~~~powershell
./Initialize-PostedTemplate.ps1 -Template <downloaded template.docx> -OutputFolder <private folder>
./Convert-MarkdownToWord.ps1 -Markdown ../testdocs/posted/example.md -TemplateConfig <private folder>/template.json -NoReviewFile -Output ./posted-example.docx
~~~

- [ ] Open the result, update all fields, and compare it with the template. Confirm Word opens it without repair.
- [ ] When updating, choose **Update entire table** for the contents and both lists. Updating only page numbers keeps md-word's own entries.
- [ ] Contents: what page do appendix headings show, "A1", "A-1" or "1"? "1" is expected. Result:
- [ ] Preparation: how many appendix heading styles does it report with the wrong outline level? 24 is expected for each of the CDRL and Misc templates until the owners fix them. Result:
- [ ] Appendix captions: after updating fields, do they read "Table A1‑1", and does the count restart at each appendix chapter? Result:
- [ ] Headings in appendices C onwards: numbered `C1.`, `C1.1` and so on, at the right level? Result:
- [ ] Each appendix footer shows its own letter before the page number. Result:
- [ ] Cover, header and footers show the frontmatter values, and blank places where a value was left out. Result:

## 5. Word to Markdown comments

Use the `appendices.docx` copy made in section 4. Keep the document text unchanged. In Word, add a comment to one sentence and save a copy as `appendices-reviewed.docx`.

~~~powershell
pwsh ./word-md/Convert-WordDocumentToMarkdown.ps1 ./md-word/appendices-reviewed.docx ./md-word/appendices-reviewed.md -ExtractImages
Get-Content ./md-word/appendices-reviewed.review.yaml
pwsh ./md-word/Convert-MarkdownToWord.ps1 -Markdown ./md-word/appendices-reviewed.md -TemplateConfig ./testdocs/templates/operations-report/template.json -ReviewFile ./md-word/appendices-reviewed.review.yaml -Check
~~~

Record whether the comment body stayed out of Markdown and whether the sidecar preserved the author, date, selected text and surrounding context. Also run md-word `-Check` with `-ReviewFile ./md-word/appendices-reviewed.review.yaml` to confirm it accepts the imported comment data. The generated Markdown, sidecar and media folder are temporary validation files; remove them after recording the result.

| Check | Expected | Result | Notes |
| --- | --- | --- | --- |
| Markdown body | Comment text does not appear in the Markdown body | | |
| Sidecar comment | Author, date, comment text and a `quote`/`prefix`/`suffix` anchor are present | | |
| md-word check | No problems; imported comments remain in the sidecar and do not enter Word | | |

## 6. Edge settings

These decide whether Edge can draw Mermaid diagrams in a separate headless profile on this PC, and confirm that the portal's page is never sent through the proxy.

- [ ] Run this and paste what it prints. An empty result means no such policy is set.

  ~~~powershell
  'HKLM:\SOFTWARE\Policies\Microsoft\Edge', 'HKCU:\SOFTWARE\Policies\Microsoft\Edge' | ForEach-Object {
      Get-ItemProperty $_ -ErrorAction SilentlyContinue |
          Select-Object @{ n = 'Where'; e = { $_.PSPath -replace '.*::' } }, ProxyBypassList, ProxyMode, DeveloperToolsAvailability, RemoteDebuggingAllowed, HeadlessModeEnabled
  } | Format-List
  ~~~

  **Output:**

  ~~~text

  ~~~

- [ ] Also open `edge://policy` in Edge, and note anything about proxies, developer tools, remote debugging or headless mode:

### Mermaid trial

- [ ] Coordinate with IT security before the trial. Record any policy restrictions or alerts. If blocked, stop and consult IT.
- [ ] Leave Edge open with several tabs. From a scratch directory run the [prototype](md-word/research/mermaid-prototype.md) and confirm the existing tabs are unchanged afterward.
- [ ] Compare a template diagram with its GitHub preview. Use only the public template for this comparison.
- [ ] Time a multi-diagram document through the portal and command line. Confirm the temporary profile and job files are gone.
- [ ] Open the result in desktop Word. Check for repair prompts, update fields, and verify references, figure numbering, the List of Figures and legibility at print size.

## 7. Questions to answer

- **Horizontal lines.** Do existing Markdown documents use them? In PowerShell 7, from the folder that holds them, run this. Ignore the `---` lines at the very top of a file, which mark its frontmatter.

  ~~~powershell
  Get-ChildItem -Recurse -Filter *.md | Select-String -Pattern '^\s*(-\s*){3,}$|^\s*(\*\s*){3,}$|^\s*(_\s*){3,}$' | Select-Object Path, LineNumber, Line
  ~~~

  **Answer:**
- **Footnotes.** Do existing documents use them? Search for `[^` the same way, with `-SimpleMatch -Pattern '[^'`. **Answer:**
- **Template supplements.** Does a group need one now? Which styles would it add or override? **Answer:**

## 8. Anything else

Anything surprising, slow or confusing:
