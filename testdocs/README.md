# Work PC acceptance checks

Run from the repository root in PowerShell 7.4 or later after the [work PC setup checks](../work-pc-checks.md). The script checks the project Python and Tkinter. The diagram and validation examples need a working Mermaid browser. Run separately from the Mermaid browser tests so temporary profiles do not overlap. Windows uses Edge. On macOS set `MDWORD_BROWSER` to the Brave or Chrome executable.

~~~powershell
pwsh -NoProfile -File ./testdocs/Test-WorkPC.ps1
~~~

The runner checks **17 cases per template** with Operations Report, Procedure Guide and Technical Memo. Allow time for Mermaid to start a separate browser. Each run gets a new temporary folder. The original Markdown, template files and portal settings stay unchanged.

## Read the results

- Start with `results.csv`. Filter the Status column for FAIL to find the affected template, case, depth, supplement setting and reason. The script continues after individual case failures and returns a nonzero exit code if any fail.
- `results.txt` records the environment, expected Windows editor choice, progress and final totals. Keep the local paths and machine details on the work PC.
- The `operations-report`, `procedure-guide` and `technical-memo` subfolders hold each template's configuration, per-case check JSON and generated reports. A clean run produces **51 passes and 39 converted documents**, excluding the copies of `template.docx` and `supplement.docx`.
- Use [technical-report.md](technical-report.md) for the first visual comparison. Open `technical-report.docx` from each template folder side by side. The figures and statistics use fictional training data.

## Positive cases

Each case runs at the default five-level contents depth without the supplement unless specified below. For each DOCX the runner checks the contents field, entry counts against heading counts, embedded image relationships, watermark presence or absence and case-specific output. Word determines the final pagination.

| Input | What to inspect in Word |
| --- | --- |
| [minimal.md](minimal.md) | Only the three required fields. No empty labels, placeholders or unused cover rows. |
| [operations.md](operations.md) | Document number `000123`, Morgan Lee and Robin Chen. Check all seven heading levels and both appendix orders. The additional `draft-switch.docx` comes from the same file with `-Draft`. |
| [formatting.md](formatting.md) | Emphasis, escapes, line breaks, links, code, commands, table alignment, lists, checklist boxes, notes and images. Excluded text stays out. Check landscape and the page break. |
| [headings.md](headings.md) | Compare the four links with the typed section numbers. The second sibling ends in .2 and the first child under each new parent ends in .1. |
| [appendices.md](appendices.md) | Body Table 1 and Figure 1. North has Tables A-1 and A-2. South restarts with B-1. |
| [draft.md](draft.md) | Frontmatter sets draft status. Check the preparer-only cover and watermark behind the image, across the wide roster and on return to portrait. |
| [mermaid.md](mermaid.md) | Follow five references. Inspect the flowchart, sequence, class, entity relationship and state diagrams for readable labels and intact connectors. The examples use the [bundled templates](../md-word/vendor/mermaid-guides/templates/). |
| [split-document/main.md](split-document/main.md) | Select only the main file. Follow links between the two sections and two appendices, including Table A-1 and Section B.1. Check the image path relative to the first section. |
| [technical-report.md](technical-report.md) | Look for release 2.10, the landscape results table, a return to portrait, the checklist, the JSON sample and a working reference to Table B-1. |

## Appendix order and contents depth

| Contents depth | Use supplement | Expected errors in [should-stop.md](should-stop.md) | Valid files |
| --- | --- | ---: | --- |
| 5 (default) | Off | 20 | operations-5.docx, swapped-5.docx |
| 7 | On | 19 | operations-7.docx, swapped-7.docx |

[operations.md](operations.md) must pass Check and Convert in both runs. The script swaps the appendices in a second Markdown file and checks the initial reference text in both orders at both depths. It checks each negative diagnostic by line and message and confirms that invalid conversion creates no document. The supplement permits the horizontal line on line 18.

## Expected problems

For each template the runner checks four invalid conversions. Every error must identify the expected file, line and reason, and no DOCX may be created.

- [invalid-headings.md](invalid-headings.md) skips a parent inside an appendix on line 13.
- [invalid-metadata.md](invalid-metadata.md) omits release (line 1), uses null, a list and multiline text for optional fields (lines 4, 5 and 6), and misspells a field (line 9).
- [should-stop.md](should-stop.md) runs twice. Compare `problems-5.json` and `problems-7.json` with the table below. Only line 18 disappears with the supplement.

| Line | Reason |
| ---: | --- |
| 13 | Underlined heading |
| 18 | Horizontal line |
| 22 | Footnote |
| 26 | Inline image |
| 30 | Missing image |
| 34 | Web image |
| 38 | HTML tag |
| 42 | Heading too deep |
| 46 | Unknown name |
| 50 | Name used twice |
| 62 | Wrong number of cells |
| 67 | Table without a caption |
| 73 | Caption without a table |
| 77 | Misspelled marker |
| 81 | End without a begin |
| 85 | Begin without an end |
| 89 | Landscape end without a begin |
| 93 | Landscape begin without an end |
| 135 | Mermaid syntax |
| 142 | Missing caption |

## Portal and editor

Choose Operations Report. Check the invalid file and use **Open in VS Code** on the level-eight heading. Expect line 42 in this folder's `should-stop.md`. Compare the user, system and PATH entries in the work PC checklist. The portal prefers the user executable, then the system executable. The supplement checkbox is available only when the portal template has its own supplement installed.

Convert `operations.md` with Draft checked, saving outside this folder. Verify the watermark stays behind the two diagrams.

## Desktop Word

Keep an unrelated unsaved Word document open. Follow the [trial instructions](../md-word/docs/finish.md#first-windows-trial) with each generated document closed. For example, from the repository root, substitute the printed folder below.

~~~powershell
$root = Read-Host 'Acceptance folder printed by the runner'
$run = Join-Path $root 'operations-report'
$file = 'operations-5.docx'
pwsh -NoProfile -File ./md-word/research/word-finish-trial.ps1 (Join-Path $run $file) 2>&1 |
    Tee-Object -FilePath (Join-Path $run "$file.trial.txt")
$LASTEXITCODE
~~~

Repeat for `swapped-5.docx`, `operations-7.docx` and `swapped-7.docx` by changing `$file`. Each run saves a separate trial log. A nonzero exit code indicates a failure. Even on exit code zero, review the warnings and inspect the saved file. Record each trial PID, document counts, page labels before save and on reopen, and warnings in the [work PC checklist](../work-pc-checks.md). Confirm the trial exits and the unrelated document remains unchanged. Inspect the saved trial copy before manually updating anything.

- Compare the contents, list of figures and list of tables against actual destinations and footers. Intake follows a forced page break. Page 1 on every entry is a failure even if the total page count stays constant.
- The default five-level contents include Evidence, Escalation and Backoff. They omit Audit history, Duty roster and Retry policy at level six, plus Approval record, Escalation contact and Retry limit at level seven. The seven-level contents include all of them.
- In the original order Routes starts at A-1 and Codes at B-1. Follow the overview links to Figure A-1, Table B-1, Section A.1.1.1.1.1.1 and Section B.1.1.1.1.1.1. In the swapped copy the letters reverse and the targets stay the same.
- Repeat after manual field refresh, save and reopen. Record any changes separately. Retain the run logs with the local checklist before removing the temporary folder.
