# Test documents

Every Markdown document used to try or test md-word, word-md and md-portal lives here, with its pictures in [`assets/`](assets/). Each is made up. Engineers learning the format can start from [`example.md`](example.md) or [`sample.md`](sample.md).

The rule they test: **every kind of Markdown either converts correctly or stops with a clear message.** Nothing passes through looking wrong.

| File | What it is for | Expected |
| --- | --- | --- |
| [`sample.md`](sample.md) | The portal's **Try the example document**, and a quick first conversion | Converts |
| [`example.md`](example.md) | The main end-to-end document: the formatting engineers need most. [`example.review.yaml`](example.review.yaml) leaves its Markdown contents list out of Word. See [below](#examplemd). | Converts |
| [`formatting.md`](formatting.md) | Everyday formatting, used by the round trips in all three templates | Converts, and round-trips exactly |
| [`all-formatting.md`](all-formatting.md) | Every Markdown form md-word accepts, including Mermaid in steps and landscape, and code-fence edge cases. See [below](#all-formattingmd). | Converts (needs a Mermaid browser) |
| [`headings.md`](headings.md), [`minimal.md`](minimal.md), [`draft.md`](draft.md), [`operations.md`](operations.md), [`technical-report.md`](technical-report.md), [`mermaid.md`](mermaid.md) | Work PC acceptance and round trips. See [below](#positive-cases). | Convert |
| [`appendices.md`](appendices.md) | Appendix numbering, used by the round trips | Converts |
| [`appendix-order.md`](appendix-order.md) | Appendix letters before and after moving an appendix, in desktop Word. See [below](#appendix-ordermd). | Converts |
| [`split-document/main.md`](split-document/main.md) | A split document for the tests and round trips | Converts |
| [`split-example/architecture.md`](split-example/architecture.md) | The split document the [split-document guide](../md-word/docs/split-documents.md) walks through | Converts |
| [`posted/example.md`](posted/example.md) | A document for posted templates: the made-up [sample](../md-word/posted-sample/README.md) and the CDRL and Misc templates in the portal. It fills every field the Misc template has. CDRL also has `cdrl`, and the sample `report`; those stay blank, with a warning, because a field a template lacks would stop the conversion with the others. | Converts with that template |
| [`posted/cdrl-hand-typed.docx`](posted/cdrl-hand-typed.docx) | A Word document typed into the CDRL template by hand, with no tags, made in desktop Word by [`New-CdrlTestDocument.ps1`](posted/New-CdrlTestDocument.ps1). See [below](#a-document-typed-into-the-cdrl-template). | word-md reads it with `-TemplateConfig ../md-portal/templates/cdrl/template.json` |
| [`should-stop.md`](should-stop.md), [`invalid-headings.md`](invalid-headings.md), [`invalid-metadata.md`](invalid-metadata.md) | Mistakes that must each be reported. See [below](#expected-problems). | Stops, creating nothing |

[`templates/`](templates/) holds the three made-up templates the tests use: Operations Report, Procedure Guide and Technical Memo. The portal itself shows the posted templates in `../md-portal/templates/`.

[`Test-WorkPC.ps1`](Test-WorkPC.ps1) runs the acceptance documents against all three bundled templates.

## Work PC acceptance checks

Run from the repository root in PowerShell 7.4 or later after the [work PC setup checks](../work-pc-checks.md). The script checks the project Python and Tkinter. The diagram and validation examples need a working Mermaid browser. Run separately from the Mermaid browser tests so temporary profiles do not overlap. Windows uses Edge. On macOS set `MDWORD_BROWSER` to the Brave or Chrome executable.

~~~powershell
pwsh -NoProfile -File ./testdocs/Test-WorkPC.ps1
~~~

The runner checks **17 cases per template** with Operations Report, Procedure Guide and Technical Memo. Allow time for Mermaid to start a separate browser. Each run gets a new temporary folder. The original Markdown, template files and portal settings stay unchanged.

### Read the results

- Start with `results.csv`. Filter the Status column for FAIL to find the affected template, case, depth, supplement setting and reason. The script continues after individual case failures and returns a nonzero exit code if any fail.
- `results.txt` records the environment, expected Windows editor choice, progress and final totals. Keep the local paths and machine details on the work PC.
- The `operations-report`, `procedure-guide` and `technical-memo` subfolders hold each template's configuration, per-case check JSON and generated reports. A clean run produces **51 passes and 39 converted documents**, excluding the copies of `template.docx` and `supplement.docx`.
- Use [technical-report.md](technical-report.md) for the first visual comparison. Open `technical-report.docx` from each template folder side by side. The figures and statistics use fictional training data.

### Positive cases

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

### Appendix order and contents depth

| Contents depth | Use supplement | Expected errors in [should-stop.md](should-stop.md) | Valid files |
| --- | --- | ---: | --- |
| 5 (default) | Off | 20 | operations-5.docx, swapped-5.docx |
| 7 | On | 19 | operations-7.docx, swapped-7.docx |

[operations.md](operations.md) must pass Check and Convert in both runs. The script swaps the appendices in a second Markdown file and checks the initial reference text in both orders at both depths. It checks each negative diagnostic by line and message and confirms that invalid conversion creates no document. The supplement permits the horizontal line on line 18.

### Expected problems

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

### Portal and editor

Start the portal with the made-up templates, `python server.py --templates ../testdocs/templates` from `md-portal`, and choose Operations Report. Check the invalid file and use **Open in VS Code** on the level-eight heading. Expect line 42 in this folder's `should-stop.md`. Compare the user, system and PATH entries in the work PC checklist. The portal prefers the user executable, then the system executable. The supplement checkbox is available only when the portal template has its own supplement installed.

Convert `operations.md` with Draft checked, saving outside this folder. Verify the watermark stays behind the two diagrams.

### Desktop Word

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

## example.md

It is also a finished document to learn from: copy it, change the text and keep the parts you need. When the converter gains a feature engineers will use often, add it here and to the lists below, and keep everything else in `all-formatting.md`. It must always pass the check with no problems.


### Document

- Cover with the title, release B, the document number and both names, and a "DRAFT" watermark on every page.
- A new page starts before Section 3.
- Only one table of contents, the one Word builds. The sibling `example.review.yaml` excludes the Markdown "Contents" list, so neither it nor its heading appears, and it does not affect the numbering. The sidecar matches that exact block in `example.md`.

### Headings

The numbers are typed in the Markdown so it reads well in VS Code. The converter removes them and Word adds its own, so each number must appear **once**, both on the heading and in the table of contents.

Section 4.1 is the exception. Its Markdown heading is `## 2026 request volumes`, with no section number typed. The year is part of the heading and must stay, so Word shows "4.1 2026 request volumes".

| Number | Heading |
| --- | --- |
| 1 | Introduction |
| 1.1 | Who should read this |
| 1.2 | Text formatting |
| 2 | Before you begin |
| 2.1 | Network ports |
| 2.2 | Server size |
| 2.3 | Checklist |
| 3 | Install the server |
| 3.1 | Install the software |
| 3.2 | Configure the service |
| 3.2.1 | Change the port |
| 3.2.2 | Check the result |
| 4 | How requests move |
| 4.1 | 2026 request volumes |
| Appendix A | Error Codes |
| A.1 | Codes and fixes |
| A.2 | Codes by type |
| A.2.1 | Network |
| A.2.2 | Database |
| Appendix B | Other Routes |

### List of Tables

1. Table 1, Required ports
2. Table 2, Server sizes
3. Table 3, Optional settings
4. Table A-1, Code meanings
5. Table B-1, Who handles each route

### List of Figures

1. Figure 1, Normal route
2. Figure B-1, Missing details route

### Cross-references

| In the Markdown | In Word |
| --- | --- |
| `[@error-codes]` | Appendix A |
| `[@install-the-server]` | Section 3 |
| `[@configure-the-service]` | Section 3.2 |
| `[@required-ports]` | Table 1 |
| `[@server-sizes]` | Table 2 |
| `[@code-meanings]` | Table A-1 |
| `[@normal-route]` | Figure 1 |
| `[@missing-details-route]` | Figure B-1 |

### Details to check

| Part | Expected |
| --- | --- |
| Table 2 columns | Left, default, centered, right |
| Table cells | Bold, italic, code and cross-references work. An empty cell stays empty. `open \| closed` shows one vertical bar. |
| Table B-1 | Works without outer vertical bars in the Markdown |
| Table headers | Header row is styled, and repeats if the table runs onto another page |
| Special characters | `<`, `&`, quotes, `°` and `C:\Tracker\logs` are unchanged. `\*like this\*` shows asterisks and no italics. |
| Bullets | Three levels. The long "Workstation" item is one bullet. |
| Commands | Each `>` line is separate and exact, including `*`, `\|`, `>` and straight quotes |
| Line breaks | The support address is one paragraph on three lines |
| First procedure | Steps 1 to 5, unbroken by the commands and output. Step 3 has three sub-steps, and step 5 has two bullets. |
| Second procedure | Restarts at 1, then 2 and 3. The Markdown types `1.` for every step, as many engineers do. |
| Checklist | Two empty boxes and one checked |
| `Note:`, `Caution:`, `Warning:` | Each uses its own template style |
| Second image | Found even though its name contains a space |

## appendix-order.md


Convert [appendix-order.md](appendix-order.md) with a sample template. The body references should read Appendix A, Figure A-1, Appendix B, Section B.1 and Table B-1. In Word update the contents, both exhibit lists, references and footer fields. Check the following before and after moving the entire Codes appendix ahead of Routes in Markdown and converting again.

- Body table numbering stays at 1. Each appendix starts its own table and figure counts.
- The top-level appendix headings show Appendix A and Appendix B. The third-level Timing heading follows Retries, initially B.1.1.
- Each appendix starts a new section. Check that the footer and contents agree on A-1 and B-1.
- References still lead to the same named headings and captions after the swap.

## all-formatting.md


The VS Code preview shows the expected result for most of it. These parts are different or easy to get wrong:

| Part | Expected in Word |
| --- | --- |
| Mermaid figures | Three numbered diagrams, including one in a step and one in landscape. The example inside the longer fence stays code. |
| Text that stays as typed | No italics in `snake_case_name` or `2 * 3 * 4`. The dollar signs stay. VS Code may show some of this line as math. |
| Entities | Shown as &, <, © and ° |
| Line breaks | Two breaks. The last two source lines are joined with a space. |
| Closing marks | The heading has no `#` at the end |
| Bullet marks | All three kinds look the same |
| Lists typed 1, 1, 1 and 1, 2, 5 | Both show 1, 2, 3 |
| List starting at four | Shows 4, 5 |
| Mixed list | Steps 1 to 4, unbroken by the bullets, paragraph, table and figure |
| List after unindented text | Starts at 1 |
| Commands | Five separate lines, one of them empty. Every character is kept, including the four extra spaces. |
| Tildes block | All four lines appear as plain text. The markers, caption and page break inside do nothing. |
| Four-space block | Keeps the extra indent and the empty line |
| Cells | `a \| b` and `x \| y` each show one bar. The last cell is empty. |
| Excluded text | Only "Before.", "Between." and "After." appear |
| Landscape pages | Table 5 is alone on a landscape page. The pages before and after it are portrait, the page numbers run on, and there is no blank page before "New page". |
| Last two lines of the file | Not shown |

**List of Tables:** Table inside a step, Alignment and formatting, No outer bars, One column, Landscape table. These are Tables 1 to 5.

**List of Figures:** Figure inside a step, The alt text becomes the caption, Path in angle brackets, Path defined elsewhere. These are Figures 1 to 4.

There is no `status` in the frontmatter, so there must be no draft watermark. The revision must show as `1.0`, not `1`.

## A document typed into the CDRL template

`posted/cdrl-hand-typed.docx` is what an engineer makes by typing into the CDRL template as posted. `posted/New-CdrlTestDocument.ps1` made it in Word 16 on Windows, on 2026-12-19, through Word's own commands: typing, styles, Insert Caption fields, Insert Cross-reference, section breaks and comments. Everything in it is made up. To make it again, run the script on Windows with Word, as its help says, and replace the file.

Read it with the template:

~~~sh
pwsh word-md/Convert-WordDocumentToMarkdown.ps1 testdocs/posted/cdrl-hand-typed.docx out/cdrl-hand-typed.md -TemplateConfig md-portal/templates/cdrl/template.json -ExtractImages
~~~

word-md should write:

- **Frontmatter** with every cover, header and footer value, in the template's order: title, document number, CDRL, marking category, distribution statement, point of contact, CAGE code and copyright year. The revision and release date are left out, because md-word takes them from the last revision. `revisions` has the three rows of the revision record.
- **The body**: bold, italic and a link; three bullet levels; numbered steps; headings to level 6; three table and two figure captions; references to a table, a figure and a heading as `[@name]`; a page break; and a table between landscape markers.
- **Supplementary information**: the three reference tables, one written as "Not Applicable.", and the definitions and abbreviations, as Markdown tables.
- **Appendices** A and B, with their chapters at `##` and `###`, and their captions.

And warn about:

- the distribution statement pasted on the cover, which md-word would not write;
- six highlighted paragraphs: one typed in the body, and five pieces of the template's guidance left in. One of those ends in a bold note that is not highlighted;
- the comment, whose selected text holds cross-references, so it is saved with context for repair.

md-word's check of the result then reports one problem: the spare-parts table has no caption, as the document says. With a caption added, the Markdown converts, and word-md reads the new Word file back with the same frontmatter and body.
