# Test matrix

What has been tested, how, and what is left. Update a row whenever a feature or a test changes.

| Column | Meaning |
| --- | --- |
| Automated | Pester tests for md-word, or unittest for md-portal. They check the Word XML or the server, not how a page looks. |
| Pages (Mac) | Converted, saved as a PDF by Pages and checked by eye, with `md-word/tools/pages-preview.sh`. Close to Word, but not the same. |
| Word | Opened in desktop Word, fields updated with Ctrl+A then F9, and compared with the template |
| Windows | Run on a Windows PC, as engineers will |

| Result | Meaning |
| --- | --- |
| Pass | Works as `md-word/CLAUDE.md` says it should |
| Partly | Works, with a difference given in Notes |
| Fail | Wrong. Notes say what is wrong. |
| Cannot | This kind of test cannot show it. Notes say why. |
| Not built | The feature does not exist yet |
| (blank) | Not tested yet |

Pages results in this file are from 2026-12-13, with the converter as of that day. Word and Windows testing happens at work. This repository does not receive results from there, so the user copies them in when they want to record them here.

## 14 December 2026 results

**Managed Windows 11 Enterprise, before the six-level change.** PowerShell 7.7.1, RemoteSigned, powershell-yaml 0.4.12 and the downloaded project Python 3.12.16 with Tkinter worked. Both proxy settings and a PAC file were present. Sample validation and conversion passed. The shortcut was created on the OneDrive desktop. Word showed the draft watermark behind images. Both VS Code installations existed and PATH resolved to the system copy.

**Desktop Word 16 trial.** Both `/a` and `/w` left an empty Word instance open. The unrelated document remained open. The trial reported five pages before and after page-number refresh, yet the saved contents and both exhibit lists showed 1 on every row. The revised trial logs labels across save and reopen and allows shutdown of a verified empty instance. These changes still need a Windows rerun.

**Mac after the changes.** All 252 converter tests including both Brave tests and all 40 portal tests passed. Run the browser suite separately from acceptance because the cleanup test observes other temporary browser profiles. The [acceptance script](testdocs/README.md) runs separately with PowerShell 7.6.6 and the project Python. Earlier lab and Pages results below describe their original runs.

## md-word converter

| Feature | Automated | Pages (Mac) | Word | Windows | Notes |
| --- | --- | --- | --- | --- | --- |
| Frontmatter: title, release, marking | Pass |  Pass |  |  | Cover, header and footer show the values |
| Each sample template: operations report, procedure guide, technical memo | Pass | Pass |  |  | `all-formatting.md` through all three. Each keeps its own fonts, colours, cover, header and footer. |
| Optional cover details | Pass |  |  |  | All three templates tested with and without document number, prepared by and approved by. Verified leading zeros, partial metadata, invalid values, companion JSON and legacy configuration warnings. |
| Signature page and revision history | Not built | Not built |  |  |  |
| Page numbers: roman opening pages, body restarts at 1 | Pass |  |  | Pass (lab VM) | XML checked for all three templates. 224 non-browser converter tests passed on Mac and 38 focused tests on Windows 11. Confirm rendered footers and section breaks in desktop Word. |
| [User guides](md-word/README.md#user-guides) | Pass |  |  |  | Mac, Operations Report template. All four guides checked and converted. Verified all 15 live REF targets, the edited Mermaid reply, swapped appendix references and an inserted table changing Table 1 to Table 2 while Figure 1 stayed fixed. |
| [Split-document guide](md-word/docs/split-documents.md) and [example](testdocs/split-example/architecture.md) | Pass |  |  |  | Mac conversion and DOCX inspection. Both example orders embedded two figures. Moving Error codes to the front changed Service responses from Table C-1 to A-1 and Network ports from Table A-1 to B-1. The guide converted independently. |
| Appendix numbers and references | Pass | Partly |  | Pass (lab VM) | 2026-12-13. All three templates passed XML checks with both appendix orders. The former Section 5 case now reads Appendix A. Pages preserved caption and reference results but rendered the heading as A. instead of Appendix A. Verify after field updates in Word. |
| Appendix page numbers | Pass | Partly |  | Pass (lab VM) | Chapter numbering restarts at each appendix in the XML and continues across landscape sections. Pages showed 1 without a letter. Check A-1 and B-1 in Word's footer and contents. Per-appendix footer totals remain open. |
| Appendix regression runs | Pass |  |  | Pass (lab VM) | 220 Mac Pester tests and 36 portal tests. Windows passed 43 focused tests for references, split files and landscape sections. See [the appendix fixture](testdocs/appendix-order.md). |
| Check mode, every problem listed | Pass | Cannot |  |  | The updated `should-stop.md` reports the 20 expected cases plus four existing front matter errors with the operations-report template. |
| Headings 1 to 3 | Pass | Pass |  |  |  |
| Typed section numbers removed, numbered template | Pass | Pass |  |  | Tried with a made-up numbered copy of a sample template. Numbers appear once in headings and contents. |
| Headings 4 to 7 | Pass |  |  |  | Seven body and appendix levels across all three templates. TOC defaults to five and supports seven. Checked deep references and appendix swaps. |
| [Work PC acceptance suite](testdocs/README.md) | Pass |  |  |  | Mac with Brave. All three templates passed 17 cases each. Checked 39 generated reports and 12 rejected conversions, including skipped appendix levels, invalid metadata and 20 or 19 problems depending on the supplement. Compare the [technical report](testdocs/technical-report.md) in desktop Word. |
| Paragraphs joined from several lines | Pass | Pass |  |  |  |
| Bold, italics, strikethrough, with stars or underscores | Pass | Pass |  |  | `2 * 3 * 4` and `snake_case_name` stay as typed |
| Escapes and entities | Pass | Pass |  |  |  |
| Code in a sentence, single and double backticks | Pass | Pass |  |  |  |
| Line breaks, backslash or two spaces | Pass | Pass |  |  |  |
| Links: inline, angle brackets, bare, defined elsewhere | Pass | Pass |  |  | Blue and underlined in Pages. In the PDF that Pages saves, every link opens its address, email links included. |
| Bad links reported: files, #headings, undefined names | Pass | Cannot |  |  |  |
| Bullets, three levels | Pass | Pass |  |  |  |
| Steps: Word numbers, restart, start at another number | Pass | Pass |  |  |  |
| Commands (`>` lines) | Pass | Pass |  |  | Every character kept |
| Code blocks, fenced and indented | Pass | Pass |  |  | Shaded as one block |
| Notes, cautions, warnings | Pass | Pass |  |  | Sample templates have made-up styles |
| Checklists | Pass | Pass |  |  |  |
| Content inside list items, three levels deep | Pass | Partly |  |  | A table or picture inside a step is not indented under it |
| Tables: alignment, formatting in cells, escaped bars | Pass | Pass |  |  |  |
| Long table, header row repeats | Pass | Partly |  |  | Header repeats on each page. Pages put the caption alone on one page and the table on the next; since 2026-12-16 the caption, header row and first row keep together (`Tables.Tests.ps1`). Check in Word. |
| Wide table, eight columns | Pass | Partly |  |  | Every column got the same width, so long words broke mid-word. Since 2026-12-16 each column gets room for its longest word (the address column in `testdocs/formatting.md` widened); `Tables.Tests.ps1`. Check in Word. |
| Pictures: relative paths, spaces, angle brackets, defined elsewhere | Pass | Pass |  |  |  |
| Pictures: very tall, very wide, tiny | Pass | Pass |  |  | Scaled to the limits in the JSON |
| Same picture stored once | Pass | Cannot |  |  |  |
| Mermaid figures and references | Pass | Pass (Brave) |  | Pass (lab VM) | 2026-12-13. Six embedded PNGs at 4,800 pixels on the long edge. Pages exported 21 pages, with Figure 2 and its caption together on page 9. Review in desktop Word after field updates. |
| Automatic image sizing and print quality | Pass | Pass |  | Pass (lab VM) | Portrait 6.7 × 8.5 inches, landscape 9.2 × 6, with optional tighter template limits. Reusing Figure 2 on 11 × 17 paper at 14.5 inches high kept the PNG byte-identical at 331 ppi. Mac 212 Pester and 36 portal tests passed. Lab VM 25 focused tests passed. Five-template portal cache test passed in Brave and Edge with 4,800 pixels per long edge. |
| Mermaid templates and errors | Pass | Pass (Brave) |  | Pass (lab VM) | All five templates rendered. A parse failure with YAML did not prevent the next diagram. Simulated layout failure, fallback scales and hung renderer tested separately. |
| Mermaid lint | Pass | Cannot |  | Pass (lab VM) | Six diagrams passed with Python 3.12.16. Mac CLI reported two MUST findings at part.md line 4 for a mixed-case tilde block, exit 2. Missing Python gives a warning. |
| Portal diagram reuse | Pass | Cannot |  | Pass (lab VM) | 2026-12-13, six-diagram job through the portal server. Withheld the bundle after check and verified six pictures on conversion and folder removal. Mac 1.27 s check, 1.81 s total. Lab 11.31 s check, 15.05 s total. All eight pre-existing Edge processes remained, no new processes or profiles left. |
| Managed Edge, tab state and GitHub comparison |  |  |  |  | Pending on a work PC with IT aware. Compare the public template only. Check actual tabs and label layout visually. |
| Mermaid regression runs, 2026-12-13 | Pass | Cannot |  | Pass (lab VM) | Mac Pester 209/209. Lab Pester 205/206 on first run. One console-wrapping assertion fixed, then 37/37 check and Mermaid tests passed, including the new cases. Lab direct CLI embedded six pictures. Portal unittests 36/36 on both. |
| Formatting fixture baseline before six-level support | Partly |  |  | Partly | Work PC Operations Report rejected four metadata fields or omissions and level four in all-formatting.md. The old negative fixture gave 23 problems with the supplement and 24 without. Use testdocs for current acceptance. |
| Mermaid prototype: headless Edge from PowerShell 7 | Not built | Pass (Brave) |  | Pass (lab VM) | Windows 11 lab VM, Edge 159, no policies: drew the flowchart template, reported a broken diagram, left the user's open Edge window and tabs alone (screenshots before and after), about 7 seconds. A managed work PC is not tried yet. |
| Pictures: JPG, GIF, absolute or file share paths | Not built | Not built |  |  | PNG at relative paths only |
| Captions, List of Tables, List of Figures | Pass | Partly |  |  | Pages leaves the two lists without page numbers |
| Table of contents | Pass | Pass |  |  | Pages builds its own, and its entries link to their pages in the PDF. Word builds it with F9. |
| References to tables, figures and headings | Pass | Pass |  |  | Pages shows the text the converter wrote. Updating with F9 needs Word. |
| References across split files | Pass | Pass |  |  |  |
| Escaped reference stays as text | Pass | Pass |  |  |  |
| Excluded text (`word-exclude` markers) | Pass | Pass |  |  |  |
| Page breaks before every kind of paragraph, table and picture | Pass | Pass |  |  | Several in a row make one new page. One at the end does nothing. Step numbers carry on across one inside a list. |
| Page break markers in the wrong place | Pass | Cannot |  |  | In a sentence: reported. In code: ordinary text. Misspelled: reported. |
| Landscape pages between portrait pages | Pass | Cannot |  |  | Pages draws every page in one orientation. Needs Word: check the landscape page, its header and footer, and the page numbers either side. |
| Landscape markers in the wrong place | Pass | Cannot |  |  | Unpaired, empty, inside a list, or running into the next file: reported |
| Split documents, parts in subfolders | Pass | Pass |  |  | Picture paths relative to each part. Links defined in one part work in another. |
| Draft watermark on every page | Pass | Partly | Partly | Partly | Work PC sample looked correct behind images. Full section coverage remains to check in Word. Pages showed it on every page, including the cover. Pages draws it smaller and left of centre. |
| Other languages and emoji | Pass | Pass |  |  | Accents, Greek, Cyrillic, Chinese, Japanese, Arabic, Hebrew and emoji |
| Template gaps reported, not invented | Pass | Cannot |  |  |  |
| `-Finish` command and portal fallback | Pass | | | | Simulated replacement, review, timeout exception, damaged copy, concurrent edits and stale portal results. |
| Production Word field updates | Not built | Cannot |  |  | Manual fallback remains active. |
| Separate Word trial | Partly | Cannot | Fail | Fail | Original trial failed page labels and shutdown. Revised helpers passed simulated tests. See the dated results above. |
| 80,000 words | Pass | Pass |  |  | About 3 seconds on a Mac |
| `---` under a list item | Pass |  |  | Pass (lab VM) | Straight under the item, it is reported as an underlined heading on the item's line; after a blank line, as a horizontal line on its own line. Both as the user decided on 2026-12-13. |
| Template supplement: overrides and adds styles, maps features | Pass | Pass |  | Pass (lab VM) | 22 Pester tests. Pages showed the sample's horizontal line and its overridden Note style. On the VM, 2026-12-13: a Word file made through the portal with the sample supplement had the grey line for `---` after a blank line and the blue Note style, checked in Pages; `---` straight under text was still reported as an underlined heading. Not yet opened in Word. |
| Template supplement: broken ones stop with a message | Pass | Cannot |  |  | Bad JSON, unknown setting, missing file or style, list or table style, name clash, missing base style, unknown feature, unmapped style |
| Review sidecar: read exclusions and preserve imported comments | Pass |  |  |  | Reads `version: 1`, `exclusions`, and optional `comments`. Exclusions are validated and omitted; comment records remain in the sidecar and are not written into Word. |

## md-word config generator

| Feature | Automated | Pages (Mac) | Word | Windows | Notes |
| --- | --- | --- | --- | --- | --- |
| Config from a prepared template | Pass | Cannot |  |  | Matches the sample configs |
| Optional styles: lists, commands, code, notes, checklists, links | Pass | Cannot |  |  |  |
| Templates as posted: prepare a copy | Pass | Cannot |  |  | 2026-12-18. 14 Pester tests on the made-up sample in `md-word/posted-sample`. Placeholders on the cover and in headers and footers become tagged controls, guidance is removed, the contents and lists become bookmarks, and styles, captions, appendix families and the revision record are found. Also tried privately on the two real templates. |
| Templates as posted: convert | Pass | Pass | Pass (Mac) |  | 2026-12-18. 12 Pester tests. In Pages the cover, header, footers with "Page B1", appendix titles and chapters looked right; Pages leaves out the non-breaking hyphen in captions ("Table 11"), which Word shows. Optional fields, values from the last revision, chapter-numbered captions, appendix titles and letter styles, a section and footer per appendix, sample table layout and the revision record. In Word for Mac 16.118, on the sample and on copies of both real templates, after updating every field and rebuilding the contents and lists: captions read Table A1‑1, A2‑1 and B1‑1 and restart at each appendix chapter, appendix headings C and D number at the right levels, appendix footers show their letter, and the files pass the Open XML SDK validator. The contents shows appendix pages as "1", not "A1". Tables without captions are allowed only under the headings the template leaves them uncaptioned. Windows still to try: see `work-pc-checks.md`. |

## word-md

| Feature | Automated | Pages (Mac) | Word | Windows | Notes |
| --- | --- | --- | --- | --- | --- |
| Markdown conversion, metadata, headings, captions and image extraction | Pass | Pass |  |  | See the Word-to-Markdown round-trip results above and the focused Pester suites. |
| Review sidecar output | Pass |  |  |  | 73 Pester tests. Writes an empty sidecar without comments; preserves Word comment ID, author, initials, date, text and a quote/context anchor. Missing, mismatched or ambiguous anchors are marked unmapped with warnings. |
| Sidecar compatibility with md-word | Pass |  |  |  | A generated comment sidecar is accepted by md-word `-Check`; exclusions are applied while comment text stays out of the DOCX. Word comment bubbles and replies/status are not exported back into DOCX yet. |
| Comment replies and resolved status | Pass |  |  |  | 2026-12-16. 5 Pester tests. Replies nest under their parent with no anchor of their own; a reply to a reply joins the same thread; a comment marked done gets `resolved: true`; a reply whose parent is missing stays a comment of its own, with a warning. Not yet tried on a document with real Word threads. |
| Documents made with a posted template | Pass |  |  |  | 2026-12-18. 5 Pester tests. Frontmatter from the tagged controls, revisions from the record table, opening pages left out, appendix titles and chapter captions, and an exact second round trip. Documents written by hand from a posted template, with no tags, are read with `-TemplateConfig`. |
| Document typed into the CDRL template in Word | Pass | Pass (lab VM, Word 16) |  |  | 2026-12-19. `testdocs/posted/cdrl-hand-typed.docx`, made through Word COM in the lab VM's desktop session. word-md read every cover value and the revisions, and warned about pasted cover text, six highlighted paragraphs and one comment. md-word's check reported only the uncaptioned table; with a caption the round trip kept the frontmatter and body. Read without `-TemplateConfig`, md-word's own CDRL output puts appendix level-2 chapters at `##`, because the template's appendix styles carry the wrong outline levels. |
| Appendix heading outline levels | Pass | Pass (lab VM, Word 16) |  |  | 2026-12-19. The posted CDRL and Misc templates have 24 appendix heading styles with the wrong outline level or none. They were set in desktop Word on the sanitized copies, and `Initialize-PostedTemplate.ps1`, which now reports such styles, found none left. The portal's templates were rebuilt from the fixed copies; md-word 295, word-md 230 and the portal tests passed. An updated contents page has not yet been compared before and after in Word. |
| Appendix titles in the contents | Pass | Pass (lab VM, Word 16) |  |  | 2026-12-21: tests on copies of the made-up sample laid out both ways (`md-word/tests/PostedLayouts.ps1`). 2026-12-22: desktop Word set the title style to outline level 1 and the 71 appendix heading styles to N + 1 on the sanitized CDRL and Misc templates, and removed the contents field's `\t` list. Word's rebuilt contents put "Appendix A - First Appendix" at TOC 1 with A1. at TOC 2, and left out the sixth appendix level. The rebuilt portal templates prepare with no outline warnings; `testdocs/posted/example.md` converts with each, and word-md reads every heading back the same, with and without the template config. Word's rebuilt contents show appendix pages as 1, not A1. |
| Split into one file per section (`-Split`) | Pass | Pass |  |  | 2026-12-16. 10 Pester tests and split round trips of the split-document, operations, technical-report and appendices test documents through md-word in all three templates. Picture links and comment anchors point to the right part. Not yet on Windows. |
| Real Word comment import on managed Windows |  |  |  |  | Use the [work-PC checks](work-pc-checks.md#5-word-to-markdown-comments) to confirm author, selected text, context and resulting DOCX behavior. |

## md-portal

| Feature | Automated | Mac | Word | Windows | Notes |
| --- | --- | --- | --- | --- | --- |
| Page, server and four steps | Pass | Pass |  | Pass (lab VM) | 36 unittests. On the VM: started from the desktop shortcut on the project's Python, checked as soon as a template was picked, and converted. |
| Template supplement on the page | Pass | Pass |  | Pass (lab VM) | **Use supplement** under the cover, ticked at first. Cleared, the check leaves it out. What it changes shows when a check passes. |
| VS Code installation choice | Pass |  |  |  | Simulated user-first selection, system fallback, missing editor and exact file and line. Verify line 42 on the dual-install PC. |
| Every problem listed, with Open in VS Code | Pass | Pass |  | Pass (lab VM) | Opens the right part of a split document. On the VM VS Code opened the file at the problem's line, in front of Edge, after the fix that brings it to the front. |
| Browse windows (tkinter) | Pass | Pass |  | Pass (lab VM) | On the VM both opened in front of Edge, filtered to Markdown files, and Cancel changed nothing. A path with spaces and brackets came back intact; an accented letter was not tried there. After the fixes, with nothing remembered, the file window starts in Documents and shows the portal's icon, also when the portal runs on `pythonw.exe`. |
| Open in Word, Open folder | Cannot | Pass |  | Partly (lab VM) | Open folder opens the right folder with the file selected, in front of Edge, after the fix that brings it to the front. Word is not installed on the VM, so Open in Word brought up Windows' "How do you want to open this file?" picker; it is not known yet whether Word comes to the front. Try it on a work PC. |
| Existing Word file: ask before replacing | Pass | Pass |  |  | A file open in Word not tried |
| Desktop shortcut with no window (`New-PortalShortcut.ps1`) | Cannot | Cannot |  | Pass (lab VM) | The shortcut runs `pythonw.exe`: no console or Terminal window, nothing in the taskbar, one process. With Edge closed, the shortcut again reopened the page on the running portal and left no second process. Quit stopped it and removed `running.json`. |
| Word to Markdown tab | Pass | Pass |  |  | 2026-12-16. 24 unittests with the real md-word and word-md: plain, pictured and commented documents, the same Markdown as the command line, asking before replacing, asking again when a file appears, picture folder rules, injected publish and rollback failures, a converter failure and a timeout, leftover folders, the shared lock, the remembered folder, and separate results. Driven in headless Brave against the real server: convert, the replace dialog, replace. Not yet on Windows. |
| Convert back to Word button | Pass | Pass |  |  | 2026-12-16. 2 unittests. Driven in headless Brave against the real server: switches to the Markdown to Word tab with the new file selected, the check uses the sidecar, and Convert saves the .docx. Not yet on Windows. |
| Split into one file per section (tick box) | Pass | Pass |  |  | 2026-12-16. 4 unittests. Driven in headless Brave: parts listed, the replace dialog lists the parts folder, and Convert back to Word works on the split file. Not yet on Windows. |
| Safe replacement (`publish.py`) | Pass |  |  |  | 9 unittests, with injected move failures. |
| Page numbers step | Not built | Not built |  |  | Shows the manual steps |
| Add or replace a template | Not built | Not built |  |  | On the roadmap |
| Word to Markdown: **Made from template** | Pass | Pass |  |  | 2026-12-22, the portal server in headless Brave. The list offers None, CDRL Document and Miscellaneous Document, from the posted templates only; choosing one changes the note under it. The list is the browser's plain control, not styled like the rest of the page. A conversion through it was not run in the browser; the unittest covers that. |

## Setup

| Feature | Automated | Mac | Word | Windows | Notes |
| --- | --- | --- | --- | --- | --- |
| `SETUP.md` checklist | Cannot |  |  | Partly (lab VM) | Steps 3 to 6 run as written on 2026-12-13, from a ZIP marked as downloaded from the internet: every check gave the expected output. Steps 1 and 2 were already installed there, so only their checks ran; the winget package names were confirmed with `winget`. Not yet followed on a new work PC. |

## Project Python

| Feature | Automated | Pages (Mac) | Word | Windows | Notes |
| --- | --- | --- | --- | --- | --- |
| `runtime/Get-Python.ps1` fetches, checks and unpacks Python 3.12.16 | Cannot | Pass (Mac) |  | Pass (lab VM) | From Astral's release only, or a file given with `-Archive`; a wrong SHA-256 or another platform's file is refused. About 2 seconds on the Mac and 6 on the VM. At work, Astral's file downloaded in a browser; the script is not run on a work PC yet. |
| md-portal runs on the project Python | Cannot | Pass (Mac) |  | Pass (lab VM) | Its 23 tests pass on it. Started with another Python it starts again on this one; missing, it stops with the fetch command, from `server.py` and `start-portal.cmd`. On the VM the desktop shortcut to `start-portal.cmd` started it on this Python; see md-portal above. |
