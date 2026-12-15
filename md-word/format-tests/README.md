# Formatting tests

Test files for the converter, not for engineers to learn from. For that, see [`../example/`](../example/README.md).

For acceptance across all three templates, use [testdocs](../../testdocs/README.md). The two formatting fixtures here target a broader metadata schema. Operations Report expects `release` and accepts `document_number` and rejects `signatures` and `revisions`. The sample supplement also accepts horizontal lines.

The rule they test: **every kind of Markdown either converts correctly or stops with a clear message.** Nothing passes through looking wrong.

| File | Must |
| --- | --- |
| [`all-formatting.md`](all-formatting.md) | Convert with no problems |
| [`should-stop.md`](should-stop.md) | Report all 20 problems below and create nothing |

They describe the finished converter, so expect failures until each feature exists. If the template has no level 7 heading or no style for something, that is a gap in the template, not in the converter.

## appendices.md

Convert [appendices.md](appendices.md) with a sample template. The body references should read Appendix A, Figure A-1, Appendix B, Section B.1 and Table B-1. In Word update the contents, both exhibit lists, references and footer fields. Check the following before and after moving the entire Codes appendix ahead of Routes in Markdown and converting again.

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

## should-stop.md

The wording may differ, but the line and the meaning must match. No other problems should be reported.

| Line | Case | Reason |
| ---: | --- | --- |
| 22 | Underlined heading | Underlined headings are not supported. Use `#`. |
| 27 | Horizontal line | Horizontal lines are not supported. |
| 31 | Footnote | Footnotes are not supported. |
| 35 | Inline image | The image must be on its own line. |
| 39 | Missing image | The image was not found. |
| 43 | Web image | Images at web addresses are not supported yet. |
| 47 | HTML tag | HTML is not supported. |
| 51 | Heading too deep | Headings support at most 7 levels. Use 1 to 7 # characters. |
| 55 | Unknown name | Nothing has this name. |
| 59 | Name used twice | Two items have this name. Show both of their lines. |
| 71 | Wrong number of cells | The row has 3 cells, but the header has 2. |
| 76 | Table without a caption | The table needs a `Table:` line below it. |
| 82 | Caption without a table | There is no table above this caption. |
| 86 | Misspelled marker | The comment is not one the converter knows. |
| 90 | End without a begin | There is no matching begin. |
| 94 | Begin without an end | There is no matching end. |
| 98 | Landscape end without a begin | There is no matching begin. |
| 102 | Landscape begin without an end | There is no matching end. |
| 144 | Mermaid syntax | The reply has no destination. |
| 151 | Missing caption | Add a Figure line immediately below the fence. |

If a line is added to the file, update the numbers here.
