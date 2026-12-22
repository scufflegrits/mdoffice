# Markdown-to-Word pilot

Convert a Markdown document to an editable `.docx` using PowerShell 7 and an existing Word template. The output uses the template’s cover, headers, footers, and styles. The Table of Contents, List of Tables, and List of Figures appear in that order before the body. Images are embedded where they appear in the Markdown.

## User guides

Each guide doubles as a working example. Select the guide's Markdown file in the portal to produce a Word copy. Keep the repository folders together so relative image paths resolve.

| Guide | Try it |
| --- | --- |
| [Split documents](docs/split-documents.md) | Combine sections and appendices from multiple files. |
| [Mermaid diagrams](docs/mermaid-diagrams.md) | Change a message in a diagram and regenerate a high-resolution figure. |
| [Appendices](docs/appendices.md) | Swap two appendices and check their headings, captions and references. |
| [Cross-references](docs/cross-references.md) | Insert a table and watch an existing reference follow its target. |

## Requirements

To set up a new Windows PC step by step, follow the checklist in [`../SETUP.md`](../SETUP.md).

| Requirement | Why |
| --- | --- |
| PowerShell 7 | Runs the converter |
| The `powershell-yaml` module | Reads the document details in the frontmatter at the top of each Markdown file |

To install the module, run this in PowerShell 7. It installs for your account only, so no administrator rights are needed:

~~~powershell
Install-Module -Name powershell-yaml -Scope CurrentUser
~~~

If PowerShell asks whether to trust the PowerShell Gallery, answer **Y**.

## Template supplements

A group can keep its own styles beside a template, to override the template's styles or add new ones, such as a line for horizontal lines. See [`supplement-sample/README.md`](supplement-sample/README.md).

## Convert the sample

From this folder, convert the made-up sample document with one of the bundled templates:

~~~powershell
pwsh -NoProfile -File ./Convert-MarkdownToWord.ps1 -Markdown ../testdocs/sample.md -TemplateConfig ../testdocs/templates/operations-report/template.json -NoReviewFile -Output ./test-report.docx
~~~

| Design | Template configuration |
| --- | --- |
| Operations Report | `../testdocs/templates/operations-report/template.json` |
| Procedure Guide | `../testdocs/templates/procedure-guide/template.json` |
| Technical Memo | `../testdocs/templates/technical-memo/template.json` |

Use a different output name for each conversion, or use `-Force` to replace an existing output. Omit `-Output` to write a `.docx` with the Markdown file’s base name. Every test document is listed in [`../testdocs/README.md`](../testdocs/README.md).

## Document details

Put the document's title, release and marking at the top of the Markdown file, between two `---` lines. This is called frontmatter:

~~~markdown
---
title: Service Request Intake
release: 1.0
marking: Internal Use Only
---

# Request intake
~~~

Only `title`, `release` and `marking` are required. Add any of these lines inside the same frontmatter to show extra details below the release on the cover.

~~~yaml
document_number: 000123
prepared_by: Morgan Lee
approved_by: Robin Chen
~~~

Each field is independent. Omit a field to remove its entire row in the bundled templates. Names are display text and do not change draft status or record a signature. A template without a mapping for a supplied field produces a warning and leaves that value out of Word.

- Values are kept exactly as typed, so `release: 1.0` shows as 1.0. Quotes are optional.
- The conversion stops, with the line number, if a required field is missing or a supplied text field is empty, unknown, repeated or on more than one line, or if the closing `---` is missing.
- Reading frontmatter needs the `powershell-yaml` module. See "Requirements".

Documents without frontmatter can still use a separate metadata file, such as `procedure.metadata.json` beside `procedure.md`, or one chosen with `-Metadata`. Use JSON strings for all cover details, including `"document_number": "000123"`. A document with both stops, because the two could disagree.

## Check a document

The converter looks beside the Markdown for a companion file named `<document>.review.yaml` (for example, `sample.review.yaml`). It contains exact, anchored Markdown spans to leave out of Word and validation. Each match must occur exactly once; a missing or ambiguous match stops conversion so reviewer text cannot silently leak into the DOCX. Use `-ReviewFile path/to/file.yaml` to select another sidecar. The YAML format is versioned:

~~~yaml
version: 1
exclusions:
  - id: reviewer-note
    file: sample.md
    match: |-
      Reviewer comment: move this section after the intake steps.
~~~

`file` is relative to the main Markdown document and can name a split-document source. `match` is the exact complete line block, including blank lines inside it. Sidecar exclusions are applied before validation, and diagnostics retain their original Markdown line numbers. Existing `word-exclude-begin/end` blocks still work.

The sidecar may also contain `comments`, written by [`word-md`](../word-md/README.md), with comments imported from a Word document. md-word preserves these records but does not add their text or Word comment bubbles to the DOCX. The Markdown sidecar remains a separate file; converting the DOCX back to Markdown cannot recover comments that were not embedded in Word. `comments` and `exclusions` can be edited independently in the same file.

If no sidecar exists, an interactive command prompts before continuing. A noninteractive command fails clearly; use `-NoReviewFile` only when you intend to proceed without sidecar exclusions. `-Check` also requires a sidecar unless `-NoReviewFile` is supplied. The portal asks before proceeding without one.

Add `-Check` to list every problem in a document without creating anything:

~~~powershell
pwsh -NoProfile -File ./Convert-MarkdownToWord.ps1 -Markdown ../testdocs/sample.md -TemplateConfig ../testdocs/templates/operations-report/template.json -Check -NoReviewFile
~~~

It prints JSON, with the file, line and message of each problem, and exits with 0 when there are no problems, 2 when there are problems, and 1 when the check itself could not run, for example because the template is broken. A conversion runs the same check first. If there are problems, it lists them all and creates no Word file.

## Mark a draft

Add `status: draft` to the frontmatter, or `-Draft` to the command, to put a faint diagonal DRAFT on every page, including the cover. Leave `status` out for a finished document. Any other value stops the conversion. `-Draft` can add the watermark, but cannot remove one that the frontmatter asks for.

## Table widths

Tables span the text area in portrait and landscape. The converter estimates each column’s width from its longest displayed cell, including the header. A description can get up to about four times as much space as a short identifier. Adding spaces to the Markdown separator row has no effect.

A column also gets at least enough room for its longest word, so an address such as `duty@example.com` or a code name is not broken in the middle. Word wraps at spaces and after hyphens, so only the longest piece between them counts. One column never takes more than 45% of the table this way. If a table has more long words than fit, every column gets a fair share and some words still wrap: shorten them or put the table on a landscape page.

## Long tables

A table that runs onto another page repeats its header row at the top of each page (`repeatTableHeader` in the template JSON, on by default). A row is never split across two pages. The caption stays on the same page as the table: above it, with the header row and first row; below it, with the last row. The header row is never left alone at the bottom of a page.

## Split a long document

Maintain sections and appendices in separate Markdown files and convert them into one DOCX. Select the main file in the portal. Its YAML lists the files in reading order.

- [Working with split documents](docs/split-documents.md) covers file paths, references, troubleshooting and a reordering exercise.
- [Working example](../testdocs/split-example/) includes five sections, three appendices and two figures. Keep the folder together and select [architecture.md](../testdocs/split-example/architecture.md).

## Appendices

In one document, put appendices at the end. Begin each with `# Appendix: Title`. Use the title alone for references so they survive reordering.

~~~markdown
See [@port-list] and [@client-ports].

# Appendix: Port List

## Client ports

# Appendix: Error Codes
~~~

The references initially read “Appendix A” and “Section A.1”. In the second appendix, the first table and figure are “Table B-1” and “Figure B-1”. They appear in the same lists as body captions. Typed labels such as `# Appendix B: Port List` are accepted. The converter warns if the assigned number differs.

See the [complete example](../testdocs/appendix-order.md). The sample templates use Word multilevel numbering. Verify chapter page numbers and refreshed fields in desktop Word. Pages can shorten the headings and omit the chapter letter in footers.

## Write Markdown for the pilot

- Use `#` through `#######` for headings in the bundled templates. Seven hashes followed by a space are an md-word extension. Standard Markdown previews may show that line as ordinary text. An appendix title counts as level one. Add each parent before its children.
- Write `**bold**`, `*italic*`, `***both***` and `~~struck out~~`, with stars or underscores. Put code in backticks, such as `` `tracker.conf` ``. A star with a space on each side, as in `2 * 3`, stays as typed.
- Put a backslash before a character to show it as typed, such as `\*not italic\*`. Symbols can be written as entities, such as `&copy;`.
- End a line with a backslash or two spaces to start a new line in the same paragraph.
- Link with `[text](https://example.com)`, `<https://example.com>`, a bare `https://` address or `<name@example.com>`. A link can also use a name defined anywhere in the file, as `[text][site]` with a line `[site]: https://example.com`. Only web and email links work in Word. To point to a heading, table or figure, use a reference instead (below).
- Add a `Table: Caption text` line immediately after each pipe table. The delimiter row controls column alignment.
- Put each PNG image on its own line, such as `![Alt text](assets/request-handoff.png)`. Add an optional `Figure: Caption text` line immediately after it. The converter uses the alt text if you omit the caption. For an image with empty alt text, supply a caption. PNG paths are relative to the Markdown file. Inline PNG data URIs also work.
- Put `<!-- pagebreak -->` on its own line to start a new page. Several in a row still make only one new page.
- Put `<!-- landscape-begin -->` and `<!-- landscape-end -->` on their own lines around a wide table or picture to put it on landscape pages. The pages after it are portrait again, and the page numbers run on.
- Refer to a table, figure or heading by its name in square brackets, such as `See [@required-ports].` The name is the caption or heading text in lower case, with punctuation removed and spaces changed to hyphens, so `Table: Required ports` is `required-ports`. A typed section number is ignored, so `## 3.2 Configure the service` is `configure-the-service`. Word shows a live reference, such as "Table 1" or "Section 3.2", that follows later renumbering. A name that nothing has stops the conversion and suggests the closest one.
- Put `<!-- word-exclude-begin -->` and `<!-- word-exclude-end -->` on their own lines around text that belongs only in the Markdown file, such as a contents list for people reading it in VS Code. Everything between them is left out of Word and not checked. A file can have several of these blocks.
- Number steps with `1.` or `1)`. Word supplies the numbers, so steps typed `1.` `1.` `1.` show as 1, 2, 3. Each list starts at its first number, usually 1.
- Start bullets with `-`, `*` or `+`. Steps and bullets can go inside each other, up to three levels deep in the sample templates.
- Indent anything that belongs to a step or bullet, such as sub-steps, bullets, commands, notes, code and extra paragraphs, so it lines up with the item's text. This is three spaces under `1.` and two under `-`, as in the VS Code preview. Text that is not indented ends the list.
- Write a checklist item as `- [ ] Backup completed`, or `- [x]` for one already done. Word shows a plain box symbol, not a clickable control.
- Put command output or file contents in a code block between ` ``` ` or `~~~` lines, or indent each line by four spaces. Every line is kept exactly as typed, and nothing inside is read as Markdown.
- For a Mermaid figure, copy the complete fenced block from a [template](vendor/mermaid-guides/templates/), including its YAML settings. Put `Figure: Request review` directly below the closing fence at the same indentation. Refer to it with `[@request-review]`. Use `accDescr` for alt text. The converter falls back to `accTitle`, then the caption. See the [examples](../testdocs/all-formatting.md).
- Start a line with `>` for a command, such as `> systemctl stop example`. Each `>` line stays on its own line, and everything after `> ` is kept exactly as typed.
- Start a paragraph with `Note:`, `Caution:` or `Warning:` to use the template's style for it. If the template has no such style, the converter says so, and names it as a template gap, not a mistake in the document.

~~~markdown
1. Stop the service.

   > systemctl stop example

2. Change the port.
   1. Open the file.
   2. Set the port to 443.

   Warning: Back up the file first.

3. Check the result.

   ```text
   port = 443
   ```

- [ ] Change recorded
~~~

## Generate a config from a Word template

`New-WordTemplateConfig.ps1` reads a `.docx` and writes a reusable JSON mapping. Run it once per template and rerun it after changing style IDs, tags, bookmarks, or the body page layout. The setup script opens the Word file read-only.

From the extracted With Checks bundle, try the Operations Report template.

~~~powershell
pwsh -NoProfile -File ./New-WordTemplateConfig.ps1 -Template ./templates/Operations-Report.docx
~~~

This creates `templates/Operations-Report.config.json` beside the template. The default filename combines the template’s base name with `.config.json`. Use `-Output` to save the JSON elsewhere. The saved template path is relative to the config directory when possible. Use `-Force` when you intend to replace an existing config.

### What the JSON contains

| JSON field | What the setup script captures or supplies | How the converter uses it |
| --- | --- | --- |
| `template` | Path to the source `.docx` | Copies the template to carry over the cover, headers, footers, layout, and theme |
| `metadataTags` | Verified text-control tags in the body, headers, and footers | Inserts required and optional cover details from the Markdown file’s frontmatter |
| `bookmarks` | Verified bookmarks in dedicated paragraphs for the three lists and body | Replaces those paragraphs with the Table of Contents, List of Tables, List of Figures, and converted Markdown |
| `styles` | Style IDs for headings, body, bullets, tables, captions, images and index entries, and, when the template has them, bullet levels, steps, text under list items, commands, code, notes, cautions, warnings, checklists and links | Applies the template’s formatting to generated Word content |
| `pageWidthInches` | Width of the page containing `BodyStart`, minus its left and right margins | Sizes the generated tables |
| `tocDepth`, `captions`, `repeatTableHeader`, and image limits | Pilot defaults that you can override | Controls TOC levels, caption labels and placement, repeated table headers, and image sizing |

The generator detects consecutive Heading4–Heading7 and TOC4–TOC7 styles beyond the original three. The bundled templates support seven heading levels and show five in the contents by default. Set `"tocDepth": 7` to include all seven. The generator reduces the default when fewer styles are mapped and honors an explicit valid depth. Each included level needs an ID in both `styles.headings` and `styles.tocEntries`. A template can have six headings and just three TOC styles when `tocDepth` is three.

The defaults use table captions above, figure captions below and repeated table headers. Leave `maxImageWidthInches` and `maxImageHeightInches` at `null` to fit figures to the section’s paper size and margins. The converter reserves 0.93 inches for caption and paragraph spacing. The three sample templates allow approximately 6.7 × 8.5 inches in portrait and 9.2 × 6 inches in landscape. A numeric width limit applies only in portrait. Landscape figures can use the full width between the margins. A numeric height limit applies in both orientations.

Pictures keep their proportions. Smaller pictures retain their natural size. Word can move a figure and caption together to the next page. Check unusually long captions in print layout.

### Prepare a custom template

Give the cover its own section. In Word, place a **Next Page** section break after the cover and before the Table of Contents heading. Hiding the first page number alone still counts the cover.

On your working copy, add tagged text controls for title, release, and marking. The pilot uses `DocTitle`, `Release`, and `Marking`. Put the insertion bookmarks `ContentsStart`, `TablesStart`, `FiguresStart`, and `BodyStart` in separate placeholder paragraphs in that order. Review any existing TOC or exhibit-list fields so the generated document has one of each.

For optional details, add text controls tagged `DocumentNumber`, `PreparedBy` or `ApprovedBy`. The generator maps the controls it finds. For a custom tag use an override such as `{"metadataTags":{"prepared_by":"AuthorName"}}`. An absent value removes its control. To remove the label and paragraph too, copy the corresponding group from a bundled cover. Its outer tag is `mdword:optional:` followed by the field name, for example `mdword:optional:prepared_by`.

If two table styles are plausible, choose the exact style ID. If your template uses different bookmark names or tags, supply those names in a partial JSON file with `-Overrides`. Use the same keys as the generated config. This example selects the pilot’s Operations Report table style and limits the TOC to two heading levels.

~~~json
{
  "styles": {
    "table": "OperationsReportTable"
  },
  "tocDepth": 2
}
~~~

Save that file as `report-overrides.json` and pass `-Overrides ./report-overrides.json` when generating the config. Add `-Force` if you intend to replace the previous JSON. A missing bookmark or invalid style stops setup before a config is written.

### Use the generated config

`Convert-MarkdownToWord.ps1` reads the generated JSON through `-TemplateConfig`. It reads the individual document’s required and optional cover values from the frontmatter, as described in "Document details".

~~~powershell
pwsh -NoProfile -File ./Convert-MarkdownToWord.ps1 -Markdown ../testdocs/sample.md -TemplateConfig ./templates/Operations-Report.config.json -Output ./generated-report.docx
~~~

The sample templates leave the cover unnumbered. The contents and exhibit lists use lowercase Roman numerals starting at i. The body restarts at 1 and continues across landscape sections. Each appendix restarts at 1 with its own letter (A-1, A-2, then B-1, B-2). The converter keeps the template’s footer fields and wording.

The [finishing commands](docs/finish.md#commands) currently give manual instructions. Adding `-Finish` to conversion preserves the generated DOCX. Running `./Convert-MarkdownToWord.ps1 -Finish ./review.docx` checks the saved DOCX and returns JSON. Automatic Word updates await desktop validation.

Open the result in desktop Word and use **Update Field** on the three lists to recalculate page numbers. Select **Update entire table** when prompted.

## Use a posted template

A posted template is one downloaded as it is, with placeholder text such as `[TITLE]` or `MM/DD/YYYY` instead of tagged controls and bookmarks. `Initialize-PostedTemplate.ps1` prepares a copy for the converter and never changes the downloaded file. Try it with the made-up sample in `posted-sample`:

~~~powershell
pwsh -NoProfile -File ./Initialize-PostedTemplate.ps1 -Template ./posted-sample/posted-template.docx -OutputFolder ./my-template
~~~

The folder gets `template.docx`, the prepared copy, and `template.json`. It also gets `posted.docx`, an untouched copy of the download with its SHA-256 hash recorded, and `extraction-report.json`, which lists what was found and what was guessed. The tool names each placeholder from the label in front of it, such as `document_number` for `EX-1XXXXX` after "Document number". To rename a field, keep a placeholder as fixed text (`null`), choose different styles, or require more fields, pass a JSON file with `-Answers`. With the sample:

~~~json
{
  "fields": { "report": "report_number", "distribution_statement": null },
  "styles": { "bullet": ["BulletDot", "BulletDash"] },
  "requiredFields": ["title"]
}
~~~

Converting with a prepared posted template differs from the bundled templates:

- **Frontmatter.** Only `title` is required. Every other field the template has is optional; a missing one leaves its place blank, and `-Check` lists it as a warning. The revision and release date come from the last entry of `revisions`:

  ~~~yaml
  revisions:
    - revision: '000'
      date: 03/02/2026
      change: Initial release
    - revision: '001'
      date: 12/18/2026
      authorization: CCB-12
      change: Added the appendices
  ~~~

  The entries fill the template's revision record table, under the heading the template gives it, such as `## Revision Record`. Without `revisions` the table stays empty. An entry can use only the table's columns.
- **Appendices.** `# Appendix: Port List` becomes the title paragraph, "Appendix A – Port List". `##` starts a chapter numbered `A1.`, and deeper headings follow, in that letter's own heading styles. A template has styles for a limited number of letters and levels, and the check reports an appendix past them. Each appendix restarts its pages at 1, with its letter typed in the footer.
- **Captions** are numbered by chapter: `Table 2‑1  Pump ratings`, and `Table A1‑1` in an appendix. References read the same.
- **Tables without captions** are allowed only under the headings where the template's own sample tables have none, such as a list of abbreviations. They stay out of the List of Tables. A word in capitals in such a heading is a placeholder, so "COMPANY Referenced Documents" also matches "Acme Referenced Documents". Anywhere else a table still needs its `Table:` line.
- **Tables** take the layout of the template's sample tables.
- The contents, the lists and the opening pages' numbering are the template's own. After Word updates the contents, appendix pages read "1", not "A1": the footer types the letter, and the contents cannot see it.
- **Appendix outline levels.** The contents and Word's navigation pane place appendix headings by their styles' outline levels. Two layouts work. With appendix titles left out of the contents, each `Heading N Appendix X` style has outline level N. With them in, the title style has outline level 1 and each heading style N + 1, under it. The tool reports in `extraction-report.json` any appendix style that fits neither (`appendixOutlineLevels`), and any the contents field's style list (`\t`) places at another level (`contentsStyleLevels`), with a warning. md-word never changes the template's styles, so these are for the template's owners to fix. word-md reads documents made with either layout the same way.

Styles the template lacks, such as code, notes or a second step level, come from a [template supplement](supplement-sample/README.md).

`../testdocs/posted/example.md` is a made-up document written for the sample. Convert it to try everything above:

~~~powershell
pwsh -NoProfile -File ./Convert-MarkdownToWord.ps1 -Markdown ../testdocs/posted/example.md -TemplateConfig ./my-template/template.json -Output ./posted-example.docx
~~~

## Run the checks

In this folder, run `Invoke-Pester ./tests` to test the converter. In the With Checks bundle, run the quality checks from the extracted folder.

~~~powershell
pwsh -NoProfile -File ./Invoke-Checks.ps1
~~~

The runner requires Pester 5.7.1 or later and PSScriptAnalyzer 1.25.0 or later. If needed, install them from PowerShell.

~~~powershell
Install-Module -Name Pester -MinimumVersion 5.7.1 -Scope CurrentUser
Install-Module -Name PSScriptAnalyzer -MinimumVersion 1.25.0 -Scope CurrentUser
~~~

The runner exits with an error when a test fails or the analyzer reports a finding. The historical With Checks bundle passed its 23 tests on PowerShell 7.4 with zero analyzer findings. See the [test matrix](../test-matrix.md) for current repository runs. Run the [work-PC checks](../testdocs/README.md) separately from browser tests because both create temporary browser profiles. The automated checks inspect the generated Word files. Field refresh and final pagination still need verification in desktop Word.

## How Mermaid diagrams become Word figures

Keep the diagram source and its caption in the Markdown file. When you change the diagram, convert the document again. The converter draws the updated picture, embeds it in the DOCX and adds the caption to the List of Figures. You can skip the manual PNG export and the separate image file.

The diagram below is itself a working example. Copy the entire fenced block and the `Figure:` line into a document under a heading. Use `[@from-markdown-to-a-word-figure]` to refer to it. For a plain-text workflow and a table of component responsibilities, see [How conversion works on Windows](../SETUP.md#how-conversion-works-on-windows).

```mermaid
---
config:
  theme: base
  look: classic
  layout: elk
  themeVariables:
    darkMode: false
    background: "#ffffff"
    primaryColor: "#eff6ff"
    primaryTextColor: "#0f172a"
    primaryBorderColor: "#2563eb"
    secondaryColor: "#f1f5f9"
    tertiaryColor: "#f8fafc"
    mainBkg: "#eff6ff"
    nodeBorder: "#2563eb"
    textColor: "#0f172a"
    titleColor: "#0f172a"
    lineColor: "#64748b"
    edgeLabelBackground: "#ffffff"
    clusterBkg: "#f8fafc"
    clusterBorder: "#64748b"
    noteBkgColor: "#fefce8"
    noteTextColor: "#0f172a"
    noteBorderColor: "#a16207"
  flowchart:
    nodeSpacing: 35
    rankSpacing: 55
---
flowchart TB
  accTitle: From Markdown to a Word figure
  accDescr: PowerShell extracts a diagram from Markdown. Python checks it. Edge runs Mermaid and Canvas to produce a PNG. PowerShell and .NET embed the PNG in a copy of the Word template.
  subgraph SG_CARD[" "]
    direction TB
    SOURCE["Markdown with a Mermaid block"]
    PARSE["PowerShell extracts the diagram"]
    LINT["Python checks the diagram"]
    subgraph SG_EDGE["Headless Microsoft Edge"]
      RENDER["Mermaid draws an SVG"]
      RASTER["Canvas produces a PNG"]
    end
    WRITE["PowerShell and .NET embed the PNG"]
    OUTPUT["Finished DOCX"]
    SOURCE --> PARSE
    PARSE --> LINT
    LINT --> RENDER
    RENDER --> RASTER
    RASTER --> WRITE
    WRITE --> OUTPUT
  end
  classDef groupCard fill:#ffffff,stroke:none
  class SG_CARD groupCard
```
Figure: From Markdown to a Word figure

## Running Mermaid checks

Use the repository checkout for this feature. Keep `MermaidFigures.ps1`, `MermaidRender.ps1`, `MermaidRender.js` and `vendor/` beside the converter. Both `-Check` and conversion draw included diagrams locally using the [bundled Mermaid release](vendor/mermaid-guides/SOURCE.md). No Node installation is required.

Windows uses Edge in a separate temporary profile. On macOS set `$env:MDWORD_BROWSER` to the executable inside Brave or Chrome, or supply `-BrowserPath`. On managed PCs check with IT before running a headless browser with remote debugging. Documents without included diagrams skip the browser and diagram linter.

The [project Python](../runtime/README.md) runs the [diagram standard](vendor/mermaid-guides/mermaid-standard-r2.5.1.md) checks. MUST findings stop conversion. Without that Python, conversion continues with a warning. Check JSON may include a `warnings` array. A syntax error or missing caption is a document problem (check exit 2). A browser failure or timeout is a setup problem (exit 1).

The portal can reuse renders between checking and saving a single job. Direct runs draw fresh. Mermaid renders from SVG to a white PNG with a target of at least 4,800 pixels along the long edge, subject to browser size and memory limits. The initial Word dimensions use the diagram’s CSS size at 96 pixels per inch, scaled down to fit. If you change one section to a larger sheet in Word, resize the picture proportionally. A 4,800-pixel edge provides 300 pixels per inch at 16 inches. All three sample templates disable automatic image compression. Check this setting in custom templates. Imported PNGs retain their original pixels.
