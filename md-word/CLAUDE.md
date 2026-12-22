# md-word

A PowerShell tool that converts Markdown into a Word document that matches an existing Word template. Engineers write content in Markdown and never format anything in Word.

## Read this first

This file was written in planning sessions away from the main development copy. The planner could see only the code in this repository, which is an **older snapshot**. The development copy you are probably working in is newer.

- **This file decides what the tool should do.** The development copy decides how it is done. Keep its structure, names and working behavior unless the user asks for a change.
- **Check before you build.** For each item below, look for it in the current code first. If it exists and works, leave it alone. If it works differently from this file, tell the user and ask which should win.
- **The existing converter mostly works.** Extend it. Do not rewrite it, change its language or swap its approach.
- **This repository is public and one-way.** Work flows from here to the development copy. Never push from the development copy to this repository, and never put real templates, documents, names, document numbers or markings in it.
- **The user's current instruction beats this file.**

Labels used below:

| Label | Meaning |
| --- | --- |
| **Decided** | The user stated or approved this. Build it this way. |
| **Default** | A suggestion that was not explicitly confirmed. Use it unless the template or the user says otherwise, and mention it when you build it. |
| **Later** | A good idea for a future version. Do not build it now, but avoid choices that would block it. |

### Check the existing converter first

The user described these from memory. Look at what the development copy does, tell the user what you found, and ask if anything is unclear. Do this before changing any of them:

| Behavior | What the user remembers | Details |
| --- | --- | --- |
| Excluded text | `<!-- word-exclude-begin -->` and a matching end keep a contents list out of Word | "Text left out of Word" |
| Typed section numbers | Headings have numbers in the Markdown, and the converter ignores them | "Heading, table and figure numbers" |
| Numbered lists | Not sure how typed numbers are handled, especially when every item is `1.` | "Procedures" |

### What to pick up

The features under "Requirements", in the order given under "Build order".

### What to ignore for now

- Handling future template changes. The target is the **current template only**. The user will deal with a new template when one arrives.
- Making the extractor work on any template. The posted template is now the target: see "Templates as posted".
- Everything under "Later" and "Out of scope".
- The sample templates and line-level details of the code in this repository, if the development copy has moved past them.

## Why the tool exists

Documents written directly in Word drift from the template. An engineer opens last year's document, changes fonts or styles, and the result looks fine but is wrong: the footer is out of date, or a figure is missing from the List of Figures because its caption style changed. Other people then spend hours repairing the formatting. Some documents run past 80,000 words with many tables, figures and sections.

The tool separates content from formatting:

- **Markdown is the master copy.** Word is output and can be regenerated at any time.
- **The template controls appearance.** Engineers supply words and values, never layout.
- **Mistakes stop the conversion.** A document that converts should be right. A wrong document that looks finished is the worst outcome.

## How it works

| Step | Input | Output | Needs Word |
| --- | --- | --- | --- |
| 1. Extract | Word template | JSON describing the template | No |
| 2. Convert | Markdown, JSON and template | `.docx` | No |
| 3. Finish | Converted `.docx` | Same file with fields and page numbers updated | Yes |

**Decided**

- The extractor runs once per template. Engineers pass the resulting JSON to the converter as an argument.
- The JSON is a map: style names, locations and settings. The template `.docx` travels with it, and the converter copies that file so the cover, headers and footers stay exact.
- Template details, such as style names, belong in the JSON and never in the script. Extend the JSON when a new feature needs a new style or location.
- Steps 1 and 2 read and write the `.docx` XML directly. Do not build the document through Word COM automation. It is slower, can hang on a dialog, and Word may add its own formatting.
- Do not switch to a Word-building library such as OfficeIMO or PSWriteOffice. One was tried and could not number appendix pages A-1 without the same direct XML editing. See `research/officeimo-trial.md`.

## Requirements

### 1. Frontmatter

**Current implementation.** Require `title`, `release` and `marking`. Accept optional single-line text for `document_number`, `prepared_by` and `approved_by` in frontmatter or companion JSON. Preserve leading zeros and keep these fields independent of `status: draft`. The bundled templates omit unused cover rows. See the [author guide](README.md#document-details).

**Future signature and revision design.** The example below describes planned fields. The current converter rejects `signatures` and `revisions`.

~~~yaml
---
title: Server Installation Instructions
document_number: ABC-12345
marking: Internal Use Only
status: draft
signatures:
  - role: Prepared by
    name: Engineer Name
  - role: Approved by
    name: Manager Name
revisions:
  - revision: "A"
    date: 2026-03-02
    affected: All
    change: Initial release
    author: Engineer Name
  - revision: "B"
    date: 2026-12-12
    affected: ["@install-the-server", "@error-codes"]
    change: Updated install steps and added error codes
    author: Engineer Name
---
~~~

The single-value fields are examples. Take the real set from the current template: everything on the cover, in the header and in the footer that differs from one document to the next.

- Each value is entered once and filled in everywhere it appears, including the Word document properties where the template uses them.
- Fixed wording stays in the template. If engineers could type the whole footer, old footers would be copied from document to document, which is the problem this tool removes. Page numbers are always automatic.
- The **last** entry in `revisions` supplies the current revision and date. There are no separate `revision` or `date` fields, so the cover cannot disagree with the revision history. The date on the cover is always the date of the latest revision.
- The JSON maps each field to its place in the template and records whether it is required. A missing required field or an unknown field stops the conversion and names the field.

**Default**

- Frontmatter replaces the older companion `.metadata.json` file. Keep reading that file when a document has no frontmatter, so existing documents still convert. Stop if both are present.
- Treat `revision` and `document_number` as text. An unquoted `1.0` must not become `1`.

**Built in this repository, for comparison.** The converter here reads frontmatter with these rules: values are taken exactly as typed through the YamlDotNet library inside `powershell-yaml`, so `release: 1.0` needs no quotes; the frontmatter lines are blanked, not removed, so every later line number stays the same; and missing, empty, unknown, repeated or multi-line fields stop the conversion with the line number. See `Read-Frontmatter` in `Convert-MarkdownToWord.ps1` and `tests/Frontmatter.Tests.ps1`. The user wants it compared with the development copy's approach, and the better ideas kept from each.

PowerShell has no built-in YAML reader. The user confirmed that extra modules can be installed, so use one, such as `powershell-yaml`, instead of writing a reader. If the module is missing, stop and print the install command. Names such as `"@install-the-server"` must be quoted, because `@` cannot start a plain YAML value.

### 2. Document structure and page numbers

**Decided.** This is the fixed order:

| Part | Header and footer | Page numbers | Filled from |
| --- | --- | --- | --- |
| Cover | None | Unnumbered | Frontmatter |
| Signatures | Yes | To confirm | Frontmatter |
| Revision history | Yes | To confirm | Frontmatter |
| Table of Contents | Yes | Starts at i in lowercase Roman | Generated |
| List of Tables | Yes | Continues | Generated |
| List of Figures | Yes | Continues | Generated |
| Body | Yes | Restarts at 1 | Markdown |
| Each appendix | Yes | Restarts at A-1, B-1... | Markdown |

The **opening pages** are everything between the cover and the body: signatures, revision history, TOC and both lists. (The word "frontmatter" in this file always means the YAML in the Markdown file.) If one of these parts runs to several pages, the later roman numerals move along.

The footer shows a total that counts only its own part:

| Part | Footer text | Total counts |
| --- | --- | --- |
| Opening pages | Starts at i for the contents. Footer total to confirm | Last roman numeral before the body |
| Body | Page X of Y | Body pages only |
| Appendix A | Page A-X of A-Y | Pages in Appendix A |

**Default**

- The TOC and each list start on a new page.
- Leave out an empty List of Tables or List of Figures along with its heading.
- A landscape page in the body or an appendix continues the surrounding page numbering.

**Word details**

- Each change in page numbering needs its own section. The opening pages use `w:pgNumType` with `w:fmt="lowerRoman"` and `w:start="1"`. The body uses decimal with `w:start="1"`. A section that continues the numbering has no `w:start`.
- A section's `w:sectPr` sits in the last paragraph of that section. The final section's `w:sectPr` is the last child of `w:body`. When appendices follow the body, the body needs its own `w:sectPr` before the first appendix.
- A section with no header or footer references inherits them from the section before it.
- For the footer total, do not use `NUMPAGES`, which counts the whole document. `SECTIONPAGES` is right only while a part is a single section, so a landscape page would break it. A safer choice is a bookmark at the end of the opening pages, the body and each appendix, with a `PAGEREF` to it in that part's footer. Each appendix then needs its own footer. Check that the appendix total shows as "A-Y", prefix included.
- If the template's footer already handles totals correctly, keep its method.

### 3. Heading, table and figure numbers

**Decided**

| Markdown | Body | Appendix A |
| --- | --- | --- |
| `#` | 1 | Appendix A |
| `##` | 1.1 | A.1 |
| `###` | 1.1.1 | A.1.1 |
| `####` | 1.1.1.1 | A.1.1.1 |
| `#####` | 1.1.1.1.1 | A.1.1.1.1 |
| `######` | 1.1.1.1.1.1 | A.1.1.1.1.1 |
| `#######` | 1.1.1.1.1.1.1 | A.1.1.1.1.1.1 |
| Table | Table 1 | Table A-1 |
| Figure | Figure 1 | Figure A-1 |

- The body examples assume numbered styles. Word supplies table, figure and appendix numbers.
- Section numbers may be typed in headings, such as `## 3.2 Install the server`, so the Markdown reads well in VS Code. Remove a typed prefix when Word numbers that level. Preserve it on unnumbered body levels.
- Tables and figures restart in each appendix.
- Numbers are live in Word: headings use the template's numbered styles, and captions use fields.

**Default**

- Support up to seven configured heading levels. The seventh is an md-word extension. Reject deeper headings and skipped appendix parents. The bundled templates default to `tocDepth` 5. The generator caps that default at the available heading and TOC mappings. Preserve explicit valid depths. Require a heading and entry style for every included level.
- Recognize a typed heading number only when it has as many parts as the heading has levels: `3` for `#`, `3.2` for `##`, `3.2.1` for `###`. An optional final period is fine. This keeps the year in `## 2026 results`. `../testdocs/example.md` has a heading that tests this.
- Treat appendix numbers the same way: `A.1` for `##`, `A.2.1` for `###`, and the letter in `# Appendix A: Error Codes`.
- Typed numbers may be out of date. Word's number wins. Warn when they differ, without stopping, because it can also mean a real number was removed, as in `# 3 ways to install`.
- Appendix tables and figures appear in the main lists after the body entries.

**Word details**

- Follow the way the template builds its lists. A List of Figures can collect entries by caption label (`TOC \c "Figure"`) or by paragraph style (`TOC \t`). A caption must use whatever the list collects, or it will be missing from the list.
- Use the same configured heading styles for the body and appendices. A separate list supplies appendix numbers. Keep the body caption labels so the main lists also include appendix captions.
- For page numbers, do not type "A-" into the footer. The footer would look right, but the TOC would show only the page number. Use Word's chapter numbering in `w:pgNumType`, with `w:chapStyle` set to the appendix heading level and `w:chapSep="hyphen"`. Test this early with the real template, in both the footer and the TOC.

### 4. Appendices

**Decided.** The converter assigns letters by order, so adding or moving an appendix re-letters everything.

In a single file, a heading starts each appendix:

~~~markdown
# Appendix: Port List
~~~

In a split document, appendices have their own list in the frontmatter. See "Split documents".

**Default:** nothing but appendices may follow the first appendix.

**Built in this repository, pending desktop Word verification.** The converter uses a dedicated multilevel list on the configured heading styles. Level 1 supplies `Appendix %1` with uppercase letters, followed by decimal descendants through `%1.%2.%3.%4.%5.%6.%7`. Heading references use the full paragraph number (`REF` with `\w`). The shared heading styles keep the same TOC levels. Caption fields use `STYLEREF` for the chapter and `SEQ` with `\s 1` for the number. Each appendix starts a section with chapter numbering, while landscape sections within it continue the count. Per-appendix footer totals remain part of the pagination milestone. See [the test example](../testdocs/appendix-order.md).

### 5. Captions, names and cross-references

**Decided.** Captions go directly below the table or image. Tables, figures and headings can all be referred to by name, with nothing extra to type.

~~~markdown
| Port | Purpose |
| --- | --- |
| 443 | Web access |
Table: Required ports

![Configuration screen](images/config.png)
Figure: Configuration screen

## Install the server

Open the ports listed in [@required-ports] before starting [@install-the-server].
~~~

The last line becomes "Open the ports listed in Table 12 before starting Section 3.2."

| Target | Text in Word |
| --- | --- |
| Table | Table 12, or Table A-1 |
| Figure | Figure 3, or Figure A-1 |
| Body heading | Section 3.2 |
| Appendix | Appendix A |

- References are live Word fields, so they follow later renumbering.
- An unknown name stops the conversion.

**Names come from the text.** Engineers type only `Table: Required ports`, exactly as in the existing converter. Never ask them to add a name, ID or comment. The user rejected `{#name}` because it shows up in the VS Code preview, and `<!-- name: ... -->` because it is too much to type.

- Ignore any typed section number, so `## 3.2 Configure the service` is `configure-the-service`. Then renumbering never breaks a reference.
- The name is the caption or heading text in lower case, with punctuation removed and spaces changed to hyphens. "Required ports" becomes `required-ports`.
- For an appendix, leave out the prefix. `# Appendix: Port List` and `# Appendix A: Port List` both become `port-list`.
- Two items may have the same name if nothing refers to it. If something does, stop, show both lines, and ask the engineer to reword one.
- Rewording a caption changes its name. Any reference to the old name then stops the conversion, with the closest match suggested.

**Default:** a heading inside an appendix reads "Section A.1".

**Built in this repository, for comparison.**
- **Collecting names.** References are collected line by line while reading, leaving out anything inside backticks. They are checked once the whole file is read, so a reference can come before its target.
- **Unknown names.** A suggestion is offered when the closest name is within a few letters.
- **References in the wrong place.** A reference in a heading or caption stops the conversion.
- **Bookmarks.** Each referenced target gets a hidden `_Ref` bookmark, as Word's own cross-references do.
- **Tables and figures.** These show `REF _RefN \h` with "Table 3" as the initial text.
- **Headings.** These depend on whether the template numbers its headings:
  - **Numbered headings:** "Section " plus `REF \r`, and the typed number is left out of the heading and the TOC.
  - **Unnumbered headings,** as in the sample templates: the bookmark covers the typed body number, so references show "Section 3.2". Appendix headings use their own list even in these templates.
  - **No typed number:** the reference shows the heading text.

  **Default**, to compare with the development copy.
- The converter warns about mismatched typed appendix numbers. Equivalent warnings for body numbering are still pending.

See `tests/References.Tests.ps1`.

**Word details**

- Table and figure references are `REF` fields to a bookmark. That bookmark must cover only the label and number, not the caption text.
- Heading references use `REF` with `\r` to get the paragraph number. If the appendix heading's number format already contains the word "Appendix", do not add it again.
- Word bookmark names allow only letters, digits and underscores, must not start with a digit, and are limited to 40 characters. Convert names such as `install-server` safely, without creating clashes.
- Write the correct number as the field's initial text, so the document reads properly before its fields are updated.

### 6. Content inside sections

**Decided**

| Content | Markdown |
| --- | --- |
| Command input | `> systemctl stop example` |
| Command output or file contents | Fenced code block |
| Notes | `Note:`, `Caution:` or `Warning:` at the start of a line |
| Checklist | `- [ ] Backup completed` |
| Procedure | `1.` with indented sub-steps |

Example:

~~~markdown
1. Stop the service and check its status.

   > systemctl stop example
   > systemctl status example

2. Open the file shown in [@configuration-screen].

   Warning: Back up the file before changing it.

3. Change the port.
   1. Find the `port` line.
   2. Set it to `443`.
~~~

**Command input**

- `>` means command input, not a quotation. This differs from standard Markdown on purpose, so do not "correct" it.
- Each `>` line stays on its own line and is never joined to the next.
- Everything after `> ` is kept exactly, including spaces, `*`, `_`, `|` and straight quotes. Do not read it as Markdown. People paste these commands.
- It has its own Word style, recorded in the JSON.

**Procedures**

- Numbering continues past commands, code, notes, figures and tables inside a procedure.
- Each new procedure restarts at 1.
- Word supplies the step numbers. Never copy the typed ones. In Markdown only the first number counts, so steps typed `1.` `1.` `1.` or `1.` `2.` `5.` both show as 1, 2, 3 in VS Code, and must do so in Word.
- Sub-steps use the template's format for that level, such as a, b, c.

**Default:** follow standard Markdown in two more cases, so that Word always matches the VS Code preview:

- A list that starts with another number, such as `4.`, starts there.
- Content that belongs to a step must be indented. Text that is not indented ends the list, and the next `1.` starts a new one.

In Word, give each procedure its own `w:num` that points to the template's list definition and includes a start override. Otherwise numbering runs on from the previous procedure.

**Built in this repository, for comparison.** The converter here handles steps, nested bullets, checklists, commands, code blocks and notes:

- **Indents.** A first pass works out which lines belong to a list item, step or bullet, from their indentation, then removes it. Everything else reads those lines exactly as it reads lines outside a list. The same pass skips code blocks, so `1. text` inside one is never read as a step.
- **Nesting.** Steps and bullets nest inside each other. The style comes from the item's kind and depth: a bullet inside a step is the second bullet style.
- **Numbering.** Each list, and each list of sub-steps, gets its own `w:num` with a start override. If the template's sub-step styles share one multilevel list with the step style, sub-steps use the step's `w:num`, and Word restarts them.
- **Configuration.** The template JSON names `bullet` and `steps` (one style per level; a single `bullet` style still works, with one level), `listText` (paragraphs under a list item), `command`, `code`, `note`, `caution`, `warning` and `checklist`. `New-WordTemplateConfig.ps1` fills these in when the template has the usual styles.
- **Missing styles.** Each missing style is reported once, as a template gap.
- **Indenting commands and notes.** Inside a list item, a command, code block, note or checklist gets a left indent equal to its own style's indent plus the indent of the `listText` style for that level. That is direct formatting, taken from the template's own values. **Default**, to confirm with the real template.
- **Code and checklists.** A code block is one paragraph with a line break between lines, so its shading stays in one piece. Checklist items start with ☐ or ☒ and a tab.
- **Sample templates.** The sample templates here have made-up Note, Caution, Warning, Code Block and Checklist styles. Commands use Word's built-in `macro` style.
- **Not yet handled.** A table or image inside a step keeps the step's numbering going, but is not indented under it. An unclosed code block stops the conversion, because everything after it would be code.

See `tests/Lists.Tests.ps1`.

**Images**

The user's rule: if an image shows up in the VS Code preview of the Markdown file, the converter should find it.

- Accept relative paths, including `../`, and absolute paths on local drives, mapped drives and file shares.
- Resolve relative paths from the folder of the Markdown file that contains the image, not from the current directory.
- Handle spaces in paths, written as `%20` or inside `<...>`.
- If an image cannot be read, stop and name both the image and the Markdown line. Never leave a gap in the document.
- Images at web addresses, including SharePoint, are for later. Stop with a clear message for now. See `../md-portal/md-portal-roadmap.md`.
- **Default:** support PNG, JPG and GIF. The older snapshot accepted only PNG files at relative paths.
- **Decided.** Store each different picture once. When the same picture appears several times, even through different paths, every use points at the one stored copy. The older snapshot stored a copy for every use, so a test document using two pictures 295 times each was 7.2 MB instead of 163 KB. The converter in this repository now compares a SHA-256 hash of each picture's bytes. See `Add-Image` and `tests/Images.Tests.ps1`. Each use still needs its own `wp:docPr` ID.

Check how file share paths must be written to show up in the VS Code preview. Markdown treats a backslash as an escape, so `\\server\share` may need to be written with forward slashes. Document the form that works in the README.

**Text left out of Word**

**Decided.** Engineers can put a table of contents in the Markdown file for people reading it there. Comment lines above and below keep it out of the Word document, which would otherwise have two:

~~~markdown
<!-- word-exclude-begin -->

# Contents

- [Introduction](#introduction)

<!-- word-exclude-end -->
~~~

- **The development copy already does this.** The user wrote the marker names from memory. If the converter uses different ones, keep those and tell the user, so this file and `../testdocs/example.md` can be corrected in the public repository.
- Everything between the markers is ignored: it is not converted, checked or counted in the numbering.

**Default**

- A file can have several excluded blocks.
- A begin without an end, or an end without a begin, stops the conversion. Otherwise a missing end could silently drop the rest of the document.
- Markers inside a fenced code block are ordinary text.
- Line numbers in messages still match the original file.

**Built in this repository, for comparison.** `Skip-ExcludedText` runs before anything else reads the body:
- **Line numbers.** It blanks the left-out lines instead of removing them, so line numbers stay the same.
- **Code blocks.** Markers inside a code block are ordinary text.
- **Marker spacing.** It accepts the markers with or without spaces inside the comment.
- **Unpaired markers.** A begin with no end, an end with no begin, and a second begin before the end are each reported. Nothing is left out for an unpaired begin, so the rest of the file is still checked.
- **Problem order.** Problems from every pass are sorted by line before they are shown.

See `tests/Exclude.Tests.ps1`.

**Page breaks**

`<!-- pagebreak -->` on its own line starts a new page. The older snapshot already supports this. Keep it.

**Built in this repository, for comparison.** The paragraph after the marker gets `w:pageBreakBefore`, whatever kind it is. For a table with its caption above, the caption gets it. For a picture with its caption below, the picture does.
- **Several in a row** make one new page, and a marker at the end of the document does nothing, so neither leaves a blank page.
- **Spacing.** The marker works with or without spaces inside the comment, as `<!--pagebreak-->` or `<!-- pagebreak -->`. The landscape markers work the same way.
- **Inside a list** it starts a new page without ending the list, so step numbers carry on.
- **In the wrong place.** In a code block it is ordinary text. In a sentence it stops the conversion with "Put <!-- pagebreak --> on a line of its own".

See `tests/PageBreaks.Tests.ps1`.

**Landscape pages**

The user asked for landscape pages between portrait ones, and left the Markdown for it to the planner. **Default**, to confirm with the user if the development copy already has another way:

~~~markdown
<!-- landscape-begin -->

| A wide table | ... |
Table: Wide table

<!-- landscape-end -->
~~~

- Everything between the markers goes on landscape pages, and the pages after them are portrait again. The markers are hidden in the VS Code preview, like the exclude markers.
- Page numbers run on through the landscape pages. See "Document structure and page numbers".
- A begin without an end, an end without a begin, a second begin before the end, nothing between the markers, a marker indented inside a list, and a landscape part that runs into the next file of a split document each stop the conversion.

**Word details.** Each change of orientation is a new section. Copy the section settings of the section the body is in, with the page width and height swapped and `w:orient="landscape"`. Keep the margins and the header and footer references, so the same header and footer appear. Only the first body section may restart page numbers or have a different first page. Every later one continues.

**Built in this repository, for comparison.**
- **Sections.** Each break is an empty paragraph holding the section settings. A break is added only where there is content on both sides: landscape pages at the very start of the body need no portrait section before them, and at the very end the body's own section becomes landscape.
- **Page numbers.** The `w:start` of `w:pgNumType`, `w:titlePg` and `w:type` are kept only on the first body section.
- **Width.** Tables and images inside the markers use the landscape text width. The image height limit stays the same.
- **Page breaks.** A `<!-- pagebreak -->` straight after a section break is ignored, because the section already starts a new page.
- **Not yet confirmed in Word.** Pages on a Mac draws every page in one orientation, so it cannot show this. It has been checked only in the XML. Open `../testdocs/all-formatting.md` converted, and check the landscape page, its header and footer, and the page numbers either side.

See `tests/Landscape.Tests.ps1`.

**Notes, cautions and warnings** each map to a template style. If the template has no matching style, follow "When something has no match in the template".

**Default**

- Checklist items use a plain box symbol, not a clickable control. `- [x]` shows a checked box.
- Links become Word hyperlinks.

**Built in this repository, for comparison.** Text inside a paragraph, list item, note, heading or table cell is read by `ConvertFrom-InlineMarkdown`, which follows the CommonMark rules the VS Code preview uses:
- **Emphasis.** Bold, italics and both, with stars or underscores, and `~~strikethrough~~`. A mark with a space on both sides, or an underscore inside a word, stays as typed, so `2 * 3 * 4` and `snake_case_name` are plain text. A mark with no partner stays as typed.
- **Code, escapes and symbols.** Code between any number of backticks. Backslash escapes, and entities such as `&copy;`. Nothing inside code is read as Markdown.
- **Line breaks.** Two spaces or a backslash at the end of a line break it there.
- **Links.** `[text](address)`, `<address>`, bare web addresses, and `[text][label]`, `[text][]` and `[label]` with a `[label]: address` line anywhere in the file. Definition lines are left out of Word. In a split document a label works in every file, and a label defined twice with different addresses is reported. `![alt][label]` works for images too.
- **What links can point to.** Only web and email addresses. A link to another file or a `#heading` is reported, because it would be broken in Word, with `[@name]` suggested for a heading. An undefined `[text][label]` is reported. A plain `[word]` with no definition stays as typed, as in the preview.
- **Link style.** Links use the template's character style named by `link` in the JSON, usually Word's `Hyperlink`. The sample templates have Word's standard one, blue and underlined.
- **Plain text.** Captions, the table of contents and reference names use the text without its formatting.

See `tests/Inline.Tests.ps1`. A conversion of 80,000 words went from 2.6 to 3.2 seconds.
- Nested bullets keep their levels, and an indented continuation line stays with its bullet.

### 7. Signature page

**Decided**

- It has a fixed place directly after the cover and its numbering is still to be confirmed.
- The template controls its layout. The frontmatter lists each person's role and name.
- Signature and date lines stay blank. The date records when that person signed, so never fill it in.

**Default:** the template has one sample signature line, and the converter repeats it for each person listed.

### 8. Revision history

**Decided**

- The columns are revision, date, pages affected, change and author.
- Section numbers are acceptable under "pages affected", so the converter does not need page numbers. `["@install-the-server", "@error-codes"]` becomes "Section 3.2, Appendix B".
- `All` is acceptable for a new document or a significant change in structure.
- Older entries must keep the section numbers from their own release. They are history, and later renumbering must not change them.

**Default**

- `affected` also accepts plain text, such as `Section 3.2, Appendix B`. Until a release command exists, the engineer replaces the names with plain text at release.
- Stop if any entry except the last still uses `@names`.
- A table or figure name resolves to the section that contains it.

### 9. Split documents

**Decided.** A long document can be split into several files and joined at conversion. The main file holds the frontmatter and lists the parts in order:

~~~yaml
sections:
  - introduction.md
  - install-server.md
appendices:
  - port-list.md
  - error-codes.md
~~~

- Order comes from the list, not from file names.
- Numbers and names work across the whole document. Any file can refer to any other.

**Default**

- List paths are relative to the main file. Image paths are relative to the file that contains them.
- Only the main file has frontmatter.
- Each appendix file starts with a plain `#` heading. Its place in `appendices` makes it an appendix, so it does not need the `Appendix:` prefix.
- If `sections` is used, the main file has no body text of its own.
- A missing or repeated file stops the conversion.

Keep the source file and line number with every line as files are joined. Errors are useless in a joined document without them.

**Built in this repository, for comparison.**
- **Joining.** The parts are joined into one list of lines, with two arrays recording each line's file and line number. `Add-Problem` turns a joined line number back into the part and line.
- **What runs per file.** Exclude markers are matched within each file. Lists, code blocks, paragraphs and tables never run on into the next file.
- **What gets reported.** A missing part, a part listed twice, the main file listed as a part, frontmatter in a part, text in the main file and `sections` that is not a list.
- **Problem names.** A problem in a part names it by its path relative to the main file, such as `install/install-server.md`. md-portal opens that path with **Open in VS Code**.
- **Appendices.** The `appendices` list is joined after `sections`. Each file contributes one appendix, starting at its first included top-level heading.

See `tests/Split.Tests.ps1`.

### 10. Draft watermark

**Decided**

- `status: draft` in the frontmatter adds a "DRAFT" watermark at 45 degrees to **every page**, including the cover, signature page, appendices and landscape pages.
- It should be very faint and sit behind the text. The user's words were "almost opaque", which was taken to mean almost transparent.
- A `-Draft` argument also adds it. The argument can add the watermark but never remove it, so removal is always a visible change to the document.

**Default:** leaving out `status` means no watermark. Any value other than `draft` stops the conversion.

**Built in this repository, for comparison.** `Add-DraftWatermark` uses the VML text shape Word itself writes for a watermark:
- **Look.** Silver, 25% opacity, rotated 315 degrees and centred behind the page text. **Default**, to compare with a watermark made in Word.
- **Placement.** The shape is anchored in the first paragraph of every header the sections name, so header lines do not move.
- **First section.** For each header type the first section lacks (default, first or even), it gets a new header that holds only the watermark. Every later section without its own header inherits that, so the cover and every other page are covered.
- **Not yet confirmed in Word.** Quick Look on the Mac does not draw VML shapes, so the result has been checked only in the XML.

See `tests/Draft.Tests.ps1`.

**Word details**

- Word stores watermarks in headers, as a shape anchored there. Rotation 315 gives the usual rise from lower left to upper right.
- Add it to every header in use, including first-page and even-page headers.
- The cover has no header, so a draft needs one that holds only the watermark. It must not add visible header text or leak into other sections.
- The converter adds it to the output. Never change the template file.

### 11. Finishing in Word

See the [detailed design and Windows trial](docs/finish.md) for the command forms, ownership checks and failure handling.

Today this step is manual: open the file, press Ctrl+A then F9, and save.

**Decided.** A `-Finish` option on the converter does it through Word COM automation:

1. Start a separate Word instance, hidden, with alerts off, and open the converted file.
2. Update all fields, then the TOC, List of Tables and List of Figures.
3. Search for field errors, such as "Error! Reference source not found", and report any.
4. Save, close the document and quit that Word instance, even if a step fails. Never close a Word window the user already had open.

If Word is missing or COM is blocked, keep the converted file and print the manual instructions. That is not a failed conversion.

`$doc.Fields.Update()` covers only the main text. Headers and footers are separate story ranges and need their own update. This matters for the page totals in the footer. Ctrl+A then F9 in the main text does not update them either, so the manual instructions must cover the footers too.

The user confirmed that PowerShell can start Word through COM at work. To check another machine:

~~~powershell
$w = New-Object -ComObject Word.Application; $w.Version; $w.Quit()
~~~

A version number means PowerShell can start Word. It does not prove that updating and saving will work.

### 12. Templates as posted

**Approved on 2026-12-18. Built, not yet tried in Word.** See "Use a posted template" in the [README](README.md#use-a-posted-template). The user reviewed the posted templates' parts and approved a plan. The posted templates are where the project is going: where they differ from what md-word does today, or from earlier items in this file, the template wins. The real templates cannot come here as posted. Sanitized copies of two of them, CDRL and Misc, with made-up program, agency, contract, CAGE, place and marking details, are the portal's templates in `../md-portal/templates/`. A made-up sample laid out the same way stands in for them in tests.

**What the posted templates are like**

- **No tags, fields or bookmarks.** Every value that changes between documents is placeholder text, such as a bracketed title, `Rev ###` or `MM/DD/YYYY`. Guidance for the writer is highlighted text.
- **Four sections.** The cover is page i. The contents and the lists of figures and tables continue in lower-case Roman from ii. The body restarts at 1. The appendices restart at 1, and their footer types the appendix letter before the page number, as "A1". No footer shows a page total.
- **One header** on every page after the cover, holding the marking and the document's identifier, revision and date.
- **Headings.** The body uses the template's numbered `Heading 1`–`Heading 6`. Each appendix has a centred, unnumbered title paragraph, "Appendix A – Title", and under it chapters numbered `A1.`, `A2.`, with `A1.1` and so on below them. Each appendix letter has its own family of heading styles, for a limited number of letters.
- **Captions** are numbered by chapter: `Table 2‑1  Title` and `Figure 2‑1  Title`, with a non-breaking hyphen, two spaces and no period. In an appendix they read `Table A2‑1`. Table captions go above, figure captions below. The List of Figures collects by caption style, the List of Tables by caption label.
- **Tables** in the samples have no table style: centred, sized to their contents, with a bold centred header row that repeats.
- **No signature page.** The revision record is a table in the body, near the end.
- **Missing styles:** code, command, note, caution, warning, checklist, and numbered steps below the first level.

**Decided** by the user on 2026-12-18

- **Appendices in Markdown.** `# Appendix: Title` makes the appendix's title paragraph. `##` makes a chapter (`A1.`), and deeper levels follow. Letters are assigned by order, as before.
- **Frontmatter.** Only `title` is required. Every other value is optional.
- **Revision record** comes from the frontmatter `revisions` list. Without one the table stays empty.
- **Signature page.** Dropped: the posted templates have none. This replaces item 7.
- **Reference, definition and abbreviation sections.** word-md turns them into Markdown tables when a Word document has them. md-word converts whatever the Markdown has, and never adds these sections or placeholders for them.
- **Marking.** Only the header and footer are marked. The converter does not check portion marking in the body.
- **Missing styles** come from the group's template supplement.
- **Two templates** with the same layout and different cover values are two template folders, sharing the same rules.
- **Mistakes in the template**, such as a heading in the wrong appendix's style, are the template's. The converter chooses styles itself and does not copy them from the sample content.

**Default**, chosen when the plan was approved

- An optional value that is missing leaves its place blank, and the check lists it as a warning.
- The revision and release date come from the last `revisions` entry, as item 1 says.
- Highlighted guidance on the cover is removed from every output.
- Tables copy the sample tables' layout, not the template's indented grid table style.

**Tried in Word for Mac on 2026-12-18**

- **Appendix captions.** `STYLEREF 1 \s` found the last body chapter, and `SEQ \s 1` never restarted, because Word's `\s` switches follow only its built-in Heading styles. The converter now writes `STYLEREF "<the letter's chapter style>" \n`, which shows "A2", and hidden `SEQ Table \r 0 \h` and `SEQ Figure \r 0 \h` fields on each appendix chapter heading. A restart on the first caption instead went wrong once captions were moved or copied in Word.
- **Appendix outline levels.** In the posted CDRL and Misc templates, 24 appendix heading styles have the wrong outline level or none: `Heading 2 Appendix A`, all of B (which C to I are based on), and all of J to M. The contents then put appendix sections at the wrong level or leave them out. `Initialize-PostedTemplate.ps1` reports any appendix style without the outline level of its level. On 2026-12-19 the user chose to fix the portal's sanitized copies in Word and report the fault to the template owners; the converter still does not change template styles. Until the owners post a fixed template, work documents keep the fault, and word-md takes appendix levels from the template config. On 2026-12-21 the user chose to ask the owners for appendix titles in the contents as well: the title style at outline level 1 and each `Heading N Appendix X` at N + 1, with the contents field's `\t` style list removed. The prep check accepts either layout, judging the heading styles by the title style's outline level, reports a title style at any other level, and reports appendix styles the `\t` list places at another level. word-md reads both layouts to the same Markdown, with or without the template config. Tests: `tests/PostedLayouts.ps1` makes either layout from the made-up sample. On 2026-12-22 desktop Word on the lab VM set this layout on the portal's sanitized copies (72 styles each, every one set on the style itself) and removed the `\t` list; the rebuilt contents put each appendix title at level 1 with its chapters under it, and left out each appendix's sixth heading level, as `\o "1-6"` does.
- **Appendix pages in the contents** show "1", not "A1". Checked in desktop Word on 2026-12-22: the templates' saved contents show "A1", but Word's own update replaces it with "1". The appendix footer types the letter before `PAGE`, and the section has no chapter numbering, so the contents cannot know it. Reported to the template owners; the converter keeps the template's page numbering.
- **Headings** in appendices whose styles name only the list number at the right levels with the level written on each heading.
- **Hand-typed documents.** Built 2026-12-18: word-md's `-TemplateConfig` reads a document typed into a posted template, with no tags, at the prepared template's field places, into frontmatter. md-word then writes the template's cover from it. Copying the source's own cover (`cover: source`, as the pandoc project does) and keeping placeholders for missing values wait until a real document needs them.
- **Supplementary tables** have no captions in the posted templates, so they stay out of the List of Tables. The prep tool records the headings above them, and only there may a table have no caption. A word in capitals in such a heading, such as COMPANY, is a placeholder and matches any name.

**Earlier outline, still the approach**

- Engineers download the template from the SharePoint site to their own PC. That posted file has **no tagged content controls or bookmarks**, and nobody prepares a copy by hand.
- The extractor must therefore work on the template exactly as posted. Today it needs tags and bookmarks added first.
- md-portal will let an engineer choose the downloaded file and will put the result in its template folder. See "Add or replace a template" in `../md-portal/md-portal-roadmap.md`. The extractor does the work; the portal only runs it.
- The target is the current posted template, not every possible template.

**Default**

- **Never change the downloaded file.** The extractor writes a prepared copy, with the tags and bookmarks the converter needs, plus the JSON. The converter uses the prepared copy, exactly as it uses a hand-prepared template today.
- **What it finds.**
  - Fill-in values on the cover and in headers and footers. Look for Word's fill-in fields first, then document properties, then placeholder text such as `<Document Title>`, then highlighted or bracketed text.
  - Where the TOC, List of Tables, List of Figures and body go, from the template's existing fields and headings.
  - Styles for headings, body text, bullets, steps, tables, captions, command input, code, notes, cautions, warnings and checklists.
  - The signature line and revision history table, and the page layout, sections and numbering. This depends on what items 1 to 4 turn out to need.
  - Which wording is fixed and stays.
- **When unsure, ask.** It makes a best guess and asks the person running it to confirm. The answers are saved in an answers file beside the JSON, so the next version of the same template asks only about what changed.
- **Two ways to ask.** At the command line it asks as it goes. For md-portal it needs a mode that asks nothing: it returns its findings and open questions as JSON, and takes the answers back in a later run, for example with `-Answers`. The portal shows the questions on the page.
- **Report gaps.** It lists the styles the template lacks, as template gaps, so a stand-in can be chosen. See "When something has no match in the template". It warns when the template breaks the structure in "Document structure and page numbers".
- **Prove it before use.** A new template is not ready until `../testdocs/example.md` converts with it and the user has checked the result in Word.
- **Keep the original.** Keep the downloaded file and a hash of it beside the prepared copy. When a newer file is posted, compare the two and report what changed, such as styles removed or renamed and fields moved.

**Not decided**

- Whether the development copy's extractor already handles any of this.
- How the posted template marks its fill-in values. See "Ask the user".
- Whether the extractor or the portal makes the cover picture. Making one needs Word, for example by saving the first page as a PDF through COM and turning it into a picture.

### 13. Mermaid diagrams

**Built in this repository, for comparison.** Engineers write diagrams as Mermaid blocks in the Markdown. The converter draws each one as a picture and puts it in the Word file as a numbered figure. Ideas come from the user's `mermaid-guides` repository (`scufflegrits/mermaid-guides` on GitHub), which has a diagram standard, templates, a linter and render tools. The plan below was reviewed on 2026-12-13 by four separate reviews. Two of them drew Mermaid 12.3.0 diagrams in headless Brave, a Chromium browser like Edge, driven over the DevTools connection: one from plain PowerShell 7, one from a short Python script.

[SETUP.md](../SETUP.md#how-conversion-works-on-windows) describes the runtime components and plain-text workflow. The [README example](README.md#how-mermaid-diagrams-become-word-figures) exercises that same workflow. When changing the pipeline, check the example with the vendored linter and convert the fenced block with its caption.

Both the portal and CLI enter `Convert-MarkdownToWord.ps1`. Only the converter edits the DOCX. It uses .NET to update the template’s Open XML parts and image relationships directly, without Word automation. The portal passes a job folder between check and conversion. A cache hit skips rendering for that source while preserving lint checks and the current caption.

The parser collects included figures and calls `MermaidFigures.ps1` for linting and job-local reuse. `MermaidRender.ps1` drives the browser and `MermaidRender.js` renders each unique source. The converter passes CSS dimensions into the existing 96 dpi image path. The renderer also limits each canvas to 64 million pixels. A browser timeout stops the batch. The Mac and lab VM can be tested before the managed PC, as agreed on 2026-12-13. Record the work-PC outcome before deployment.

**Decided**

- **Nothing new to install.** Do not assume Node or npm can be installed on every PC that needs this. Use only what is already there: PowerShell 7 and Microsoft Edge, which comes with Windows 11. So do not use `mmdc`, the Mermaid command-line tool. It needs Node and Puppeteer, and Puppeteer downloads its own browser.
- **A hidden Edge is fine, as long as it never touches the engineer's open Edge windows.** Edge runs with its own new profile folder, so it cannot hand the job to an open Edge or close one. The converter stops only the process it started, never Edge by name.
- **Copied from mermaid-guides commit `c62cf6d`** (2026-12-13), and committed here, so nothing at work or in a build needs mermaid-guides. Layout:

  | Copy | From |
  | --- | --- |
  | `md-word/vendor/mermaid-guides/mermaid-standard-r2.5.1.md` | the standard, at the repository root |
  | `md-word/vendor/mermaid-guides/tools/lint_mermaid.py` | the linter. It reads the standard one folder above itself, so keep this layout, or pass `--standard`. If it cannot find the standard, it warns and lints without its rule-ID check. |
  | `md-word/vendor/mermaid-guides/templates/` | `class.md`, `er.md`, `flowchart.md`, `sequence.md` and `state.md`. Engineers start each diagram from one of these. |
  | `md-word/vendor/mermaid-guides/LICENSE` | MIT |
  | `md-word/vendor/mermaid/mermaid.min.js` | not in git there. Run `npm ci` at that commit, then copy `node_modules/mermaid-12.3.0/dist/mermaid.min.js`. |
  | `md-word/vendor/mermaid/THIRD-PARTY-NOTICES.txt` | made here; see the next point |

  Mermaid 12.3.0 is the version mermaid-guides pins in `package.json`, and GitHub's version when this was written, so the drawing matches GitHub. GitHub may move to a newer Mermaid.
- **A record of the copies.** `md-word/vendor/mermaid-guides/SOURCE.md` records the mermaid-guides commit, its date, the Mermaid version, and the date of the copy. The converter never reads it.
- **Copies are kept byte for byte.** Add `md-word/vendor/** -text` to `.gitattributes`, so git at work does not change their line endings.
- **This project keeps working if mermaid-guides goes away.** The converter only ever uses the copies here. It never looks for a mermaid-guides clone, even if one is on the PC, so every engineer gets exactly the tested versions. Updating is optional and done on the planning Mac. While mermaid-guides is maintained, do not edit the copies: report problems there, and copy again. If it is archived or removed, the copies here become the source: fix them here, and say so in `SOURCE.md`.
- **Bringing in an update**, on the planning Mac, which has Node 24 for `npm ci`:
  1. In mermaid-guides, list what changed since the recorded commit:

     ```sh
     git diff --stat COMMIT..origin/main -- tools/lint_mermaid.py \
       'mermaid-standard-r*.md' templates/ package.json package-lock.json LICENSE
     git log --oneline COMMIT..origin/main -- tools/lint_mermaid.py \
       'mermaid-standard-r*.md' templates/ package.json package-lock.json LICENSE
     ```

  2. Look for "Breaking for existing diagrams: <rule IDs>" in the commit messages. Diff the old and new standard for added or changed MUST rules too, in case a message missed one.
  3. Copy what changed. The standard's file name carries its version, so replace the old copy and delete it; do not update it under the old name. A Mermaid upgrade shows only in `package.json` or `package-lock.json`: run `npm ci`, copy the new `mermaid.min.js`, and make the notices again.
  4. Lint every sample diagram, and any real documents the user names, with the new linter. Run all the tests, including the real-browser ones.
  5. Update `SOURCE.md` and `../test-matrix.md`.
- **What is in the bundle**, checked on 2026-12-13 for Mermaid 12.3.0. The file is 5.5 MB. Mermaid is MIT. It includes ELK, the layout engine the standard requires for flowcharts, so no separate ELK file is needed. Its dependencies and their licences, from the npm registry:
  - elkjs: EPL-2.0 or GPL-3.0-or-later
  - DOMPurify: MPL-2.0 or Apache-2.0
  - chevrotain: Apache-2.0
  - d3: ISC. d3-sankey: BSD-3-Clause.
  - MIT: cytoscape and its two layouts, dagre-d3-es, KaTeX, roughjs, marked, dayjs, khroma, stylis, @iconify/utils, @upsetjs/venn.js, @braintree/sanitize-url, es-toolkit, ts-dedent, @mermaid-js/parser, and langium and lodash-es through other packages

  Only a few notices survive in the minified file. mermaid-guides does not make the missing ones, because it does not ship the file; this project does, so it makes them. On the planning Mac, after `npm ci` in mermaid-guides, run an npm licence tool against that `package-lock.json`, over Mermaid 12.3.0's dependency tree only: the repository also installs Mermaid 11.16.1 and the Mermaid command-line tool. Write `THIRD-PARTY-NOTICES.txt` with each package, its version and licence text. For ELK under EPL-2.0, the notice must also say where its source code can be found. The user approved this bundle, with these licences, on 2026-12-13.
- **Diagrams follow the mermaid-guides standard.** That means its templates, its light palette, and each diagram's settings in its own front matter. Every sample diagram in this repository, in the README and `../testdocs/`, must pass its linter with no MUST findings.
- **The linter runs on the project's own Python.** That is Python 3.12.16, the same for every tool here; see `../python-runtime.md`. mermaid-guides commit `267e3cd` made `lint_mermaid.py` run on Python 3.9 or later, and its toolchain is tested on 3.12.16 and 3.13.5.
- **PNG first.** Put each diagram in Word as a PNG. Storing an SVG as well, with the PNG as a fallback for older readers, may come later.
- **Diagrams live in the Markdown.** VS Code at work shows Mermaid blocks in the Markdown preview, but not separate `.mmd` files. So the converter reads only fenced blocks, not `.mmd` files.

**Default: how it reads in Markdown**

- A diagram is a fenced block, with ``` or ~~~ and any fence length, whose info string's first word is `mermaid`. A block indented four or more spaces, or inside a longer fence, is code.
- A `Figure:` line directly under the closing fence is required, with no blank line between, as for pictures. Without it the conversion stops. Inside a step, the caption is indented like the fence. The caption gives the diagram a figure number, a place in the List of Figures, and a name for `[@name]`.
- Alt text comes from Mermaid's own `accDescr` line or `accDescr { … }` block, then `accTitle`, then the caption.
- This shows the shape only. A real diagram starts from the mermaid-guides template for its type, whose front matter is much longer:

  ````markdown
  ```mermaid
  ---
  config:
    theme: base
    look: classic
    layout: elk
    themeVariables: …
  ---
  flowchart TB
    accDescr: The request moves from intake to review
    …
  ```
  Figure: Request handoff
  ````

**Default: how it draws**

1. **Where.** Mermaid blocks are recognised only in the main parse loop, in the same branch as fenced code, which is where the stop is today. That loop runs after excluded text is removed, links are defined and lists are read. So excluded diagrams are never drawn, and diagrams inside steps work. The loop adds a `figure` block with the source, its line and no picture yet.
2. **When.** After the loop, and before references are checked and before `-Check` returns, all diagrams still to draw are drawn in one batch. Each block's picture and size are filled in. A document with no Mermaid blocks never starts Edge, so it still checks and converts on a PC without Edge.
3. **Finding Edge.** In this order: a `-BrowserPath` parameter, an `MDWORD_BROWSER` environment variable, the `App Paths\msedge.exe` registry key (HKCU, then HKLM), `${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe`, then the same under `$env:ProgramFiles`. The error lists every place tried. The parameter and variable also let Brave or Chrome stand in on a Mac.
4. **Starting Edge.** Use a new, unique profile folder under the temp folder for each run, so two portal jobs cannot collide. Arguments: `--user-data-dir=<that folder> --headless=new --remote-debugging-port=0 --no-first-run --no-default-browser-check --disable-extensions --disable-sync --disable-background-networking --disable-component-update about:blank`. Read the port from line 1 of `DevToolsActivePort` in the profile folder, waiting until the file has two lines, for at most 20 seconds.
5. **PowerShell traps the prototype hit.**
   - Start the process with `ProcessStartInfo.ArgumentList`.
   - Redirect both output streams and drain them with `ReadToEndAsync()`. A scriptblock event handler crashed PowerShell, and an output stream left unredirected kept the caller hanging.
   - Put `$null =` before every awaited task, or task results leak into the output.
   - Build the DevTools URL from the port; do not cast a path to `[Uri]`.
6. **The DevTools connection.** Connect with `System.Net.WebSockets.ClientWebSocket`, which is built into PowerShell 7. Set its `Options.Proxy` to `$null` before connecting. Work PCs use a proxy with a PAC file, and a connection to Edge on `127.0.0.1` must never go through it. Without a proxy this changes nothing, so it does not wait for a check at work. Do not write an HTML file: policies often block `file://` pages. Instead:
   1. Send the whole of `mermaid.min.js` to the blank page with `Runtime.evaluate`. It took about 0.1 seconds.
   2. Call `mermaid.initialize` with only `startOnLoad: false`, `securityLevel: 'strict'` and `handDrawnSeed: 1`. Everything else comes from each diagram's own front matter, which overrides `initialize` anyway. `securityLevel` is one of the few settings a diagram cannot override, and `strict` removes click actions and HTML in labels. Do not force `htmlLabels: false`: Mermaid's default HTML labels turn into a PNG correctly in a browser. Forcing SVG text labels ran edge lines through their labels, switched off the templates' label styles, and changed the layout from GitHub's.
   3. Draw one diagram per call, with `awaitPromise` and `returnByValue`. Pass the source as data, through `Runtime.callFunctionOn` arguments or a JSON string with `<` escaped. Never paste it into script text. Give each render its own id, such as `mmd-1`.
   4. Wait for the reply whose `id` matches, skipping other messages. The `timeout` of `Runtime.evaluate` does not cover the wait, so use a `CancellationTokenSource` on `ReceiveAsync`: 30 seconds a diagram.
7. **In the page, for each diagram.**
   1. Run `mermaid.parse`, then `mermaid.render`, catching each separately. Record console errors during the render too, and treat any of them as a failure. Rendering can fail after parsing succeeds, for example in ELK.
   2. Read the alt text from the SVG's `<desc>`, then its `<title>`.
   3. Mermaid writes `width="100%"`. Set the SVG's width and height from its `viewBox` and remove `max-width`, or the picture comes out about 300 by 150 pixels.
   4. Rasterize the SVG on white at the larger of 2× or 4,800 pixels on the long edge, subject to canvas limits. Mermaid leaves the background see-through. Return the PNG as base64, with the diagram's size in CSS pixels.
   5. Check that the PNG is not empty. Past about 32,000 pixels a side, Chromium returns an empty picture with no error. Skip scales above 16,000 pixels a side or 64 million total pixels. Retry at 2×, 1.5× and 1× as needed. If it is still too big, report that it is too large to print legibly.
   6. If canvas fails, a DevTools element screenshot (`Page.captureScreenshot` with a `clip` and `scale: 2`) is the fallback. It is what mermaid-guides' `render_check.py` does.
8. **Stopping.** In `finally`, send `Browser.close`, wait up to 5 seconds, then `Kill($true)`, which stops that process and its helper processes only. Then delete the profile folder, retrying for about 3 seconds while files are still locked.
9. **Size in Word.** Pass CSS dimensions at 96 pixels per inch to `Add-Image`. Retain the high-resolution PNG for later enlargement in Word. Use actual section dimensions minus margins, gutter and 0.93 inches for caption spacing. Numeric template limits further restrict the available area. Keep the caption with the picture, preserve aspect ratio, avoid enlarging small pictures and store identical bytes only once.
10. **Pictures last for one portal job only.** Decided by the user on 2026-12-13. The portal checks, then converts, and conversion checks again, so without this Edge would start twice.
    - **What happens.** The check draws the pictures into a new folder for that job. The conversion that follows uses them, and the folder is deleted when the job ends, whether it succeeded or not.
    - **No lasting cache.** Nothing carries over between jobs. A lasting cache could reuse a picture after something it depends on changed, or use a picture someone else put there, in a signed document with no error.
    - **The command line.** Run directly, the converter draws every time.
    - **Matching pictures to diagrams.** Inside the job, match each picture to its diagram by a SHA-256 of the diagram's source, and draw again if any diagram changed between check and conversion. Do not match by a hash of the SVG: element ids depend on drawing order.
    - **Failures.** A failed drawing is never kept.

**Default: errors**, each with the Markdown file and line:

- **Mermaid cannot read the diagram.** The Markdown line is the fence's line, plus the lines of the diagram's front matter from `---` to `---`, plus `hash.loc.first_line` from the error. That number starts at 1 and counts from after the front matter. Remove Mermaid's own "on line N" from the message, because it misleads. An error with no `hash`, such as an unknown diagram type or bad YAML, is reported at the fence's line.
- **The diagram has no `Figure:` caption,** or a MUST rule of the standard is broken, if the linter runs.
- **The diagram is too large to print legibly.**
- **Edge cannot be found, will not start, or times out.** This is a setup problem: the check stops with exit code 1 and lists where it looked. In the portal, that hides the document's other problems until it is fixed. Mermaid syntax errors and linter findings are document problems, exit code 2.

**Tests**

- All drawing goes through one function, such as `Invoke-MermaidRender`, which takes `{Source, Line}` items and returns `{Png, CssWidth, CssHeight, AltText, Error, ErrorLine}`. Tests replace it with a fake that returns a fixed PNG or a set error.
- `tests/Mermaid.Tests.ps1`, with the fake, covers:
  - an excluded diagram that is not drawn
  - a diagram inside a step, with the numbering kept
  - one inside a landscape part, at the landscape width
  - a page break before one
  - `[@name]` and its List of Figures entry
  - two identical diagrams stored once
  - file and line numbers in a split document
  - an error line inside a block with front matter
  - a missing caption
  - an unclosed fence
  - a 2x PNG getting the same size in Word as a 1x picture
  - no browser started for a document with no diagrams
- Tests with a real browser carry `-Tag Browser` and are skipped when no browser is found.
- `../testdocs/all-formatting.md` gains:
  - a captioned diagram
  - one inside a step
  - one inside landscape markers
  - a `~~~mermaid` block
  - a Mermaid block shown as code inside a longer fence

  `should-stop.md` gains a syntax error and a missing caption, in place of today's not-drawn-yet case.
- `../test-matrix.md` gains rows for:
  - drawing in Edge on Windows, and in Brave or Chrome on the Mac
  - headless Edge on a work PC, with policies and security software
  - open Edge windows left alone
  - labels compared with GitHub
  - size in Word
  - check-then-convert time in the portal, with Edge started once

**Try first, at work, before building the rest.** These could rule out the approach or need IT's help:

- **Security software.** A script that starts a browser with `--remote-debugging-port` and its own profile looks like cookie-stealing malware, and at least one security product ships a rule for exactly that. Run the prototype with IT security aware. Ask for an allow rule for the script, or expect an alert.
- **Edge policies.** Record `edge://policy` on a work PC. These can block the approach:
  - `DeveloperToolsAvailability` set to 2, which also blocks remote debugging
  - `RemoteDebuggingAllowed`
  - `HeadlessModeEnabled`

  A forced extension slows start-up but does no harm. On failure, the converter should say which policy is set.
- **The engineer's own Edge.** Run it with Edge open on several tabs. Check that nothing in it closes, reloads or opens.
- **The picture.** Compare a template diagram's PNG with GitHub's drawing of it, and time a document with several diagrams.

**Tried in a Windows 11 lab VM on 2026-12-13.** The prototype ran from PowerShell 7.7.1 over SSH, with Edge 159, no Edge policies set, and Microsoft Defender only. Results:

- It found Edge at `${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe`.
- It drew the full mermaid-guides flowchart template and a small diagram. Both pictures matched the Mac's, with HTML labels on white backgrounds. It also reported a broken diagram. The diagram line in that error's `hash.loc` (2) and the line in Mermaid's own message ("line 4") differed, which is another reason to use `hash.loc` and remove Mermaid's message line.
- It took 6 to 7 seconds in all:
  - about 3 to 4 seconds to start Edge
  - 1.2 seconds to load Mermaid
  - 0.7 seconds to draw
  - the rest to stop Edge

  On the Mac with Brave the whole job took 1 second. The VM has limited resources, so its time says little about a work PC; time it there.
- The user had Edge open on the VM's desktop, with three tabs, over Remote Desktop. Desktop screenshots taken before and after two runs showed the same window and tabs, with no new window. All 10 of its processes were still running afterwards. Nothing from the test was left running, its profile folder was deleted, and Defender reported nothing.

A work PC can still differ, with its policies, its security software and a signed-in work profile. So the "Try first" list still applies there.

**Fallbacks.** If Edge cannot be used, the portal page, which already runs in Edge, could draw diagrams with the same `mermaid.min.js` into the job's picture folder. The converter would then stop on any diagram with no picture there. The last resort is today's: the engineer draws the diagram with a Mermaid tool, such as the mermaid-guides tools or the Mermaid Live Editor, and adds a PNG picture.

**Smaller points**

- Mermaid's font inside a picture is part of the drawing, not template formatting, so it does not break "never invent formatting". Templates with `theme: base` use Trebuchet MS, which Windows has. Emoji use Segoe UI Emoji and may look different from GitHub's.
- A diagram inside a step is not indented under it, as for pictures today.

**Implementation choices for this version**

The converter runs the linter on extracted sources. It reports MUST findings and warns when project Python is absent. It omits SHOULD findings. No PNG folder is kept beside the output. Revisit Mermaid fonts after comparing the result in desktop Word.

### 14. Template supplements

**Built in this repository, for comparison, on 2026-12-13.** Check whether the development copy has anything like it before building it there. A group sometimes formats documents differently from the official template, or formats something the template does not cover, such as a horizontal line. That is too narrow a need to ask CM/DM, who own the official template, to change it for every group. A supplement is the group's own way of overriding the template's styles and adding new ones in the finished document, consistently across its documents, while the official template file stays untouched.

This is not inventing formatting. The rule against that exists to stop documents drifting from the template one engineer at a time. A supplement is defined once, in a file someone owns, and it is visible in every check.

**Decided** by the user on 2026-12-13

- **Supplements win.** A supplement can add styles the official template lacks, and override styles it defines. Where both define the same style or the same feature, the supplement's is used, even when a newer official template adds it later.
- **One supplement per template, provided by the user.** The person who sets up the template on their machine supplies it and is responsible for it. Nothing in this repository makes or approves one.
- **It sits beside the template,** in the template folder on the machine where the converter runs.
- **It is not tied to a template version.** It does not record which official template it was made for, and is used with whichever template is beside it.
- **The official template and its extracted JSON are never edited for it.** When a new official template is extracted, the supplement carries over unchanged.

**Default**

- **Two files**, beside `template.docx` and `template.json`:
  - `supplement.docx`: a Word file holding only the group's styles. The group designs them in Word, where they can see them.
  - `supplement.json`: which Markdown feature each style is for, in the same form as the template JSON, for example `"horizontalLine": "GroupDivider"`, with the style's ID. Any entry here replaces the template JSON's entry for that feature.

  Describing fonts and borders in JSON instead would be hard to write, could not be previewed, and would mean the script building formatting itself.
- **How the converter uses it.** It copies each named style definition from `supplement.docx` into the output's styles, replacing the template's definition of a style with the same ID. It also copies any style a supplement style is based on that the template lacks. Base supplement styles on the official template's styles, such as Normal, so they pick up its font and follow it when it changes.
- **What stops the conversion:** a style named in `supplement.json` that is missing from `supplement.docx`. The build added more; see below.
- **Visible everywhere.** An override is never silent. The check result and the portal name the supplement whenever it is used, for example "Operations Report, with supplement", and list each template style and feature it overrides. A supplement is found only beside the template JSON passed to the converter, never anywhere else.
- **Features it can add.** Only Markdown the converter already understands. A horizontal line is the first case: with a mapped style it converts; without one it stops with today's message.

**Built in this repository, for comparison.** `Read-Supplement` in `Convert-MarkdownToWord.ps1` runs straight after the template JSON is read, so `-Check` uses the supplement too. See `supplement-sample/README.md`, which also explains how a group makes one, and `tests/Supplement.Tests.ps1`.
- **Settings.** `supplement.json` has `styleFile` (default `supplement.docx`), `copyStyles`, the IDs of the styles to copy, and `styles`, the feature map. `copyStyles` is needed because a Word file always holds standard styles such as Normal, which must not replace the template's by accident.
- **Copying.** Each listed style replaces the template's style with the same ID, or is added. A style it is based on, followed by or linked to is copied too when the template lacks it. The styles go into the output's `styles.xml`; the template file is never changed.
- **The feature map.** Entries replace the template JSON's. Anything the converter formats can be mapped, plus `horizontalLine`. A mapped style must be in the template or in `copyStyles`.
- **First version's limits.** Only paragraph and character styles. A list style with numbering, a table style, or a style with a template style's name under another ID stops at once, with a message.
- **Problems** with a supplement are setup problems, like a broken template: they stop at once, with exit code 1 from `-Check`.
- **Visible.** `-Check` adds `"supplement": {"file", "overridesStyles", "addsStyles", "overridesFeatures", "addsFeatures"}` to its JSON, only when a supplement is used, so a check without one prints exactly what it did before. A conversion prints a line saying what the supplement changed. md-portal shows the same sentence when a check passes.
- **Leaving it out.** `-NoSupplement` ignores the supplement, for the official template's look. **Decided** by the user on 2026-12-13: md-portal shows a **Use supplement** tick box under each template that has one. **Default:** it starts ticked every time the page opens, so the group's look is the usual one, and clearing it is not remembered.
- **Horizontal lines.** With `horizontalLine` mapped, `---` after a blank line becomes an empty paragraph in that style, indented inside a list item like a note. `---` straight under text is still an underlined heading.
- **The sample**, in `supplement-sample/`, adds a Group Divider style for horizontal lines and overrides Note. `New-SupplementDocx.ps1` makes its Word file without Word.

## Errors

**Decided**

- Every kind of Markdown either converts correctly or stops with a clear message. See "Markdown coverage".
- Anything the converter cannot handle stops the conversion with the file and line number. It never passes through as literal text.
- A failed conversion leaves no partial output and does not touch an existing file.
- Replacing an existing output requires `-Force`. The existing file might be a signed copy.

Messages should say what is wrong and how to fix it, for example:

~~~text
install-server.md, line 42: No table, figure or heading is named 'required-port'. Did you mean 'required-ports'?
~~~

### Markdown coverage

**Decided.** `../testdocs/all-formatting.md` must convert, and `../testdocs/should-stop.md` must report every problem listed in `../testdocs/README.md`.

**Default.** This is how each kind of Markdown is treated, beyond what is described above. If the development copy already handles one differently, tell the user before changing it.

| Markdown | Treatment |
| --- | --- |
| `__bold__`, `_italic_`, `***both***`, `~~struck out~~` | Convert |
| Bullets with `*`, `+` or `-`, and numbers with `1.` or `1)` | Convert. The mark makes no difference in Word. |
| Bullets inside steps, steps inside bullets, and more than one paragraph in an item | Convert |
| Line breaks made with `\` or two spaces at the end of a line | Convert |
| `<https://example.com>`, bare web addresses, and links or images defined elsewhere in the file | Convert |
| `~~~` fences, double backticks and code indented by four spaces | Convert |
| Symbols written as `&copy;` or `\*` | Show the symbol |
| Headings 4 to 6 | Convert as far as the template goes, then stop |
| ```` ```mermaid ```` blocks | Draw as a numbered figure. See "Mermaid diagrams". |
| Horizontal lines, such as `---` | Stop, unless a template supplement maps a style for them. See "Ask the user". **Decided:** `---` straight under a line of text or a list item is reported as an underlined heading, on that line; after a blank line it is reported as a horizontal line, on its own line. Built: a template supplement that maps `horizontalLine` turns the second into a line in its style. See "Template supplements". |
| Footnotes, such as `[^1]` | Stop for now. See "Ask the user". |
| Underlined headings, images inside a sentence, HTML tags | Stop |

### When something has no match in the template

**Decided.** There are two different gaps, and each has its own fix:

| Gap | Example | Fix |
| --- | --- | --- |
| The converter does not support the Markdown | A kind of list it has never handled | Update the converter and its tests, including the files in `../testdocs/` |
| The template has no style for it | `Warning:` is supported, but the template has no warning style | Ask the group that owns the templates to add the style, then update the JSON |

- The message must say which gap it is, so the engineer knows it is not a mistake in their document. For example: "The template 'misc' has no style for warnings. Ask the template owners to add one."
- Never invent formatting in the script to cover a missing style. The document would no longer match the template, which is the problem this tool exists to solve.

**Default:** while waiting for a template update, the user may choose an existing style as a stand-in. Record it in the JSON, where it is easy to find and remove, and never choose one silently. For formatting the official template will never have, a template supplement is the lasting answer. See "Template supplements".

### Check mode

**Decided.** The Markdown is always checked in full before anything is converted. The md-portal web page shows the results.

- Conversion does the full check first. If there are problems, it lists them all and creates nothing.
- A check on its own, such as `-Check`, does the same without converting.
- Both use the same code, so a file that passes the check does not then fail for a Markdown problem.

**Default**

- Keep checking after the first problem where that is sensible. Avoid reporting knock-on problems caused by an earlier one.
- Offer a machine-readable result for the portal, such as JSON with `file`, `line` and `message` for each problem. Use a different exit code for "problems found" than for "the check itself failed".
- The finishing step should also be able to run by itself on an existing Word file, because the portal runs it as a separate step.

**Built in this repository, for comparison.** The converter here has `-Check`. It prints `{"problems": [{"file", "line", "message"}]}` and exits with 0, 2 for problems, or 1 when the check could not run. Document problems are collected with `Add-Problem` instead of thrown; setup problems, such as a broken template, still stop at once. A table whose header is wrong is reported once, not once per row. A conversion with problems lists them all and creates nothing. It checked 80,000 words in 0.3 seconds, against 2 seconds for a full conversion. See `tests/Check.Tests.ps1`. It also stops on underlined headings, horizontal lines, footnotes, HTML tags and unknown comments, in text, headings and table cells, instead of passing them through as text. Web and email addresses in angle brackets, and anything inside backticks, are not mistaken for HTML. See `../testdocs/README.md` for expected cases.

### Gaps seen in the older snapshot

Check whether the development copy still has these. Each one produced a wrong document with no error, or could:

- Links, including links defined at the end of the file, appeared as literal text. The definitions also appeared as a stray last paragraph. Fixed in this repository.
- `~~strikethrough~~` appeared as literal text. Fixed in this repository.
- `---` appeared as literal text. Frontmatter handling must not hide a stray `---` later in the file. The converter in this repository now stops on it.
- Nested bullets were flattened to one level. Fixed in this repository.
- An indented continuation line under a bullet became a separate paragraph. Fixed in this repository.
- `- [ ]` was treated as an ordinary bullet, with the brackets in its text. Fixed in this repository.
- Escapes such as `\*` were not recognized. The backslashes stayed, and the escaped asterisks still made italics. Fixed in this repository.
- Bold and italics written with underscores, `__bold__` and `_italic_`, appeared as literal text. Fixed in this repository.
- Entities such as `&amp;`, `&copy;` and `&deg;` appeared as typed instead of as the symbol. Fixed in this repository.
- A line break made with `\` or two spaces at the end of a line was lost, and the backslash appeared. Fixed in this repository.
- Code written with double backticks, such as ``` ``a ` b`` ```, came out wrong, with backticks left over. Fixed in this repository.
- Lone asterisks were read as italics: in `2 * 3 * 4` the asterisks disappeared and the 3 became italic. In standard Markdown an asterisk with a space on both sides is plain text. Fixed in this repository.

These were found by opening the output of `../testdocs/all-formatting.md` and `../testdocs/example.md` in Pages on a Mac, which draws the page much as Word does. Opening the output is worth doing after every change: the tests check the XML, and none of these produced an error.

## Out of scope

- **Merged table cells.** The user considers them a poor way to represent data. Repeat the value in each row or split the table. A form that needs merged cells belongs in the template.
- **Engineers controlling formatting from Markdown**, such as fonts, colors or spacing.
- **Word as an editable source.** Edits made in Word are lost at the next conversion, by design.

## Later

- Release command that freezes the revision history and refuses drafts
- Starter Markdown file for each template
- Converting one section for preview, with numbers from the full document
- Short template names, such as `-Template misc`, that resolve to a shared folder
- Sections shared by several documents
- Resolve imported Word comment quotes and context against changed Markdown (word-md already keeps Word replies and resolved status)
- Tracked changes from a reviewed Word file
- Import of existing Word documents. This may need to move up if the first real document is an existing long one, because otherwise someone has to convert it to Markdown by hand.
- Affected sections suggested from git history
- PDF export during the finishing step
- Images at web addresses, including SharePoint

## Build order

See the [project roadmap](../ROADMAP.md) for current priorities across md-word and md-portal. The sequence below describes the original implementation dependencies.

Start by comparing the development copy with this file. Show the user a short list of what is done, partly done, missing or different, and agree on the starting point. Then suggest this order:

1. Frontmatter, including the cover, header and footer values
2. Signature page and revision history
3. Page numbering for the opening pages and body
4. Appendices, with heading, caption and page numbers
5. Names and cross-references, including those in the revision history
6. Steps, commands, code, notes, checklists and nested lists
7. Split documents
8. Draft watermark
9. `-Finish`
10. Templates as posted. **Approved and built 2026-12-18, pending desktop Word.** Test with the made-up sample laid out like the posted templates.
11. Mermaid diagrams. **Built in this repository, for comparison.** Managed-PC validation is still pending.
12. Template supplements. **Built in this repository, for comparison.** Paragraph and character styles only, so far.

Build the check mode early, after item 1, and add each new feature's checks to it.

Try the appendix page numbers early. They depend most on how the template is built.

## Working on the code

- Build one feature at a time and keep existing documents converting correctly.
- **Test first.** Decided by the user on 2026-12-19: write the tests for a change, run them and see them fail for the expected reason, then write the code that makes them pass.
- Add tests for each feature, including the error cases. The snapshot uses Pester and PSScriptAnalyzer through `Invoke-Checks.ps1`. Use whatever the development copy has now.
- Tests can inspect the XML, but they cannot prove how Word displays it. After each feature, ask the user to open the result in desktop Word, update the fields and compare it with the template.
- On a Mac, `tools/pages-preview.sh` turns a converted file into page pictures through Pages. It is closer to Word than reading the XML, but not the same. See `tools/README.md`.
- `../testdocs/example.md` uses the formatting engineers need most, and `../testdocs/README.md` lists what the Word file should show. Use it as the main end-to-end test. The other files in `../testdocs/` cover every other variation, plus mistakes that must be reported. Parts will fail until their features exist, so use the list to track progress. Keep both up to date as features are added.
- Use made-up content in tests and samples.
- Record what was tested, and how, in `../test-matrix.md`.
- Every tool here is planned to run on one known Python, 3.12.16. See `../python-runtime.md`; build it only when the user asks.
- Keep the README in step with the syntax engineers use.
- Keep progress notes in a separate file, not here. New versions of this file will be pulled from the public repository, and local edits would conflict.

A feature is done when its tests pass, the document opens in Word without a repair message, the result matches the template, and no manual formatting is needed.

## Ask the user

**Ask these two before building the cover, headers, footers or page numbering.** The user planned to check them against the template at work, so prompt for them:

1. Besides the title, which values in the header and footer change between documents, and which are required? The user confirmed that the title comes from the frontmatter and that the header and footer can differ between documents. Find out whether that means a few values or the whole text.
2. Check the official template at work for footer totals and the numbering of future signature and revision pages. The contents start at i.

Ask the rest when they become relevant:

3. Which template styles should be used for command input, code, notes, cautions, warnings and checklists?
4. Which real document should be the first full test? A new, shorter one is easiest. An existing long one needs converting to Markdown first, which may move importing forward.
5. Do real documents use footnotes or horizontal lines? The user was not sure. Offer to search existing Markdown files for `[^` and for lines of only `---`, `***` or `___`, leaving out the frontmatter markers. For documents still in Word, look for footnotes there. If they are used, support them. Word has real footnotes. A horizontal line would get its look from a template supplement; see "Template supplements".
6. How do reviews come back today: comments, tracked changes or direct edits in Word? Does the team use git? The answers decide how useful the review features under "Later" would be.
7. How does the posted template mark the values that change between documents: Word fields, content controls, document properties, or placeholder text such as `<Document Title>`? Ask before building "Templates as posted". A copy of the posted template cannot come to this repository, so the answer has to be described.
8. Does each engineer add templates to md-portal, or does one person add them for everyone?
