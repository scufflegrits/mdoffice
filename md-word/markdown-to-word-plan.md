# Markdown-to-Word plan

Status: agreed direction from a planning discussion on 2026-12-12. Nothing here has been built as a result of this plan yet. Items marked **Proposed** were suggested but not explicitly confirmed. The plan was written against commit `be18cdc`, so newer work on another machine may already cover some of it.

## Goal

Engineers write documents in Markdown and never format them in Word. A converter produces a Word document that matches the current template. When the template changes, the document is regenerated instead of being reformatted by hand.

Markdown is the master copy. Word is output.

## Roles

| Role | When | Task |
| --- | --- | --- |
| Template maintainer | A new template is posted | Run the extractor, confirm its choices, publish the result |
| Engineer | Every document | Write Markdown, fill in the frontmatter, run the converter |

## The extractor

Word template in, JSON out. It should work on the template as posted, without bookmarks or tags being added first.

It identifies:

- Styles for headings, body text, bullets, numbered steps, tables, captions, command input, code, notes, cautions, warnings and checklists
- How the template builds its TOC, List of Tables and List of Figures, so the converter follows the same rules
- Fill-in fields on the cover and in headers and footers
- Where the body begins and ends, and which boilerplate stays
- Page layout, sections and page numbering

When a choice is ambiguous, it makes a best guess and asks the maintainer to confirm. It reports anything the template lacks, such as a style for warnings, so the maintainer can pick a substitute. It warns when the template breaks the document structure below.

**Proposed:** the JSON is a map of the template, not a full copy of it. It travels with the template `.docx`, and the converter copies the cover, headers and footers from that file so they stay exact.

## How it runs

| Step | What happens | Needs Word |
| --- | --- | --- |
| Extract | Template in, JSON out | No |
| Convert | Markdown, JSON and template in, `.docx` out | No |
| Finish | Word updates the TOC, lists, cross-references and page numbers, then saves | Yes |

The extractor and converter read and write the `.docx` XML directly. They do not build the document through Word, which is slower and may apply its own formatting.

### The finishing step

Today this is manual: open the file, press Ctrl+A then F9, and save. A `-Finish` option on the converter will do it through Word's COM automation:

1. Open the converted file in Word with alerts turned off.
2. Update all fields, including those in headers and footers, then the TOC, List of Tables and List of Figures.
3. Search the result for field errors, such as "Error! Reference source not found", and report any.
4. Save, close the document and quit Word, even if a step fails.

If Word is missing or COM is blocked, the converter still produces the file and prints the manual instructions. PDF export could be added here later.

## Document structure

| Part | Header and footer | Page numbers | Filled from |
| --- | --- | --- | --- |
| Cover | None | i, not shown | Frontmatter |
| Signatures | Yes | ii | Frontmatter |
| Revision history | Yes | iii | Frontmatter |
| TOC | Yes | Continues in roman numerals | Generated |
| List of Tables | Yes | Continues | Generated |
| List of Figures | Yes | Continues | Generated |
| Body | Yes | Restarts at 1 | Markdown |
| Appendix A, B... | Yes | Restarts at A-1, B-1... | Markdown |

If an early part runs to several pages, the later roman numerals move along.

**Proposed:**

- The TOC and each list start on a new page.
- An empty list and its heading are left out.
- Landscape pages continue the surrounding page numbering.

## Numbering

| Element | Body | Appendix A |
| --- | --- | --- |
| `#` heading | 1 | Appendix A |
| `##` heading | 1.1 | A.1 |
| `###` heading | 1.1.1 | A.1.1 |
| Table | Table 1 | Table A-1 |
| Figure | Figure 1 | Figure A-1 |

- Engineers never type numbers or appendix letters.
- **Proposed:** support as many heading levels as the template defines, and stop with an error on anything deeper.
- **Proposed:** flag headings with typed numbers, such as `## 3.2 Install Server`.
- **Proposed:** appendix tables and figures appear in the main lists, after the body entries.

## Frontmatter

YAML at the top of the Markdown file replaces the current `.metadata.json` file.

~~~yaml
---
template: misc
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
    affected: ["@install-server", "@error-codes"]
    change: Updated install steps and added error codes
    author: Engineer Name
---
~~~

Rules:

- Each value is entered once and filled in everywhere it appears.
- Engineers supply values. The template supplies layout, fixed wording and page numbers.
- The template defines which fields exist and which are required. Missing or unknown fields stop the conversion.
- The last revision entry supplies the current revision and date.
- `@names` must be quoted, because `@` cannot start a plain YAML value.

### Signatures

The signature page has a fixed place after the cover. The converter repeats the template's signature line for each person listed. Signature and date lines are left blank for signing.

### Revision history

The columns are revision, date, pages affected, change and author. Section numbers are acceptable under "pages affected". Use `All` for a new document or a major restructure. Names resolve to section numbers, such as "Section 3.2, Appendix B".

Older entries must keep the section numbers from their own release. Until the release command exists, engineers replace the names with plain text when they release.

### Draft watermark

`status: draft` adds a very faint "DRAFT" at 45 degrees, behind the text, on every page including the cover and signature page. A `-Draft` argument can add the watermark but never remove it.

## Markdown

| Content | Syntax |
| --- | --- |
| Table caption | `Table: Required ports {#required-ports}` directly below the table |
| Figure caption | `Figure: Configuration screen {#config-screen}` directly below the image |
| Named heading | `## Install the server {#install-server}` |
| Cross-reference | `[@required-ports]`, shown as "Table 12", "Figure 3", "Section 3.2" or "Appendix A" |
| Appendix in a single file | `# Appendix: Port List {#port-list}` |
| Command input | `> systemctl stop example` |
| Output or file contents | Fenced code block |
| Notes | `Note:`, `Caution:` or `Warning:` at the start of a line |
| Checklist | `- [ ] Backup completed` |
| Steps | `1.` with indented sub-steps |

- Each `>` line stays a separate line. Text after `> ` is kept exactly, including `*`, `_` and straight quotes. This differs from standard Markdown, which treats `>` as a quotation and joins the lines.
- Step numbering continues past commands, figures and notes within a procedure, and restarts for each new procedure.
- Cross-references are live Word fields. Unknown and duplicate names stop the conversion.
- Merged table cells are not supported. Repeat the value or split the table. Forms that need them belong in the template.
- Anything the converter cannot handle stops with the file and line number. It never passes through as literal text.

### Split documents

The main file uses the same frontmatter and adds the order of the parts:

~~~yaml
sections:
  - introduction.md
  - install-server.md
appendices:
  - port-list.md
  - error-codes.md
~~~

**Proposed:** one section can be converted alone for preview, with numbers taken from the full document. Image paths are relative to the file that contains them.

## Versions

### Version 1: one real document, start to finish

Suggested build order:

1. Move the templates, samples and tests out of the ZIP files and into the repository.
2. Extractor working on an unmodified template.
3. Frontmatter, cover, headers, footers, signatures and revision history.
4. Page numbering for the front matter, body and appendices.
5. Heading, table and figure numbering, then cross-references.
6. Steps, commands, code, notes and checklists.
7. Split documents.
8. Draft watermark.
9. `-Finish` option, with the manual step as the fallback.

Clear errors and tests belong in every step. After each step, open the result in desktop Word, update the fields and compare it with the template.

Version 1 is done when one real document converts with no manual formatting in Word and matches the current template.

### Version 2: easier for a team

- Starter Markdown file for each template
- Report of what changed between template versions
- Release command that freezes the revision history and refuses drafts
- Shared sections used by several documents
- Short template names that resolve to a shared folder

### Later

- List comments and tracked changes from a reviewed Word file beside the matching Markdown lines
- Import existing Word documents
- Suggest affected sections from git history

## Technical notes to test early

- **Appendix page numbers.** A typed "A-" in the footer would not reach the TOC. Word can take the prefix from a numbered heading style, which should make both show A-1. Confirm this with the real appendix heading style.
- **Lists of tables and figures.** Word can build these from caption numbering or from a style. Follow whichever the template uses, and confirm that appendix entries appear.
- **Watermark.** Word stores watermarks in headers. Every section needs one, including first-page and even-page headers where used. The cover needs a header that holds only the watermark.
- **YAML in PowerShell.** PowerShell has no built-in YAML reader. Choose between a module and a small reader for the limited format above.

- **Word automation at work.** Run this in PowerShell on a work machine. A version number, such as 16.0, means PowerShell can start Word. Opening, updating and saving a converted file still needs its own test.

  ~~~powershell
  $w = New-Object -ComObject Word.Application; $w.Version; $w.Quit()
  ~~~

## Open questions

1. Which document goes first? An existing 80,000-word document may move importing forward. A new, shorter one avoids that.
2. Which cover, header and footer fields does the real template need?
3. Is the date on the cover always the revision date?
4. Does the footer show a total, as in "Page X of Y"? If so, what does it count?
5. Can extra PowerShell modules be installed on work machines?
6. Can PowerShell start Word through COM on work machines?
7. How do reviews come back today, and does the team use git?
