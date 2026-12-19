# Word to Markdown

Convert a `.docx` into Markdown without installing or automating Word. The converter writes the Markdown beside the Word file by default and also writes a companion `.review.yaml` sidecar. Images can be extracted with `-ExtractImages`.

## Convert a document

Run from the repository root:

~~~powershell
pwsh -NoProfile -File ./word-md/Convert-WordDocumentToMarkdown.ps1 `
  ./report.docx `
  ./report.md `
  -ExtractImages
~~~

The default output is `report.md`; its sidecar is `report.review.yaml`. When setting a different Markdown path, the sidecar uses that output's base name. Use `-ReviewFile` to choose another sidecar path, and `-Force` to replace existing outputs. The converter writes an empty sidecar when the DOCX has no comments, so the Markdown-to-Word converter can read the pair without a missing-sidecar prompt.

The Markdown body does not contain comment text. Review comments are kept in the YAML sidecar with Word's comment ID, author, initials, date, comment text, and an anchor. The anchor stores the selected plain text (`quote`) and up to 40 characters on each side (`prefix` and `suffix`), plus the Markdown filename. This gives a reviewer enough context to find the selection after conversion, including when Word's selection crosses a paragraph boundary.

~~~yaml
version: 1
exclusions: []
comments:
  - id: "0"
    author: "Morgan Lee"
    initials: "ML"
    date: "2026-12-16T15:30:00Z"
    text: "Move this after the intake section."
    anchor:
      file: "report.md"
      quote: "this section"
      prefix: "Read "
      suffix: " carefully."
~~~

The sidecar can also contain `exclusions` entries for spans to omit when converting Markdown to Word. Word comment records and exclusion directives have separate purposes: comment records preserve imported review notes; exclusions identify Markdown lines to leave out of the DOCX. md-word accepts both in the same file.

If Word has a comment without a complete range in the document body, the converter still preserves its author and text, sets `anchor: null`, and adds `unmappedReason`. A complete selection that is missing from the generated Markdown, has mismatched context, or remains ambiguous is also retained with its quote and context plus `unmappedReason`. Each such case produces a warning so the comment is not silently attached to the wrong passage. Comments attached only to a point or to content outside the document body have no anchor.

The converter does not insert comments into Markdown, create Word comment bubbles, or resolve/reject comments. It preserves the Word comment text and stored author/initials/date.

**Replies and resolved comments.** A reply is written under the comment it answers, in a `replies` list with its own `id`, `author`, `initials`, `date` and `text`. It has no anchor of its own, because it belongs to the passage of the comment it answers. Word nests replies one level deep, so a reply to a reply joins the same list. A comment marked done in Word gets `resolved: true`; open comments have no `resolved` field. If a reply's parent cannot be found, the reply is kept as a comment of its own, with a warning. A document from an editor that does not store reply information (Word's `commentsExtended` part) gives one record per comment, as before. Deleted comments and tracked changes are not read.

~~~yaml
comments:
  - id: "0"
    author: "Morgan Lee"
    initials: "M"
    date: "2026-12-16T10:00:00Z"
    text: "Which agent version?"
    anchor:
      file: "report.md"
      quote: "Install the agent"
      prefix: ""
      suffix: " on every server."
    replies:
      - id: "1"
        author: "Sam Ortiz"
        initials: "S"
        date: "2026-12-16T11:00:00Z"
        text: "Version 4.2."
  - id: "3"
    author: "Sam Ortiz"
    initials: "S"
    date: "2026-12-16T13:00:00Z"
    text: "Say how."
    anchor:
      file: "report.md"
      quote: "restart it"
      prefix: "Install the agent on every server.\nThen "
      suffix: "."
    resolved: true
~~~

## Documents made with a posted template

When md-word made the document from a [posted template](../md-word/README.md#use-a-posted-template), word-md reads it back for that template. The frontmatter comes from the values on the cover and in the headers and footers, and `revisions` from the revision record table; the revision and release date are left out, because md-word takes them from the last revision. The cover, contents and lists are left out. Each appendix title, "Appendix A – Port List", becomes `# Appendix: Port List`, with the appendix's chapters at `##`. Chapter-numbered captions such as `Table 2‑1  Pump ratings` become `Table: Pump ratings`.

A document typed into a posted template by hand has no tagged values. Name the template it was made from with `-TemplateConfig`, the prepared template's `template.json`:

~~~powershell
pwsh ./Convert-WordDocumentToMarkdown.ps1 report.docx -TemplateConfig ../md-portal/templates/cdrl/template.json
~~~

word-md then reads each value where the prepared template has its field, such as the text after "Point of contact:" or the cell under "DOCUMENT NUMBER:", and writes the frontmatter in the template's order. A value still showing its placeholder, such as `MM/DD/YYYY`, was never filled in and is left out, as is the template's sample revision row. Appendix heading levels come from the template's appendix styles. word-md warns about cover text the template does not have, which md-word would not write, and about paragraphs still mostly highlighted, as the template's guidance is, even when a bold note at the end is not; both are kept in view rather than lost. A table without a caption stays uncaptioned, so md-word's check asks for one unless the template leaves tables under that heading uncaptioned. In md-portal, choose the template under **Made from template**.

## Split into one file per section

Add `-Split` to write md-word's [split form](../md-word/docs/split-documents.md) instead of one long file:

~~~powershell
pwsh -NoProfile -File ./word-md/Convert-WordDocumentToMarkdown.ps1 ./report.docx -ExtractImages -Split
~~~

- `report.md` keeps the frontmatter and lists the parts under `sections:` and `appendices:`. It has no text of its own.
- Each top-level `#` heading starts a part in `report_parts`, in order: `01-introduction.md`, `02-install-the-server.md`, then `appendix-01-port-list.md` and so on, named from the heading. Use `-PartsDirectory` for another folder inside the Markdown file's folder.
- Text before the first heading goes into the first section.
- Appendix parts begin with a plain `# Port List`. Their place in `appendices:` makes them appendices, so the `Appendix:` prefix is left out.
- A heading inside a code block or a landscape section does not start a part, because md-word does not let a landscape section run into the next file.
- Picture links in the parts start from the parts folder: `../report_media/image-001.png`.
- Each comment's anchor in the review sidecar names the part that holds its text, such as `report_parts/02-install-the-server.md`. A comment whose text no single part holds keeps `report.md`, is marked for manual repair, and gives a warning.
- A document with no top-level heading is saved as one file, with a warning.

md-word converts the result into the same document as the single file. The round-trip tests check this for the split, operations, technical-report and appendices test documents.

## Cross-references

A Word cross-reference to a heading or caption comes back as md-word's `[@name]`, so the reference stays live when the Markdown is converted to Word again. The name is made the way md-word makes it, from the heading or caption text: lower case, punctuation removed, spaces as hyphens, with any typed section number, `Appendix A:` label or `Table 1.` label left out. "3.2 Install the server" becomes `[@install-the-server]`.

- **What is read.** `REF` fields, in either of Word's field forms, and links to a bookmark inside the document. Page numbers (`PAGEREF`), caption numbers (`SEQ`, `STYLEREF`) and the contents and exhibit lists are not references and keep their text.
- **The word "Section".** md-word writes "Section " in front of a reference to an appendix subsection, a heading with a typed number or a numbered heading. word-md takes that word out before such a reference, so "See Section 3.2." becomes `See [@install-the-server].` and converts back with one "Section".
- **Links.** A link becomes `[@name]` only when its words are what md-word would show, such as "Table 1" or the heading's text. Other wording is kept as plain text. Links to web and email addresses stay links. No `#fragment` links are written, because md-word rejects them.
- **Kept as text, with a warning.** A reference that cannot be written as `[@name]` keeps the text Word showed. The warning gives the paragraph, the target and what to do. This covers a missing bookmark, a bookmark on ordinary text, a name two headings or captions share, a heading with no letters or digits, a figure whose picture could not be kept, references inside headings and captions (md-word does not allow them there), the `REF` switches `\p`, `\f` and `\d`, broken fields and links to Word's own contents bookmarks.
- **Literal text.** Text in the document that merely looks like `[@name]` is escaped as `\[@name\]`, so md-word reads it as text.
- **Comments.** Comment anchors are matched as Word showed each reference, so a comment on "see Section 3.2" still maps after the reference becomes `[@name]`.

## Tests and round trips

Run the tests from the repository root:

~~~powershell
./word-md/tools/Invoke-WordMdTests.ps1
~~~

`tests/RoundTrip.Tests.ps1` runs full round trips: md-word makes DOCX A from a `testdocs` example, word-md converts it back, md-word checks that Markdown and makes DOCX B, and word-md converts B back again. A supported example must pass the check without warnings, keep its frontmatter, headings, captions and `[@name]` references, give A and B the same structure, pictures and reference destinations, and come back identical the second time. The tests cover all three templates, swapped appendices, contents depth 7, `-Draft`, the split document, and `mermaid.md` when a browser is found (`MDWORD_BROWSER`, or Brave or Chrome on a Mac). They need md-word's `powershell-yaml` module and take about half a minute. `formatting.md` must round-trip exactly in all three templates, and focused tests check that its code, commands, line breaks, lists, checklists, table alignment and landscape pages come back as written. `tests/Formatting.Tests.ps1` covers each of these one at a time, with small Word documents and with md-word.

For a manual Markdown-to-Word-to-Markdown check, see [the round-trip helper](tools/README.md#check-a-round-trip). For the reverse Markdown-to-Word direction and its exclusion sidecar format, see the [md-word guide](../md-word/README.md#check-a-document).

## Formatting

word-md writes what md-word reads, so a document md-word made converts back to the same Markdown structure:

| In Word | In the Markdown |
| --- | --- |
| A line break in a paragraph, list item or quote | A backslash at the end of the line. A line after it that would start a list, quote or heading is escaped |
| A line break in a heading, caption or table cell, or several paragraphs in one cell | A space, with a warning, because md-word cannot hold a break there |
| md-word's code block, or consecutive one-line code paragraphs | A fenced block with the text exactly as stored, inside a fence longer than any backticks in it |
| Command lines (Word's `macro` style) | `>` lines, exactly as stored, with `>` alone for an empty line |
| Text in a code font, such as Consolas | Inline code. Neighbouring runs with the same formatting are joined first |
| Struck-out text | `~~text~~` |
| Nested lists | Indented items. Depth comes from md-word's list styles (List Bullet 2, List Number 3), or from the list level in other documents |
| A list that starts at 4 | `4.`, with the following items counted on |
| List Continue paragraphs, and commands, code, notes and checklists md-word indented | Indented under the item they belong to. A table or picture stays inside a list when the same list carries on after it |
| Checklist items | `- [ ]` and `- [x]` |
| Table columns aligned the same way in every row | `:---`, `:---:` or `---:` |
| A table header that is bold throughout | Plain header text, because md-word bolds header cells itself |
| A landscape section | `<!-- landscape-begin -->` and `<!-- landscape-end -->` around it |

A numbered list directly after another numbered list gets a warning: md-word numbers the two as one list, so put a line of text between them if the second should start again at 1.

### What does not come back

These are written differently from the original Markdown, but convert to the same Word document:

- Bullet characters (`*`, `+`) and `1)` markers come back as `-` and `1.`; `[X]` comes back as `[x]`.
- A fenced block's language (` ```json `) is not stored in Word.
- Picture paths point at the extracted pictures, link-reference definitions become inline links, and picture titles are dropped.
- A picture md-word captioned from its alt text gets an explicit `Figure:` line.
- Lines md-word joined into one paragraph (a note that ran over two lines) come back as one line.
- `<!-- word-exclude -->` blocks are not in the Word document, and a `<!-- pagebreak -->` straight after a landscape section is dropped by md-word, because the section break already starts a new page.
- Mermaid diagrams come back as their pictures with captions, not as diagram code.
