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

The converter does not insert comments into Markdown, create Word comment bubbles, or resolve/reject comments. It preserves the Word comment text and stored author/initials/date. Word replies may be retained as separate comment records, but parent/reply relationships and resolved status are not currently recorded.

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

`tests/RoundTrip.Tests.ps1` runs full round trips: md-word makes DOCX A from a `testdocs` example, word-md converts it back, md-word checks that Markdown and makes DOCX B, and word-md converts B back again. A supported example must pass the check without warnings, keep its frontmatter, headings, captions and `[@name]` references, give A and B the same structure, pictures and reference destinations, and come back identical the second time. The tests cover all three templates, swapped appendices, contents depth 7, `-Draft`, the split document, and `mermaid.md` when a browser is found (`MDWORD_BROWSER`, or Brave or Chrome on a Mac). They need md-word's `powershell-yaml` module and take about half a minute. `formatting.md` is reported as inconclusive, not passed, because of the first two gaps below.

For a manual Markdown-to-Word-to-Markdown check, see [the round-trip helper](tools/README.md#check-a-round-trip). For the reverse Markdown-to-Word direction and its exclusion sidecar format, see the [md-word guide](../md-word/README.md#check-a-document).

## Known gaps

Found by the round-trip tests on 16 December 2026. The first two make md-word `-Check` reject the result; the rest pass the check but lose formatting or meaning.

| Gap | Example in `testdocs` | What comes back |
| --- | --- | --- |
| Line breaks | `formatting.md`, Line breaks | `<br>`, which md-word rejects as HTML |
| Fenced and indented code blocks | `formatting.md`, Code blocks; `technical-report.md` | The code as an ordinary paragraph, escaped, with lines joined by `<br>` |
| Command input (`>` lines) | `formatting.md`, Commands | Ordinary paragraphs |
| Inline code | `` `owner` `` in `technical-report.md` | Plain text. md-word sets a code font rather than a character style, which word-md does not recognise |
| Strikethrough | `~~old~~` in `formatting.md` | Plain text |
| Nested lists and list paragraphs | Bullets under a step in `technical-report.md` | One flat level; the step's extra paragraphs lose their indent and a list that started at 4 starts at 1 |
| Checklists | `- [x]` items | `☒` and a tab at the start of an ordinary paragraph |
| Table alignment | `:---:` and `---:` columns | Default alignment. Header cells also come back bold, which md-word accepts |
| Landscape pages | `<!-- landscape-begin -->` | The pages' content without the markers, so it converts back in portrait |

