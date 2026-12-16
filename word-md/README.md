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

## Tests and round trips

Run the tests from the repository root:

~~~powershell
./word-md/tools/Invoke-WordMdTests.ps1
~~~

For a manual Markdown-to-Word-to-Markdown check, see [the round-trip helper](tools/README.md#check-a-round-trip). For the reverse Markdown-to-Word direction and its exclusion sidecar format, see the [md-word guide](../md-word/README.md#check-a-document).
