# Tools

Helpers for developing the Word-to-Markdown converter. Engineers converting documents do not need them. Run them from the repository root in PowerShell 7.

## Run the tests, before and after a change

```powershell
./word-md/tools/Invoke-WordMdTests.ps1
./word-md/tools/Invoke-WordMdTests.ps1 -Before HEAD~1
./word-md/tools/Invoke-WordMdTests.ps1 -Before main -Path ./word-md/tests/Captions.Tests.ps1
```

Prints one line per test and a total. A test reported as inconclusive is neither passed nor failed: the round trip of `formatting.md` reports this way while known gaps block it. `-Before <git revision>` runs the same tests against the converter as it was at that revision. Use it to show that a new test fails without the fix. `-Converter <file>` runs them against any other copy. A test file that fails while Pester is still finding its tests runs none of them, so the runner reports that file separately.

## See what a Word file contains

```powershell
./word-md/tools/Show-DocxParagraphs.ps1 ./operations.docx
./word-md/tools/Show-DocxParagraphs.ps1 ./operations.docx -All
```

Lists each body paragraph, including table cells, with its style, list numbering, field codes, bookmarks and internal links. The listing starts at the first heading. `-All` includes the cover and contents. The markers are explained at the top of the script. Use it to see how md-word wrote something before changing how word-md reads it.

## Check a round trip

```powershell
./word-md/tools/Test-RoundTrip.ps1 -OutputFolder ~/Desktop/round-trip
./word-md/tools/Test-RoundTrip.ps1 -OutputFolder ./rt -Template technical-memo -Example operations
```

For each `testdocs` example, md-word makes a Word file, word-md converts it back with `-ExtractImages`, and md-word `-Check` validates the result. The frontmatter, headings, captions and `[@name]` references must match the original. word-md also writes a `.review.yaml` sidecar; this helper does not compare its comment records. Prints PASS or FAIL per example with any word-md warnings, and keeps every file in the output folder.

- It needs md-word's dependencies, including the `powershell-yaml` module.
- It leaves out `mermaid.md`, which needs a browser.
- It is a quick manual check that keeps its files for inspection. The full round-trip tests are in `tests/RoundTrip.Tests.ps1`; see the [word-md guide](../README.md#tests-and-round-trips).
