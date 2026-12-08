# Markdown-to-Word pilot

Convert a Markdown document to an editable `.docx` using PowerShell 7 and an existing Word template. The output uses the template’s cover, headers, footers, and styles. The Table of Contents, List of Tables, and List of Figures appear in that order before the body. Images are embedded where they appear in the Markdown.

## Choose a bundle

| Bundle | Contents |
| --- | --- |
| [With Checks](Markdown-to-Word-Pilot-With-Checks.zip) | Converter, templates, sample files, 15 Pester tests, PSScriptAnalyzer settings, and a check runner |
| [Revised](Markdown-to-Word-Pilot-Revised.zip) | Bug-fixed converter with the same templates and samples |

Both bundles use the command below. Pester and PSScriptAnalyzer are only needed for the checks.

## Convert the sample

Extract the ZIP, open PowerShell in the extracted folder, and run the converter.

~~~powershell
pwsh -NoProfile -File ./Convert-MarkdownToWord.ps1 -Markdown ./sample.md -TemplateConfig ./templates/report.json -Output ./test-report.docx
~~~

| Design | Template configuration |
| --- | --- |
| Operations Report | `templates/report.json` |
| Procedure Guide | `templates/guide.json` |
| Technical Memo | `templates/memo.json` |

Use a different output name for each conversion, or use `-Force` to replace an existing output. Omit `-Output` to write a `.docx` with the Markdown file’s base name. The `examples/` folder contains three finished examples.

For your own Markdown, provide a matching metadata file such as `procedure.metadata.json` alongside `procedure.md`. Use `-Metadata` to select a different file. Store the release as a string so Word displays the supplied form, such as `1.0`.

~~~json
{
  "title": "Service Request Intake",
  "release": "1.0",
  "marking": "Internal Use Only"
}
~~~

## Write Markdown for the pilot

- Use `#` through `###` for headings. The pilot also handles paragraphs, simple bullets, bold, italic, and inline code.
- Add a `Table: Caption text` line immediately after each pipe table. The delimiter row controls column alignment.
- Put each PNG image on its own line, such as `![Alt text](assets/request-handoff.png)`. Add an optional `Figure: Caption text` line immediately after it. The converter uses the alt text if you omit the caption. For an image with empty alt text, supply a caption. PNG paths are relative to the Markdown file. Inline PNG data URIs also work.
- Put `<!-- pagebreak -->` on its own line to start a new page.

## Use an office template

Copy a supplied template or prepare a working copy of an approved `.docx`. Tag the title, release, and marking content controls. Add separate bookmark paragraphs for the three lists and the Markdown body. The supplied configurations use `ContentsStart`, `TablesStart`, `FiguresStart`, and `BodyStart`. Keep each bookmark in a dedicated paragraph because the converter replaces that paragraph.

Point the template JSON at the `.docx` and set the style IDs from `word/styles.xml`. Open each generated document in desktop Word and use **Update Field** on all three lists to refresh the page numbers. Select **Update entire table** when prompted.

## Run the checks

In the With Checks bundle, run the quality checks from the extracted folder.

~~~powershell
pwsh -NoProfile -File ./Invoke-Checks.ps1
~~~

The runner requires Pester 5.7.1 or later and PSScriptAnalyzer 1.25.0 or later. If needed, install them from PowerShell.

~~~powershell
Install-Module -Name Pester -MinimumVersion 5.7.1 -Scope CurrentUser
Install-Module -Name PSScriptAnalyzer -MinimumVersion 1.25.0 -Scope CurrentUser
~~~

The runner exits with an error when a test fails or the analyzer reports a finding. All 15 tests passed with PowerShell 7.4, and PSScriptAnalyzer reported zero findings. The automated checks inspect the generated Word files. Field refresh and final pagination still need verification in desktop Word.
