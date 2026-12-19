<#
Documents md-word makes from a posted template, read back: the made-up sample in md-word/posted-sample is
prepared with md-word's Initialize-PostedTemplate.ps1, a document is converted with it, and word-md turns the
result back into Markdown that md-word converts to the same document. Needs md-word's powershell-yaml module.
#>
BeforeDiscovery {
    $script:HasYaml = [bool](Get-Module -ListAvailable powershell-yaml)
}

Describe 'A document made with a posted template' -Skip:(!$HasYaml) {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'TestDocx.ps1')
        $mdWord = Join-Path $RepoRoot 'md-word'
        $prepared = Join-Path $TestDrive 'prepared'
        & pwsh -NoProfile -File (Join-Path $mdWord 'Initialize-PostedTemplate.ps1') -Template (Join-Path $mdWord 'posted-sample/posted-template.docx') -OutputFolder $prepared | Out-Null
        $script:Config = Join-Path $prepared 'template.json'

        function script:ConvertTo-Word([string] $Markdown, [string] $Docx) {
            $output = & pwsh -NoProfile -File (Join-Path $mdWord 'Convert-MarkdownToWord.ps1') -Markdown $Markdown -TemplateConfig $Config -NoReviewFile -Output $Docx -Force 2>&1
            if ($LASTEXITCODE) { throw ($output | Out-String) }
        }

        $source = Join-Path $TestDrive 'source.md'
        [IO.File]::WriteAllText($source, @'
---
title: Pump Station
document_number: EX-1004
copyright_year: '2026'
revisions:
  - revision: '000'
    date: 03/02/2026
    change: First
  - revision: '001'
    date: 12/18/2026
    authorization: CCB-12
    change: It's second
---

# Introduction

See [@pump-ratings] and [@port-list].

| Pump | Rating |
| --- | --- |
| P-101 | 40 kW |
Table: Pump ratings

# Supplementary Information

## Abbreviations and Acronyms

| Abbreviation | Meaning |
| --- | --- |
| kW | Kilowatt |

## Revision Record

The changes in each release.

# Appendix: Port List

## Ports

| Port | Use |
| --- | --- |
| 443 | Web |
Table: Ports in use

### Notes

Text.
'@, [Text.UTF8Encoding]::new($false))
        $script:First = Join-Path $TestDrive 'first.docx'
        ConvertTo-Word $source $First
        $script:Result = Invoke-TestConversion -Docx $First -OutputPath (Join-Path $TestDrive 'first.md')
    }

    It 'reads the values from the cover, header and footer, and the revisions from the record table' {
        $Result.Warnings | Should -HaveCount 0
        $Result.Markdown | Should -Match "(?s)^---\ntitle: 'Pump Station'\ndocument_number: 'EX-1004'\ncopyright_year: '2026'\nrevisions:\n  - revision: '000'\n    date: '03/02/2026'\n    change: 'First'\n  - revision: '001'\n    date: '12/18/2026'\n    authorization: 'CCB-12'\n    change: 'It''s second'\n---\n"
        $Result.Markdown | Should -Not -Match 'release_date|revision: .Rev'
    }

    It 'leaves out the cover, contents and lists, and the revision record table' {
        $Result.Markdown | Should -Not -Match 'Table of Contents|List of Tables|DOCUMENT NUMBER|Release Date'
        $Result.Markdown | Should -Match '(?s)## Revision Record\n\nThe changes in each release\.\n\n# Appendix: Port List'
    }

    It 'writes chapter-numbered captions and references to them' {
        $Result.Markdown | Should -Match '(?s)\| P-101 \| 40 kW \|\nTable: Pump ratings\n'
        $Result.Markdown | Should -Match '\nTable: Ports in use\n'
        $Result.Markdown | Should -Match 'See \[@pump-ratings\] and \[@port-list\]\.'
    }

    It 'writes a table the template leaves uncaptioned without a caption' {
        $Result.Markdown | Should -Match '(?s)## Abbreviations and Acronyms\n\n\| Abbreviation \| Meaning \|\n\| --- \| --- \|\n\| kW \| Kilowatt \|\n\n## Revision Record'
    }

    It 'writes the appendix title as # Appendix: and its chapters one level down' {
        $Result.Markdown | Should -Match '(?s)\n# Appendix: Port List\n\n## Ports\n.*\n### Notes\n'
    }

    It 'converts back to the same Markdown' {
        $second = Join-Path $TestDrive 'second.docx'
        ConvertTo-Word $Result.Path $second
        (Invoke-TestConversion -Docx $second -OutputPath (Join-Path $TestDrive 'second.md')).Markdown | Should -BeExactly $Result.Markdown
    }
}

Describe 'A document typed into a posted template by hand' -Skip:(!$HasYaml) {
    BeforeAll {
        . (Join-Path $PSScriptRoot 'TestDocx.ps1')
        $mdWord = Join-Path $RepoRoot 'md-word'
        $prepared = Join-Path $TestDrive 'prepared'
        & pwsh -NoProfile -File (Join-Path $mdWord 'Initialize-PostedTemplate.ps1') -Template (Join-Path $mdWord 'posted-sample/posted-template.docx') -OutputFolder $prepared | Out-Null
        $script:Config = Join-Path $prepared 'template.json'
        # As an engineer would: values typed over the placeholders of the template as posted, with no tags.
        $script:Hand = Join-Path $TestDrive 'hand.docx'
        Copy-Item (Join-Path $mdWord 'posted-sample/posted-template.docx') $Hand
        Update-TestDocxPart $Hand 'word/document.xml' ([ordered]@{
            '[TITLE]' = 'Pump Station Upgrade'; 'EX-1XXXXX' = 'EX-1004'; 'Rev ###' = 'Rev 001'; 'MM/DD/YYYY' = '12/18/2026'
            'R###' = 'R017'; 'Marking Category(ies): ????' = 'Marking Category(ies): General'
            'Choose the distribution statement for this document and paste it here.' = 'Distribution is limited to the project team.'
            'First Last, XXX-XXX-XXXX' = 'Sam Example, 555-0100'; '>000<' = '>001<'; '>N/A<' = '>CCB-12<'
        })
        Update-TestDocxPart $Hand 'word/header1.xml' @{ '[Identifier], Rev ###' = 'EX-1004, Rev 001'; 'MM/DD/YYYY' = '12/18/2026' }
        Update-TestDocxPart $Hand 'word/footer1.xml' @{ 'CAGE Code XXXXX' = 'CAGE Code 0EX00'; 'YYYY' = '2026' }
        $script:Result = Invoke-TestConversion -Docx $Hand -OutputPath (Join-Path $TestDrive 'hand.md') -TemplateConfig $Config
    }

    It 'reads the typed values at the template''s places, in its order, and leaves out one never filled in' {
        $Result.Markdown | Should -Match "(?s)^---\ntitle: 'Pump Station Upgrade'\ndocument_number: 'EX-1004'\nreport: 'R017'\nmarking_category: 'General'\npoint_of_contact: 'Sam Example, 555-0100'\ncage_code: '0EX00'\ncopyright_year: '2026'\nrevisions:\n  - revision: '001'\n    date: '12/18/2026'\n    authorization: 'CCB-12'\n---\n"
    }

    It 'warns about cover text the template does not have' {
        $Result.Warnings -match "the cover has text the template does not: 'Distribution is limited to the project team.'" | Should -HaveCount 1
    }

    It 'warns about highlighted paragraphs in the body, which are usually the template''s guidance, and keeps them' {
        $Result.Warnings -match "'Follow the order the contract asks for\. Otherwise use the se\.\.\.' is highlighted" | Should -HaveCount 1
        $Result.Markdown | Should -Match 'Follow the order the contract asks for\.'
    }

    It 'leaves out the template''s sample revision row while its date is not filled in' {
        $blank = Join-Path $TestDrive 'blank.docx'
        Copy-Item (Join-Path $RepoRoot 'md-word/posted-sample/posted-template.docx') $blank
        Update-TestDocxPart $blank 'word/document.xml' @{ '[TITLE]' = 'Plain' }
        $plain = Invoke-TestConversion -Docx $blank -OutputPath (Join-Path $TestDrive 'blank.md') -TemplateConfig $Config
        $plain.Markdown | Should -Match "(?s)^---\ntitle: 'Plain'\n---\n"
    }

    It 'reads the body: appendix title, chapters in the letter''s styles and chapter-numbered captions' {
        $Result.Markdown | Should -Match '(?s)\n# Appendix: First Appendix\n\n## Appendix A Chapter\n.*\n### Appendix A Section\n'
        $Result.Markdown | Should -Match '\nTable: Sample Table\n'
        $Result.Markdown | Should -Match '\nTable: Sample Appendix Table\n'
    }

    It 'writes Markdown md-word converts with the same template, and reads back the same values' {
        $docx = Join-Path $TestDrive 'made.docx'
        $output = & pwsh -NoProfile -File (Join-Path $RepoRoot 'md-word/Convert-MarkdownToWord.ps1') -Markdown $Result.Path -TemplateConfig $Config -NoReviewFile -Output $docx 2>&1
        $LASTEXITCODE | Should -Be 0 -Because ($output | Out-String)
        $back = Invoke-TestConversion -Docx $docx -OutputPath (Join-Path $TestDrive 'made.md')
        Get-TestFrontmatter $back.Markdown | Should -Be (Get-TestFrontmatter $Result.Markdown)
    }

    It 'refuses a template that was not prepared from a posted template' {
        $other = Join-Path $RepoRoot 'testdocs/templates/operations-report/template.json'
        { & $script:Converter -InputPath $Hand -OutputPath (Join-Path $TestDrive 'other.md') -TemplateConfig $other -Force } | Should -Throw "*layout 'posted'*"
    }
}
