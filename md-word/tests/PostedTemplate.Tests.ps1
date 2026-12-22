# Run from md-word: Invoke-Pester ./tests/PostedTemplate.Tests.ps1

BeforeAll {
    $script:Extractor = Join-Path $PSScriptRoot '../Initialize-PostedTemplate.ps1'
    $script:Sample = Join-Path $PSScriptRoot '../posted-sample/posted-template.docx'

    # Prepares the sample into a new folder. Returns the folder, the config and the report.
    function script:Invoke-Extractor([hashtable] $Answers, [string] $Folder) {
        if (-not $Folder) { $Folder = Join-Path $TestDrive ([guid]::NewGuid()) }
        $arguments = @{ Template = $Sample; OutputFolder = $Folder }
        if ($Answers) {
            $answerPath = Join-Path $TestDrive "$([guid]::NewGuid()).json"
            Set-Content -LiteralPath $answerPath -Value ($Answers | ConvertTo-Json -Depth 5)
            $arguments.Answers = $answerPath
        }
        & $Extractor @arguments 6>$null 3>$null | Out-Null
        @{
            Folder = $Folder
            Config = Get-Content -Raw (Join-Path $Folder 'template.json') | ConvertFrom-Json -AsHashtable
            Report = Get-Content -Raw (Join-Path $Folder 'extraction-report.json') | ConvertFrom-Json -AsHashtable
        }
    }

    function script:Read-DocxPart([string] $Docx, [string] $Name) {
        $zip = [IO.Compression.ZipFile]::OpenRead($Docx)
        try {
            $reader = [IO.StreamReader]::new($zip.GetEntry($Name).Open())
            try { $reader.ReadToEnd() } finally { $reader.Dispose() }
        } finally { $zip.Dispose() }
    }

    . (Join-Path $PSScriptRoot 'PostedLayouts.ps1')

    # Prepares another template. Returns the report and the warnings.
    function script:Invoke-ExtractorOn([string] $Template) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        $warnings = & $Extractor -Template $Template -OutputFolder $folder 3>&1 6>$null | Where-Object { $_ -is [Management.Automation.WarningRecord] }
        @{
            Folder = $folder
            Report = Get-Content -Raw (Join-Path $folder 'extraction-report.json') | ConvertFrom-Json -AsHashtable
            Warnings = @($warnings | ForEach-Object Message)
        }
    }

    $script:Prepared = Invoke-Extractor
    $script:Document = Read-DocxPart (Join-Path $Prepared.Folder 'template.docx') 'word/document.xml'
}

Describe 'Preparing a posted template whose appendix titles are in the contents' {
    It 'accepts the title at outline level 1 and each appendix heading style one level below it' {
        $result = Invoke-ExtractorOn (New-PostedSampleCopy -Path (Join-Path $TestDrive 'titles.docx') -TitlesInContents)
        $result.Report.Contains('appendixOutlineLevels') | Should -BeFalse
        $result.Report.Contains('contentsStyleLevels') | Should -BeFalse
        @($result.Warnings -match 'outline level|style list') | Should -HaveCount 0
    }

    It 'reports a heading style left at the level it would have without the title' {
        $result = Invoke-ExtractorOn (New-PostedSampleCopy -Path (Join-Path $TestDrive 'one-left.docx') -TitlesInContents -Levels @{ AppxA2 = 2 })
        $result.Report.appendixOutlineLevels | Should -Be @('Appendix A Heading 2 (2, should be 3)')
        @($result.Warnings -match '^1 appendix heading styles do not have the outline level') | Should -HaveCount 1
    }

    It 'reports a title style at an outline level other than 1, and checks the headings as if the title were left out' {
        $result = Invoke-ExtractorOn (New-PostedSampleCopy -Path (Join-Path $TestDrive 'title-two.docx') -TitleLevel 2)
        $result.Report.appendixOutlineLevels | Should -Be @('Appendix Title (2, should be 1 or none)')
    }

    It 'reports a heading style that takes the title''s outline level from the style it is based on' {
        $result = Invoke-ExtractorOn (New-PostedSampleCopy -Path (Join-Path $TestDrive 'based-on-title.docx') -TitlesInContents -BasedOnTitle AppxB5)
        $result.Report.appendixOutlineLevels | Should -Be @('Appendix B Heading 5 (1, should be 6)')
    }

    It 'reports appendix styles the contents field lists at another level than their outline level' {
        $Prepared.Report.Contains('contentsStyleLevels') | Should -BeFalse
        $result = Invoke-ExtractorOn (New-PostedSampleCopy -Path (Join-Path $TestDrive 'list-kept.docx') -TitlesInContents -KeepContentsList)
        $result.Report.Contains('appendixOutlineLevels') | Should -BeFalse
        $result.Report.contentsStyleLevels | Should -Be @(
            'Appendix A Heading 1 (listed at 1, outline level 2)', 'Appendix B Heading 1 (listed at 1, outline level 2)',
            'Appendix C Heading 1 (listed at 1, outline level 2)', 'Appendix D Heading 1 (listed at 1, outline level 2)')
        @($result.Warnings -match '^4 styles are listed in the contents field at another level than their outline level') | Should -HaveCount 1
    }

    It 'keeps the contents field as the template has it, and writes appendix titles and chapters in their styles' {
        $result = Invoke-ExtractorOn (New-PostedSampleCopy -Path (Join-Path $TestDrive 'convert.docx') -TitlesInContents)
        $config = Get-Content -Raw (Join-Path $result.Folder 'template.json') | ConvertFrom-Json -AsHashtable
        $config.indexes.contents | Should -Not -Match '\\t'
        $markdown = Join-Path $TestDrive 'titles.md'
        Set-Content -LiteralPath $markdown -Value "---`ntitle: Pump Station`n---`n`n# Introduction`n`nText.`n`n# Appendix: Port List`n`n## Ports`n`nText.`n"
        $docx = Join-Path $TestDrive 'titles-out.docx'
        & (Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1') -Markdown $markdown -TemplateConfig (Join-Path $result.Folder 'template.json') -NoReviewFile -Output $docx -Force 6>$null 3>$null | Out-Null
        $body = Read-DocxPart $docx 'word/document.xml'
        $body | Should -Match '<w:pStyle w:val="AppendixTitle" />.*?Port List'
        $body | Should -Match '<w:pStyle w:val="AppxA1" />.*?Ports'
        $body | Should -Match 'TOC \\o "1-6" \\h \\z '
        $body | Should -Not -Match 'TOC \\o "1-6"[^<]*\\t'
    }
}

Describe 'Preparing a posted template' {
    It 'reports appendix heading styles without the outline level of their level, for the template owners' {
        $Prepared.Report.Contains('appendixOutlineLevels') | Should -BeFalse
        # As in the CDRL and Misc templates: a level-2 style with no outline level of its own, so it takes
        # its base style's, or none.
        $broken = Join-Path $TestDrive 'broken-levels.docx'
        Copy-Item $Sample $broken
        $zip = [IO.Compression.ZipFile]::Open($broken, 'Update')
        try {
            $entry = $zip.GetEntry('word/styles.xml')
            $reader = [IO.StreamReader]::new($entry.Open()); $styles = $reader.ReadToEnd(); $reader.Dispose()
            $styles = [regex]::Replace($styles, '(<w:style [^>]*w:styleId="AppxA2".*?)<w:outlineLvl w:val="1"/>', '$1', 'Singleline')
            $entry.Delete()
            $writer = [IO.StreamWriter]::new($zip.CreateEntry('word/styles.xml').Open()); $writer.Write($styles); $writer.Dispose()
        } finally { $zip.Dispose() }
        $folder = Join-Path $TestDrive 'broken-levels'
        $warnings = & $Extractor -Template $broken -OutputFolder $folder 3>&1 6>$null | Where-Object { $_ -is [Management.Automation.WarningRecord] }
        $report = Get-Content -Raw (Join-Path $folder 'extraction-report.json') | ConvertFrom-Json -AsHashtable
        $report.appendixOutlineLevels | Should -Be @('Appendix A Heading 2 (none, should be 2)')
        @($warnings.Message -match '^1 appendix heading styles do not have the outline level') | Should -HaveCount 1
    }

    It 'keeps the downloaded file unchanged and records its hash' {
        $hash = (Get-FileHash $Sample -Algorithm SHA256).Hash.ToLowerInvariant()
        $Prepared.Config.posted.sha256 | Should -Be $hash
        (Get-FileHash (Join-Path $Prepared.Folder 'posted.docx') -Algorithm SHA256).Hash.ToLowerInvariant() | Should -Be $hash
    }

    It 'tags each placeholder on the cover and in the headers and footers with its field' {
        $Prepared.Config.metadataTags.Keys | Should -Be @('title', 'document_number', 'revision', 'release_date', 'report', 'marking_category', 'distribution_statement', 'point_of_contact', 'cage_code', 'copyright_year')
        $Document | Should -Match '<w:tag w:val="mdword:title" />.*?<w:t xml:space="preserve">\[TITLE\]</w:t>'
        $Document | Should -Match 'Example Systems </w:t>'
        $header = Read-DocxPart (Join-Path $Prepared.Folder 'template.docx') 'word/header1.xml'
        $header | Should -Match 'mdword:document_number'
        $header | Should -Match 'mdword:revision'
        $header | Should -Match 'mdword:release_date'
        $header | Should -Match '>, Rev </w:t>'
        $Prepared.Config.requiredFields | Should -Be @('title')
    }

    It 'splits text without inventing a prefix for xml:space' {
        $Document | Should -Not -Match 'XML/1998/namespace'
        $Document | Should -Match '<w:t xml:space="preserve">REPORT </w:t>'
    }

    It 'removes highlighted guidance from the cover' {
        $Document | Should -Not -Match 'Choose the distribution statement'
        $Prepared.Report.removedGuidance | Should -HaveCount 1
    }

    It 'replaces the contents and lists with bookmarks and keeps their fields' {
        foreach ($name in 'ContentsStart', 'TablesStart', 'FiguresStart', 'BodyStart') {
            ([regex]::Matches($Document, "w:name=""$name""")).Count | Should -Be 1
        }
        $ids = [regex]::Matches($Document, 'w:bookmarkStart[^>]*w:id="(\d+)"') | ForEach-Object { $_.Groups[1].Value }
        $ids | Should -HaveCount (@($ids | Select-Object -Unique).Count)
        $Prepared.Config.indexes.tables | Should -Be 'TOC \h \z \c "Table"'
        $Prepared.Config.indexes.figures | Should -Be 'TOC \h \z \t "Caption Figure" \c'
        $Prepared.Config.indexes.contents | Should -BeLike 'TOC \o "1-6"*Appendix A Heading 1,1*'
    }

    It 'removes the sample body and appendix and ends with the body section' {
        $Document | Should -Not -Match 'Sample Table|Appendix A Chapter|Revision Record'
        $Document | Should -Match 'w:name="BodyStart"[^§]*</w:p><w:sectPr'
        $Document | Should -Match '<w:pgNumType w:start="1" /><w:cols[^>]*/></w:sectPr></w:body>'
        $Document | Should -Not -Match 'footerReference[^>]*rIdF5'
    }

    It 'reads chapter-numbered captions from the sample' {
        $captions = $Prepared.Config.captions
        $captions.numbering | Should -Be 'chapter'
        $captions.chapterSeparator | Should -Be ([string] [char] 0x2011)
        $captions.titleSeparator | Should -Be '  '
        $captions.table.position | Should -Be 'above'
        $captions.figure.position | Should -Be 'below'
        $Prepared.Config.styles.tableCaption | Should -Be 'CaptionTable'
        $Prepared.Config.styles.figureCaption | Should -Be 'CaptionFigure'
        $Prepared.Config.styles.image | Should -Be 'FigureImage'
    }

    It 'chooses body, heading, list and table styles' {
        $styles = $Prepared.Config.styles
        $styles.body | Should -Be 'BodyText'
        $styles.headings | Should -Be @('Heading1', 'Heading2', 'Heading3', 'Heading4', 'Heading5', 'Heading6')
        $styles.tocEntries | Should -HaveCount 6
        $styles.bullet | Should -Be @('BulletDot', 'BulletDash', 'BulletCircle')
        $styles.steps | Should -Be @('NumberedStep')
        $styles.cell | Should -Be 'TableText10'
        $styles.headerCell | Should -Be 'TableText10BoldCentered'
        $Prepared.Config.tocDepth | Should -Be 6
        $Prepared.Config.pageWidthInches | Should -Be 6.5
    }

    It 'copies the sample table layout without its width, indent or table style' {
        $tables = $Prepared.Config.tables
        $tables.layout | Should -Be 'content'
        $tables.properties | Should -Match '<w:jc w:val="center" />'
        $tables.properties | Should -Match 'w:tblBorders'
        $tables.properties | Should -Not -Match 'tblStyle|tblW|tblInd'
        $Prepared.Config.repeatTableHeader | Should -BeTrue
    }

    It 'finds each appendix letter''s heading family, title and footer letter' {
        $appendices = $Prepared.Config.appendices
        $appendices.families.Keys | Should -Be @('A', 'B', 'C', 'D')
        $appendices.families.C | Should -HaveCount 4
        $appendices.families.D | Should -Be @('AppxD1', 'AppxD2', 'AppxD3', 'AppxD4', 'AppxD5', 'AppxD6')
        $appendices.titleStyle | Should -Be 'AppendixTitle'
        $appendices.titleFormat | Should -Be "Appendix {letter} $([char] 0x2013) {title}"
        $appendices.letterTag | Should -Be 'mdword:appendix-letter'
        $appendices.section | Should -Match 'rIdF5'
        $footer = Read-DocxPart (Join-Path $Prepared.Folder 'template.docx') 'word/footer5.xml'
        $footer | Should -Match '>Page </w:t>.*mdword:appendix-letter.*<w:t>A</w:t>'
    }

    It 'keeps the revision record table with one row to copy' {
        $record = $Prepared.Config.revisionRecord
        $record.heading | Should -Be 'Revision Record'
        $record.columns | Should -Be @('revision', 'date', 'authorization', 'change')
        ([regex]::Matches($record.table, '<w:tr>')).Count | Should -Be 2
        $record.table | Should -Not -Match 'MM/DD/YYYY|>000<'
    }

    It 'finds the headings whose sample tables have no caption, and their cell styles' {
        $plain = @($Prepared.Config.uncaptionedTables)
        $plain.heading | Should -Be @('Government Referenced Documents', 'Abbreviations and Acronyms')
        $plain[0].headerCell | Should -Be 'ReferenceTableText'
        $plain[0].cell | Should -Be 'ReferenceTableText'
    }

    It 'renames fields, keeps one as text and chooses styles from the answers' {
        $result = Invoke-Extractor -Answers @{ fields = @{ report = 'report_number'; distribution_statement = $null }; styles = @{ bullet = @('BulletDash') } }
        $result.Config.metadataTags.Keys | Should -Contain 'report_number'
        $result.Config.metadataTags.Keys | Should -Not -Contain 'distribution_statement'
        $result.Config.styles.bullet | Should -Be @('BulletDash')
        $document = Read-DocxPart (Join-Path $result.Folder 'template.docx') 'word/document.xml'
        $document | Should -Match 'Distribution Statement: \?\?\?\?</w:t>'
    }

    It 'refuses unknown answers and a style the template lacks' {
        { Invoke-Extractor -Answers @{ colours = @{} } } | Should -Throw '*Unknown answer*'
        { Invoke-Extractor -Answers @{ styles = @{ body = 'Missing' } } } | Should -Throw "*'Missing'*"
    }

    It 'does not replace an earlier result without -Force' {
        { & $Extractor -Template $Sample -OutputFolder $Prepared.Folder 6>$null 3>$null } | Should -Throw '*Output exists*'
        & $Extractor -Template $Sample -OutputFolder $Prepared.Folder -Force 6>$null 3>$null
        Test-Path (Join-Path $Prepared.Folder 'template.json') | Should -BeTrue
        @(Get-ChildItem -Force $Prepared.Folder -Filter '.prepare-*') | Should -HaveCount 0
    }
}

Describe 'Converting with a posted template' {
    BeforeAll {
        $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
        $script:Config = Join-Path $Prepared.Folder 'template.json'
        $script:Front = "---`ntitle: Pump Station`ndocument_number: EX-1004`ncopyright_year: '2026'`nrevisions:`n  - revision: '000'`n    date: 03/02/2026`n    change: First`n  - revision: '001'`n    date: 12/18/2026`n    authorization: CCB-12`n    change: Second`n---`n"

        # Runs the converter in its own PowerShell, so the exit code is real.
        function script:Invoke-Posted([string] $Text, [switch] $Check, [string] $Frontmatter = $Front) {
            $folder = Join-Path $TestDrive ([guid]::NewGuid())
            New-Item -ItemType Directory $folder | Out-Null
            $markdown = Join-Path $folder 'doc.md'
            [IO.File]::WriteAllText($markdown, $Frontmatter + $Text, [Text.UTF8Encoding]::new($false))
            [string[]] $arguments = if ($Check) { '-Check' } else { '-Output', (Join-Path $folder 'doc.docx') }
            $output = & pwsh -NoProfile -File $Converter -Markdown $markdown -TemplateConfig $Config -NoReviewFile @arguments 2>&1
            $text = ($output | Out-String) -replace '\x1b\[[0-9;]*m' -replace '(?m)^\s*\|\s?' -replace '\s+', ' '
            $docx = Join-Path $folder 'doc.docx'
            @{ Code = $LASTEXITCODE; Text = $text.Trim(); Docx = $docx
                Document = if (Test-Path $docx) { Read-DocxPart $docx 'word/document.xml' } }
        }
        $script:Body = @'
# Introduction

See [@pump-ratings] and [@port-list].

| Pump | Rating |
| --- | --- |
| P-101 | 40 kW |
Table: Pump ratings

# Design

| A | B |
| --- | --- |
| 1 | 2 |
Table: Second table

# Supplementary Information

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

# Appendix: Codes

## Codes

Text.
'@
        $script:Result = Invoke-Posted $Body
    }

    It 'fills the cover, header and footers, and the revision and date from the last revision' {
        $Result.Code | Should -Be 0
        $Result.Document | Should -Match '>Pump Station</w:t>'
        $Result.Document | Should -Match '>EX-1004</w:t>'
        $Result.Document | Should -Match '>001</w:t>'
        $Result.Document | Should -Match '>12/18/2026</w:t>'
        $header = Read-DocxPart $Result.Docx 'word/header1.xml'
        ($header -replace '<[^>]+>') | Should -Match 'EX-1004, Rev 00112/18/2026'
        (Read-DocxPart $Result.Docx 'word/footer4.xml') | Should -Match '>2026</w:t>'
    }

    It 'leaves a missing value blank and says so in the check' {
        $check = Invoke-Posted $Body -Check | ForEach-Object { $_.Text } | ConvertFrom-Json
        $check.problems | Should -HaveCount 0
        $check.warnings | Should -Contain "'report' is not in the frontmatter, so its place in the template is left blank."
        $Result.Document | Should -Not -Match 'R###|\?\?\?\?|First Last'
        $none = Invoke-Posted "# Introduction`n`nText.`n" -Check -Frontmatter "---`ntitle: Pump Station`n---`n" | ForEach-Object { $_.Text } | ConvertFrom-Json
        $none.warnings | Should -Contain 'There are no revisions, so the revision and release date are left blank. Add a revisions list to the frontmatter.'
    }

    It 'requires only the title, and never a revision or date of its own' {
        $check = Invoke-Posted "# A`n" -Check -Frontmatter "---`nrevision: '002'`n---`n"
        $check.Code | Should -Be 2
        $check.Text | Should -Match "The frontmatter has no 'title'"
        $check.Text | Should -Match "Unknown field 'revision'"
    }

    It 'numbers captions by chapter, with the template''s separators' {
        $nb = [char] 0x2011
        ($Result.Document -replace '<[^>]+>') | Should -Match "Table 1${nb}1  Pump ratings"
        ($Result.Document -replace '<[^>]+>') | Should -Match "Table 2${nb}1  Second table"
        ($Result.Document -replace '<[^>]+>') | Should -Match "Table A1${nb}1  Ports in use"
        $Result.Document | Should -Match 'STYLEREF 1 \\s'
        $Result.Document | Should -Match 'SEQ Table \\\* ARABIC \\s 1'
        $Result.Document | Should -Match '<w:noBreakHyphen />'
        ($Result.Document -replace '<[^>]+>') | Should -Match "See  REF _Ref\d+ \\h Table 1${nb}1 and  REF _Ref\d+ \\h Appendix A\."
    }

    It 'numbers appendix captions from the chapter heading, which restarts the counts' {
        # Word's \s switches follow only its built-in Heading styles, so an appendix chapter is found by its own
        # style, and hidden fields on the chapter heading restart the counts. Tried in desktop Word on 2026-12-18.
        $Result.Document | Should -Match 'STYLEREF &quot;Appendix A Heading 1&quot; \\n|STYLEREF "Appendix A Heading 1" \\n'
        $chapter = [regex]::Match($Result.Document, '<w:p><w:pPr><w:pStyle w:val="AppxA1" />.*?</w:p>').Value
        $chapter | Should -Match 'SEQ Table \\r 0 \\h'
        $chapter | Should -Match 'SEQ Figure \\r 0 \\h'
        $caption = [regex]::Match($Result.Document, '<w:p><w:pPr><w:pStyle w:val="CaptionTable" />(?:(?!</w:p>).)*Ports in use.*?</w:p>').Value
        $caption | Should -Match 'SEQ Table \\\* ARABIC </w:instrText>'
        ($caption -replace '<w:instrText[^>]*>[^<]*</w:instrText>' -replace '<w:noBreakHyphen />', [string] [char] 0x2011 -replace '<[^>]+>') | Should -BeLike "Table A1$([char] 0x2011)1  Ports in use"
    }

    It 'allows a table without a caption only under a heading the template leaves uncaptioned' {
        $plain = Invoke-Posted "# Supplementary Information`n`n## Abbreviations and Acronyms`n`n| Abbreviation | Meaning |`n| --- | --- |`n| kW | Kilowatt |`n" -Frontmatter "---`ntitle: T`n---`n"
        $plain.Code | Should -Be 0
        $table = [regex]::Match($plain.Document, 'Abbreviations and Acronyms.*?(<w:tbl>.*?</w:tbl>)').Groups[1].Value
        $table | Should -Match '<w:pStyle w:val="ReferenceTableText" />'
        $plain.Document | Should -Not -Match 'CaptionTable" />'
        $stray = Invoke-Posted "# Introduction`n`n| A | B |`n| --- | --- |`n| 1 | 2 |`n" -Check -Frontmatter "---`ntitle: T`n---`n"
        $stray.Text | Should -Match 'The table needs a Table: caption immediately below it'
    }

    It 'reads a word in capitals in an uncaptioned heading as a placeholder for any name' {
        $settings = Get-Content -Raw $Config | ConvertFrom-Json -AsHashtable
        $settings.uncaptionedTables[0].heading = 'COMPANY Referenced Documents'
        $placeholderConfig = Join-Path (Split-Path $Config) 'placeholder-heading.json'
        Set-Content -LiteralPath $placeholderConfig -Value ($settings | ConvertTo-Json -Depth 20)
        $table = "`n`n| Section | Document |`n| --- | --- |`n| 1 | EX-1 |`n"
        foreach ($heading in 'Acme Systems Referenced Documents', 'COMPANY Referenced Documents', 'Unrelated Documents') {
            $markdown = Join-Path $TestDrive "placeholder-$([guid]::NewGuid()).md"
            [IO.File]::WriteAllText($markdown, "---`ntitle: T`n---`n# Supplementary Information`n`n## $heading$table", [Text.UTF8Encoding]::new($false))
            $output = & pwsh -NoProfile -File $Converter -Markdown $markdown -TemplateConfig $placeholderConfig -NoReviewFile -Check 2>&1
            $expected = if ($heading -eq 'Unrelated Documents') { 2 } else { 0 }
            $LASTEXITCODE | Should -Be $expected -Because "$heading`: $output"
        }
    }

    It 'keeps the template''s contents and list fields and its opening page numbers' {
        $Result.Document | Should -Match 'TOC \\h \\z \\t &quot;Caption Figure&quot; \\c|TOC \\h \\z \\t "Caption Figure" \\c'
        $Result.Document | Should -Match 'Appendix A Heading 1,1'
        $Result.Document | Should -Match '<w:pgNumType w:fmt="lowerRoman" w:start="2" />'
    }

    It 'writes each appendix as a title and chapters in its letter''s heading styles' {
        $text = $Result.Document -replace '<[^>]+>'
        $text | Should -Match "Appendix A $([char] 0x2013) Port List"
        $Result.Document | Should -Match '<w:pStyle w:val="AppendixTitle" />'
        $Result.Document | Should -Match '<w:pStyle w:val="AppxA1" /><w:numPr><w:ilvl w:val="0" /><w:numId w:val="2" />'
        $Result.Document | Should -Match '<w:pStyle w:val="AppxA2" /><w:numPr><w:ilvl w:val="1" /><w:numId w:val="2" />'
        $Result.Document | Should -Match '<w:pStyle w:val="AppxB1" /><w:numPr><w:ilvl w:val="0" /><w:numId w:val="3" />'
        $text | Should -Match 'Appendix A\.'
    }

    It 'gives each appendix its own section and footer with its letter' {
        $Result.Document | Should -Match 'footerReference w:type="default" r:id="rIdMdAppendixAdefault"'
        $Result.Document | Should -Match 'footerReference w:type="default" r:id="rIdMdAppendixBdefault"'
        ((Read-DocxPart $Result.Docx 'word/footerAppendixBdefault.xml') -replace '<[^>]+>') | Should -Match 'Page B'
        ([regex]::Matches($Result.Document, '<w:pgNumType w:start="1" />')).Count | Should -Be 2
    }

    It 'lays out tables as the template''s samples are' {
        $table = [regex]::Match($Result.Document, '<w:tbl><w:tblPr>.*?</w:tblPr>').Value
        $table | Should -Match '<w:tblW w:w="0" w:type="auto" />'
        $table | Should -Match '<w:jc w:val="center" />'
        $table | Should -Not -Match 'tblStyle|tblInd|fixed'
        $Result.Document | Should -Match 'TableText10BoldCentered'
    }

    It 'fills the revision record table under its heading' {
        $text = $Result.Document -replace '<[^>]+>'
        $text | Should -Match 'The changes in each release\.RevisionRelease DateChange AuthorizationChanges Made000.*03/02/2026.*First001.*12/18/2026CCB-12Second'
        $empty = Invoke-Posted "# Revision Record`n`nNone yet.`n" -Frontmatter "---`ntitle: T`n---`n"
        $empty.Code | Should -Be 0
        ($empty.Document -replace '<[^>]+>') | Should -Match 'None yet\.RevisionRelease DateChange AuthorizationChanges Made$|None yet\.RevisionRelease DateChange AuthorizationChanges Made'
    }

    It 'reports a revision without its heading, and an unknown revision field' {
        $check = Invoke-Posted "# Introduction`n" -Check
        $check.Text | Should -Match "under a heading named 'Revision Record'"
        $unknown = Invoke-Posted "## Revision Record`n" -Check -Frontmatter "---`ntitle: T`nrevisions:`n  - revision: A`n    author: Me`n---`n"
        $unknown.Text | Should -Match "Unknown revision field 'author'"
    }

    It 'stops at an appendix letter or depth the template does not have' {
        $deep = Invoke-Posted "# Appendix: A`n`n# Appendix: B`n`n# Appendix: C`n`n## C1`n`n### C2`n`n#### C3`n`n##### C4`n`n###### Too deep`n" -Check -Frontmatter "---`ntitle: T`n---`n"
        $deep.Text | Should -Match 'Appendix C in this template has 4 heading levels'
        $many = Invoke-Posted ((1..5 | ForEach-Object { "# Appendix: Part $_`n" }) -join "`n") -Check -Frontmatter "---`ntitle: T`n---`n"
        $many.Text | Should -Match 'appendices A to D only, so it cannot have Appendix E'
    }

    It 'writes the level on appendix headings whose style names only the list' {
        $d = Invoke-Posted ((1..4 | ForEach-Object { "# Appendix: Part $_`n`n## Chapter $_`n`n### Section $_`n" }) -join "`n") -Frontmatter "---`ntitle: T`n---`n"
        $d.Code | Should -Be 0
        $d.Document | Should -Match '<w:pStyle w:val="AppxD2" /><w:numPr><w:ilvl w:val="1" /><w:numId w:val="5" />'
    }
}
