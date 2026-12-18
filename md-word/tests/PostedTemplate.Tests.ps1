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

    $script:Prepared = Invoke-Extractor
    $script:Document = Read-DocxPart (Join-Path $Prepared.Folder 'template.docx') 'word/document.xml'
}

Describe 'Preparing a posted template' {
    It 'keeps the downloaded file unchanged and records its hash' {
        $hash = (Get-FileHash $Sample -Algorithm SHA256).Hash.ToLowerInvariant()
        $Prepared.Config.posted.sha256 | Should -Be $hash
        (Get-FileHash (Join-Path $Prepared.Folder 'posted.docx') -Algorithm SHA256).Hash.ToLowerInvariant() | Should -Be $hash
    }

    It 'tags each placeholder on the cover and in the headers and footers with its field' {
        $Prepared.Config.metadataTags.Keys | Should -Be @('title', 'document_number', 'revision', 'release_date', 'report', 'information_category', 'distribution', 'point_of_contact', 'copyright_year')
        $Document | Should -Match '<w:tag w:val="mdword:title" />.*?<w:t xml:space="preserve">\[TITLE\]</w:t>'
        $Document | Should -Match 'Example Systems </w:t>'
        $header = Read-DocxPart (Join-Path $Prepared.Folder 'template.docx') 'word/header1.xml'
        $header | Should -Match 'mdword:document_number'
        $header | Should -Match 'mdword:revision'
        $header | Should -Match 'mdword:release_date'
        $header | Should -Match '>, Rev </w:t>'
        $Prepared.Config.requiredFields | Should -Be @('title')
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

    It 'renames fields, keeps one as text and chooses styles from the answers' {
        $result = Invoke-Extractor -Answers @{ fields = @{ report = 'report_number'; distribution = $null }; styles = @{ bullet = @('BulletDash') } }
        $result.Config.metadataTags.Keys | Should -Contain 'report_number'
        $result.Config.metadataTags.Keys | Should -Not -Contain 'distribution'
        $result.Config.styles.bullet | Should -Be @('BulletDash')
        $document = Read-DocxPart (Join-Path $result.Folder 'template.docx') 'word/document.xml'
        $document | Should -Match 'Distribution: \?\?\?\?</w:t>'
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
