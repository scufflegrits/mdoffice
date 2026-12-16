# Run from md-word: Invoke-Pester ./tests

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    # The text under test starts on line 9.
    $script:Header = "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n`n# Start`n`n"
    $script:WordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    function script:New-Markdown([string] $Text) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Header + $Text, [Text.UTF8Encoding]::new($false))
        $markdown
    }

    # Converts the text and returns each body paragraph after the first heading, with whether it starts a new page.
    function script:Get-BodyParagraph([string] $Text) {
        $markdown = New-Markdown $Text
        $output = [IO.Path]::ChangeExtension($markdown, '.docx')
        & $Converter -Markdown $markdown -TemplateConfig $Config -NoReviewFile -Output $output -InformationAction SilentlyContinue
        $zip = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            try { $document = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
        } finally { $zip.Dispose() }
        $ns = [Xml.XmlNamespaceManager]::new($document.NameTable)
        $ns.AddNamespace('w', $WordNs)
        $paragraphs = @($document.SelectNodes('//w:body/w:p | //w:body/w:tbl', $ns))
        $start = [array]::FindIndex($paragraphs, [Predicate[object]] { param($p) $p.InnerText -eq 'Start' }) + 1
        foreach ($p in $paragraphs[$start..($paragraphs.Count - 1)]) {
            if ($p.SelectSingleNode('w:pPr/w:sectPr', $ns)) { continue }
            [pscustomobject] @{
                Text = ($p.InnerText -replace ' SEQ \w+ \\\* ARABIC ', '')
                NewPage = $null -ne $p.SelectSingleNode('w:pPr/w:pageBreakBefore', $ns)
                Table = $p.LocalName -eq 'tbl'
            }
        }
    }

    # The text of the paragraphs that start a new page.
    function script:Get-NewPageText([string] $Text) {
        @(Get-BodyParagraph $Text | Where-Object NewPage | ForEach-Object Text)
    }

    function script:Get-CheckProblem([string] $Text) {
        $markdown = New-Markdown $Text
        @((& pwsh -NoProfile -File $Converter -Markdown $markdown -TemplateConfig $Config -NoReviewFile -Check | ConvertFrom-Json).problems)
    }
}

Describe 'Page breaks' {
    It 'starts the next paragraph on a new page, whatever kind it is' -TestCases @(
        @{ Case = 'a heading'; Text = "## Next"; Expected = 'Next' }
        @{ Case = 'a paragraph'; Text = 'Next text.'; Expected = 'Next text.' }
        @{ Case = 'a step'; Text = '1. Next step'; Expected = 'Next step' }
        @{ Case = 'a bullet'; Text = '- Next bullet'; Expected = 'Next bullet' }
        @{ Case = 'a checklist item'; Text = '- [ ] Next item'; Expected = [string] [char] 0x2610 + 'Next item' }
        @{ Case = 'a note'; Text = 'Note: Next note.'; Expected = 'Note: Next note.' }
        @{ Case = 'a command'; Text = '> next-command'; Expected = 'next-command' }
        @{ Case = 'a code block'; Text = "``````text`nnext code`n``````"; Expected = 'next code' }
    ) {
        Get-NewPageText "Before.`n`n<!-- pagebreak -->`n`n$Text`n" | Should -Be @($Expected)
    }

    It 'puts a table''s caption, which is above the table in this template, on the new page' {
        Get-NewPageText "Before.`n`n<!-- pagebreak -->`n`n| A |`n| --- |`n| 1 |`nTable: Next table`n" | Should -Be @('Table 1. Next table')
    }

    It 'puts a picture, whose caption is below it, on the new page' {
        $png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
        $paragraphs = @(Get-BodyParagraph "Before.`n`n<!-- pagebreak -->`n`n![Picture](data:image/png;base64,$png)`nFigure: Next picture`n")
        @($paragraphs.NewPage) | Should -Be @($false, $true, $false)
        $paragraphs[2].Text | Should -Be 'Figure 1. Next picture'
    }

    It 'makes one new page from several page breaks in a row, so there is no blank page' {
        $paragraphs = @(Get-BodyParagraph "Before.`n`n<!-- pagebreak -->`n<!-- pagebreak -->`n`n<!-- pagebreak -->`n`nAfter.`n")
        @($paragraphs.Text) | Should -Be @('Before.', 'After.')
        @($paragraphs.NewPage) | Should -Be @($false, $true)
    }

    It 'ignores a page break at the end of the document' {
        $paragraphs = @(Get-BodyParagraph "Last.`n`n<!-- pagebreak -->`n")
        @($paragraphs.Text) | Should -Be @('Last.')
        @($paragraphs.NewPage) | Should -Be @($false)
    }

    It 'accepts the marker with or without spaces inside the comment' {
        Get-NewPageText "A.`n`n<!--pagebreak-->`n`nB.`n`n<!--  pagebreak  -->`n`nC.`n" | Should -Be @('B.', 'C.')
    }

    It 'ends the paragraph above it, even without a blank line' {
        $paragraphs = @(Get-BodyParagraph "First line`n<!-- pagebreak -->`nSecond line`n")
        @($paragraphs.Text) | Should -Be @('First line', 'Second line')
        @($paragraphs.NewPage) | Should -Be @($false, $true)
    }

    It 'keeps step numbering going across a page break inside a list' {
        $paragraphs = @(Get-BodyParagraph "1. One`n`n   <!-- pagebreak -->`n`n2. Two`n")
        @($paragraphs.Text) | Should -Be @('One', 'Two')
        @($paragraphs.NewPage) | Should -Be @($false, $true)
    }

    It 'treats the marker inside a code block, or in a sentence, as ordinary text' {
        $paragraphs = @(Get-BodyParagraph "``````text`n<!-- pagebreak -->`n``````")
        $paragraphs[0].Text | Should -Be '<!-- pagebreak -->'
        $paragraphs[0].NewPage | Should -BeFalse
        $problems = Get-CheckProblem "Text <!-- pagebreak --> in a sentence.`n"
        @($problems.line) | Should -Be @(9)
        $problems[0].message | Should -Match 'on a line of its own'
    }

    It 'reports a misspelled marker' {
        $problems = Get-CheckProblem "<!-- page-break -->`n"
        @($problems.line) | Should -Be @(9)
        $problems[0].message | Should -Match 'does not know the comment'
    }
}
