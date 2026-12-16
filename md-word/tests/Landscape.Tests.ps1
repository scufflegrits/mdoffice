# Run from md-word: Invoke-Pester ./tests

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    # The text under test starts on line 9.
    $script:Header = "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n`n# Start`n`n"
    $script:WordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $script:Table = "| A | B |`n| --- | --- |`n| 1 | 2 |`nTable: Wide`n"

    function script:New-Markdown([string] $Text, [string] $Top = $Header) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Top + $Text, [Text.UTF8Encoding]::new($false))
        $markdown
    }

    # Converts the text and returns the document's sections in order, after the template's own first one,
    # with their size, orientation, page number start and whether they have a different first page.
    function script:Get-Section([string] $Text, [string] $ConfigPath = $Config, [string] $Top = $Header) {
        $markdown = New-Markdown $Text $Top
        $output = [IO.Path]::ChangeExtension($markdown, '.docx')
        & $Converter -Markdown $markdown -TemplateConfig $ConfigPath -NoReviewFile -Output $output -InformationAction SilentlyContinue
        $zip = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            try { $document = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
        } finally { $zip.Dispose() }
        $ns = [Xml.XmlNamespaceManager]::new($document.NameTable)
        $ns.AddNamespace('w', $WordNs)
        $script:LastDocument = $document
        $script:LastNs = $ns
        foreach ($section in @($document.SelectNodes('//w:sectPr', $ns))) {
            $size = $section.SelectSingleNode('w:pgSz', $ns)
            $numbering = $section.SelectSingleNode('w:pgNumType', $ns)
            [pscustomobject] @{
                Width = [int] $size.GetAttribute('w', $WordNs)
                Height = [int] $size.GetAttribute('h', $WordNs)
                Landscape = $size.GetAttribute('orient', $WordNs) -eq 'landscape'
                Start = if ($numbering -and $numbering.HasAttribute('start', $WordNs)) { [int] $numbering.GetAttribute('start', $WordNs) } else { $null }
                TitlePage = $null -ne $section.SelectSingleNode('w:titlePg', $ns)
                Text = $section.ParentNode.ParentNode.PreviousSibling.InnerText
            }
        }
    }

    function script:Get-CheckProblem([string] $Text) {
        $markdown = New-Markdown $Text
        @((& pwsh -NoProfile -File $Converter -Markdown $markdown -TemplateConfig $Config -NoReviewFile -Check | ConvertFrom-Json).problems)
    }

    function script:New-SectionTemplate([switch] $RemoveCoverBreak) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory -Force $folder | Out-Null
        $data = Get-Content -Raw $Config | ConvertFrom-Json
        $template = Join-Path $folder 'template.docx'
        Copy-Item (Join-Path (Split-Path $Config) $data.template) $template
        $zip = [IO.Compression.ZipFile]::Open($template, 'Update')
        try {
            $entry = $zip.GetEntry('word/document.xml')
            $reader = [IO.StreamReader]::new($entry.Open())
            try { $xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
            if ($RemoveCoverBreak) {
                $document = [xml] $xml
                $ns = [Xml.XmlNamespaceManager]::new($document.NameTable)
                $ns.AddNamespace('w', $WordNs)
                $cover = $document.SelectSingleNode('/w:document/w:body/w:p/w:pPr/w:sectPr', $ns)
                [void] $cover.ParentNode.RemoveChild($cover)
                $xml = $document.OuterXml
            } else {
                $last = $xml.LastIndexOf('<w:sectPr')
                $tail = $xml.Substring($last) -replace '<w:cols ', '<w:pgNumType w:start="1"/><w:cols ' -replace '<w:docGrid ', '<w:titlePg/><w:docGrid '
                $xml = $xml.Substring(0, $last) + $tail
            }
            $entry.Delete()
            $writer = [IO.StreamWriter]::new($zip.CreateEntry('word/document.xml').Open())
            try { $writer.Write($xml) } finally { $writer.Dispose() }
        } finally { $zip.Dispose() }
        $data.template = $template
        $path = Join-Path $folder 'template.json'
        $data | ConvertTo-Json -Depth 5 | Set-Content $path
        $path
    }
}

Describe 'Landscape pages' {
    It 'rejects a shared cover and contents section during checking, conversion and extraction' {
        $configPath = New-SectionTemplate -RemoveCoverBreak
        $template = (Get-Content -Raw $configPath | ConvertFrom-Json).template
        $markdown = New-Markdown 'Body text.'
        $output = [IO.Path]::ChangeExtension($markdown, '.docx')
        $extractor = Join-Path $PSScriptRoot '../New-WordTemplateConfig.ps1'
        $extracted = Join-Path $TestDrive 'extracted.json'
        $message = '*needs its own section*'

        $check = & pwsh -NoProfile -File $Converter -Markdown $markdown -TemplateConfig $configPath -NoReviewFile -Check 2>&1
        $LASTEXITCODE | Should -Be 1
        ($check | Out-String) | Should -BeLike $message
        { & $Converter -Markdown $markdown -TemplateConfig $configPath -NoReviewFile -Output $output } | Should -Throw $message
        $output | Should -Not -Exist
        { & $extractor -Template $template -Output $extracted } | Should -Throw $message
        $extracted | Should -Not -Exist
    }

    It 'numbers opening pages from i and the body from 1 in <_>' -ForEach @('operations-report','procedure-guide','technical-memo') {
        $path = Join-Path $PSScriptRoot "../../md-portal/templates/$_/template.json"
        $sections = @(Get-Section "Body text." $path)
        @($sections.Start) | Should -Be @($null,1,1)
        $formats = $LastDocument.SelectNodes('//w:sectPr/w:pgNumType', $LastNs)
        @($formats | ForEach-Object { $_.GetAttribute('fmt', $WordNs) }) | Should -Be @('lowerRoman','decimal')
    }

    It 'puts the marked content on landscape pages between portrait ones' {
        $before = @(Get-Section "Text.`n")
        $sections = @(Get-Section "Before.`n`n<!-- landscape-begin -->`n`n$Table`n<!-- landscape-end -->`n`nAfter.`n")
        $sections.Count | Should -Be ($before.Count + 2)
        $body = $sections[($before.Count - 1)..($sections.Count - 1)]
        @($body.Landscape) | Should -Be @($false, $true, $false)
        $body[1].Width | Should -Be $body[0].Height
        $body[1].Height | Should -Be $body[0].Width
    }

    It 'makes tables on landscape pages as wide as the landscape page' {
        Get-Section "$Table`n<!-- landscape-begin -->`n`n$($Table -replace 'Wide', 'Wider')`n<!-- landscape-end -->`n`nAfter.`n" | Out-Null
        $widths = @($LastDocument.SelectNodes('//w:tbl/w:tblGrid/w:gridCol[1]', $LastNs) | ForEach-Object { [int] $_.GetAttribute('w', $WordNs) })
        $widths.Count | Should -Be 2
        $widths[1] | Should -BeGreaterThan ($widths[0] * 1.2)
    }

    It 'sizes columns by body and header text without losing width to rounding' {
        # Lengths 6 (minimum), 96 (maximum) and 24 give weights of 1:4:2.
        $description = 'Long description with spaces. ' * 4
        $tableText = @"
| ID | Description | Responsible team contact |
| --- | --- | --- |
| A1 | $description | Jo |
Table: Details
"@
        Get-Section "$tableText`n`n<!-- landscape-begin -->`n`n$($tableText.Replace('Details','More details'))`n`n<!-- landscape-end -->`n" | Out-Null
        $tables = $LastDocument.SelectNodes('//w:tbl', $LastNs)
        $tables.Count | Should -Be 2
        $textWidths = @(9648, 13248) # 6.7 and 9.2 inches in the sample template
        for ($i = 0; $i -lt 2; $i++) {
            $widths = @($tables[$i].SelectNodes('w:tblGrid/w:gridCol', $LastNs) |
                ForEach-Object { [int] $_.GetAttribute('w', $WordNs) })
            ($widths | Measure-Object -Sum).Sum | Should -Be $textWidths[$i]
            [Math]::Round($widths[1] / $widths[0], 2) | Should -Be 4
            [Math]::Round($widths[2] / $widths[0], 2) | Should -Be 2
            foreach ($row in $tables[$i].SelectNodes('w:tr', $LastNs)) {
                @($row.SelectNodes('w:tc/w:tcPr/w:tcW', $LastNs) |
                    ForEach-Object { [int] $_.GetAttribute('w', $WordNs) }) | Should -Be $widths
            }
        }
    }

    It 'restarts page numbers only at the start of the body, so they run on through landscape pages' {
        $template = New-SectionTemplate
        $sections = @(Get-Section "Before.`n`n<!-- landscape-begin -->`n`n$Table`n<!-- landscape-end -->`n`nAfter.`n" $template)
        $body = $sections[-3..-1]
        @($body.Start) | Should -Be @(1, $null, $null)
        @($body.TitlePage) | Should -Be @($true, $false, $false)
    }

    It 'adds no empty portrait section when the landscape pages start the body or end the document' {
        $before = @(Get-Section "Text.`n")
        # This document has no heading before the landscape part, so the landscape part is the first thing in the body.
        $start = @(Get-Section "<!-- landscape-begin -->`n`n$Table`n<!-- landscape-end -->`n`nAfter.`n" $Config "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n`n")
        $start.Count | Should -Be ($before.Count + 1)
        @($start[-2..-1].Landscape) | Should -Be @($true, $false)
        $end = @(Get-Section "Before.`n`n<!-- landscape-begin -->`n`n$Table`n<!-- landscape-end -->`n")
        $end.Count | Should -Be ($before.Count + 1)
        @($end[-2..-1].Landscape) | Should -Be @($false, $true)
    }

    It 'adds no blank page for a page break next to a landscape part' {
        Get-Section "Before.`n`n<!-- pagebreak -->`n`n<!-- landscape-begin -->`n`n$Table`n<!-- landscape-end -->`n`n<!-- pagebreak -->`n`nAfter.`n" | Out-Null
        # The section break now starts the body.
        @($LastDocument.SelectNodes('//w:p[w:pPr/w:pageBreakBefore]', $LastNs) | ForEach-Object InnerText) | Should -BeNullOrEmpty
    }

    It 'can have several landscape parts' {
        $text = "A.`n`n<!-- landscape-begin -->`n`n$Table`n<!-- landscape-end -->`n`nB.`n`n<!-- landscape-begin -->`n`nWide text.`n`n<!-- landscape-end -->`n`nC.`n"
        $sections = @(Get-Section $text)
        @($sections[-5..-1].Landscape) | Should -Be @($false, $true, $false, $true, $false)
    }

    It 'reports markers without a partner, an empty landscape part, and markers inside a list' {
        $problems = Get-CheckProblem "<!-- landscape-end -->`n`nText.`n`n<!-- landscape-begin -->`n`n<!-- landscape-end -->`n`n- Item`n`n  <!-- landscape-begin -->`n`n<!-- landscape-begin -->`n`nText.`n"
        @($problems.line) | Should -Be @(9, 13, 19, 21)
        $problems[0].message | Should -Match 'no <!-- landscape-begin --> line above'
        $problems[1].message | Should -Match 'nothing between'
        $problems[2].message | Should -Match 'inside a list'
        $problems[3].message | Should -Match 'no <!-- landscape-end --> line after'
    }

    It 'reports a begin line followed by another begin line' {
        $problems = Get-CheckProblem "<!-- landscape-begin -->`n`nA.`n`n<!-- landscape-begin -->`n`nB.`n`n<!-- landscape-end -->`n"
        @($problems.line) | Should -Be @(9)
        $problems[0].message | Should -Match 'before the next begin line'
    }

    It 'treats the markers inside a code block as ordinary text' {
        $problems = Get-CheckProblem "``````text`n<!-- landscape-begin -->`n``````"
        $problems.Count | Should -Be 0
    }
}

Describe 'Appendix page numbering' {
    It 'restarts once per appendix and carries the chapter across landscape sections' {
        $sections = @(Get-Section @'
# Body

# Appendix: Routes

<!-- landscape-begin -->

Wide material.

<!-- landscape-end -->

More text.

# Appendix: Codes

Last.
'@)
        $tail = $sections[-5..-1]
        @($tail.Landscape) | Should -Be @($false,$false,$true,$false,$false)
        @($tail.Start) | Should -Be @(1,1,$null,$null,1)
        $pages = $LastDocument.SelectNodes('//w:sectPr/w:pgNumType[@w:chapStyle="1" and @w:chapSep="hyphen"]', $LastNs)
        $pages.Count | Should -Be 4
    }
}
