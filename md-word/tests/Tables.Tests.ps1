# Run from md-word: Invoke-Pester ./tests

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    $script:Header = "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n`n# Start`n`n"
    $script:WordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    # A copy of the template settings with table captions below the table.
    function script:New-CaptionBelowConfig {
        $data = Get-Content -Raw $Config | ConvertFrom-Json
        $data.template = Join-Path (Split-Path $Config) $data.template
        $data.captions.table.position = 'below'
        $path = Join-Path $TestDrive "below-$([guid]::NewGuid()).json"
        $data | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath $path
        $path
    }

    # Converts the text and returns the document, with $script:Ns set for queries.
    function script:Convert-Text([string] $Text, [string] $ConfigPath = $Config) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Header + $Text, [Text.UTF8Encoding]::new($false))
        $output = Join-Path $folder 'doc.docx'
        & $Converter -Markdown $markdown -TemplateConfig $ConfigPath -NoReviewFile -Output $output -InformationAction SilentlyContinue
        $zip = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            try { $document = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
        } finally { $zip.Dispose() }
        $script:Ns = [Xml.XmlNamespaceManager]::new($document.NameTable)
        $Ns.AddNamespace('w', $WordNs)
        $document
    }

    # For each row of the body's only table: whether every paragraph in it keeps with the next.
    function script:Get-RowKeep($Document) {
        foreach ($row in $Document.SelectNodes('//w:body/w:tbl/w:tr', $Ns)) {
            $paragraphs = @($row.SelectNodes('.//w:p', $Ns))
            @($paragraphs | Where-Object { $_.SelectSingleNode('w:pPr/w:keepNext', $Ns) }).Count -eq $paragraphs.Count
        }
    }

    function script:Get-Caption($Document) {
        $Document.SelectSingleNode("//w:body/w:p[w:pPr/w:pStyle/@w:val='TableCaption']", $Ns)
    }

    $script:ThreeRows = "| Name | Value |`n| --- | --- |`n| a | 1 |`n| b | 2 |`n| c | 3 |`nTable: Values`n"
}

Describe 'Table layout' {
    Context 'keeping a table together with its caption and header' {
        It 'keeps a caption above the table with the table' {
            $document = Convert-Text $ThreeRows
            $caption = Get-Caption $document
            $caption.SelectSingleNode('w:pPr/w:keepNext', $Ns) | Should -Not -BeNullOrEmpty
            $caption.NextSibling.LocalName | Should -Be 'tbl'
        }

        It 'keeps the header row with the first body row, and nothing else, when the caption is above' {
            Get-RowKeep (Convert-Text $ThreeRows) | Should -Be @($true, $false, $false, $false)
        }

        It 'still repeats the header row and keeps rows from splitting' {
            $document = Convert-Text $ThreeRows
            $rows = @($document.SelectNodes('//w:body/w:tbl/w:tr', $Ns))
            $rows[0].SelectSingleNode('w:trPr/w:tblHeader', $Ns) | Should -Not -BeNullOrEmpty
            @($rows | Where-Object { !$_.SelectSingleNode('w:trPr/w:cantSplit', $Ns) }) | Should -BeNullOrEmpty
            @($rows[1..3] | Where-Object { $_.SelectSingleNode('w:trPr/w:tblHeader', $Ns) }) | Should -BeNullOrEmpty
        }

        It 'keeps the last row with a caption below the table' {
            $document = Convert-Text $ThreeRows (New-CaptionBelowConfig)
            Get-RowKeep $document | Should -Be @($true, $false, $false, $true)
            $caption = Get-Caption $document
            $caption.PreviousSibling.LocalName | Should -Be 'tbl'
            $caption.SelectSingleNode('w:pPr/w:keepNext', $Ns) | Should -BeNullOrEmpty
        }

        It 'does not keep a header-only table with the paragraph after it' {
            Get-RowKeep (Convert-Text "| Name | Value |`n| --- | --- |`nTable: Empty`n") | Should -Be @($false)
        }
    }

    Context 'column widths' {
        BeforeAll {
            function script:Get-Width($Document) {
                @($Document.SelectNodes('//w:body/w:tbl/w:tblGrid/w:gridCol', $Ns) | ForEach-Object { [int] $_.GetAttribute('w', $WordNs) })
            }
            # The share each column had before minimum widths: proportional to the square root of its longest cell.
            function script:Get-Proportional([int[]] $Lengths, [double] $Inches = 6.7) {
                $weights = $Lengths | ForEach-Object { [Math]::Sqrt([Math]::Min(96, [Math]::Max(6, $_))) }
                $total = ($weights | Measure-Object -Sum).Sum
                $cumulative = 0.0; $left = 0
                foreach ($weight in $weights) {
                    $cumulative += $weight
                    $right = [int] [Math]::Round($Inches * 1440 * $cumulative / $total)
                    $right - $left
                    $left = $right
                }
            }
            $script:TableWidth = [int] (6.7 * 1440)
        }

        It 'keeps proportional widths when every word fits' {
            $sentence = 'The service restarts after the configuration file changes on any server'
            $widths = Get-Width (Convert-Text "| ID | Description |`n| --- | --- |`n| 7 | $sentence |`nTable: Plain`n")
            $widths | Should -Be @(Get-Proportional 6, $sentence.Length)
            ($widths | Measure-Object -Sum).Sum | Should -Be $TableWidth
        }

        It 'widens a column so its longest word is not broken' {
            $address = 'https://downloads.example.com/agents/release/current/installer.msi'
            $text = "| Name | Notes | Location |`n| --- | --- | --- |`n| Agent installer for servers | Use the current release on every server in the group | $address |`nTable: Addresses`n"
            $widths = Get-Width (Convert-Text $text)
            $proportional = @(Get-Proportional 27, 52, $address.Length)
            $widths[2] | Should -BeGreaterThan $proportional[2]
            $widths[2] | Should -BeGreaterOrEqual ([Math]::Min(0.45 * $TableWidth, $address.Length * 115 + 216) - 1)
            $widths[0] | Should -BeLessThan $proportional[0]
            $widths[1] | Should -BeLessThan $proportional[1]
            ($widths | Measure-Object -Sum).Sum | Should -Be $TableWidth
        }

        It 'lets a hyphenated word wrap at its hyphens' {
            $joined = 'short-words-joined-by-many-hyphens-into-one-long-line'
            Get-Width (Convert-Text "| Name | Value |`n| --- | --- |`n| a | $joined |`nTable: Hyphens`n") | Should -Be @(Get-Proportional 6, $joined.Length)
        }

        It 'scales the minimums down when the long words cannot all fit' {
            $word = 'x' * 40
            $text = "| A | B | C |`n| --- | --- | --- |`n| $word | $word | $word |`nTable: Crowded`n"
            $widths = Get-Width (Convert-Text $text)
            ($widths | Measure-Object -Sum).Sum | Should -Be $TableWidth
            ($widths | Measure-Object -Maximum).Maximum - ($widths | Measure-Object -Minimum).Minimum | Should -BeLessOrEqual 1
        }

        It 'uses the landscape width for minimums on a landscape page' {
            $address = 'https://downloads.example.com/agents/release/current/installer.msi'
            $text = "<!-- landscape-begin -->`n`n| Name | Notes | Location |`n| --- | --- | --- |`n| Agent installer for servers | Use the current release on every server in the group | $address |`nTable: Wide`n`n<!-- landscape-end -->`n"
            $widths = Get-Width (Convert-Text $text)
            $total = ($widths | Measure-Object -Sum).Sum
            $total | Should -BeGreaterThan $TableWidth
            $widths[2] | Should -BeGreaterOrEqual ([Math]::Min(0.45 * $total, $address.Length * 115 + 216) - 1)
            $widths[2] | Should -BeGreaterThan (0.45 * $TableWidth)
        }
    }
}

