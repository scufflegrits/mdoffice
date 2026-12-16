# Run from md-word: Invoke-Pester ./tests

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    # The text under test starts on line 9.
    $script:Header = "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n`n# Text`n`n"
    $script:WordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    # Converts the text and returns each body paragraph after the heading, as its runs and their formats.
    function script:ConvertTo-InlineParagraph([string] $Text, [string] $ConfigPath = $Config) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $markdown = Join-Path $folder 'doc.md'
        $output = Join-Path $folder 'doc.docx'
        [IO.File]::WriteAllText($markdown, $Header + $Text, [Text.UTF8Encoding]::new($false))
        & $Converter -Markdown $markdown -TemplateConfig $ConfigPath -NoReviewFile -Output $output -InformationAction SilentlyContinue
        $zip = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            $read = { param($name) $reader = [IO.StreamReader]::new($zip.GetEntry($name).Open()); try { [xml] $reader.ReadToEnd() } finally { $reader.Dispose() } }
            $document = & $read 'word/document.xml'
            $relations = & $read 'word/_rels/document.xml.rels'
        } finally { $zip.Dispose() }
        $targets = @{}
        foreach ($relation in $relations.DocumentElement.ChildNodes) { $targets[$relation.GetAttribute('Id')] = $relation }
        $ns = [Xml.XmlNamespaceManager]::new($document.NameTable)
        $ns.AddNamespace('w', $WordNs)
        $paragraphs = @($document.SelectNodes('//w:body/w:p', $ns))
        $start = [array]::FindIndex($paragraphs, [Predicate[object]] { param($p) $p.InnerText -eq 'Text' }) + 1
        foreach ($p in $paragraphs[$start..($paragraphs.Count - 1)]) {
            $runs = foreach ($run in $p.SelectNodes('.//w:r', $ns)) {
                $link = $run.ParentNode
                $relation = if ($link.LocalName -eq 'hyperlink') { $targets[$link.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')] }
                [pscustomobject] @{
                    Text = $run.InnerText
                    Break = $null -ne $run.SelectSingleNode('w:br', $ns)
                    Bold = $null -ne $run.SelectSingleNode('w:rPr/w:b', $ns)
                    Italic = $null -ne $run.SelectSingleNode('w:rPr/w:i', $ns)
                    Strike = $null -ne $run.SelectSingleNode('w:rPr/w:strike', $ns)
                    Code = $null -ne $run.SelectSingleNode('w:rPr/w:rFonts', $ns)
                    Style = if ($style = $run.SelectSingleNode('w:rPr/w:rStyle', $ns)) { $style.GetAttribute('val', $WordNs) }
                    Link = if ($relation) { $relation.GetAttribute('Target') }
                    External = if ($relation) { $relation.GetAttribute('TargetMode') }
                }
            }
            [pscustomobject] @{ Text = $p.InnerText; Runs = @($runs) }
        }
    }

    function script:Get-CheckProblem([string] $Text) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Header + $Text, [Text.UTF8Encoding]::new($false))
        @((& pwsh -NoProfile -File $Converter -Markdown $markdown -TemplateConfig $Config -NoReviewFile -Check | ConvertFrom-Json).problems)
    }

    # The runs with the given format, as their text.
    function script:Select-Run($Paragraph, [string] $Format) {
        @($Paragraph.Runs | Where-Object $Format | ForEach-Object Text)
    }
}

Describe 'Emphasis' {
    It 'reads bold, italics and strikethrough written with stars, underscores or tildes' {
        $p = @(ConvertTo-InlineParagraph "**a** __b__ *c* _d_ ***e*** ___f___ ~~g~~`n")[0]
        $p.Text | Should -Be 'a b c d e f g'
        Select-Run $p Bold | Should -Be @('a', 'b', 'e', 'f')
        Select-Run $p Italic | Should -Be @('c', 'd', 'e', 'f')
        Select-Run $p Strike | Should -Be @('g')
    }

    It 'nests italics inside bold' {
        $p = @(ConvertTo-InlineParagraph "**bold *both* bold**`n")[0]
        $p.Text | Should -Be 'bold both bold'
        Select-Run $p Bold | Should -Be @('bold ', 'both', ' bold')
        Select-Run $p Italic | Should -Be @('both')
    }

    It 'leaves stars and underscores alone where Markdown does' {
        $p = @(ConvertTo-InlineParagraph "2 * 3 * 4, snake_case_name and a ~single~ tilde`n")[0]
        $p.Text | Should -Be '2 * 3 * 4, snake_case_name and a ~single~ tilde'
        @($p.Runs | Where-Object { $_.Italic -or $_.Bold -or $_.Strike }).Count | Should -Be 0
    }

    It 'leaves a mark with no partner as typed' {
        (ConvertTo-InlineParagraph "A **lonely mark`n")[0].Text | Should -Be 'A **lonely mark'
    }
}

Describe 'Escapes, entities and code' {
    It 'shows an escaped character as typed, without formatting' {
        $p = @(ConvertTo-InlineParagraph ('\*a\* \_b\_ \\ \# \[c\] \`' + "`n"))[0]
        $p.Text | Should -Be '*a* _b_ \ # [c] `'
        @($p.Runs | Where-Object Italic).Count | Should -Be 0
    }

    It 'keeps a backslash that escapes nothing' {
        (ConvertTo-InlineParagraph "C:\Tracker\logs`n")[0].Text | Should -Be 'C:\Tracker\logs'
    }

    It 'shows entities as their symbols' {
        (ConvertTo-InlineParagraph "&amp; &lt; &copy; &deg; &#169; &#xA9; &nosuch;`n")[0].Text | Should -Be ('& < {0} {1} {0} {0} &nosuch;' -f [char] 0xA9, [char] 0xB0)
    }

    It 'reads code with double backticks, and keeps everything inside code as typed' {
        $p = @(ConvertTo-InlineParagraph ('``a ` b`` and ``**not bold** &amp; \*``' + "`n"))[0]
        Select-Run $p Code | Should -Be @('a ` b', '**not bold** &amp; \*')
        @($p.Runs | Where-Object Bold).Count | Should -Be 0
    }

    It 'shows a backtick with no partner as typed' {
        (ConvertTo-InlineParagraph "One `` alone`n")[0].Text | Should -Be 'One ` alone'
    }
}

Describe 'Line breaks' {
    It 'breaks the line after a backslash or two spaces, and joins other lines with a space' {
        $p = @(ConvertTo-InlineParagraph "One\`nTwo  `nThree`nFour`n")[0]
        $p.Text | Should -Be 'OneTwoThree Four'
        @($p.Runs | Where-Object Break).Count | Should -Be 2
    }

    It 'ignores a break at the end of a paragraph' {
        $p = @(ConvertTo-InlineParagraph "Last  `n`nNext`n")
        $p[0].Text | Should -Be 'Last'
        @($p[0].Runs | Where-Object Break).Count | Should -Be 0
    }

    It 'breaks lines inside a step' {
        $p = @(ConvertTo-InlineParagraph "1. Name\`n   Address`n")[0]
        @($p.Runs | Where-Object Break).Count | Should -Be 1
    }
}

Describe 'Links' {
    It 'makes web and email links into Word hyperlinks with the template''s link style' {
        $text = "[inline](https://example.com/a ""Title"") <https://example.com/b> https://example.com/c. www.example.com <help@example.com>`n"
        $p = @(ConvertTo-InlineParagraph $text)[0]
        $p.Text | Should -Be 'inline https://example.com/b https://example.com/c. www.example.com help@example.com'
        $links = @($p.Runs | Where-Object Link)
        @($links.Text) | Should -Be @('inline', 'https://example.com/b', 'https://example.com/c', 'www.example.com', 'help@example.com')
        @($links.Link) | Should -Be @('https://example.com/a', 'https://example.com/b', 'https://example.com/c', 'http://www.example.com', 'mailto:help@example.com')
        @($links.External | Select-Object -Unique) | Should -Be @('External')
        @($links.Style | Select-Object -Unique) | Should -Be @('Hyperlink')
    }

    It 'uses links defined elsewhere in the file, and leaves the definitions out of Word' {
        $p = @(ConvertTo-InlineParagraph "[Full][Site], [site][] and [SITE].`n`n[site]: https://example.com/defined`n")
        $p.Count | Should -Be 1
        $p[0].Text | Should -Be 'Full, site and SITE.'
        @($p[0].Runs | Where-Object Link | ForEach-Object Link) | Should -Be @('https://example.com/defined', 'https://example.com/defined', 'https://example.com/defined')
    }

    It 'keeps formatting inside a link' {
        $p = @(ConvertTo-InlineParagraph "[**bold** link](https://example.com)`n")[0]
        Select-Run $p Bold | Should -Be @('bold')
        @($p.Runs | Where-Object Link).Count | Should -Be 2
    }

    It 'leaves square brackets that are not a link as typed' {
        (ConvertTo-InlineParagraph "Press [Enter] to go on.`n")[0].Text | Should -Be 'Press [Enter] to go on.'
    }

    It 'stores each address once' {
        $p = @(ConvertTo-InlineParagraph "[a](https://example.com) [b](https://example.com)`n")[0]
        @($p.Runs | Where-Object Link).Count | Should -Be 2
    }

    It 'reports a link to a file or heading, and a name that is not defined' {
        $problems = Get-CheckProblem "[a](other.md)`n`n[b](#install)`n`n[c][missing]`n"
        @($problems.line) | Should -Be @(9, 11, 13)
        $problems[0].message | Should -Match 'would not work in Word'
        $problems[1].message | Should -Match '\[@name\]'
        $problems[2].message | Should -Match 'No link is defined as \[missing\]'
    }

    It 'reports a name defined twice with different addresses' {
        $problems = Get-CheckProblem "Text.`n`n[a]: https://example.com/one`n[a]: https://example.com/two`n"
        @($problems.line) | Should -Be @(12)
    }

    It 'reads a link that starts a line as text, not HTML' {
        (ConvertTo-InlineParagraph "<https://example.com> is the site.`n")[0].Text | Should -Be 'https://example.com is the site.'
    }
}

Describe 'References written as text' {
    It 'treats an escaped reference, or one inside code, as ordinary text' {
        $p = @(ConvertTo-InlineParagraph ('\[@nothing] and ``[@code]`` stay.' + "`n"))[0]
        $p.Text | Should -Be '[@nothing] and [@code] stay.'
    }
}

Describe 'Plain text from formatted text' {
    It 'leaves the formatting out of captions and their names' {
        $text = "Open [@two-more].`n`n| A |`n| --- |`n| 1 |`nTable: *Two* &amp; more`n"
        $p = @(ConvertTo-InlineParagraph $text)
        # The paragraph text includes Word's field code, REF and its bookmark, before the shown number.
        $p[0].Text -replace ' REF _Ref[0-9]+ \\h ', '' | Should -Be 'Open Table 1.'
        ($p | Where-Object { $_.Text -like 'Table *' }).Text -replace ' SEQ Table \\\* ARABIC ', '' | Should -Be 'Table 1. Two & more'
    }
}
