# Run from md-word: Invoke-Pester ./tests

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    $script:Header = "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n`n# Kept`n`n"

    function script:New-Document([string] $Text) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Header + $Text, [Text.UTF8Encoding]::new($false))
        $markdown
    }

    # Returns the text of every paragraph in the Word file's body.
    function script:Get-WordText([string] $Text) {
        $markdown = New-Document $Text
        $output = [IO.Path]::ChangeExtension($markdown, '.docx')
        & $Converter -Markdown $markdown -TemplateConfig $Config -NoReviewFile -Output $output -InformationAction SilentlyContinue
        $zip = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            try { $document = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
        } finally { $zip.Dispose() }
        $ns = [Xml.XmlNamespaceManager]::new($document.NameTable)
        $ns.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
        @($document.SelectNodes('//w:body//w:p', $ns) | ForEach-Object { $_.InnerText })
    }

    function script:Get-CheckProblem([string] $Text) {
        @((& pwsh -NoProfile -File $Converter -Markdown (New-Document $Text) -TemplateConfig $Config -NoReviewFile -Check | ConvertFrom-Json).problems)
    }
}

Describe 'Text left out of Word' {
    It 'leaves out everything between the markers, without checking it' {
        $text = Get-WordText "<!-- word-exclude-begin -->`n`n# Contents`n`n- [Kept](#kept)`n<u>not checked</u>`n`n<!-- word-exclude-end -->`n`nBody text.`n"
        $text | Should -Contain 'Body text.'
        $text | Should -Not -Contain 'Contents'
        ($text -join ' ') | Should -Not -Match 'word-exclude|not checked'
    }

    It 'handles several blocks, and markers indented in a list' {
        $text = Get-WordText "One.`n<!-- word-exclude-begin -->`nGone.`n<!-- word-exclude-end -->`nTwo.`n`n- Item`n  <!-- word-exclude-begin -->`n  Also gone.`n  <!-- word-exclude-end -->`n"
        # A comment line ends a paragraph in the VS Code preview, so these are two paragraphs there too.
        $text | Should -Contain 'One.'
        $text | Should -Contain 'Two.'
        ($text -join ' ') | Should -Not -Match 'gone'
    }

    It 'keeps markers inside a code block as ordinary text' {
        $text = Get-WordText "~~~`n<!-- word-exclude-begin -->`n~~~`n`nAfter.`n"
        ($text -join ' ') | Should -Match '<!-- word-exclude-begin -->'
        $text | Should -Contain 'After.'
    }

    It 'keeps the line numbers of later problems' {
        $problems = Get-CheckProblem "<!-- word-exclude-begin -->`nA`nB`n<!-- word-exclude-end -->`n<u>x</u>`n"
        $problems.Count | Should -Be 1
        $problems[0].line | Should -Be 13
    }

    It 'stops on <Case>' -ForEach @(
        @{ Case = 'a begin without an end'; Text = "<!-- word-exclude-begin -->`nText.`n"; Line = 9; Expected = 'no <!-- word-exclude-end --> line after it' }
        @{ Case = 'an end without a begin'; Text = "Text.`n<!-- word-exclude-end -->`n"; Line = 10; Expected = 'no <!-- word-exclude-begin --> line above it' }
        @{ Case = 'a second begin before the end'; Text = "<!-- word-exclude-begin -->`nA`n<!-- word-exclude-begin -->`nB`n<!-- word-exclude-end -->`n"; Line = 9; Expected = 'before the next begin line' }
    ) {
        $problems = Get-CheckProblem $Text
        $problems.Count | Should -Be 1
        $problems[0].line | Should -Be $Line
        $problems[0].message | Should -Match ([regex]::Escape($Expected))
    }

    It 'still checks the rest of the file when an end is missing' {
        $problems = Get-CheckProblem "<!-- word-exclude-begin -->`nText.`n`n<u>x</u>`n"
        @($problems.line) | Should -Be @(9, 12)
    }
}
