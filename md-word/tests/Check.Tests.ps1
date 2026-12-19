# Run from md-word: Invoke-Pester ./tests

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    $script:Header = "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n"

    # Runs the converter in its own PowerShell, so the exit code is real. Returns the exit code, output and folder.
    function script:Invoke-Converter([string] $Text, [string[]] $Arguments) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        Copy-Item -Recurse (Join-Path $PSScriptRoot '../../testdocs/assets') $folder
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Text, [Text.UTF8Encoding]::new($false))
        $output = & pwsh -NoProfile -File $Converter -Markdown $markdown -TemplateConfig $Config -NoReviewFile @Arguments 2>&1
        @{ Code = $LASTEXITCODE; Output = ($output | Out-String).Trim(); Folder = $folder }
    }

    function script:Invoke-Check([string] $Text) {
        $run = Invoke-Converter $Text @('-Check')
        $run.Problems = @(($run.Output | ConvertFrom-Json).problems)
        $run
    }

    # A document with one of each kind of problem, and the lines they are on.
    $script:Messy = $Header + @'

# Mistakes

| Port | Purpose |
| --- | --- | --- |
| 443 | Web | extra |
Table: Header wrong

| A | B |
| --- | --- |
| 1 | 2 | 3 |
| 4 |
Table: Two short or long rows

| A | B |
| --- | --- |
| 1 | 2 |

Text after a table with no caption.

![Missing](assets/not-here.png)

![](assets/request-handoff.png)

See ![inline](assets/request-handoff.png) here.

Some <u>underlined</u> text.

######## Too deep

Text that is fine.
'@
    $script:MessyLines = @(9, 16, 17, 20, 26, 28, 30, 32, 34)
}

Describe 'Check mode' {
    It 'lists every problem with its line, and creates nothing' {
        $run = Invoke-Check $Messy
        $run.Code | Should -Be 2
        @($run.Problems.line) | Should -Be $MessyLines
        $run.Problems | ForEach-Object { $_.file | Should -Be 'doc.md'; $_.message | Should -Not -BeNullOrEmpty }
        $run.Problems[2].message | Should -Be 'This table row has 1 cell, but the header has 2.'
        @(Get-ChildItem $run.Folder -Filter '*.docx').Count | Should -Be 0
    }

    It 'reports a bad table header once, not once for every row' {
        $run = Invoke-Check $Messy
        @($run.Problems | Where-Object { $_.line -ge 9 -and $_.line -le 12 }).Count | Should -Be 1
    }

    It 'returns an empty list and exit code 0 for a good document' {
        $run = Invoke-Check ($Header + "# Fine`n`nText.`n")
        $run.Code | Should -Be 0
        $run.Problems.Count | Should -Be 0
    }

    It 'lists frontmatter problems with the body problems' {
        $run = Invoke-Check ("---`ntitle: A`nauthor: C`nrelease: ~`n---`n`n# Heading`n`n######## Deep`n")
        $run.Code | Should -Be 2
        @($run.Problems | ForEach-Object { "$($_.line) $($_.message)" }) | Should -Be @(
            "1 The frontmatter has no 'marking'. Add a line such as 'marking: ...' between the --- lines."
            "3 Unknown field 'author'. The fields are title, release, marking, status, document_number, prepared_by, approved_by, sections, appendices."
            "4 'release' must be a single line of text."
            '9 Headings support at most 7 levels. Use 1 to 7 # characters.'
        )
    }

    It 'does not need an output path, and ignores an existing Word file' {
        $run = Invoke-Converter ($Header + "# Fine`n") @('-Check', '-Output', 'not-a-word-file.txt')
        $run.Code | Should -Be 0
    }

    It 'returns exit code 1 when the check itself cannot run' {
        $run = Invoke-Converter ($Header + "# Fine`n") @('-Check')
        $broken = Join-Path $run.Folder 'broken.json'
        Set-Content $broken '{ "template": "missing.docx" }'
        & pwsh -NoProfile -File $Converter -Markdown (Join-Path $run.Folder 'doc.md') -TemplateConfig $broken -NoReviewFile -Check 2>&1 | Out-Null
        $LASTEXITCODE | Should -Be 1
    }
}

Describe 'Converting a document with problems' {
    It 'lists them all and creates nothing' {
        $run = Invoke-Converter $Messy @()
        $run.Code | Should -Not -Be 0
        $run.Output | Should -Match 'No Word file was created\. Fix these 9 problems'
        # PowerShell may wrap the formatted error between 'line' and its number.
        $message = $run.Output -replace '\r?\n\s*\|\s*', ' '
        foreach ($line in $MessyLines) { $message | Should -Match "doc\.md, line $line\b" }
        @(Get-ChildItem $run.Folder -Filter '*.docx').Count | Should -Be 0
    }
}

Describe 'Markdown the converter cannot show' {
    It 'stops on <Case>, on line <Line>' -ForEach @(
        @{ Case = 'an underlined heading'; Text = "Heading`n======="; Line = 1; Expected = 'Underlined headings' }
        @{ Case = 'a heading underlined with dashes'; Text = "Heading`n---"; Line = 1; Expected = 'Underlined headings' }
        @{ Case = 'a horizontal line of dashes'; Text = "Text.`n`n---"; Line = 3; Expected = 'Horizontal lines' }
        @{ Case = 'dashes straight under a list item'; Text = "- [ ] Told`n---"; Line = 1; Expected = 'Underlined headings' }
        @{ Case = 'dashes under a list item after a blank line'; Text = "- [ ] Told`n`n---"; Line = 3; Expected = 'Horizontal lines' }
        @{ Case = 'a horizontal line of stars'; Text = "* * *"; Line = 1; Expected = 'Horizontal lines' }
        @{ Case = 'a horizontal line of underscores'; Text = "___"; Line = 1; Expected = 'Horizontal lines' }
        @{ Case = 'a footnote'; Text = "Text.[^1]"; Line = 1; Expected = 'Footnotes' }
        @{ Case = 'a footnote definition'; Text = "[^1]: The note."; Line = 1; Expected = 'Footnotes' }
        @{ Case = 'an HTML tag'; Text = "This is <u>underlined</u>."; Line = 1; Expected = 'HTML is not supported: <u>' }
        @{ Case = 'an HTML line break'; Text = "One<br>two"; Line = 1; Expected = 'HTML is not supported: <br>' }
        @{ Case = 'a misspelled comment'; Text = "<!-- pagebrake -->"; Line = 1; Expected = 'does not know the comment <!-- pagebrake -->' }
        @{ Case = 'HTML in a table cell'; Text = "| A | B |`n| --- | --- |`n| <b>1</b> | 2 |`nTable: Cells"; Line = 3; Expected = 'HTML is not supported: <b>' }
        @{ Case = 'a footnote in a heading'; Text = "## Results[^2]"; Line = 1; Expected = 'Footnotes' }
    ) {
        $run = Invoke-Converter ($Header + $Text + "`n`nMore text.`n") @('-Check', '-NoSupplement')
        $run.Problems = @(($run.Output | ConvertFrom-Json).problems)
        $run.Code | Should -Be 2
        @($run.Problems).Count | Should -Be 1
        $run.Problems[0].line | Should -Be ($Line + 5)
        $run.Problems[0].message | Should -Match ([regex]::Escape($Expected))
    }

    It 'allows <Case>' -ForEach @(
        @{ Case = 'web and email addresses in angle brackets'; Text = "See <https://example.com> or <help@example.com>." }
        @{ Case = 'tags and footnotes inside code'; Text = 'Type `<br>` or `[^1]` exactly.' }
        @{ Case = 'a page break'; Text = "Before.`n`n<!-- pagebreak -->`n`nAfter." }
        @{ Case = 'a less-than sign in text'; Text = 'Use a value of 1 < 2 and 3 > 2.' }
    ) {
        (Invoke-Check ($Header + "# Heading`n`n" + $Text + "`n")).Problems.Count | Should -Be 0
    }
}
