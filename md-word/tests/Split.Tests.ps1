# Run from md-word: Invoke-Pester ./tests

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'

    # Writes a main file that lists its parts, and the parts, in a new folder. Returns the main file's path.
    function script:New-SplitDocument([string[]] $Sections, [hashtable] $Parts, [string] $MainBody = '', [string] $Extra = '') {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $list = ($Sections | ForEach-Object { "  - $_" }) -join "`n"
        $main = Join-Path $folder 'main.md'
        [IO.File]::WriteAllText($main, "---`ntitle: A`nrelease: 1.0`nmarking: B`nsections:`n$list`n$Extra---`n$MainBody")
        foreach ($name in $Parts.Keys) {
            $path = Join-Path $folder $name
            New-Item -ItemType Directory -Force (Split-Path $path) | Out-Null
            [IO.File]::WriteAllText($path, $Parts[$name])
        }
        $main
    }

    function script:Get-CheckProblem([string] $Main) {
        @((& pwsh -NoProfile -File $Converter -Markdown $Main -TemplateConfig $Config -Check | ConvertFrom-Json).problems |
            ForEach-Object { "$($_.file) $($_.line): $($_.message)" })
    }

    function script:Get-WordText([string] $Main) {
        $output = [IO.Path]::ChangeExtension($Main, '.docx')
        & $Converter -Markdown $Main -TemplateConfig $Config -Output $output -InformationAction SilentlyContinue
        $zip = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            try { $document = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
            $media = @($zip.Entries | Where-Object FullName -like 'word/media/*').Count
        } finally { $zip.Dispose() }
        $ns = [Xml.XmlNamespaceManager]::new($document.NameTable)
        $ns.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
        $start = $false
        $text = foreach ($p in $document.SelectNodes('//w:body/w:p', $ns)) {
            if ($p.InnerText -eq 'First') { $start = $true }
            if ($start) { ($p.SelectNodes('.//w:t', $ns) | ForEach-Object InnerText) -join '' }
        }
        @{ Text = @($text); Media = $media }
    }
}

Describe 'Split documents' {
    It 'joins the parts in the order listed, with names and images working across them' {
        Copy-Item (Join-Path $PSScriptRoot '../assets/request-handoff.png') $TestDrive
        $main = New-SplitDocument @('b/second.md', 'a/first.md') @{
            'a/first.md' = "# Third`n`nBack to [@first].`n"
            'b/second.md' = "# First`n`nSee [@a-picture] and [@third].`n`n![Pic](images/pic.png)`nFigure: A picture`n"
        }
        New-Item -ItemType Directory (Join-Path (Split-Path $main) 'b/images') | Out-Null
        Copy-Item (Join-Path $TestDrive 'request-handoff.png') (Join-Path (Split-Path $main) 'b/images/pic.png')
        $word = Get-WordText $main
        $word.Text | Should -Be @('First', 'See Figure 1 and Third.', '', 'Figure 1. A picture', 'Third', 'Back to First.')
        $word.Media | Should -Be 1
    }

    It 'reports each problem in its own file, at its own line' {
        $main = New-SplitDocument @('one.md', 'two.md') @{
            'one.md' = "# One`n`n<u>x</u>`n"
            'two.md' = "# Two`n`nText.`n`n[@nothing]`n"
        }
        Get-CheckProblem $main | Should -Be @(
            'one.md 3: HTML is not supported: <u>. Use Markdown instead.'
            "two.md 5: No table, figure or heading is named 'nothing'."
        )
    }

    It 'keeps a list or unclosed code block from running into the next part' {
        $main = New-SplitDocument @('one.md', 'two.md') @{
            'one.md' = "1. Step`n`n``````text`ncode`n"
            'two.md' = "   Indented, but a new file.`n`n# Two`n"
        }
        Get-CheckProblem $main | Should -Be @('one.md 3: The code block has no closing ``` line. Add one after the last line of code.')
    }

    It 'names both files when two items share a referenced name' {
        $main = New-SplitDocument @('one.md', 'two.md') @{ 'one.md' = "# Same`n`nSee [@same].`n"; 'two.md' = "Text.`n`n# Same`n" }
        Get-CheckProblem $main | Should -Be @("one.md 3: More than one item is named 'same', on line 1 and line 3 of two.md. Reword one of them, so it is clear which one this refers to.")
    }

    It 'stops on <Case>' -ForEach @(
        @{ Case = 'a missing part'; Sections = @('one.md', 'gone.md'); Parts = @{ 'one.md' = "# One`n" }; Expected = "main.md 7: The part 'gone.md' was not found. Paths are relative to main.md." }
        @{ Case = 'a part listed twice'; Sections = @('one.md', './one.md'); Parts = @{ 'one.md' = "# One`n" }; Expected = "main.md 7: './one.md' is listed more than once. Each part can appear only once." }
        @{ Case = 'the main file listed as a part'; Sections = @('one.md', 'main.md'); Parts = @{ 'one.md' = "# One`n" }; Expected = "main.md 7: 'main.md' is the main file itself. List only the parts." }
        @{ Case = 'frontmatter in a part'; Sections = @('one.md'); Parts = @{ 'one.md' = "---`ntitle: B`n---`n# One`n" }; Expected = 'one.md 1: Only the main file, main.md, has frontmatter. Move these fields there, or remove them.' }
        @{ Case = 'an unclosed exclude block in a part'; Sections = @('one.md', 'two.md'); Parts = @{ 'one.md' = "# One`n<!-- word-exclude-begin -->`n"; 'two.md' = "<!-- word-exclude-end -->`n# Two`n" }; Expected = @('one.md 2: This <!-- word-exclude-begin --> line has no <!-- word-exclude-end --> line after it, so the rest of the file would be left out of Word. Add one where the left-out text ends.', 'two.md 1: This <!-- word-exclude-end --> line has no <!-- word-exclude-begin --> line above it.') }
    ) {
        Get-CheckProblem (New-SplitDocument $Sections $Parts) | Should -Be $Expected
    }

    It 'stops when the main file has text of its own' {
        Get-CheckProblem (New-SplitDocument @('one.md') @{ 'one.md' = "# One`n" } "`nStray text.`n") |
            Should -Be @('main.md 9: This main file lists its sections, so it has no text of its own. Move this text into one of the section files.')
    }

    It 'stops when sections is not a list' {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $main = Join-Path $folder 'main.md'
        [IO.File]::WriteAllText($main, "---`ntitle: A`nrelease: 1.0`nmarking: B`nsections: one.md`n---`n# Text`n")
        Get-CheckProblem $main | Should -Be @("main.md 5: 'sections' must be a list of file names, each on its own line starting with '- '.")
    }

    It 'says that appendices are not supported yet' {
        Get-CheckProblem (New-SplitDocument @('one.md') @{ 'one.md' = "# One`n" } '' "appendices:`n  - a.md`n") |
            Should -Be @('main.md 7: Appendices are not supported yet. List the appendix files under sections for now.')
    }
}
