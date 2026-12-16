# Run from md-word: Invoke-Pester ./tests

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    $script:Template = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.docx'
    $script:WordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $script:RelNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

    function script:New-Document([string] $Status) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $markdown = Join-Path $folder 'doc.md'
        $line = if ($Status) { "status: $Status`n" } else { '' }
        [IO.File]::WriteAllText($markdown, "---`ntitle: A`nrelease: 1.0`nmarking: B`n$line---`n`n# One`n`nText.`n")
        $markdown
    }

    # Converts and returns, for each section in order, the header parts it names and whether each has the watermark.
    function script:Get-Watermark([string] $Status, [switch] $Draft) {
        $markdown = New-Document $Status
        $output = [IO.Path]::ChangeExtension($markdown, '.docx')
        & $Converter -Markdown $markdown -TemplateConfig $Config -NoReviewFile -Output $output -Draft:$Draft -InformationAction SilentlyContinue
        $zip = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            $read = { param($name) $reader = [IO.StreamReader]::new($zip.GetEntry($name).Open()); try { $reader.ReadToEnd() } finally { $reader.Dispose() } }
            $document = [xml] (& $read 'word/document.xml')
            $relations = [xml] (& $read 'word/_rels/document.xml.rels')
            $types = & $read '[Content_Types].xml'
            $ns = [Xml.XmlNamespaceManager]::new($document.NameTable)
            $ns.AddNamespace('w', $WordNs)
            $targets = @{}
            foreach ($r in $relations.DocumentElement.ChildNodes) { $targets[$r.GetAttribute('Id')] = $r.GetAttribute('Target') }
            $sections = foreach ($section in $document.SelectNodes('//w:sectPr', $ns)) {
                $headers = [ordered] @{}
                foreach ($reference in $section.SelectNodes('w:headerReference', $ns)) {
                    $target = $targets[$reference.GetAttribute('id', $RelNs)]
                    $xml = & $read "word/$target"
                    $headers[$reference.GetAttribute('type', $WordNs)] = @{
                        Target = $target
                        Watermarks = ([regex]::Matches($xml, 'string="DRAFT"')).Count
                        Text = ([xml] $xml).DocumentElement.InnerText
                        Registered = $types -match [regex]::Escape("/word/$target")
                    }
                }
                , $headers
            }
            @{ Sections = @($sections); Headers = @($zip.Entries.FullName -match '^word/header\d+\.xml$') }
        } finally { $zip.Dispose() }
    }

    function script:Get-CheckProblem([string] $Status) {
        @((& pwsh -NoProfile -File $Converter -Markdown (New-Document $Status) -TemplateConfig $Config -NoReviewFile -Check | ConvertFrom-Json).problems)
    }
}

Describe 'Draft watermark' {
    It 'puts DRAFT on every page when status is draft, including the cover, which has no header in the template' {
        $result = Get-Watermark 'draft'
        $result.Sections.Count | Should -Be 3
        @($result.Sections[0].Keys) | Should -Be @('even', 'first', 'default')
        foreach ($section in $result.Sections) {
            foreach ($header in $section.Values) {
                $header.Watermarks | Should -Be 1
                $header.Registered | Should -BeTrue
            }
        }
    }

    It 'adds no visible text to the headers' {
        $result = Get-Watermark 'draft'
        $plain = Get-Watermark
        $result.Sections[0]['default'].Text | Should -BeNullOrEmpty
        $result.Sections[1]['default'].Text | Should -Be $plain.Sections[1]['default'].Text
    }

    It 'adds the watermark with -Draft when the frontmatter has no status' {
        (Get-Watermark -Draft).Sections[1]['default'].Watermarks | Should -Be 1
    }

    It 'adds nothing when there is no status and no -Draft' {
        $result = Get-Watermark
        $result.Sections[0].Count | Should -Be 0
        $result.Sections[1]['default'].Watermarks | Should -Be 0
        $result.Headers.Count | Should -Be 1
    }

    It 'never changes the template file' {
        $before = (Get-FileHash $Template).Hash
        Get-Watermark 'draft' | Out-Null
        (Get-FileHash $Template).Hash | Should -Be $before
    }

    It 'stops when status is anything but draft' {
        $problems = Get-CheckProblem 'final'
        $problems.Count | Should -Be 1
        $problems[0].line | Should -Be 5
        $problems[0].message | Should -Be "'status' can only be draft. Remove the line for a finished document."
    }

    It 'passes the check when status is draft' {
        (Get-CheckProblem 'draft').Count | Should -Be 0
    }
}
