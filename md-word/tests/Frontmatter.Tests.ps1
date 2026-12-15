# Run from md-word: Invoke-Pester ./tests
# Needs Pester 5 or later and the powershell-yaml module.

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    $script:Body = (Get-Content -Raw (Join-Path $PSScriptRoot '../sample.md')) -replace '(?s)\A---.*?\n---\r?\n', ''
    $script:Header = "---`ntitle: Service Request Intake`nrelease: 1.0`nmarking: Internal Use Only`n---`n"

    # Writes a document beside the sample's images, converts it, and returns the error or the text of the result.
    function script:Convert-Test([string] $Text, [string] $Metadata, [hashtable] $Arguments = @{}) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        Copy-Item -Recurse (Join-Path $PSScriptRoot '../assets') $folder
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Text, [Text.UTF8Encoding]::new($false))
        if ($Metadata) { Set-Content -LiteralPath (Join-Path $folder 'doc.metadata.json') $Metadata }
        $output = Join-Path $folder 'doc.docx'
        try {
            & $script:Converter -Markdown $markdown -TemplateConfig $script:Config -Output $output @Arguments | Out-Null
        } catch {
            return @{ Error = $_.Exception.Message; Created = (Test-Path $output) }
        }
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            $text = foreach ($entry in $zip.Entries | Where-Object FullName -match '^word/(document|header\d*|footer\d*)\.xml$') {
                $reader = [IO.StreamReader]::new($entry.Open()); $reader.ReadToEnd(); $reader.Dispose()
            }
        } finally { $zip.Dispose() }
        @{ Error = $null; Text = (($text -join ' ') -replace '<[^>]+>', ' ') }
    }
}

Describe 'Frontmatter' {
    It 'fills in the cover and leaves the frontmatter out of the document' {
        $result = Convert-Test ($Header + $Body)
        $result.Error | Should -BeNullOrEmpty
        $result.Text | Should -Match 'Service Request Intake'
        $result.Text | Should -Match 'Internal Use Only'
        $result.Text | Should -Not -Match 'title:|marking:|---'
    }

    It 'keeps a release such as 1.0 exactly as typed, without quotes' {
        (Convert-Test ($Header + $Body)).Text | Should -Match '\b1\.0\b'
    }

    It 'accepts quotes, comments, Windows line endings and a byte order mark' {
        $text = "`u{FEFF}---`r`n# Cover details`r`ntitle: ""Service Request Intake""`r`nrelease: '2.10'`r`nmarking: Internal Use Only   `r`n---`r`n" + ($Body -replace '\r?\n', "`r`n")
        $result = Convert-Test $text
        $result.Error | Should -BeNullOrEmpty
        $result.Text | Should -Match '\b2\.10\b'
    }

    It 'reports a problem in the body at its line in the file' {
        $result = Convert-Test ($Header + "# Title`n`nText.`n`n####### Deep`n")
        # The five frontmatter lines come first, so the heading that is too deep is on line 10.
        $result.Error | Should -Match 'line 10\b'
        $result.Created | Should -BeFalse
    }

    It 'stops when <Case>' -ForEach @(
        @{ Case = 'the closing line is missing'; Text = "---`ntitle: A`n# Heading`n"; Expected = 'line 1: The frontmatter has no closing ---' }
        @{ Case = 'a field is unknown'; Text = "---`ntitle: A`nrelease: B`nmarking: C`nauthor: D`n---`n"; Expected = "line 5: Unknown field 'author'" }
        @{ Case = 'a field is missing'; Text = "---`ntitle: A`nrelease: B`n---`n"; Expected = "no 'marking'" }
        @{ Case = 'a field is empty'; Text = "---`ntitle: A`nrelease: ~`nmarking: C`n---`n"; Expected = "line 3: 'release' must be a single line" }
        @{ Case = 'a field is a list'; Text = "---`ntitle: [A, B]`nrelease: B`nmarking: C`n---`n"; Expected = "line 2: 'title' must be a single line" }
        @{ Case = 'a field is on several lines'; Text = "---`ntitle: |`n  A`n  B`nrelease: B`nmarking: C`n---`n"; Expected = "'title' must be a single line" }
        @{ Case = 'a field appears twice'; Text = "---`ntitle: A`ntitle: B`nrelease: B`nmarking: C`n---`n"; Expected = 'not valid YAML.*Duplicate key' }
        @{ Case = 'the YAML is broken'; Text = "---`ntitle: A`nrelease: [B`nmarking: C`n---`n"; Expected = 'line \d+: The frontmatter is not valid YAML' }
        @{ Case = 'it is not a list of fields'; Text = "---`njust some text`n---`n"; Expected = 'must be a list of fields' }
    ) {
        $result = Convert-Test ($Text + $Body)
        $result.Error | Should -Match $Expected
        $result.Created | Should -BeFalse
    }

    It 'stops when a metadata file is also present' {
        $result = Convert-Test ($Header + $Body) '{ "title": "Other", "release": "9", "marking": "Other" }'
        $result.Error | Should -Match 'frontmatter and also a metadata file'
        $result.Created | Should -BeFalse
    }

    It 'stops when -Metadata is given as well' {
        $other = Join-Path $TestDrive 'other.metadata.json'
        Set-Content $other '{ "title": "Other", "release": "9", "marking": "Other" }'
        (Convert-Test ($Header + $Body) -Arguments @{ Metadata = $other }).Error | Should -Match 'frontmatter and also a metadata file'
    }
}

Describe 'Documents without frontmatter' {
    It 'still read the metadata file' {
        $result = Convert-Test $Body '{ "title": "Older Document", "release": "1.0", "marking": "Internal Use Only" }'
        $result.Error | Should -BeNullOrEmpty
        $result.Text | Should -Match 'Older Document'
    }

    It 'say how to add frontmatter when there is no metadata file' {
        (Convert-Test $Body).Error | Should -Match 'no frontmatter.*Add frontmatter with title, release, marking'
    }

    It 'do not mistake a --- line further down for frontmatter' {
        $result = Convert-Test ("# Heading`n`n---`n" + $Body) '{ "title": "A", "release": "1", "marking": "B" }'
        $result.Error | Should -Match 'line 3: Horizontal lines are not supported'
        $result.Error | Should -Not -Match 'frontmatter'
    }
}
