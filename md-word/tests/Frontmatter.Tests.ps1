# Run from md-word: Invoke-Pester ./tests
# Needs Pester 5 or later and the powershell-yaml module.

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    $script:Body = (Get-Content -Raw (Join-Path $PSScriptRoot '../../testdocs/sample.md')) -replace '(?s)\A---.*?\n---\r?\n', ''
    $script:Header = "---`ntitle: Service Request Intake`nrelease: 1.0`nmarking: Internal Use Only`n---`n"

    # Writes a document beside the sample's images, converts it, and returns the error or the text of the result.
    function script:Convert-Test([string] $Text, [string] $Metadata, [hashtable] $Arguments = @{}, [string] $ConfigPath = $script:Config) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        Copy-Item -Recurse (Join-Path $PSScriptRoot '../../testdocs/assets') $folder
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Text, [Text.UTF8Encoding]::new($false))
        if ($Metadata) { Set-Content -LiteralPath (Join-Path $folder 'doc.metadata.json') $Metadata }
        $output = Join-Path $folder 'doc.docx'
        try {
            & $script:Converter -Markdown $markdown -TemplateConfig $ConfigPath -NoReviewFile -Output $output -WarningVariable messages @Arguments | Out-Null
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
        @{ Error = $null; Warnings = $messages; Text = (($text -join ' ') -replace '<[^>]+>', ' ') }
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
        $result = Convert-Test ($Header + "# Title`n`nText.`n`n######## Deep`n")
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
        $result = Convert-Test ("# Heading`n`n---`n" + $Body) '{ "title": "A", "release": "1", "marking": "B" }' -Arguments @{ NoSupplement = $true }
        $result.Error | Should -Match 'line 3: Horizontal lines are not supported'
        $result.Error | Should -Not -Match 'frontmatter'
    }
}

Describe 'Optional cover details' {
    It 'populates all three optional fields and suppresses omitted rows for <Name>' -ForEach @(
        @{ Name = 'operations-report' }
        @{ Name = 'technical-memo' }
        @{ Name = 'procedure-guide' }
    ) {
        $folder = Join-Path $PSScriptRoot "../../md-portal/templates/$Name"
        $generated = Join-Path $TestDrive "$Name.json"
        & "$PSScriptRoot/../New-WordTemplateConfig.ps1" -Template "$folder/template.docx" -Output $generated
        $tags = (Get-Content -Raw $generated | ConvertFrom-Json).metadataTags
        $tags.document_number | Should -Be 'DocumentNumber'
        $tags.prepared_by | Should -Be 'PreparedBy'
        $tags.approved_by | Should -Be 'ApprovedBy'
        $details = "document_number: 000123`nprepared_by: Kim & Lee`napproved_by: Sam García`nstatus: draft`n"
        $text = $Header.Replace('release:', $details + 'release:') + $Body
        $full = Convert-Test $text -ConfigPath "$folder/template.json"
        $full.Error | Should -BeNullOrEmpty
        $full.Text | Should -Match 'Document number\s+000123'
        $full.Text | Should -Match 'Prepared by\s+Kim &amp; Lee'
        $full.Text | Should -Match 'Approved by\s+Sam García'
        $minimal = Convert-Test ($Header + $Body) -ConfigPath $generated
        $minimal.Error | Should -BeNullOrEmpty
        $minimal.Text | Should -Not -Match 'Document number|Prepared by|Approved by'
    }

    It 'accepts a single optional value without requiring approval or draft status' {
        $result = Convert-Test ($Header.Replace('release:', "prepared_by: Jo`nrelease:") + $Body)
        $result.Error | Should -BeNullOrEmpty
        $result.Text | Should -Match 'Prepared by\s+Jo'
        $result.Text | Should -Not -Match 'Document number|Approved by'
    }

    It 'validates each supplied field at its own line' {
        $details = "document_number: null`nprepared_by: [A, B]`napproved_by: |`n  One`n  Two`n"
        $result = Convert-Test ($Header.Replace('release:', $details + 'release:') + $Body)
        $result.Created | Should -BeFalse
        $result.Error | Should -Match "line 3: 'document_number' must be a single line"
        $result.Error | Should -Match "line 4: 'prepared_by' must be a single line"
        $result.Error | Should -Match "line 5: 'approved_by' must be a single line"
    }

    It 'supports optional text in a companion file and rejects a numeric document number there' {
        $json = '{"title":"Example","release":"1.0","marking":"Example","document_number":"007","approved_by":"Alex"}'
        $result = Convert-Test $Body $json
        $result.Error | Should -BeNullOrEmpty
        $result.Text | Should -Match 'Document number\s+007'
        $result.Text | Should -Match 'Approved by\s+Alex'
        (Convert-Test $Body ($json.Replace('"007"', '7'))).Error | Should -Match 'document_number.*single line'
    }

    It 'warns and converts when an older configuration has no optional mappings' {
        $legacy = Get-Content -Raw $Config | ConvertFrom-Json
        $legacy.template = Join-Path (Split-Path $Config) 'template.docx'
        foreach ($key in 'document_number','prepared_by','approved_by') {
            $legacy.metadataTags.PSObject.Properties.Remove($key)
        }
        $path = Join-Path $TestDrive 'legacy.json'
        $legacy | ConvertTo-Json -Depth 10 | Set-Content $path
        $text = $Header.Replace('release:', "approved_by: Jo`nrelease:") + $Body
        $result = Convert-Test $text -ConfigPath $path -Arguments @{ WarningAction = 'SilentlyContinue' }
        $result.Error | Should -BeNullOrEmpty
        $result.Text | Should -Not -Match 'Document number|Prepared by|Approved by'
        $result.Warnings | Should -Match 'no mapping for .*approved_by'
    }
}
