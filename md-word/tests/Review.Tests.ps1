# Run from md-word: Invoke-Pester ./tests/Review.Tests.ps1

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    $script:Header = "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n`n"

    function script:New-ReviewDocument([string] $Body) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Header + $Body, [Text.UTF8Encoding]::new($false))
        $markdown
    }
}

Describe 'Review sidecar exclusions' {
    It 'excludes one exact anchored span from checking and Word' {
        $markdown = New-ReviewDocument "# Kept`n`n<u>review note</u>`n`n# Also kept`n"
        @'
version: 1
exclusions:
  - id: reviewer-note
    file: doc.md
    match: '<u>review note</u>'
'@ | Set-Content -LiteralPath ([IO.Path]::ChangeExtension($markdown, '.review.yaml')) -Encoding utf8
        $report = & $Converter -Markdown $markdown -TemplateConfig $Config -Check | ConvertFrom-Json
        $LASTEXITCODE | Should -Be 0
        $report.problems.Count | Should -Be 0
        $report.review.exclusions | Should -Be 1
        $output = [IO.Path]::ChangeExtension($markdown, '.docx')
        & $Converter -Markdown $markdown -TemplateConfig $Config -Output $output -InformationAction SilentlyContinue | Out-Null
        $LASTEXITCODE | Should -Be 0
        $zip = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            try { $document = $reader.ReadToEnd() } finally { $reader.Dispose() }
        } finally { $zip.Dispose() }
        $document | Should -Not -Match 'review note'
        $document | Should -Match 'Kept'
    }

    It 'fails a noninteractive check when the sidecar is missing' {
        $markdown = New-ReviewDocument "# Kept`n"
        { & $Converter -Markdown $markdown -TemplateConfig $Config -Check } | Should -Throw '*No review sidecar was found*'
    }

    It 'fails when a sidecar anchor is stale or repeated' {
        $markdown = New-ReviewDocument "# Kept`n`nRepeated note.`n`nRepeated note.`n"
        $sidecar = [IO.Path]::ChangeExtension($markdown, '.review.yaml')
        @'
version: 1
exclusions:
  - id: stale
    file: doc.md
    match: 'Changed note.'
'@ | Set-Content -LiteralPath $sidecar -Encoding utf8
        { & $Converter -Markdown $markdown -TemplateConfig $Config -Check } | Should -Throw '*no longer matches*'
        @'
version: 1
exclusions:
  - id: repeated
    file: doc.md
    match: 'Repeated note.'
'@ | Set-Content -LiteralPath $sidecar -Encoding utf8
        { & $Converter -Markdown $markdown -TemplateConfig $Config -Check } | Should -Throw '*matches more than once*'
    }
}
