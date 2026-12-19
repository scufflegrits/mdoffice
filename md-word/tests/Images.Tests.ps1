# Run from md-word: Invoke-Pester ./tests

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    Add-Type -AssemblyName System.IO.Compression.FileSystem
}

Describe 'Images' {
    It 'stores a picture used several times only once' {
        $folder = Join-Path $TestDrive 'repeat'
        New-Item -ItemType Directory $folder | Out-Null
        Copy-Item -Recurse (Join-Path $PSScriptRoot '../../testdocs/assets') $folder
        # The same picture three times, once through a second path, plus one different picture.
        Copy-Item (Join-Path $folder 'assets/request-handoff.png') (Join-Path $folder 'assets/same picture.png')
        $markdown = Join-Path $folder 'doc.md'
        @(
            '---', 'title: A', 'release: 1', 'marking: B', '---', '', '# Pictures', ''
            '![First](assets/request-handoff.png)', 'Figure: First', ''
            '![Second](assets/exception-route.png)', 'Figure: Second', ''
            '![Again](assets/request-handoff.png)', 'Figure: Again', ''
            '![Copy](<assets/same picture.png>)', 'Figure: Copy', ''
        ) | Set-Content -LiteralPath $markdown
        $output = Join-Path $folder 'doc.docx'
        & $Converter -Markdown $markdown -TemplateConfig $Config -NoReviewFile -Output $output | Out-Null

        $zip = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            @($zip.Entries | Where-Object FullName -like 'word/media/pilot-image-*').Count | Should -Be 2
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            $document = $reader.ReadToEnd(); $reader.Dispose()
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/_rels/document.xml.rels').Open())
            $relations = $reader.ReadToEnd(); $reader.Dispose()
        } finally { $zip.Dispose() }

        $uses = [regex]::Matches($document, 'r:embed="(rIdPilotImage\d+)"') | ForEach-Object { $_.Groups[1].Value }
        $uses.Count | Should -Be 4
        @($uses | Select-Object -Unique).Count | Should -Be 2
        $uses[0] | Should -Be $uses[2]
        $uses[0] | Should -Be $uses[3]
        foreach ($id in $uses) { $relations | Should -Match "Id=""$id""" }
        # Each picture on the page still needs its own drawing ID.
        $ids = [regex]::Matches($document, '<wp:docPr id="(\d+)"') | ForEach-Object { $_.Groups[1].Value }
        @($ids | Select-Object -Unique).Count | Should -Be 4
    }
}

Describe 'Page-aware figure limits' {
    It 'fits wide pictures to each orientation and respects <Mode> limits' -ForEach @(
        @{ Mode = 'automatic'; Limit = $null; Portrait = 6.7; Landscape = 9.2 }
        @{ Mode = 'legacy'; Limit = 6.35; Portrait = 6.35; Landscape = 9.2 }
        @{ Mode = 'explicit'; Limit = 4.0; Portrait = 4.0; Landscape = 9.2 }
    ) {
        $folder = New-Item -ItemType Directory (Join-Path $TestDrive $Mode)
        $data = Get-Content $Config -Raw | ConvertFrom-Json
        $data.template = Join-Path (Split-Path $Config) $data.template
        $data.maxImageWidthInches = $Limit
        $data | ConvertTo-Json -Depth 8 | Set-Content "$folder/test.json"
        Copy-Item "$PSScriptRoot/../../testdocs/assets/request-handoff.png" "$folder/wide.png"
        @'
---
title: Sizing
release: 1
marking: Test
---
# Figures

![Portrait](wide.png)

<!-- landscape-begin -->

![Landscape](wide.png)

<!-- landscape-end -->

![Back](wide.png)
'@ | Set-Content "$folder/test.md"
        & $Converter -TemplateConfig "$folder/test.json" -NoReviewFile -Markdown "$folder/test.md" -Output "$folder/test.docx"
        $zip = [IO.Compression.ZipFile]::OpenRead("$folder/test.docx")
        try {
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            try { $document = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
            $sizes = $document.SelectNodes('//*[local-name()="inline"]/*[local-name()="extent"]')
            @($sizes | ForEach-Object { [Math]::Round([double] $_.cx / 914400, 3) }) | Should -Be @($Portrait,$Landscape,$Portrait)
            $document.SelectNodes('//*[local-name()="p"][.//*[local-name()="inline"]]/*[local-name()="pPr"]/*[local-name()="keepNext"]').Count | Should -Be 3
        } finally { $zip.Dispose() }
    }
}
