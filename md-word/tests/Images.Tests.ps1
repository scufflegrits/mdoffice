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
        Copy-Item -Recurse (Join-Path $PSScriptRoot '../assets') $folder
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
        & $Converter -Markdown $markdown -TemplateConfig $Config -Output $output | Out-Null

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
