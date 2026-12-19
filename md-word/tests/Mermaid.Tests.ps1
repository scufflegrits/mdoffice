BeforeAll {
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    $script:Header = "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n`n# Start`n`n"
    $script:Folder = Join-Path $TestDrive md-word
    $null = New-Item -ItemType Directory $Folder
    Copy-Item "$PSScriptRoot/../Convert-MarkdownToWord.ps1","$PSScriptRoot/../MermaidFigures.ps1","$PSScriptRoot/../TemplateConfig.ps1" $Folder
    $script:Converter = Join-Path $Folder Convert-MarkdownToWord.ps1
    $null = New-Item -ItemType Directory "$Folder/vendor/mermaid-guides/tools" -Force
    Copy-Item "$PSScriptRoot/../vendor/mermaid-guides/tools/lint_mermaid.py" "$Folder/vendor/mermaid-guides/tools"
    Copy-Item "$PSScriptRoot/../../testdocs/assets/request-handoff.png" "$Folder/fake.png"
    @'
function Invoke-MermaidRender($Items, $BrowserPath) {
    foreach ($item in $Items) {
        Add-Content "$PSScriptRoot/calls" $item.Line
        Add-Content "$PSScriptRoot/locations" "$($item.SourceFile)|$($item.SourceLine)"
        $bytes = [IO.File]::ReadAllBytes("$PSScriptRoot/fake.png")
        $size = Get-PngSize $bytes
        if ($item.Source -eq "tall") { $size = @{ Width = 100; Height = 2400 } }
        $failure = if ($item.Source -like '*broken*') { 'syntax error' }
        @{ Png = [Convert]::ToBase64String($bytes); Scale = $(if ($BrowserPath) { [double] $BrowserPath } else { 2 })
           CssWidth = $size.Width / 2; CssHeight = $size.Height / 2
           AltText = ''; Error = $failure; ErrorLine = $item.Line + 4 }
    }
}
'@ | Set-Content "$Folder/MermaidRender.ps1"
    function script:Check-Text($Text) {
        [IO.File]::WriteAllText("$Folder/doc.md", $Header + $Text)
        & $Converter -Markdown "$Folder/doc.md" -TemplateConfig $Config -NoReviewFile -Check | ConvertFrom-Json
    }
}

Describe 'Mermaid blocks with a fake browser' {
    BeforeEach {
        [IO.File]::WriteAllText("$Folder/calls", '')
        [IO.File]::WriteAllText("$Folder/locations", '')
    }
    It 'draws <Fence> and warns when the project Python is absent' -ForEach @(
        @{ Fence = '```mermaid' }, @{ Fence = '~~~Mermaid' }, @{ Fence = '````  mermaid title' }
    ) {
        $end = [regex]::Match($Fence,'^[~`]+').Value
        $result = Check-Text "$Fence`nflowchart TD`n$end`nFigure: A"
        $result.problems.Count | Should -Be 0
        $result.warnings[0] | Should -Match 'skipped'
        Get-Content "$Folder/calls" | Should -Be '9'
    }
    It 'passes the source file and line to the renderer for a split part' {
        $main = Join-Path $Folder main.md
        [IO.File]::WriteAllText($main, "---`ntitle: A`nrelease: 1`nmarking: B`nsections:`n  - section.md`n---`n")
        [IO.File]::WriteAllText((Join-Path $Folder section.md), "# Start`n`n~~~mermaid`nflowchart TD`n A --> B`n~~~`nFigure: Flow`n")
        & $Converter -Markdown $main -TemplateConfig $Config -NoReviewFile -Check | Out-Null
        Get-Content "$Folder/locations" | Should -Be 'section.md|3'
    }
    It 'leaves excluded blocks, examples, indented code and unrelated languages alone' {
        $result = Check-Text @'
<!-- word-exclude-begin -->
~~~mermaid
A
~~~
<!-- word-exclude-end -->

````markdown
```mermaid
A
```
````

    ~~~mermaid
    A
    ~~~

~~~mermaidx
A
~~~

Use `mermaid` here.
'@
        $result.problems.Count | Should -Be 0
        $result.warnings | Should -BeNullOrEmpty
        Get-Content "$Folder/calls" | Should -BeNullOrEmpty
    }
    It 'reserves caption space for a tall figure on both orientations' {
        $source = "~~~mermaid`ntall`n~~~`nFigure: Tall"
        ($Header + "$source`n`n<!-- landscape-begin -->`n`n$source`n`n<!-- landscape-end -->`n") | Set-Content "$Folder/tall.md"
        & $Converter -Markdown "$Folder/tall.md" -TemplateConfig $Config -NoReviewFile -Output "$Folder/tall.docx" -WarningAction SilentlyContinue
        $zip = [IO.Compression.ZipFile]::OpenRead("$Folder/tall.docx")
        try {
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            try { $doc = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
            $sizes = $doc.SelectNodes('//*[local-name()="inline"]/*[local-name()="extent"]')
            @($sizes | ForEach-Object { [Math]::Round([double] $_.cy / 914400, 3) }) | Should -Be @(8.5,6.0)
        } finally { $zip.Dispose() }
    }
    It 'requires an immediate caption' {
        $result = Check-Text "~~~mermaid`nA`n~~~"
        $result.problems[0].line | Should -Be 9
        $result.problems[0].message | Should -Match 'Figure:'
    }
    It 'reports an unclosed fence without rendering' {
        (Check-Text "~~~mermaid`nA").problems[0].message | Should -Match 'no closing'
        Get-Content "$Folder/calls" | Should -BeNullOrEmpty
    }
    It 'maps a broken diagram past front matter to its section without a duplicate reference error' {
        "---`ntitle: A`nrelease: 1`nmarking: B`nsections:`n  - part.md`n---" | Set-Content "$Folder/main.md"
        "# Start`nSee [@route].`n`n~~~mermaid`n---`ntitle: A`n---`nbroken`n~~~`nFigure: Route" | Set-Content "$Folder/part.md"
        $result = & $Converter -Markdown "$Folder/main.md" -TemplateConfig $Config -NoReviewFile -Check | ConvertFrom-Json
        $result.problems.Count | Should -Be 1
        $result.problems[0].file | Should -Be part.md
        $result.problems[0].line | Should -Be 8
    }
    It 'uses CSS dimensions for every raster scale and keeps a page break with the figure' {
        $doc = "$Folder/scale.md"
        ($Header + "Before.`n`n<!-- pagebreak -->`n`n~~~mermaid`nflowchart TD`n~~~`nFigure: New diagram") | Set-Content $doc
        foreach ($scale in 1,1.5,2) {
            $output = "$Folder/scale-$scale.docx"
            & $Converter -Markdown $doc -TemplateConfig $Config -NoReviewFile -BrowserPath "$scale" -Output $output -WarningAction SilentlyContinue
            $zip = [IO.Compression.ZipFile]::OpenRead($output)
            try {
                $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
                $document = [xml] $reader.ReadToEnd()
                $reader.Dispose()
                $drawing = $document.SelectSingleNode('//*[local-name()="inline"]')
                $drawing.extent.cx | Should -Be '5334000'
                $drawing.extent.cy | Should -Be '990600'
                $drawing.SelectSingleNode('ancestor::*[local-name()="p"][1]/*[local-name()="pPr"]/*[local-name()="pageBreakBefore"]') | Should -Not -BeNullOrEmpty
                ([regex]::Matches($document.OuterXml, "New diagram")).Count | Should -BeGreaterOrEqual 3
            } finally { $zip.Dispose() }
        }
    }
    It 'reuses one picture in a step and landscape with distinct captions, then redraws corrupt or changed entries' {
        $cache = New-Item -ItemType Directory "$Folder/cache"
        $text = @'
See [@route] and [@other].

1. First.

   ~~~mermaid
   flowchart TD
   ~~~
   Figure: Route

2. Second.

<!-- landscape-begin -->

~~~mermaid
flowchart TD
~~~
Figure: Other

<!-- landscape-end -->
'@
        ($Header + $text) | Set-Content "$Folder/doc.md"
        $params = @{ Markdown = "$Folder/doc.md"; TemplateConfig = $Config; NoReviewFile = $true; DiagramFolder = $cache.FullName }
        (& $Converter @params -Check | ConvertFrom-Json).problems.Count | Should -Be 0
        & $Converter @params -Output "$Folder/doc.docx" -WarningAction SilentlyContinue
        @(Get-Content "$Folder/calls").Count | Should -Be 1
        $zip = [IO.Compression.ZipFile]::OpenRead("$Folder/doc.docx")
        try {
            @($zip.Entries | Where-Object FullName -like 'word/media/pilot-image-*').Count | Should -Be 1
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            $xml = $reader.ReadToEnd()
            $reader.Dispose()
            $xml | Should -Match 'descr="Route"'
            $xml | Should -Match 'descr="Other"'
            $xml | Should -Match 'w:orient="landscape"'
            $xml | Should -Match 'REF '
            $xml | Should -Match 'Second'
        } finally { $zip.Dispose() }
        Get-ChildItem $cache | Set-Content -Value 'corrupt'
        & $Converter @params -Output "$Folder/retry.docx" -WarningAction SilentlyContinue
        @(Get-Content "$Folder/calls").Count | Should -Be 2
        $null = & $Converter @params -Check
        ($Header + $text.Replace("TD`n~~~","LR`n~~~")) | Set-Content "$Folder/doc.md"
        & $Converter @params -Output "$Folder/change.docx" -WarningAction SilentlyContinue
        @(Get-Content "$Folder/calls").Count | Should -Be 4
    }
}

Describe 'Mermaid browser' -Tag Browser {
    BeforeAll {
        . "$PSScriptRoot/../MermaidRender.ps1"
        try { $script:Browser = (Find-DiagramBrowser '').Path } catch { $script:Browser = $null }
    }
    It 'handles layout failures and size limits after parsing, and cleans up a hung page' {
        if (!$Browser) { Set-ItResult -Skipped -Because 'No configured browser'; return }
        # Exercise the production drawing code with a deterministic replacement for Mermaid.
        $testRoot = Join-Path $TestDrive isolated
        $null = New-Item -ItemType Directory "$testRoot/vendor/mermaid" -Force
        Copy-Item "$PSScriptRoot/../MermaidRender.*" $testRoot
        @'
window.mermaid = {
  initialize() {},
  async parse() {},
  async render(id, source) {
    if (source === 'hang') return new Promise(() => {});
    if (source === 'layout') console.error('ELK layout failed');
    const w = Number(source) || 100;
    return {svg:'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 '+w+' 12"><title>Fallback</title></svg>'};
  }
};
'@ | Set-Content "$testRoot/vendor/mermaid/mermaid.min.js"
        . "$testRoot/MermaidRender.ps1"
        $items = foreach ($width in 'layout','9000','12000','17000','100') { @{ Source = $width; Line = 2 } }
        $results = @(Invoke-MermaidRender $items $Browser)
        $results[0].Error | Should -Match 'ELK'
        $results[1].Scale | Should -Be 1.5
        $results[2].Scale | Should -Be 1
        $results[3].Error | Should -Match 'too large'
        $results[4].AltText | Should -Be Fallback
        $temp = [IO.Path]::GetTempPath()
        $before = @(Get-ChildItem $temp -Filter mdword-edge-* -Directory | ForEach-Object Name)
        { Invoke-MermaidRender @(@{ Source = 'hang'; Line = 1; SourceFile = 'section.md'; SourceLine = 4 }) $Browser } |
            Should -Throw '*drawing diagram 1 at section.md, line 4. Timed out after 30 seconds*'
        @(Get-ChildItem $temp -Filter mdword-edge-* -Directory | Where-Object Name -NotIn $before).Count | Should -Be 0
    }
    It 'renders all templates, isolates errors and preserves accessibility text' {
        if (!$Browser) { Set-ItResult -Skipped -Because 'No configured browser'; return }
        $items = foreach ($file in Get-ChildItem "$PSScriptRoot/../vendor/mermaid-guides/templates/*.md") {
            @{ Source = ((Get-Content $file -Raw) -split '```mermaid\r?\n')[1].Split('```')[0]; Line = 1 }
        }
        $items += @{ Source = "---`ntitle: A`n---`nflowchart TD`n A --> `n"; Line = 10 }
        $items += @{ Source = "flowchart TD`n accTitle: Title`n accDescr: Café 'A' \ B`n A --> B"; Line = 20 }
        $results = @(Invoke-MermaidRender $items $Browser)
        $results.Count | Should -Be 7
        foreach ($r in $results[0..4]) {
            $r.Error | Should -BeNullOrEmpty
            $r.Png | Should -Match '^iVBOR'
            $png = [Convert]::FromBase64String($r.Png)
            $width = [Net.IPAddress]::NetworkToHostOrder([BitConverter]::ToInt32($png,16))
            $height = [Net.IPAddress]::NetworkToHostOrder([BitConverter]::ToInt32($png,20))
            [Math]::Max($width, $height) | Should -Be 4800
        }
        $results[5].Error | Should -Not -BeNullOrEmpty
        $results[5].ErrorLine | Should -Be 15
        $results[6].AltText | Should -Be "Café 'A' \ B"
    }
}

Describe 'Mermaid lint integration' {
    It 'reports MUST rules on the right lines for extracted blocks, including repeats' {
        $python = Join-Path $PSScriptRoot $(if ($IsWindows) { '../../runtime/python/python.exe' } else { '../../runtime/python/bin/python3' })
        if (!(Test-Path $python)) { Set-ItResult -Skipped -Because 'No project Python'; return }
        . "$PSScriptRoot/../MermaidFigures.ps1"
        $issues = [Collections.Generic.List[string]]::new()
        function Add-Problem($Line, $Message) { $issues.Add("$Line $Message") }
        Test-DiagramStyle @(@{ Source="flowchart TD`nA --> B"; Line=15 }, @{ Source="flowchart TD`nA --> B"; Line=22 })
        $issues -match '^16 MMD-FM-01 ' | Should -Not -BeNullOrEmpty
        $issues -match '^23 MMD-FM-01 ' | Should -Not -BeNullOrEmpty
    }
}
