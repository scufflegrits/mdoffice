#Requires -Version 7.4
$ErrorActionPreference = 'Stop'
# The negative case deliberately returns nonzero native exit codes.
$PSNativeCommandUseErrorActionPreference = $false
$converter = Join-Path $PSScriptRoot '../md-word/Convert-MarkdownToWord.ps1'
$run = [IO.Directory]::CreateTempSubdirectory('mdoffice-').FullName
Write-Host "Acceptance files: $run"
$log = Join-Path $run 'results.txt'
function Write-Result([string] $Message) {
    Add-Content -LiteralPath $log -Value $Message
    Write-Host $Message
}
trap {
    Write-Result "FAIL at script line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"
    throw
}
Write-Result "Work PC acceptance $(Get-Date -Format o)"
Write-Result "$([Environment]::OSVersion) | PowerShell $($PSVersionTable.PSVersion) | powershell-yaml $((Get-Module -ListAvailable powershell-yaml | Select-Object -First 1).Version)"
if ($IsWindows) {
    $userCode = Test-Path "$env:LOCALAPPDATA/Programs/Microsoft VS Code/Code.exe"
    $systemCode = Test-Path "$env:ProgramFiles/Microsoft VS Code/Code.exe"
    $pathCode = (Get-Command code -ErrorAction SilentlyContinue).Source
    $selected = if ($userCode) { 'user' } elseif ($systemCode) { 'system' } else { 'missing' }
    Write-Result "VS Code user=$userCode system=$systemCode PATH=$pathCode expected portal choice=$selected"
    $python = "$PSScriptRoot/../runtime/python/python.exe"
} else { $python = "$PSScriptRoot/../runtime/python/bin/python3" }
if (!(Test-Path -LiteralPath $python)) { throw 'Project Python missing. Follow runtime/README.md.' }
$runtime = & $python -c "import platform, tkinter; print(platform.python_version())"
if ($LASTEXITCODE -ne 0) { throw 'Project Python or Tkinter check failed.' }
Write-Result "Project Python $runtime and Tkinter available."
Write-Result 'Manual checks pending: Word refresh, save, reopen, process exit, unrelated document, draft appearance, shortcut and VS Code navigation.'
Copy-Item "$PSScriptRoot/assets" $run -Recurse
$body, $routes, $codes = (Get-Content "$PSScriptRoot/operations.md" -Raw) -split '(?m)(?=^# Appendix:)'
"$body$codes`n$routes" | Set-Content "$run/swapped.md"
$expected = @{
    13='Underlined headings'; 18='Horizontal lines'; 22='Footnotes'; 26='image on its own line'
    30='does-not-exist'; 34='relative'; 38='HTML'; 42='7 levels'; 46='no-such-table'
    50='More than one'; 62='3 cells'; 67='Table: caption'; 73='Nothing above this'
    77='pagebrake'; 81='no .*word-exclude-begin'; 85='no .*word-exclude-end'
    89='no .*landscape-begin'; 93='no .*landscape-end'; 135='Parse error'; 142='Figure: caption'
}
function Assert-Report($Path, $Case, $Depth, [bool] $Draft) {
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
        try { $doc = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
        # A drawing can exist even if Word cannot resolve its image.
        $reader = [IO.StreamReader]::new($zip.GetEntry('word/_rels/document.xml.rels').Open())
        try { $rels = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
        $targets = @{}
        foreach ($rel in $rels.Relationships.Relationship) {
            if ($rel.Type -like '*/image') { $targets[$rel.Id] = $rel.Target }
        }
        $relationshipNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        foreach ($blip in $doc.GetElementsByTagName('blip', 'http://schemas.openxmlformats.org/drawingml/2006/main')) {
            $id = $blip.GetAttribute('embed', $relationshipNs)
            $target = $targets[$id]
            if (!$target -or !$zip.GetEntry("word/$target").Length) { throw "Missing embedded image $id." }
        }
        $marked = $false
        foreach ($header in ($zip.Entries | Where-Object FullName -like 'word/header*.xml')) {
            $reader = [IO.StreamReader]::new($header.Open())
            try { if ($reader.ReadToEnd() -match 'string="DRAFT"') { $marked = $true } }
            finally { $reader.Dispose() }
        }
        if ($marked -ne $Draft) { throw "Unexpected draft watermark state in $Path" }
    } finally { $zip.Dispose() }
    $ns = [Xml.XmlNamespaceManager]::new($doc.NameTable)
    $ns.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
    $ns.AddNamespace('r', $relationshipNs)
    $labels = foreach ($node in $doc.SelectNodes('//w:p', $ns)) {
        ($node.SelectNodes('.//w:t', $ns) | ForEach-Object { $_.InnerText }) -join ''
    }
    $images = $doc.SelectNodes('//w:drawing', $ns).Count
    $tables = $doc.SelectNodes('//w:tbl', $ns).Count
    $landscape = $doc.SelectNodes("//w:pgSz[@w:orient='landscape']", $ns).Count
    $content = $labels -join "`n"
    if ($content -match '\[(Document number|Prepared by|Approved by)\]') { throw 'Unfilled cover placeholder.' }
    foreach ($level in 1..7) {
        $headings = $doc.SelectNodes("//w:pStyle[@w:val='Heading$level']", $ns).Count
        $entries = $doc.SelectNodes("//w:pStyle[@w:val='TOC$level']", $ns).Count
        $expectedEntries = if ($level -le $Depth) { $headings } else { 0 }
        if ($entries -ne $expectedEntries) { throw "Level $level has $entries TOC entries, expected $expectedEntries." }
        if ($Case -in 'operations','swapped') {
            $count = if ($level -eq 1) { 6 } else { 3 }
            if ($headings -ne $count) { throw "Unexpected level $level heading count." }
        }
    }
    $fields = $doc.SelectNodes('//w:instrText', $ns).InnerText -join ' '
    if (!$fields.Contains(('TOC \o "1-{0}"' -f $Depth))) { throw 'Wrong contents field.' }
    switch ($Case) {
        'minimal' {
            if ($content -match 'Document number|Prepared by|Approved by' -or $labels -notcontains 'Shift handover') {
                throw 'Expected the minimal cover with no optional labels.'
            }
            return
        }
        'formatting' {
            foreach ($style in 'Note','Caution','Warning','Checklist','MacroText','CodeBlock','ListNumber3','ListBullet2') {
                if (!$doc.SelectSingleNode("//w:pStyle[@w:val='$style']", $ns)) { throw "Missing style $style." }
            }
            if ($content -match 'This heading must not appear|A second block' -or $landscape -ne 1 -or
                $images -ne 4 -or $tables -ne 5 -or !$doc.SelectSingleNode('//w:hyperlink[@r:id]', $ns)) {
                throw 'Check formatting, exclusions, external links, exhibits and landscape section.'
            }
            return
        }
        'headings' {
            if ($labels -notcontains 'Compare Section 1.1.1.1.1.1.1, Section 1.1.1.1.1.1.2, Section 1.1.1.1.1.2.1 and Section 2.1.1.1.1.1.1.') {
                throw 'Incorrect seventh-level references.'
            }
            return
        }
        'appendices' {
            if ($labels -notcontains 'Compare Table A-1, Table A-2 and Table B-1. See Figure A-1 and Figure B-1.' -or
                $images -ne 3 -or $tables -ne 4) { throw 'Incorrect appendix captions or references.' }
            return
        }
        'draft' {
            if ($landscape -ne 1 -or $images -ne 1 -or $content -match 'Approved by|Document number' -or
                $labels -notcontains 'Prepared by  Morgan Lee') { throw 'Check draft sections and partial cover.' }
            return
        }
        'mermaid' {
            if ($images -ne 5) { throw "Expected five diagrams, found $images." }
            foreach ($n in 1..5) {
                if ($labels -notcontains "See Figure $n.") { throw "Missing diagram reference $n." }
            }
            return
        }
        'split-document' {
            if ($images -ne 1 -or $labels -notcontains 'Follow Recovery after checking Table A-1. Contact Section B.1 after hours.' -or
                $labels -notcontains 'Repeat Figure 1 once. Record the result in Table 1.') { throw 'Broken cross-file reference.' }
            return
        }
        'technical-report' {
            if ($images -ne 2 -or $tables -ne 3 -or $landscape -ne 1 -or $labels -notcontains 'Release 2.10' -or
                $labels -notcontains 'Route exceptions using Table B-1.') { throw 'Check release, exhibits and exception reference.' }
            return
        }
    }
    $Swapped = $Case -eq 'swapped'
    foreach ($detail in 'Document number  000123','Prepared by  Morgan Lee','Approved by  Robin Chen') {
        if ($labels -notcontains $detail) { throw "Missing cover detail '$detail' in $Path" }
    }
    $routes, $codes = if ($Swapped) { 'B','A' } else { 'A','B' }
    if ($labels -notcontains "See Approval record, Section $routes.1.1.1.1.1.1 and Section $codes.1.1.1.1.1.1." -or
        $labels -notcontains "For routes, see Appendix $routes and Figure $routes-1. For exceptions, see Appendix $codes, Section $codes.1 and Table $codes-1.") {
        throw "Wrong reference results in $Path"
    }
    if ($images -ne 2) { throw 'Expected both PNG figures.' }
    foreach ($field in '\c "Table"', '\c "Figure"') {
        if (!$fields.Contains($field)) { throw "Missing field $field in $Path" }
    }
    $chapters = $doc.SelectNodes("//w:sectPr/w:pgNumType[@w:chapStyle='1' and @w:chapSep='hyphen' and @w:start='1']", $ns)
    if ($chapters.Count -ne 2) { throw "Expected two appendix page restarts in $Path" }
}

function Invoke-Fixture($Case, $Depth, $Name, $Problems, [switch] $Draft) {
    $source = switch ($Case) {
        'swapped' { "$run/swapped.md" }
        'split-document' { "$PSScriptRoot/split-document/main.md" }
        default { "$PSScriptRoot/$Case.md" }
    }
    $output = "$folder/$Name.docx"
    $options = @('-TemplateConfig', "$folder/depth-$Depth.json", '-Markdown', $source, '-NoReviewFile')
    if ($Depth -eq 5) { $options += '-NoSupplement' }
    if ($Draft) { $options += '-Draft' }
    $report = & pwsh -NoProfile -File $converter @options -Check | ConvertFrom-Json
    $checkExit = $LASTEXITCODE
    $report | ConvertTo-Json -Depth 10 | Set-Content "$folder/$Name.json"
    if ($report.problems -isnot [array]) { throw 'Missing check report.' }
    if ($Problems) {
        $lines = @($Problems.Keys | Sort-Object)
        if ($checkExit -ne 2 -or ($report.problems.line -join ',') -ne ($lines -join ',')) {
            throw "Expected lines $lines. Received $($report.problems.line)."
        }
        foreach ($problem in $report.problems) {
            if ($problem.file -ne (Split-Path $source -Leaf) -or $problem.message -notmatch $Problems[[int]$problem.line]) {
                throw "Unexpected diagnostic at line $($problem.line). $($problem.message)"
            }
        }
        $failure = & pwsh -NoProfile -File $converter @options -Output $output 2>&1
        if ($LASTEXITCODE -eq 0 -or (Test-Path $output) -or "$failure" -notmatch 'No Word file was created') {
            throw "Unexpected conversion result for invalid input. $failure"
        }
        return "$($lines.Count) expected problem(s) and no output"
    }
    if ($checkExit -ne 0 -or $report.problems.Count) { throw "Check failed. $($report.problems.message)" }
    $messages = & pwsh -NoProfile -File $converter @options -Output $output 2>&1
    if ($LASTEXITCODE -ne 0 -or !(Test-Path $output)) { throw "Conversion failed. $messages" }
    Assert-Report $output $Case $Depth ($Draft -or $Case -eq 'draft')
    return 'DOCX verified'
}

$results = [Collections.Generic.List[object]]::new()
function Test-Fixture($Case, $Depth = 5, $Name = $Case, [hashtable] $Problems, [switch] $Draft) {
    try {
        $detail = Invoke-Fixture $Case $Depth $Name $Problems -Draft:$Draft
        $status = 'PASS'
    } catch {
        $status = 'FAIL'
        $detail = "Line $($_.InvocationInfo.ScriptLineNumber). $($_.Exception.Message)"
    }
    $results.Add([pscustomobject]@{
        Template = $template; Case = $Name; Depth = $Depth; Supplement = ($Depth -eq 7)
        Status = $status; Detail = $detail
    })
    Write-Result "$status $template/$Name | $detail"
}

$withSupplement = $expected.Clone()
$withSupplement.Remove(18)
foreach ($template in 'operations-report','procedure-guide','technical-memo') {
    $folder = Join-Path $run $template
    $null = New-Item -ItemType Directory $folder
    $base = "$PSScriptRoot/../md-portal/templates/$template"
    Copy-Item "$base/template.docx" $folder
    foreach ($part in 'supplement.json','supplement.docx') {
        Copy-Item "$PSScriptRoot/../md-word/supplement-sample/$part" $folder
    }
    $config = Get-Content "$base/template.json" -Raw | ConvertFrom-Json
    if ($config.tocDepth -ne 5) { throw "$template must default to five TOC levels." }
    Copy-Item "$base/template.json" "$folder/depth-5.json"
    $config.tocDepth = 7
    $config | ConvertTo-Json -Depth 10 | Set-Content "$folder/depth-7.json"
    foreach ($case in 'minimal','formatting','headings','appendices','draft','split-document','technical-report','mermaid') {
        Test-Fixture $case
    }
    foreach ($depth in 5,7) {
        Test-Fixture operations $depth "operations-$depth"
        Test-Fixture swapped $depth "swapped-$depth"
    }
    Test-Fixture operations -Name 'draft-switch' -Draft
    Test-Fixture invalid-headings -Problems @{13='skips a level'}
    Test-Fixture invalid-metadata -Problems @{
        1="no 'release'"; 4="document_number.*single line"; 5="prepared_by.*single line"
        6="approved_by.*single line"; 9="Unknown field 'approver'"
    }
    Test-Fixture should-stop 5 'problems-5' $expected
    Test-Fixture should-stop 7 'problems-7' $withSupplement
    $results | Export-Csv "$run/results.csv" -NoTypeInformation
}
$failed = @($results | Where-Object Status -eq FAIL).Count
Write-Result "$($results.Count - $failed) passed, $failed failed. Complete the manual checks in testdocs/README.md."
if ($failed) { exit 1 }
