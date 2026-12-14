# Loaded only when the parser has found an included Mermaid block.
function Test-DiagramStyle($Items) {
    $python = Join-Path $PSScriptRoot $(if ($IsWindows) { '../runtime/python/python.exe' } else { '../runtime/python/bin/python3' })
    $lint = Join-Path $PSScriptRoot 'vendor/mermaid-guides/tools/lint_mermaid.py'
    if (![IO.File]::Exists($lint)) { throw "Missing Mermaid linter at $lint." }
    if (![IO.File]::Exists($python)) {
        return 'Mermaid style checks were skipped. Install the project Python with runtime/Get-Python.ps1.'
    }
    $folder = Join-Path ([IO.Path]::GetTempPath()) "mdword-lint-$([guid]::NewGuid())"
    try {
        $null = [IO.Directory]::CreateDirectory($folder)
        $files = @{}
        foreach ($item in $Items) {
            $file = Join-Path $folder "$($item.Line).mmd"
            [IO.File]::WriteAllText($file, $item.Source)
            $files[$file] = $item
        }
        $paths = @($files.Keys)
        $PSNativeCommandUseErrorActionPreference = $false
        $json = & $python $lint --json @paths
        $status = $LASTEXITCODE
        $global:LASTEXITCODE = 0
        if ($status -notin 0,1) { throw "Mermaid linter failed with exit code $status." }
        $report = $json | ConvertFrom-Json
        if ($report.blocks -ne $Items.Count -or $report.findings -isnot [array]) { throw 'Incomplete Mermaid lint report.' }
        $must = @($report.findings | Where-Object level -eq MUST)
        if (($status -eq 1) -ne ($must.Count -gt 0)) { throw 'Inconsistent Mermaid lint report.' }
        foreach ($issue in $must) {
            $item = $files[$issue.path]
            Add-Problem ($item.Line + [int]$issue.line) "$($issue.rule) $($issue.message)"
        }
    } finally {
        if ([IO.Directory]::Exists($folder)) { [IO.Directory]::Delete($folder, $true) }
    }
}

function Get-DiagramHash([byte[]] $Bytes) {
    [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($Bytes))
}

function Read-DiagramEntry($Path, $Key) {
    if (![IO.File]::Exists($Path)) { return }
    try {
        $entry = [IO.File]::ReadAllText($Path) | ConvertFrom-Json -AsHashtable
        $bytes = [Convert]::FromBase64String($entry.Png)
        $size = Get-PngSize $bytes
        if ($entry.ContainsKey('Error') -and !$entry.Error -and $entry.Key -ceq $Key -and $entry.Hash -ceq (Get-DiagramHash $bytes) -and
            $entry.Scale -is [ValueType] -and $entry.Scale -ge 1 -and $entry.AltText -is [string] -and
            $entry.CssWidth -gt 0 -and $entry.CssHeight -gt 0 -and
            [Math]::Abs($size.Width - $entry.CssWidth * $entry.Scale) -le 0.500001 -and
            [Math]::Abs($size.Height - $entry.CssHeight * $entry.Scale) -le 0.500001) { return $entry }
    } catch {
        # A truncated or unreadable entry is a miss. The original source is authoritative.
        return
    }
}

function Resolve-DiagramFigure($Items, $Folder, $Browser, $Checking) {
    $pending = [Collections.Generic.List[object]]::new()
    $results = @{}
    foreach ($item in $Items) {
        $key = Get-DiagramHash ([Text.Encoding]::UTF8.GetBytes($item.Source))
        $item.Key = $key
        if ($results.ContainsKey($key)) { continue }
        $results[$key] = $null
        if ($Folder -and !$Checking) {
            $results[$key] = Read-DiagramEntry (Join-Path $Folder "$key.json") $key
        }
        if (!$results[$key]) { $pending.Add($item) }
    }
    if ($pending.Count) {
        . (Join-Path $PSScriptRoot MermaidRender.ps1)
        $batch = @(Invoke-MermaidRender -Items $pending.ToArray() -BrowserPath $Browser)
        if ($batch.Count -ne $pending.Count) { throw 'The browser returned an incomplete set of diagrams.' }
        for ($j = 0; $j -lt $pending.Count; $j++) {
            $item = $pending[$j]
            $result = $batch[$j]
            $results[$item.Key] = $result
            if ($result.Error) {
                $result.Offset = $result.ErrorLine - $item.Line
                continue
            }
            $bytes = [Convert]::FromBase64String($result.Png)
            $null = Get-PngSize $bytes
            if ($Folder -and $Checking) {
                $path = Join-Path $Folder "$($item.Key).json"
                $result.Key = $item.Key
                $result.Hash = Get-DiagramHash $bytes
                [IO.File]::WriteAllText("$path.tmp", ($result | ConvertTo-Json -Compress))
                [IO.File]::Move("$path.tmp", $path, $true)
            }
        }
    }
    foreach ($item in $Items) {
        $result = $results[$item.Key]
        if ($result.Error) {
            Add-Problem ($item.Line + $result.Offset) "Mermaid diagram. $($result.Error)"
            continue
        }
        $item.Bytes = [Convert]::FromBase64String($result.Png)
        # Add-Image already sizes at 96 CSS pixels per inch before applying page limits.
        $item.Size = @{ Width = $result.CssWidth; Height = $result.CssHeight }
        $item.Alt = if ($result.AltText) { $result.AltText } else { $item.Text }
    }
}
