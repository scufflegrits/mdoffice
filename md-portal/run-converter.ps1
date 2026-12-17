#Requires -Version 7.0

# Runs the converter for server.py and prints one line of JSON, so that Python
# never has to pick a message out of PowerShell's formatted error text.
# Request is base64 of UTF-8 JSON: { "script": "...", "parameters": { ... }, "modules": [ ... ] }
# Without "parameters", it only reports which parameters the converter has, and which of the
# requested "modules" are installed. Warnings the converter writes come back in "warnings",
# apart from its other output, so guidance is not lost and does not count as failure.

param([Parameter(Mandatory)] [string] $Request)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)

$result = [ordered] @{ ok = $true; exitCode = 0; message = ''; output = ''; warnings = @(); parameters = @(); modules = @() }
try {
    $json = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($Request))
    $job = $json | ConvertFrom-Json -AsHashtable
    if ($job.ContainsKey('parameters')) {
        $parameters = $job.parameters
        $global:LASTEXITCODE = 0
        # Warnings are merged into the output stream here and sorted out below, which works for any script.
        $items = @(& $job.script @parameters 3>&1 6>$null)
        $result.warnings = @($items | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object Message)
        $result.output = (@($items | Where-Object { $_ -isnot [System.Management.Automation.WarningRecord] }) | Out-String).Trim()
        $result.exitCode = $global:LASTEXITCODE
        $result.ok = $result.exitCode -eq 0
    } else {
        $result.parameters = @((Get-Command -Name $job.script).Parameters.Keys)
        $wanted = @($job.modules | Where-Object { $_ })
        if ($wanted) { $result.modules = @(Get-Module -ListAvailable -Name $wanted | Select-Object -ExpandProperty Name -Unique) }
    }
} catch {
    $result.ok = $false
    $result.exitCode = 1
    $result.message = $_.Exception.Message
}
[Console]::Out.WriteLine(($result | ConvertTo-Json -Compress -Depth 4))
