#Requires -Version 7.0

# Runs the converter for server.py and prints one line of JSON, so that Python
# never has to pick a message out of PowerShell's formatted error text.
# Request is base64 of UTF-8 JSON: { "script": "...", "parameters": { ... } }
# Without "parameters", it only reports which parameters the converter has.

param([Parameter(Mandatory)] [string] $Request)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)

$result = [ordered] @{ ok = $true; exitCode = 0; message = ''; output = ''; parameters = @(); modules = @() }
try {
    $json = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($Request))
    $job = $json | ConvertFrom-Json -AsHashtable
    if ($job.ContainsKey('parameters')) {
        $parameters = $job.parameters
        $global:LASTEXITCODE = 0
        $result.output = (& $job.script @parameters 3>$null 6>$null | Out-String).Trim()
        $result.exitCode = $global:LASTEXITCODE
        $result.ok = $result.exitCode -eq 0
    } else {
        $result.parameters = @((Get-Command -Name $job.script).Parameters.Keys)
        $result.modules = @(Get-Module -ListAvailable -Name powershell-yaml | Select-Object -ExpandProperty Name -Unique)
    }
} catch {
    $result.ok = $false
    $result.exitCode = 1
    $result.message = $_.Exception.Message
}
[Console]::Out.WriteLine(($result | ConvertTo-Json -Compress -Depth 4))
