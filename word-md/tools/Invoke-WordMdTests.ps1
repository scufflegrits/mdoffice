#requires -Version 7.0
<#
.SYNOPSIS
Runs the word-md Pester tests, optionally against an older version of the converter.
.DESCRIPTION
Prints one line per test and a total. With -Before, the tests run against the converter as it was at that
git revision instead of the working copy. Use it to show that a new test fails before a fix:

  ./word-md/tools/Invoke-WordMdTests.ps1 -Before HEAD~1

-Converter points at any other copy of the converter. Both work through the WORDMD_CONVERTER setting that
word-md/tests/TestDocx.ps1 reads.
.EXAMPLE
./word-md/tools/Invoke-WordMdTests.ps1
.EXAMPLE
./word-md/tools/Invoke-WordMdTests.ps1 -Before main -Path ./word-md/tests/Captions.Tests.ps1
#>
[CmdletBinding(DefaultParameterSetName = 'Current')]
param(
    [string] $Path = (Join-Path $PSScriptRoot '../tests'),
    [Parameter(ParameterSetName = 'Before')] [string] $Before,
    [Parameter(ParameterSetName = 'Converter')] [string] $Converter
)
$ErrorActionPreference = 'Stop'
Import-Module Pester -MinimumVersion 5.0

$temporary = $null
$previous = $env:WORDMD_CONVERTER
try {
    if ($Before) {
        $repository = Join-Path $PSScriptRoot '../..'
        $temporary = Join-Path ([IO.Path]::GetTempPath()) "word-md-before-$([guid]::NewGuid()).ps1"
        $text = git -C $repository show "${Before}:word-md/Convert-WordDocumentToMarkdown.ps1"
        if ($LASTEXITCODE -ne 0) { throw "git could not read the converter at '$Before'." }
        [IO.File]::WriteAllLines($temporary, [string[]] $text)
        $env:WORDMD_CONVERTER = $temporary
    } elseif ($Converter) {
        $env:WORDMD_CONVERTER = (Resolve-Path -LiteralPath $Converter).ProviderPath
    } else {
        $env:WORDMD_CONVERTER = $null
    }

    $configuration = New-PesterConfiguration
    $configuration.Run.Path = $Path
    $configuration.Run.PassThru = $true
    $configuration.Output.Verbosity = 'None'
    $result = Invoke-Pester -Configuration $configuration
    foreach ($test in $result.Tests) { '{0,-7} {1}' -f $test.Result, $test.ExpandedPath }
    foreach ($container in $result.Containers | Where-Object Result -eq 'Failed') {
        # A file that fails during discovery runs no tests, so say so rather than hide it.
        "Failed  $($container.Item): $($container.ErrorRecord | Select-Object -First 1)"
    }
    $summary = '{0} passed, {1} failed, {2} skipped' -f $result.PassedCount, $result.FailedCount, $result.SkippedCount
    # An inconclusive test is neither a pass nor a failure, such as a round trip blocked by a known gap.
    if ($result.InconclusiveCount) { $summary += ", $($result.InconclusiveCount) inconclusive" }
    $summary
} finally {
    $env:WORDMD_CONVERTER = $previous
    if ($temporary) { Remove-Item -LiteralPath $temporary -ErrorAction SilentlyContinue }
}
