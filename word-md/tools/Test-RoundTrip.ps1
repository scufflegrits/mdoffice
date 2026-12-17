#requires -Version 7.0
<#
.SYNOPSIS
Converts testdocs examples to Word with md-word, back with word-md, and checks the result with md-word.
.DESCRIPTION
For each example: md-word makes a .docx, word-md turns it back into Markdown with -ExtractImages, md-word
-Check validates that Markdown, and the frontmatter, heading and caption lines and the [@name] references are
compared with the original, in order. Frontmatter field order and quoting are ignored. Prints one line per example and writes everything to
-OutputFolder, which must not exist yet, so it can be inspected afterwards.

Needs md-word's dependencies (the powershell-yaml module). Leaves out mermaid.md unless asked
for, because it needs a browser: md-word finds Edge on Windows; elsewhere set MDWORD_BROWSER.
This is a quick manual check, not the full round-trip test suite.
.EXAMPLE
./word-md/tools/Test-RoundTrip.ps1 -OutputFolder ~/Desktop/round-trip
.EXAMPLE
./word-md/tools/Test-RoundTrip.ps1 -OutputFolder ./rt -Template technical-memo -Example operations
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string] $OutputFolder,
    [ValidateSet('operations-report', 'procedure-guide', 'technical-memo')] [string] $Template = 'operations-report',
    [string[]] $Example = @('minimal', 'operations', 'draft', 'headings', 'appendices', 'technical-report', 'formatting')
)
$ErrorActionPreference = 'Stop'
$repository = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$mdWord = Join-Path $repository 'md-word/Convert-MarkdownToWord.ps1'
$wordMd = Join-Path $repository 'word-md/Convert-WordDocumentToMarkdown.ps1'
$config = Join-Path $repository "md-portal/templates/$Template/template.json"
$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFolder)
if (Test-Path -LiteralPath $output) { throw "Choose a folder that does not exist yet: $output" }
[void] [IO.Directory]::CreateDirectory($output)

# The lines that must survive: frontmatter fields in any order (quotes removed), then headings and captions in order,
# then every [@name] reference in order. Fenced code and word-exclude blocks are not structure, a heading's closing
# #s are not part of it, and a picture alone on its line without a Figure: line is captioned from its alt text, as
# md-word does.
function Get-Outline([string] $File) {
    $lines = @(Get-Content -LiteralPath $File)
    $end = if ($lines[0] -eq '---') { [Array]::IndexOf($lines, '---', 1) } else { -1 }
    $fields = if ($end -gt 0) { $lines[1..($end - 1)] | ForEach-Object { $_ -replace "^([a-z_]+): '(.*)'$", '$1: $2' -replace "''", "'" } | Sort-Object }
    $fence = $null
    $excluded = $false
    $body = @(foreach ($line in $lines[($end + 1)..($lines.Count - 1)]) {
        if ($fence) { if ($line -match "^\s*$([regex]::Escape($fence))[``~]*\s*$") { $fence = $null }; continue }
        if ($line -match '^\s{0,3}(```+|~~~+)') { $fence = $Matches[1]; continue }
        if ($line -match '^\s*<!--\s*word-exclude-begin\s*-->\s*$') { $excluded = $true; continue }
        if ($line -match '^\s*<!--\s*word-exclude-end\s*-->\s*$') { $excluded = $false; continue }
        if (!$excluded) { $line }
    })
    $structure = for ($i = 0; $i -lt $body.Count; $i++) {
        $line = $body[$i]
        $next = if ($i + 1 -lt $body.Count) { $body[$i + 1] } else { '' }
        if ($line -match '^\s*!\[([^\]]+)\](\([^)]*\)|\[[^\]]*\])\s*$' -and $next -notmatch '^\s*Figure: ') { "Figure: $($Matches[1])" }
        elseif ($line -match '^#{1,7} ') { $line -replace '^(#{1,7} .*?)\s+#+\s*$', '$1' }
        elseif ($line -match '^\s*((Table|Figure): .*)$') { $Matches[1] }
    }
    $references = [regex]::Matches(($body -join "`n"), '(?<!\\)\[@[^\]]+\]') | ForEach-Object { "reference $($_.Value)" }
    @($fields) + @($structure) + @($references)
}

$failed = 0
foreach ($name in $Example) {
    $source = Join-Path $repository "testdocs/$name.md"
    $docx = Join-Path $output "$name.docx"
    $markdown = Join-Path $output "$name.md"
    $status = 'PASS'
    $notes = @()
    try {
        & pwsh -NoProfile -File $mdWord $source $config -NoReviewFile -Output $docx | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "md-word could not convert $name.md" }
        $warnings = $null
        & $wordMd $docx $markdown -ExtractImages -WarningVariable warnings -WarningAction SilentlyContinue | Out-Null
        if ($warnings) { $notes += "$(@($warnings).Count) warning(s): $(($warnings | ForEach-Object Message) -join ' | ')" }
        $check = (& pwsh -NoProfile -File $mdWord $markdown $config -NoReviewFile -Check) -join "`n"
        if ($check -notmatch '"problems":\[\]') { $status = 'FAIL'; $notes += "md-word -Check: $check" }
        $difference = Compare-Object (Get-Outline $source) (Get-Outline $markdown) -SyncWindow 0
        if ($difference) {
            $status = 'FAIL'
            $notes += 'outline differs: ' + (($difference | ForEach-Object { "$($_.SideIndicator) $($_.InputObject)" }) -join ' | ')
        }
    } catch {
        $status = 'FAIL'
        $notes += $_.Exception.Message
    }
    if ($status -eq 'FAIL') { $failed++ }
    '{0,-5} {1}{2}' -f $status, $name, $(if ($notes) { ' — ' + ($notes -join '; ') } else { '' })
}
"Output in $output"
if ($failed) { exit 1 }
