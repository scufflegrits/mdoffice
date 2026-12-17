#Requires -Version 7
<#
.SYNOPSIS
Puts a "Markdown to Word" shortcut on the desktop that starts the portal with no console window.

.DESCRIPTION
The shortcut runs server.py with pythonw.exe, the project's own Python without a window. So no
console or Windows Terminal window opens, and nothing stays in the taskbar while the portal runs.
Click Quit on the page to stop it. To see the server's messages instead, for example when
something goes wrong, double-click start-portal.cmd.

Run it again after moving the project folder: a shortcut holds full paths, so it is made on each PC
and not shipped in the ZIP file.

.EXAMPLE
pwsh md-portal/New-PortalShortcut.ps1
#>
[CmdletBinding()]
param(
    # Where to put the shortcut. The desktop by default, wherever Windows keeps it.
    [string] $Folder = [Environment]::GetFolderPath('Desktop')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if (-not $IsWindows) { throw 'Desktop shortcuts are made only on Windows. Elsewhere, start the portal with: python3 server.py' }

$windowless = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\runtime\python\pythonw.exe'))
if (-not (Test-Path -LiteralPath $windowless)) {
    throw "The project's own Python is not set up on this PC yet. From the project folder, run: pwsh runtime/Get-Python.ps1"
}

$path = Join-Path $Folder 'Markdown to Word.lnk'
$replacing = Test-Path -LiteralPath $path
$shell = New-Object -ComObject WScript.Shell
try {
    $link = $shell.CreateShortcut($path)
    $link.TargetPath = $windowless
    $link.Arguments = '"' + (Join-Path $PSScriptRoot 'server.py') + '"'
    $link.WorkingDirectory = $PSScriptRoot
    $link.IconLocation = (Join-Path $PSScriptRoot 'icons\portal.ico') + ',0'
    $link.Description = 'Convert Markdown to Word, or Word back to Markdown'
    $link.Save()
} finally {
    [void] [Runtime.InteropServices.Marshal]::ReleaseComObject($shell)
}
Write-Information ($(if ($replacing) { 'Replaced' } else { 'Made' }) + " the shortcut $path") -InformationAction Continue
return $path
