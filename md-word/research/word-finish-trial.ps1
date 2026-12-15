#Requires -Version 7.0
# Run from an interactive Windows desktop with a trusted converter-generated example.
param(
    [Parameter(Mandatory, Position=0)] [string] $Path,
    [ValidateSet('/a','/w')] [string] $StartupSwitch = '/a'
)
$ErrorActionPreference = 'Stop'
if (!$IsWindows) { throw 'Run this trial in PowerShell 7 on Windows with desktop Word.' }
. "$PSScriptRoot/word-trial-checks.ps1"
$source = Get-Item -LiteralPath $Path
if ($source.Extension -ine '.docx' -or $source.PSIsContainer) { throw 'Choose a generated .docx file.' }
$exe = $null
foreach ($hive in 'HKEY_LOCAL_MACHINE', 'HKEY_CURRENT_USER') {
    $key = Get-Item -LiteralPath "Registry::$hive\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE" -ErrorAction SilentlyContinue
    if (!$key) { continue }
    $candidate = ([string] $key.GetValue('')).Trim('"')
    if ($candidate -and (Test-Path -LiteralPath $candidate -PathType Leaf)) {
        $exe = $candidate
        break
    }
}
if (!$exe) { throw 'Desktop Word was not found in machine or user App Paths.' }

# Word exposes a Window object on its _WwG child. Only query the launched process.
if (!('TrialWordWindow' -as [type])) {
    Add-Type @'
using System;
using System.Text;
using System.Runtime.InteropServices;
public static class TrialWordWindow {
    delegate bool Visitor(IntPtr h, IntPtr arg);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr root, Visitor visit, IntPtr arg);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder name, int n);
    [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint id, ref Guid iid,
        [MarshalAs(UnmanagedType.IDispatch)] out object obj);
    public static object Find(IntPtr root, uint pid) {
        uint owner;
        if (root == IntPtr.Zero || GetWindowThreadProcessId(root, out owner)==0 || owner!=pid) return null;
        object result = null;
        EnumChildWindows(root, (h,arg) => {
            var name = new StringBuilder(64);
            GetClassName(h,name,64);
            uint child;
            if (name.ToString()=="_WwG" && GetWindowThreadProcessId(h,out child)!=0 && child==pid) {
                var iid = new Guid("00020400-0000-0000-C000-000000000046");
                if (AccessibleObjectFromWindow(h,0xfffffff0,ref iid,out result)==0) return false;
            }
            return true;
        },IntPtr.Zero);
        return result;
    }
}
'@
}
function Get-WordProcessId {
    Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id
}
$copy = Join-Path $source.DirectoryName "word-trial-$([guid]::NewGuid()).docx"
$hash = (Get-FileHash -LiteralPath $source.FullName).Hash
[IO.File]::Copy($source.FullName, $copy)
Write-Output "Trial copy: $copy"
$before = @(Get-WordProcessId)
Write-Output "Existing Word PIDs: $($before -join ', ')"
$process = Start-Process -FilePath $exe -ArgumentList $StartupSwitch -PassThru
Write-Output "Started Word $StartupSwitch PID $($process.Id)"
$owned = $false
$doc = $word = $window = $blank = $null
try {
    for ($i = 0; $i -lt 100; $i++) {
        $process.Refresh()
        if ($process.HasExited) { throw 'Word exited during startup.' }
        $window = [TrialWordWindow]::Find($process.MainWindowHandle, $process.Id)
        if ($window) { break }
        Start-Sleep -Milliseconds 200
    }
    if (!$window) { throw 'Could not verify the new Word window within 20 seconds.' }
    $word = $window.Application
    $blank = $window.Document
    if ($process.HasExited -or $process.Id -in $before -or $word.Documents.Count -ne 1 -or
        $blank.Path -or !$blank.Saved -or $blank.Content.Text.Trim()) { throw 'Unexpected startup document or process.' }
    $owned = $true
    $other = @(Get-WordProcessId | Where-Object { $_ -notin $before -and $_ -ne $process.Id })
    if ($other.Count) { throw "Startup conflict. Other new Word PIDs: $($other -join ', ')" }
    Write-Output "Word $($word.Version). Startup clear."
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $links = $word.Options.UpdateLinksAtOpen
    try {
        $word.Options.UpdateLinksAtOpen = $false
        $doc = $word.Documents.Open($copy, $false, $false, $false)
        if ($doc.ReadOnly) { throw 'Trial copy opened read-only.' }
        # Force print layout and pagination before Word builds any index.
        $doc.ActiveWindow.View.Type = 3
        $doc.Repaginate()
        Write-Output "Opened trial. Documents: $($word.Documents.Count). Pages: $($doc.ComputeStatistics(2))."
        # Finish numbering in every story before resolving forward references.
        foreach ($pattern in '^\s*(SEQ|STYLEREF)\b', '^\s*(REF|PAGEREF|PAGE|NUMPAGES|SECTIONPAGES)\b') {
            foreach ($first in $doc.StoryRanges) {
                for ($range = $first; $null -ne $range; $range = $range.NextStoryRange) {
                    foreach ($field in $range.Fields) {
                        if ($field.Code.Text -match $pattern -and !$field.Update()) {
                            throw "Field update failed in story $($range.StoryType)."
                        }
                    }
                }
            }
        }
        foreach ($index in $doc.TablesOfContents) { $index.Update() }
        foreach ($index in $doc.TablesOfFigures) { $index.Update() }
        # Building the lists can push the body onto later pages.
        $doc.Repaginate()
        $wdStatisticPages = 2
        $pagesBefore = $doc.ComputeStatistics($wdStatisticPages)
        foreach ($index in $doc.TablesOfContents) { $index.UpdatePageNumbers() }
        foreach ($index in $doc.TablesOfFigures) { $index.UpdatePageNumbers() }
        foreach ($field in $doc.Fields) {
            if ($field.Code.Text -match '^\s*PAGEREF\b' -and !$field.Update()) {
                throw 'Body page reference update failed.'
            }
        }
        foreach ($section in $doc.Sections) {
            foreach ($parts in @($section.Headers, $section.Footers)) {
                foreach ($part in $parts) {
                    if ($part.Exists) {
                        foreach ($field in $part.Range.Fields) {
                            if ($field.Code.Text -match '^\s*(PAGE|PAGEREF|NUMPAGES|SECTIONPAGES)\b' -and !$field.Update()) {
                                throw 'Page field update failed.'
                            }
                        }
                    }
                }
            }
        }
        $doc.Repaginate()
        $pagesAfter = $doc.ComputeStatistics($wdStatisticPages)
        if ($pagesAfter -ne $pagesBefore) {
            Write-Warning "Unstable pagination. Page count changed from $pagesBefore to $pagesAfter. Check the trial copy for stale page numbers."
        } else {
            Write-Output "Page count unchanged after refreshing page numbers ($pagesAfter pages)."
        }
        $beforeSave = @(Get-TrialIndexPages $doc)
        Write-Output "Before save: $($beforeSave -join ', ')"
        $doc.Save()
        $doc.Close(0)
        $doc = $null
        Write-Output "After close. Documents: $($word.Documents.Count)."
        $doc = $word.Documents.Open($copy, $false, $true, $false)
        $reopened = @(Get-TrialIndexPages $doc)
        Write-Output "On reopen: $($reopened -join ', ')"
        if (!$reopened.Count) { Write-Warning 'No tab-separated index page numbers found. Inspect the copy.' }
        elseif (($beforeSave -join ',') -ne ($reopened -join ',')) { Write-Warning 'Index results changed across save and reopen.' }
        if ($pagesAfter -gt 1 -and $reopened.Count -and !@($reopened -notmatch '=1$').Count) {
            Write-Warning 'Every index entry shows page 1. Check the saved copy against its destinations.'
        }
        Write-Output "Reopened saved copy. Sections: $($doc.Sections.Count)."
    } finally { $word.Options.UpdateLinksAtOpen = $links }
} finally {
    try {
        if ($doc) { $doc.Close(0) }
    } finally {
        if ($owned -and !$process.HasExited -and (Test-TrialCanQuit $word $blank)) {
            Write-Output "Quitting trial PID $($process.Id). Remaining documents: $($word.Documents.Count)."
            $word.Quit(0)
        } elseif (!$process.HasExited) {
            if ($owned) { $word.Visible = $true }
            Write-Warning 'Skipped Quit. Inspect the launched Word window manually.'
        }
        if ((Get-FileHash -LiteralPath $source.FullName).Hash -ne $hash) { throw 'Source changed during trial.' }
    }
}
$doc = $window = $word = $blank = $first = $range = $field = $index = $section = $parts = $part = $null
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
if (!$process.WaitForExit(10000)) { throw 'Trial Word process did not exit within 10 seconds.' }
$after = @(Get-WordProcessId)
if (@($before | Where-Object { $_ -notin $after }).Count) { throw 'An existing Word process exited during the trial.' }
Write-Output 'Trial process exited. Check the saved copy and the unrelated unsaved document manually.'
