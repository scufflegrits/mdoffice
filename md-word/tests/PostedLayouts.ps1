<#
Copies of md-word's made-up posted sample with its appendix outline levels laid out another way, for tests in
md-word and word-md. Dot-source this file.

The sample as committed keeps appendix titles out of the contents: the title style has no outline level and
each "Appendix X Heading N" style has outline level N. New-PostedSampleCopy -TitlesInContents lays it out as the
template owners were asked to: the title style at outline level 1, and each heading style at N + 1, under it.
#>

function Edit-PostedSamplePart([IO.Compression.ZipArchive] $Zip, [string] $Part, [scriptblock] $Change) {
    $entry = $Zip.GetEntry($Part)
    $reader = [IO.StreamReader]::new($entry.Open())
    try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
    $changed = & $Change $text
    if ($changed -ceq $text) { throw "Test setup: nothing changed in $Part." }
    $entry.Delete()
    $writer = [IO.StreamWriter]::new($Zip.CreateEntry($Part).Open(), [Text.UTF8Encoding]::new($false))
    try { $writer.Write($changed) } finally { $writer.Dispose() }
}

<#
Writes a copy of the sample to -Path.
-TitlesInContents: the title style at outline level 1, every appendix heading style one level down, and the
  contents field's style list removed, unless -KeepContentsList.
-TitleLevel: the title style's outline level (1 to 9) instead of 1.
-Levels: outline levels (1 to 9) for named styles, such as @{ 'AppxA2' = 2 }, set after the rest.
-BasedOnTitle: styles, such as 'AppxB5', based on the title style with no outline level of their own, as
  "Heading 5 Appendix B" is in the CDRL and Misc templates.
#>
function New-PostedSampleCopy {
    param([Parameter(Mandatory)] [string] $Path, [switch] $TitlesInContents, [int] $TitleLevel, [switch] $KeepContentsList, [hashtable] $Levels = @{}, [string[]] $BasedOnTitle = @())
    $sample = Join-Path $PSScriptRoot '../posted-sample/posted-template.docx'
    Copy-Item -LiteralPath $sample -Destination $Path -Force
    if ($TitlesInContents -and -not $TitleLevel) { $TitleLevel = 1 }
    $zip = [IO.Compression.ZipFile]::Open($Path, 'Update')
    try {
        Edit-PostedSamplePart $zip 'word/styles.xml' {
            param($styles)
            if ($TitlesInContents) {
                $styles = [regex]::Replace($styles, '(<w:style [^>]*w:styleId="Appx[A-Z]\d"[^>]*>.*?<w:outlineLvl w:val=")(\d)(")', {
                    param($m) $m.Groups[1].Value + ([int] $m.Groups[2].Value + 1) + $m.Groups[3].Value }, 'Singleline')
            }
            if ($TitleLevel) {
                $styles = [regex]::Replace($styles, '(<w:style [^>]*w:styleId="AppendixTitle"[^>]*>.*?)(</w:pPr>)', "`${1}<w:outlineLvl w:val=`"$($TitleLevel - 1)`"/>`$2", 'Singleline')
            }
            foreach ($id in $Levels.Keys) {
                $styles = [regex]::Replace($styles, "(<w:style [^>]*w:styleId=`"$id`"[^>]*>.*?<w:outlineLvl w:val=`")\d(`")", "`${1}$($Levels[$id] - 1)`$2", 'Singleline')
            }
            foreach ($id in $BasedOnTitle) {
                $styles = [regex]::Replace($styles, "(<w:style [^>]*w:styleId=`"$id`"[^>]*>.*?)<w:basedOn w:val=`"[^`"]*`"/>(.*?)<w:outlineLvl w:val=`"\d`"/>", '$1<w:basedOn w:val="AppendixTitle"/>$2', 'Singleline')
            }
            $styles
        }
        if ($TitlesInContents -and -not $KeepContentsList) {
            Edit-PostedSamplePart $zip 'word/document.xml' { param($document) $document -replace ' \\t "Appendix [^"]*"', '' }
        }
    } finally { $zip.Dispose() }
    $Path
}
