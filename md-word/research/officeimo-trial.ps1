# OfficeIMO trial, December 2026. See officeimo-trial.md for the results.
#
# Builds a document with opening pages numbered ii, iii..., a body restarting at 1, and
# Appendix A, then checks whether OfficeIMO can number the appendix pages A-1.
#
# To rerun it, download the module beside this script without installing it, then run the script:
#   Save-Module PSWriteOffice -Path ./modules -RequiredVersion 3.6.2
#   ./officeimo-trial.ps1 -Out ./trial.docx
# A later version will need its folder name below. Do not commit modules/ or trial.docx.
param([string] $Out = "$PSScriptRoot/trial.docx", [string] $Version = '3.6.2')
$ErrorActionPreference = 'Stop'
Import-Module "$PSScriptRoot/modules/PSWriteOffice/$Version/PSWriteOffice.psd1"
function Note($t) { Write-Host "-- $t" }

# Structure and footers through the PSWriteOffice commands.
New-OfficeWord -Path $Out -Force {
    Add-OfficeWordParagraph -Text 'Revision history' -Style Heading1
    Add-OfficeWordTableOfContents -Style Template1
    Add-OfficeWordFooter { Add-OfficeWordPageNumber }
    Add-OfficeWordSection -BreakType NextPage {
        Add-OfficeWordParagraph -Text 'Introduction' -Style Heading1
        Add-OfficeWordParagraph -Text 'Body text.'
        Add-OfficeWordFooter { Add-OfficeWordPageNumber }
    }
    Add-OfficeWordSection -BreakType NextPage {
        Add-OfficeWordParagraph -Text 'Port List' -Style Heading7
        Add-OfficeWordParagraph -Text 'Appendix text.'
        Add-OfficeWordFooter { Add-OfficeWordPageNumber }
    }
}
Note 'structure, TOC and PAGE footers: PSWriteOffice commands'

# Page numbering per section through the .NET API.
$doc = [OfficeIMO.Word.WordDocument]::Load($Out, $null)
Note "sections: $($doc.Sections.Count)"
[void] $doc.Sections[0].AddPageNumbering(2, [OfficeIMO.Word.WordNumberFormat]::LowerRoman)
[void] $doc.Sections[1].AddPageNumbering(1, [OfficeIMO.Word.WordNumberFormat]::Decimal)
[void] $doc.Sections[2].AddPageNumbering(1, [OfficeIMO.Word.WordNumberFormat]::Decimal)
$doc.Save(); $doc.Dispose()
Note 'roman, then restart at 1: OfficeIMO API'

# ---- Chapter numbering, which the API lacks: edit the saved XML directly.
Add-Type -AssemblyName System.IO.Compression
$zip = [IO.Compression.ZipFile]::Open($Out, 'Update')
function Edit-Part($name, [scriptblock] $change) {
    $entry = $zip.GetEntry($name)
    $r = [IO.StreamReader]::new($entry.Open()); $text = $r.ReadToEnd(); $r.Dispose()
    $new = & $change $text
    if ($new -eq $text) { throw "No change made to $name" }
    $entry.Delete(); $e = $zip.CreateEntry($name)
    $w = [IO.StreamWriter]::new($e.Open(), [Text.UTF8Encoding]::new($false)); $w.Write($new); $w.Dispose()
}
$hasNumbering = [bool] $zip.GetEntry('word/numbering.xml')
Note "numbering part present: $hasNumbering"
$absNum = '<w:abstractNum w:abstractNumId="900"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperLetter"/><w:pStyle w:val="Heading7"/><w:lvlText w:val="Appendix %1"/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>'
$numInst = '<w:num w:numId="900"><w:abstractNumId w:val="900"/></w:num>'
if ($hasNumbering) {
    Edit-Part 'word/numbering.xml' { param($t) $t = [regex]::Replace($t, '(<w:numbering[^>]*>)', "`$1$absNum", 1); $t -replace '</w:numbering>', "$numInst</w:numbering>" }
} else {
    # OfficeIMO made no numbering part, so add one, with its relationship and content type.
    $e = $zip.CreateEntry('word/numbering.xml'); $w = [IO.StreamWriter]::new($e.Open(), [Text.UTF8Encoding]::new($false))
    $w.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' + $absNum + $numInst + '</w:numbering>'); $w.Dispose()
    Edit-Part 'word/_rels/document.xml.rels' { param($t) $t -replace '</Relationships>', '<Relationship Id="rIdNum900" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>' }
    Edit-Part '[Content_Types].xml' { param($t) $t -replace '</Types>', '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>' }
}
Edit-Part 'word/styles.xml' { param($t) [regex]::Replace($t, '(<w:style [^>]*w:styleId="Heading7"[^>]*>.*?<w:pPr>)', '$1<w:numPr><w:numId w:val="900"/></w:numPr>', [Text.RegularExpressions.RegexOptions]::Singleline) }
Edit-Part 'word/document.xml' { param($t)
    $m = [regex]::Matches($t, '<w:pgNumType[^>]*/>')
    $last = $m[$m.Count - 1]
    $t.Remove($last.Index, $last.Length).Insert($last.Index, ($last.Value -replace '/>$', ' w:chapStyle="7" w:chapSep="hyphen"/>')) }
$zip.Dispose()
Note 'chapter numbering added to the last section by editing XML'

# ---- Does a later OfficeIMO load, field update and save keep it?
$doc = [OfficeIMO.Word.WordDocument]::Load($Out, $null)
$report = $doc.UpdateFieldsAndGetReport()
Note ("OfficeIMO field update: " + (($report | Format-List | Out-String -Width 200) -replace '\s+', ' ').Trim())
$doc.Save(); $doc.Dispose()
Note 'reopened, fields updated and saved through OfficeIMO'
