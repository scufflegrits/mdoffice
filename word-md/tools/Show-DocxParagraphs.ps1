#requires -Version 7.0
<#
.SYNOPSIS
Lists the paragraphs of a .docx body with their style, numbering, fields, bookmarks and links.
.DESCRIPTION
Shows what word-md has to work with: one line per paragraph, in document order, including table cells.
Markers in the text:
  {b} {s} {e}   complex field begin, separate and end
  {I:...}       field instruction text
  {S:...}       simple field (w:fldSimple) instruction
  {B:name}      bookmark start
  {H:anchor}    internal hyperlink
By default the listing starts at the first heading or the BodyStart bookmark. -All lists the cover too.
.EXAMPLE
./word-md/tools/Show-DocxParagraphs.ps1 ./operations.docx
.EXAMPLE
./word-md/tools/Show-DocxParagraphs.ps1 ./operations.docx -All
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory, Position = 0)] [string] $Path,
    [switch] $All
)
$ErrorActionPreference = 'Stop'
$w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

$zip = [IO.Compression.ZipFile]::OpenRead((Resolve-Path -LiteralPath $Path).ProviderPath)
try {
    $stream = $zip.GetEntry('word/document.xml').Open()
    try {
        $document = [xml]::new()
        $document.XmlResolver = $null
        $document.Load($stream)
    } finally { $stream.Dispose() }
} finally { $zip.Dispose() }

$ns = [Xml.XmlNamespaceManager]::new($document.NameTable)
$ns.AddNamespace('w', $w)
$started = [bool] $All
foreach ($paragraph in $document.SelectNodes('/w:document/w:body//w:p', $ns)) {
    $style = $paragraph.SelectSingleNode('w:pPr/w:pStyle/@w:val', $ns).Value
    $numbering = ''
    $numPr = $paragraph.SelectSingleNode('w:pPr/w:numPr', $ns)
    if ($numPr) {
        $numId = $numPr.SelectSingleNode('w:numId/@w:val', $ns).Value
        $ilvl = $numPr.SelectSingleNode('w:ilvl/@w:val', $ns).Value
        $numbering = "num=$(if ($numId) { $numId } else { '-' })/$(if ($ilvl) { $ilvl } else { '-' })"
    }
    $text = [Text.StringBuilder]::new()
    foreach ($node in $paragraph.SelectNodes('descendant::*', $ns)) {
        if ($node.NamespaceURI -ne $w) { continue }
        switch ($node.LocalName) {
            't' { [void] $text.Append($node.InnerText) }
            'instrText' { [void] $text.Append("{I:$($node.InnerText)}") }
            'fldChar' { [void] $text.Append('{' + $node.GetAttribute('fldCharType', $w).Substring(0, 1) + '}') }
            'fldSimple' { [void] $text.Append("{S:$($node.GetAttribute('instr', $w))}") }
            'bookmarkStart' { [void] $text.Append("{B:$($node.GetAttribute('name', $w))}") }
            'hyperlink' {
                $anchor = $node.GetAttribute('anchor', $w)
                if ($anchor) { [void] $text.Append("{H:$anchor}") }
            }
        }
    }
    $line = $text.ToString()
    if ($line.Contains('{B:BodyStart}') -or "$style" -like 'Heading*') { $started = $true }
    if (!$started) { continue }
    if ($line.Length -gt 200) { $line = $line.Substring(0, 200) }
    '{0,-16} {1,-10} {2}' -f $style, $numbering, $line
}
