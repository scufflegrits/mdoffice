#Requires -Version 7
<#
.SYNOPSIS
Makes a small Word file holding only the given styles, for a template supplement.

.DESCRIPTION
A group normally makes its supplement's Word file in Word, where it can see its styles. This
script makes one without Word: the sample beside it, and the supplements the tests need. The file
opens in Word and shows one paragraph in each paragraph style.

.EXAMPLE
pwsh New-SupplementDocx.ps1
Makes the sample supplement.docx beside this script.
#>
[CmdletBinding()]
param(
    # Where to write the Word file.
    [string] $Path = (Join-Path $PSScriptRoot 'supplement.docx'),
    # The <w:style> elements, as XML text with the w: prefix. The sample's styles if left out.
    [string] $StylesXml
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if (-not $StylesXml) {
    $StylesXml = @'
<w:style w:type="paragraph" w:customStyle="1" w:styleId="GroupDivider">
  <w:name w:val="Group Divider"/>
  <w:basedOn w:val="BodyText"/>
  <w:next w:val="BodyText"/>
  <w:qFormat/>
  <w:pPr>
    <w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="7F7F7F"/></w:pBdr>
    <w:spacing w:before="120" w:after="240"/>
  </w:pPr>
  <w:rPr><w:sz w:val="8"/></w:rPr>
</w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="Note">
  <w:name w:val="Note"/>
  <w:basedOn w:val="BodyText"/>
  <w:qFormat/>
  <w:pPr>
    <w:pBdr><w:left w:val="single" w:sz="24" w:space="8" w:color="2E74B5"/></w:pBdr>
    <w:shd w:val="clear" w:color="auto" w:fill="EAF1FB"/>
    <w:ind w:left="284"/>
  </w:pPr>
</w:style>
'@
}

$wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$styles = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n<w:styles xmlns:w=`"$wordNs`">" +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/><w:basedOn w:val="Normal"/></w:style>' +
    $StylesXml + '</w:styles>'

# One sample paragraph in each paragraph style, so the file shows its styles when opened in Word.
$parsed = [xml] $styles
$manager = [Xml.XmlNamespaceManager]::new($parsed.NameTable)
$manager.AddNamespace('w', $wordNs)
$paragraphs = foreach ($style in $parsed.SelectNodes("/w:styles/w:style[@w:type='paragraph' and @w:customStyle='1']", $manager)) {
    $name = [Security.SecurityElement]::Escape($style.SelectSingleNode('w:name', $manager).GetAttribute('val', $wordNs))
    '<w:p><w:pPr><w:pStyle w:val="{0}"/></w:pPr><w:r><w:t>{1}</w:t></w:r></w:p>' -f $style.GetAttribute('styleId', $wordNs), $name
}
$document = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n<w:document xmlns:w=`"$wordNs`"><w:body>" +
    ($paragraphs -join '') + '<w:sectPr/></w:body></w:document>'

$parts = [ordered] @{
    '[Content_Types].xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'
    '_rels/.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    'word/_rels/document.xml.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
    'word/document.xml' = $document
    'word/styles.xml' = $styles
}

$full = [IO.Path]::GetFullPath($Path)
if (Test-Path -LiteralPath $full) { Remove-Item -LiteralPath $full }
$zip = [IO.Compression.ZipFile]::Open($full, [IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($name in $parts.Keys) {
        $writer = [IO.StreamWriter]::new($zip.CreateEntry($name).Open(), [Text.UTF8Encoding]::new($false))
        try { $writer.Write($parts[$name]) } finally { $writer.Dispose() }
    }
} finally { $zip.Dispose() }
$full
