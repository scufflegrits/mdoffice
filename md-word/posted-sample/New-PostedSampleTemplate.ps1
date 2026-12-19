#Requires -Version 7
<#
.SYNOPSIS
Makes a made-up Word template laid out like the templates posted for engineers to download.

.DESCRIPTION
The real posted templates cannot come to this repository. This script makes a stand-in with the same
layout and none of their names or wording, so the extractor and converter can be tested on it:

- No content controls, fields for values, or bookmarks. Values that change between documents are
  placeholder text, such as [TITLE], Rev ### and MM/DD/YYYY. Guidance for the writer is highlighted.
- Four sections: the cover (page i), the contents and lists (Roman from ii), the body (from 1) and the
  appendices (from 1, with the letter typed before the page number in the footer).
- Numbered Heading 1 to Heading 6, and one family of heading styles for each appendix letter, A to D.
  Family C has only four levels. Family D's styles below its first name the list but not the level,
  as a real template does.
- Captions numbered by chapter, Table 2-1 and Figure 2-1, with a non-breaking hyphen and two spaces.
- Sample tables with no table style, centred, with a bold header row that repeats; a revision record
  table in the body; and an indented grid table style that documents should not use.

.EXAMPLE
pwsh New-PostedSampleTemplate.ps1
Makes posted-template.docx beside this script.
#>
[CmdletBinding()]
param(
    # Where to write the Word file.
    [string] $Path = (Join-Path $PSScriptRoot 'posted-template.docx')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

function ConvertTo-XmlText([string] $Text) { [Security.SecurityElement]::Escape($Text) }

# A run of text. Highlighted runs are guidance for the writer.
# -Plain leaves out xml:space, as Word does for text with no space at either end.
function T([string] $Text, [switch] $Highlight, [switch] $Bold, [switch] $Plain) {
    $props = ''
    if ($Bold) { $props += '<w:b/>' }
    if ($Highlight) { $props += '<w:highlight w:val="yellow"/>' }
    if ($props) { $props = "<w:rPr>$props</w:rPr>" }
    $space = if ($Plain) { '' } else { ' xml:space="preserve"' }
    '<w:r>{0}<w:t{1}>{2}</w:t></w:r>' -f $props, $space, (ConvertTo-XmlText $Text)
}
function NbHyphen { '<w:r><w:noBreakHyphen/></w:r>' }
function Tab { '<w:r><w:tab/></w:r>' }
function PageBreak { '<w:r><w:br w:type="page"/></w:r>' }
# A field with its current result.
function F([string] $Instruction, [string] $Result) {
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {0} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{1}<w:r><w:fldChar w:fldCharType="end"/></w:r>' -f (ConvertTo-XmlText $Instruction), (T $Result)
}
function P([string] $Style, [string] $Runs = '', [string] $Extra = '') {
    $props = ''
    if ($Style) { $props += "<w:pStyle w:val=""$Style""/>" }
    $props += $Extra
    if ($props) { $props = "<w:pPr>$props</w:pPr>" }
    "<w:p>$props$Runs</w:p>"
}
function Bookmark([int] $Id, [string] $Name, [string] $Runs) {
    "<w:bookmarkStart w:id=""$Id"" w:name=""$Name""/>$Runs<w:bookmarkEnd w:id=""$Id""/>"
}
$borders = '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders>'
# A table laid out as the posted samples are: no table style, centred, sized to its contents, header row repeated.
function Table([string[]] $Widths, [object[]] $Rows, [string] $HeaderStyle = 'TableText10BoldCentered', [string] $CellStyle = 'TableText10', [string] $TableStyle) {
    $styleXml = if ($TableStyle) { "<w:tblStyle w:val=""$TableStyle""/>" } else { '' }
    $grid = ($Widths | ForEach-Object { "<w:gridCol w:w=""$_""/>" }) -join ''
    $xml = "<w:tbl><w:tblPr>$styleXml<w:tblW w:w=""0"" w:type=""auto""/><w:jc w:val=""center""/>$borders<w:tblLook w:val=""04A0"" w:firstRow=""1"" w:lastRow=""0"" w:firstColumn=""1"" w:lastColumn=""0"" w:noHBand=""0"" w:noVBand=""1""/></w:tblPr><w:tblGrid>$grid</w:tblGrid>"
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $rowProps = if ($i -eq 0) { '<w:trPr><w:tblHeader/></w:trPr>' } else { '' }
        $xml += "<w:tr>$rowProps"
        for ($c = 0; $c -lt $Widths.Count; $c++) {
            $rowStyle = if ($i -eq 0) { $HeaderStyle } else { $CellStyle }
            $xml += '<w:tc><w:tcPr><w:tcW w:w="{0}" w:type="dxa"/></w:tcPr>{1}</w:tc>' -f $Widths[$c], (P $rowStyle (T ([string] $Rows[$i][$c])))
        }
        $xml += '</w:tr>'
    }
    "$xml</w:tbl>"
}
function Section([string] $References, [string] $PageNumbers, [switch] $TitlePage) {
    $titleXml = if ($TitlePage) { '<w:titlePg/>' } else { '' }
    "<w:sectPr>$References<w:pgSz w:w=""12240"" w:h=""15840""/><w:pgMar w:top=""1440"" w:right=""1440"" w:bottom=""1440"" w:left=""1440"" w:header=""720"" w:footer=""720"" w:gutter=""0""/>$PageNumbers<w:cols w:space=""720""/>$titleXml</w:sectPr>"
}
function Ref([string] $Kind, [string] $Type, [string] $Id) { "<w:$($Kind)Reference w:type=""$Type"" r:id=""$Id""/>" }

# A caption numbered by chapter: Table 2-1, with a non-breaking hyphen and two spaces before the title.
function Caption([string] $Style, [string] $Label, [string] $Chapter, [int] $Number, [string] $Title, [string] $Letter = '') {
    $runs = (T "$Label $Letter") + (F 'STYLEREF 1 \s' $Chapter) + (NbHyphen) + (F "SEQ $Label \* ARABIC \s 1" ([string] $Number)) + (T "  $Title")
    P $Style $runs
}

# --- Styles ---------------------------------------------------------------------------------------
function Style([string] $Type, [string] $Id, [string] $Name, [string] $Body, [switch] $Custom) {
    $customAttribute = if ($Custom) { ' w:customStyle="1"' } else { '' }
    "<w:style w:type=""$Type""$customAttribute w:styleId=""$Id""><w:name w:val=""$Name""/>$Body</w:style>"
}
$styles = [Collections.Generic.List[string]]::new()
$styles.Add('<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="40" w:after="40"/></w:pPr></w:style>')
$styles.Add('<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>')
$styles.Add('<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>')
$styles.Add((Style paragraph BodyText 'Body Text' '<w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="120" w:after="120"/><w:ind w:firstLine="720"/></w:pPr>'))
$headingSizes = 36, 32, 28, 24, 24, 24
for ($level = 1; $level -le 6; $level++) {
    $numbering = if ($level -eq 1) { '<w:numPr><w:numId w:val="1"/></w:numPr>' } else { "<w:numPr><w:ilvl w:val=""$($level - 1)""/><w:numId w:val=""1""/></w:numPr>" }
    $pageBreak = if ($level -eq 1) { '<w:pageBreakBefore/>' } else { '' }
    $italic = if ($level -ge 5) { '<w:i/>' } else { '' }
    $styles.Add((Style paragraph "Heading$level" "heading $level" ("<w:basedOn w:val=""Normal""/><w:next w:val=""BodyText""/><w:qFormat/><w:pPr><w:keepNext/>$pageBreak$numbering<w:spacing w:before=""240"" w:after=""120""/><w:outlineLvl w:val=""$($level - 1)""/></w:pPr><w:rPr><w:b/>$italic<w:sz w:val=""$($headingSizes[$level - 1])""/></w:rPr>")))
}
for ($level = 1; $level -le 6; $level++) {
    $styles.Add((Style paragraph "TOC$level" "toc $level" ("<w:basedOn w:val=""Normal""/><w:next w:val=""Normal""/><w:pPr><w:tabs><w:tab w:val=""right"" w:leader=""dot"" w:pos=""9350""/></w:tabs><w:ind w:left=""$(($level - 1) * 240)""/></w:pPr>")))
}
$styles.Add((Style paragraph TableofFigures 'table of figures' '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs><w:ind w:left="480" w:hanging="480"/></w:pPr>'))
$styles.Add((Style paragraph ListTitle 'List Title' '<w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="240"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr>' -Custom))
$styles.Add((Style paragraph ListPageLabel 'List Page Label' '<w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="right"/></w:pPr><w:rPr><w:b/></w:rPr>' -Custom))
$styles.Add((Style paragraph CaptionTable 'Caption Table' '<w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr>' -Custom))
$styles.Add((Style paragraph CaptionFigure 'Caption Figure' '<w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="240"/><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr>' -Custom))
$styles.Add((Style paragraph FigureImage 'Figure Image' '<w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:jc w:val="center"/></w:pPr>' -Custom))
$styles.Add((Style paragraph TableText10 'Table Text 10' '<w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="60" w:after="60"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr>' -Custom))
$styles.Add((Style paragraph TableText10BoldCentered 'Table Text 10 Bold Centered' '<w:basedOn w:val="TableText10"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr>' -Custom))
$styles.Add((Style paragraph ReferenceTableText 'Reference Table Text' '<w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="20"/></w:rPr>' -Custom))
$styles.Add((Style paragraph BulletDot 'Bullet Dot' '<w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="6"/></w:numPr><w:spacing w:before="60" w:after="60"/></w:pPr>' -Custom))
$styles.Add((Style paragraph BulletDash 'Bullet Dash' '<w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="7"/></w:numPr><w:spacing w:before="60" w:after="60"/></w:pPr>' -Custom))
$styles.Add((Style paragraph BulletCircle 'Bullet Circle' '<w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="8"/></w:numPr><w:spacing w:before="60" w:after="60"/></w:pPr>' -Custom))
$styles.Add((Style paragraph NumberedStep 'Numbered Step' '<w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="9"/></w:numPr><w:spacing w:before="60" w:after="60"/></w:pPr>' -Custom))
$styles.Add((Style paragraph AppendixTitle 'Appendix Title' '<w:basedOn w:val="Normal"/><w:next w:val="BodyText"/><w:pPr><w:keepNext/><w:pageBreakBefore/><w:spacing w:after="240"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="36"/></w:rPr>' -Custom))
# One family of heading styles for each appendix letter, numbered A1., A1.1 and so on.
$families = [ordered] @{ A = 6; B = 6; C = 4; D = 6 }
$numId = 2
foreach ($letter in $families.Keys) {
    for ($level = 1; $level -le $families[$letter]; $level++) {
        # Family D, below its first level, names the list but not the level, as a real template does.
        $numbering = if ($letter -eq 'D' -and $level -gt 1) { "<w:numPr><w:numId w:val=""$numId""/></w:numPr>" } else { "<w:numPr><w:ilvl w:val=""$($level - 1)""/><w:numId w:val=""$numId""/></w:numPr>" }
        # A chapter follows its appendix's title on the same page.
        $pageBreak = ''
        $styles.Add((Style paragraph "Appx$letter$level" "Appendix $letter Heading $level" ("<w:basedOn w:val=""Normal""/><w:next w:val=""BodyText""/><w:pPr><w:keepNext/>$pageBreak$numbering<w:spacing w:before=""240"" w:after=""120""/><w:outlineLvl w:val=""$($level - 1)""/></w:pPr><w:rPr><w:b/><w:sz w:val=""$($headingSizes[$level - 1])""/></w:rPr>") -Custom))
    }
    $numId++
}
$styles.Add((Style paragraph CoverTitle 'Cover Title' '<w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="2400" w:after="480"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="44"/></w:rPr>' -Custom))
$styles.Add((Style paragraph CoverLabel 'Cover Label' '<w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="18"/></w:rPr>' -Custom))
$styles.Add((Style paragraph CoverValue 'Cover Value' '<w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr>' -Custom))
$styles.Add((Style paragraph CoverDocumentType 'Cover Document Type' '<w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="480"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr>' -Custom))
$styles.Add((Style paragraph CoverBlockText 'Cover Block Text' '<w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="18"/></w:rPr>' -Custom))
$styles.Add((Style paragraph Header header '<w:basedOn w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs></w:pPr>'))
$styles.Add((Style paragraph Footer footer '<w:basedOn w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs></w:pPr><w:rPr><w:sz w:val="18"/></w:rPr>'))
$styles.Add((Style paragraph MarkingLine 'Marking Line' '<w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr>' -Custom))
$styles.Add((Style character Hyperlink Hyperlink '<w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr>'))
$styles.Add((Style table TableGrid 'Table Grid' "<w:basedOn w:val=""TableNormal""/><w:tblPr><w:tblInd w:w=""720"" w:type=""dxa""/>$borders</w:tblPr>"))
$stylesXml = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><w:styles xmlns:w=""$w""><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=""Arial"" w:hAnsi=""Arial"" w:eastAsia=""Arial"" w:cs=""Arial""/><w:sz w:val=""24""/><w:szCs w:val=""24""/><w:lang w:val=""en-US""/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>$($styles -join '')</w:styles>"

# --- Numbering ------------------------------------------------------------------------------------
function Level([int] $Level, [string] $Format, [string] $Text, [string] $Style, [int] $Indent) {
    $styleXml = if ($Style) { "<w:pStyle w:val=""$Style""/>" } else { '' }
    "<w:lvl w:ilvl=""$Level""><w:start w:val=""1""/><w:numFmt w:val=""$Format""/>$styleXml<w:lvlText w:val=""$Text""/><w:lvlJc w:val=""left""/><w:pPr><w:ind w:left=""$Indent"" w:hanging=""$Indent""/></w:pPr></w:lvl>"
}
$abstracts = [Collections.Generic.List[string]]::new()
$levels = for ($l = 0; $l -lt 9; $l++) {
    $text = (1..($l + 1) | ForEach-Object { "%$_" }) -join '.'
    if ($l -eq 0) { $text += '.' }
    Level $l decimal $text $(if ($l -lt 6) { "Heading$($l + 1)" }) (720 + 144 * $l)
}
$abstracts.Add("<w:abstractNum w:abstractNumId=""0""><w:multiLevelType w:val=""multilevel""/>$($levels -join '')</w:abstractNum>")
$abstractId = 1
foreach ($letter in $families.Keys) {
    $levels = for ($l = 0; $l -lt 9; $l++) {
        $text = $letter + ((1..($l + 1) | ForEach-Object { "%$_" }) -join '.')
        if ($l -eq 0) { $text += '.' }
        Level $l decimal $text $(if ($l -lt $families[$letter]) { "Appx$letter$($l + 1)" }) (864 + 144 * $l)
    }
    $abstracts.Add("<w:abstractNum w:abstractNumId=""$abstractId""><w:multiLevelType w:val=""multilevel""/>$($levels -join '')</w:abstractNum>")
    $abstractId++
}
$abstracts.Add("<w:abstractNum w:abstractNumId=""5""><w:multiLevelType w:val=""singleLevel""/>$(Level 0 bullet ([string][char]0x2022) BulletDot 360)</w:abstractNum>")
$abstracts.Add("<w:abstractNum w:abstractNumId=""6""><w:multiLevelType w:val=""singleLevel""/>$((Level 0 bullet ([string][char]0x2013) BulletDash 360) -replace 'w:left="360"', 'w:left="1080"')</w:abstractNum>")
$abstracts.Add("<w:abstractNum w:abstractNumId=""7""><w:multiLevelType w:val=""singleLevel""/>$((Level 0 bullet 'o' BulletCircle 360) -replace 'w:left="360"', 'w:left="1440"')</w:abstractNum>")
$abstracts.Add("<w:abstractNum w:abstractNumId=""8""><w:multiLevelType w:val=""singleLevel""/>$(Level 0 decimal '%1.' NumberedStep 360)</w:abstractNum>")
$nums = (1..9 | ForEach-Object { "<w:num w:numId=""$_""><w:abstractNumId w:val=""$($_ - 1)""/></w:num>" }) -join ''
$numberingXml = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><w:numbering xmlns:w=""$w"">$($abstracts -join '')$nums</w:numbering>"

# --- Document -------------------------------------------------------------------------------------
$body = [Text.StringBuilder]::new()
function Add([string] $Xml) { [void] $body.Append($Xml) }

# Cover.
Add (P CoverTitle (T 'Example Systems [TITLE]'))
Add ((Table -Widths 2880, 2880, 2880 -Rows @(, @('DOCUMENT NUMBER:', 'REVISION:', 'RELEASE DATE:')) -HeaderStyle CoverLabel) -replace '</w:tbl>', ('<w:tr>' + (('EX-1XXXXX', 'Rev ###', 'MM/DD/YYYY' | ForEach-Object { '<w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr>' + (P CoverValue (T $_)) + '</w:tc>' }) -join '') + '</w:tr></w:tbl>'))
Add (P CoverDocumentType (T 'REPORT R###' -Plain))
Add (P CoverBlockText (T 'Marking Category(ies): ????'))
Add (P CoverBlockText (T 'Distribution Statement: ????'))
Add (P CoverBlockText ((T 'Choose the distribution statement for this document and paste it here.' -Highlight)))
Add (P CoverBlockText (T 'Point of contact: First Last, XXX-XXX-XXXX'))
$coverRefs = (Ref header default rIdH1) + (Ref header first rIdH2) + (Ref footer default rIdF2) + (Ref footer first rIdF1)
Add (P '' '' (Section $coverRefs '' -TitlePage))

# Contents and the two lists, numbered in lower-case Roman from ii.
Add (P ListTitle (T 'Table of Contents'))
Add (P ListPageLabel (T 'Page'))
$tocStart = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \o "1-6" \h \z \t "Appendix A Heading 1,1,Appendix B Heading 1,1,Appendix C Heading 1,1,Appendix D Heading 1,1" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
Add (P TOC1 ($tocStart + (T '1.') + (Tab) + (T 'Introduction') + (Tab) + (T '1')))
Add (P TOC2 ((T '1.1') + (Tab) + (T 'Purpose') + (Tab) + (T '1')))
Add (P TOC1 ((T '2.') + (Tab) + (T 'Supplementary Information') + (Tab) + (T '2') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'))
Add (P BodyText '')
Add (P ListTitle ((PageBreak) + (T 'List of Figures')))
Add (P ListPageLabel (T 'Page'))
Add (P TableofFigures ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \h \z \t "Caption Figure" \c </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + (T 'Figure 1-1  Sample Figure') + (Tab) + (T '1') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'))
Add (P BodyText '')
Add (P ListTitle (T 'List of Tables'))
Add (P ListPageLabel (T 'Page'))
Add (P TableofFigures ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \h \z \c "Table" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + (T 'Table 1-1  Sample Table') + (Tab) + (T '1') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'))
Add (P '' '' (Section (Ref footer default rIdF3) '<w:pgNumType w:fmt="lowerRoman" w:start="2"/>'))

# Sample body: guidance, one chapter-numbered table and figure, and the closing reference sections.
Add (P Heading1 (Bookmark 1 '_Toc100' (T 'Introduction')))
Add (P BodyText (T 'Follow the order the contract asks for. Otherwise use the sections below.' -Highlight))
Add (P Heading2 (Bookmark 2 '_Toc101' (T 'Purpose')))
Add (P BodyText (T 'Each table and figure has a caption numbered within its chapter: the number, two spaces and the title, with no period.' -Highlight))
Add (P BulletDot (T 'The chapter number comes first.'))
Add (P BulletDot (T 'The number within the chapter follows a hyphen.'))
Add (P NumberedStep (T 'Insert the caption.'))
Add (P NumberedStep (T 'Type the title after two spaces.'))
Add (Caption CaptionTable Table 1 1 'Sample Table')
Add (Table -Widths 2200, 6000 -Rows @(@('Column Heading 1', 'Column Heading 2'), @('X', 'Chapter number'), @('Y', 'Number within the chapter')))
Add (P FigureImage '')
Add (Caption CaptionFigure Figure 1 1 'Sample Figure')
Add (P Heading1 (Bookmark 3 '_Toc102' (T 'Supplementary Information')))
Add (P BodyText (T 'Keep this chapter last, before the appendices. Remove sections you do not use.' -Highlight))
Add (P Heading2 (T 'Government Referenced Documents'))
Add (Table -Widths 2000, 2500, 4800 -Rows @(@('Section', 'Document Number', 'Document Title'), @('', '', '')) -HeaderStyle ReferenceTableText -CellStyle ReferenceTableText)
Add (P Heading2 (T 'Abbreviations and Acronyms'))
Add (Table -Widths 2300, 7000 -Rows @(@('', ''), @('', '')) -HeaderStyle ReferenceTableText -CellStyle ReferenceTableText)
Add (P Heading2 (T 'Revision Record'))
Add (Table -Widths 1100, 1600, 1600, 5000 -Rows @(@('Revision', 'Release Date', 'Change Authorization', 'Changes Made'), @('000', 'MM/DD/YYYY', 'N/A', '')) -HeaderStyle ReferenceTableText -CellStyle ReferenceTableText -TableStyle TableGrid)
Add (P '' '' (Section (Ref footer default rIdF4) '<w:pgNumType w:start="1"/>'))

# Sample appendix.
Add (P AppendixTitle (T "Appendix A $([char]0x2013) First Appendix"))
Add (P AppxA1 (T 'Appendix A Chapter'))
Add (P BodyText (T 'Pages in an appendix are numbered from 1, with the appendix letter before the number.' -Highlight))
Add (P AppxA2 (T 'Appendix A Section'))
Add (Caption CaptionTable Table 1 1 'Sample Appendix Table' -Letter A)
Add (Table -Widths 2200, 6000 -Rows @(@('Column Heading 1', 'Column Heading 2'), @('X', 'Appendix chapter number')))
[void] $body.Append((Section (Ref footer default rIdF5) '<w:pgNumType w:start="1"/>'))

$documentXml = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><w:document xmlns:w=""$w"" xmlns:r=""$r""><w:body>$body</w:body></w:document>"

# --- Headers and footers --------------------------------------------------------------------------
function Story([string] $Kind, [string] $Paragraphs) {
    "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><w:$Kind xmlns:w=""$w"" xmlns:r=""$r"">$Paragraphs</w:$Kind>"
}
$stories = [ordered] @{
    'header1.xml' = Story hdr ((P MarkingLine (T 'INTERNAL USE')) + (P Header ((T '[Identifier], Rev ###') + (Tab) + (Tab) + (T 'MM/DD/YYYY'))))
    'header2.xml' = Story hdr (P MarkingLine (T 'INTERNAL USE'))
    'footer1.xml' = Story ftr ((P Footer (T 'Example Systems Corporation, 100 Example Way, Example City')) + (P Footer (T 'CAGE Code XXXXX')) + (P Footer (T "$([char]0x00A9) YYYY Example Systems Corporation")) + (P MarkingLine (T 'INTERNAL USE')))
    'footer2.xml' = Story ftr (P Footer '')
    'footer3.xml' = Story ftr ((P Footer ((T 'Page ') + (F 'PAGE' 'ii'))) + (P Footer (T "$([char]0x00A9) YYYY Example Systems Corporation")) + (P MarkingLine (T 'INTERNAL USE')))
    'footer4.xml' = Story ftr ((P Footer ((T 'Page ') + (F 'PAGE' '1'))) + (P Footer (T "$([char]0x00A9) YYYY Example Systems Corporation")) + (P MarkingLine (T 'INTERNAL USE')))
    'footer5.xml' = Story ftr ((P Footer ((T 'Page A') + (F 'PAGE' '1'))) + (P Footer (T "$([char]0x00A9) YYYY Example Systems Corporation")) + (P MarkingLine (T 'INTERNAL USE')))
}
$storyIds = @{ 'header1.xml' = 'rIdH1'; 'header2.xml' = 'rIdH2'; 'footer1.xml' = 'rIdF1'; 'footer2.xml' = 'rIdF2'; 'footer3.xml' = 'rIdF3'; 'footer4.xml' = 'rIdF4'; 'footer5.xml' = 'rIdF5' }

# --- Package --------------------------------------------------------------------------------------
$contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
foreach ($name in $stories.Keys) {
    $kind = if ($name -like 'header*') { 'header' } else { 'footer' }
    $contentTypes += "<Override PartName=""/word/$name"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.$kind+xml""/>"
}
$contentTypes += '</Types>'
$rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>'
$documentRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>'
foreach ($name in $stories.Keys) {
    $kind = if ($name -like 'header*') { 'header' } else { 'footer' }
    $documentRels += "<Relationship Id=""$($storyIds[$name])"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/$kind"" Target=""$name""/>"
}
$documentRels += '</Relationships>'
$settings = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><w:settings xmlns:w=""$w""><w:defaultTabStop w:val=""720""/><w:characterSpacingControl w:val=""doNotCompress""/><w:compat><w:compatSetting w:name=""compatibilityMode"" w:uri=""http://schemas.microsoft.com/office/word"" w:val=""15""/></w:compat></w:settings>"
$core = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Example Systems Report Template</dc:title><dc:creator>md-word sample</dc:creator></cp:coreProperties>'
$app = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>md-word</Application></Properties>'

$parts = [ordered] @{
    '[Content_Types].xml' = $contentTypes
    '_rels/.rels' = $rootRels
    'docProps/core.xml' = $core
    'docProps/app.xml' = $app
    'word/document.xml' = $documentXml
    'word/_rels/document.xml.rels' = $documentRels
    'word/styles.xml' = $stylesXml
    'word/numbering.xml' = $numberingXml
    'word/settings.xml' = $settings
}
foreach ($name in $stories.Keys) { $parts["word/$name"] = $stories[$name] }

# Every part must be well-formed before it is written.
foreach ($name in $parts.Keys) { [void] ([xml] $parts[$name]) }

$target = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
$temp = "$target.tmp"
if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp }
$zip = [IO.Compression.ZipFile]::Open($temp, [IO.Compression.ZipArchiveMode]::Create)
try {
    $utf8 = [Text.UTF8Encoding]::new($false)
    foreach ($name in $parts.Keys) {
        $entry = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
        # A fixed date, so the same script always makes the same file.
        $entry.LastWriteTime = [DateTimeOffset]::new(2026, 12, 18, 0, 0, 0, [TimeSpan]::Zero)
        $stream = $entry.Open()
        try { $bytes = $utf8.GetBytes($parts[$name]); $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
    }
} finally { $zip.Dispose() }
Move-Item -LiteralPath $temp -Destination $target -Force
Write-Information "Created $target" -InformationAction Continue
