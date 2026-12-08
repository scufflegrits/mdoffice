#Requires -Version 7.0

[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string] $Markdown,
    [Parameter(Mandatory)] [string] $TemplateConfig,
    [string] $Metadata,
    [string] $Output,
    [switch] $Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$relationNs = 'http://schemas.openxmlformats.org/package/2006/relationships'
$contentTypeNs = 'http://schemas.openxmlformats.org/package/2006/content-types'
$officeRelationNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$utf8 = [Text.UTF8Encoding]::new($false, $true)
$inlinePattern = '\*\*(?<bold>[^*]+)\*\*|\*(?<italic>[^*]+)\*|\x60(?<code>[^\x60]+)\x60'

function ConvertTo-XmlText([string] $Text) {
    [Security.SecurityElement]::Escape($Text)
}

function New-TextRun([string] $Text, [string] $Properties = '') {
    if ($Properties) { $Properties = "<w:rPr>$Properties</w:rPr>" }
    '<w:r>{0}<w:t xml:space="preserve">{1}</w:t></w:r>' -f $Properties, (ConvertTo-XmlText $Text)
}

function ConvertTo-InlineRuns([string] $Text, [switch] $Bold) {
    $plainProperties = ''
    if ($Bold) { $plainProperties = '<w:b/>' }
    $runs = [Text.StringBuilder]::new()
    $offset = 0
    foreach ($match in [regex]::Matches($Text, $inlinePattern)) {
        if ($match.Index -gt $offset) {
            [void] $runs.Append((New-TextRun $Text.Substring($offset, $match.Index - $offset) $plainProperties))
        }
        if ($match.Groups['bold'].Success) {
            [void] $runs.Append((New-TextRun $match.Groups['bold'].Value '<w:b/>'))
        } elseif ($match.Groups['italic'].Success) {
            [void] $runs.Append((New-TextRun $match.Groups['italic'].Value ($plainProperties + '<w:i/>')))
        } else {
            $codeProperties = '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>' + $plainProperties
            [void] $runs.Append((New-TextRun $match.Groups['code'].Value $codeProperties))
        }
        $offset = $match.Index + $match.Length
    }
    if ($offset -lt $Text.Length) {
        [void] $runs.Append((New-TextRun $Text.Substring($offset) $plainProperties))
    }
    $runs.ToString()
}

function New-Paragraph([string] $Style, [string] $Runs, [switch] $NewPage, [string] $Alignment) {
    $properties = ''
    if ($NewPage) { $properties = '<w:pageBreakBefore/>' }
    if ($Alignment) { $properties += '<w:jc w:val="{0}"/>' -f $Alignment }
    '<w:p><w:pPr><w:pStyle w:val="{0}"/>{1}</w:pPr>{2}</w:p>' -f (ConvertTo-XmlText $Style), $properties, $Runs
}

function New-FieldStart([string] $Instruction) {
    '<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> {0} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' -f (ConvertTo-XmlText $Instruction)
}

function New-BookmarkStart($Entry) {
    '<w:bookmarkStart w:id="{0}" w:name="{1}"/>' -f $Entry.Id, $Entry.Bookmark
}

function New-BookmarkEnd($Entry) {
    '<w:bookmarkEnd w:id="{0}"/>' -f $Entry.Id
}

function New-Entry([int] $Id, [string] $Text, [string] $Style) {
    [pscustomobject] @{
        Id = $Id
        Text = $Text
        Style = $Style
        Bookmark = "Entry$Id"
    }
}

function New-Index([string] $Instruction, [object[]] $Entries, [string] $FallbackStyle) {
    $fieldEnd = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    $start = New-FieldStart $Instruction
    if ($Entries.Count -eq 0) {
        return New-Paragraph $FallbackStyle ($start + (New-TextRun 'No entries') + $fieldEnd)
    }
    for ($i = 0; $i -lt $Entries.Count; $i++) {
        $entry = $Entries[$i]
        $runs = ''
        if ($i -eq 0) { $runs += $start }
        $runs += '<w:hyperlink w:anchor="{0}">{1}</w:hyperlink>' -f $entry.Bookmark, (New-TextRun $entry.Text)
        # Word resolves the page numbers when it refreshes the index.
        $runs += '<w:r><w:tab/></w:r><w:fldSimple w:instr=" PAGEREF {0} \h " w:dirty="true"/>' -f $entry.Bookmark
        if ($i -eq $Entries.Count - 1) { $runs += $fieldEnd }
        New-Paragraph $entry.Style $runs
    }
}

function New-Caption($Entry, [string] $Label, [int] $Number, [string] $Text, [string] $Style, [switch] $NewPage) {
    $runs = (New-BookmarkStart $Entry) + (New-TextRun "$Label ")
    $runs += (New-FieldStart "SEQ $Label \* ARABIC") + (New-TextRun "$Number")
    $runs += '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    $runs += (New-TextRun ". $Text") + (New-BookmarkEnd $Entry)
    New-Paragraph $Style $runs -NewPage:$NewPage
}

function Split-TableRow([string] $Line) {
    $row = $Line.Trim()
    $start = 0
    foreach ($separator in [regex]::Matches($row, '(?<!\\)(?:\\\\)*\|')) {
        $pipe = $separator.Index + $separator.Length - 1
        if ($pipe -gt 0) { $row.Substring($start, $pipe - $start).Trim().Replace('\|', '|') }
        $start = $pipe + 1
    }
    if ($start -lt $row.Length) { $row.Substring($start).Trim().Replace('\|', '|') }
}

function New-Table([object[]] $Rows, [string[]] $Alignments, $Config) {
    $columns = $Rows[0].Count
    $width = [int] ($Config.pageWidthInches * 1440 / $columns)
    $style = ConvertTo-XmlText $Config.styles.table
    $xml = [Text.StringBuilder]::new()
    [void] $xml.Append(('<w:tbl><w:tblPr><w:tblStyle w:val="{0}"/><w:tblW w:w="5000" w:type="pct"/><w:tblLook w:val="04A0" w:firstRow="1" w:noVBand="1"/></w:tblPr><w:tblGrid>' -f $style))
    for ($i = 0; $i -lt $columns; $i++) {
        [void] $xml.Append(('<w:gridCol w:w="{0}"/>' -f $width))
    }
    [void] $xml.Append('</w:tblGrid>')
    for ($r = 0; $r -lt $Rows.Count; $r++) {
        [void] $xml.Append('<w:tr><w:trPr><w:cantSplit/>')
        if ($r -eq 0 -and $Config.repeatTableHeader) { [void] $xml.Append('<w:tblHeader/>') }
        [void] $xml.Append('</w:trPr>')
        for ($column = 0; $column -lt $columns; $column++) {
            $runs = ConvertTo-InlineRuns $Rows[$r][$column] -Bold:($r -eq 0)
            [void] $xml.Append(('<w:tc><w:tcPr><w:tcW w:w="{0}" w:type="dxa"/></w:tcPr>' -f $width))
            [void] $xml.Append((New-Paragraph $Config.styles.cell $runs -Alignment $Alignments[$column]))
            [void] $xml.Append('</w:tc>')
        }
        [void] $xml.Append('</w:tr>')
    }
    [void] $xml.Append('</w:tbl>')
    $xml.ToString()
}

function Read-PngUInt32([byte[]] $Bytes, [int] $Offset) {
    [int64] $Bytes[$Offset] * 16777216 + $Bytes[$Offset + 1] * 65536 + $Bytes[$Offset + 2] * 256 + $Bytes[$Offset + 3]
}

function Get-PngSize([byte[]] $Bytes) {
    if ($Bytes.Length -lt 33 -or [BitConverter]::ToString($Bytes[0..7]) -ne '89-50-4E-47-0D-0A-1A-0A' -or
        [Text.Encoding]::ASCII.GetString($Bytes, 12, 4) -cne 'IHDR') {
        throw 'The embedded image must be a PNG.'
    }
    $width = Read-PngUInt32 $Bytes 16
    $height = Read-PngUInt32 $Bytes 20
    if ($width -lt 1 -or $height -lt 1) { throw 'The PNG has invalid dimensions.' }
    $hasImageData = $false
    for ($offset = 8; $offset + 12 -le $Bytes.Length; $offset += $length + 12) {
        $length = Read-PngUInt32 $Bytes $offset
        if ($length -gt $Bytes.Length - $offset - 12) { break }
        $type = [Text.Encoding]::ASCII.GetString($Bytes, $offset + 4, 4)
        if ($offset -eq 8 -and $length -ne 13) { break }
        if ($type -ceq 'IDAT' -and $length -gt 0) { $hasImageData = $true }
        if ($type -ceq 'IEND') {
            if ($length -eq 0 -and $hasImageData) { return [pscustomobject] @{ Width = $width; Height = $height } }
            break
        }
    }
    throw 'The PNG is incomplete or has no image data.'
}

function Add-Image($Image, $Relations, $Zip, $Config) {
    $size = $Image.Size
    $widthLimit = [double] $Config.maxImageWidthInches * 914400
    $heightLimit = [double] $Config.maxImageHeightInches * 914400
    $scale = [Math]::Min(9525, [Math]::Min($widthLimit / $size.Width, $heightLimit / $size.Height))
    $width = [long] ($size.Width * $scale)
    $height = [long] ($size.Height * $scale)
    $id = "rIdPilotImage$($Image.Id)"
    if ($Relations.DocumentElement.SelectSingleNode("*[@Id='$id']")) {
        throw "Image relationship '$id' is in use."
    }
    $file = "media/pilot-image-$($Image.Id).png"
    if ($Zip.GetEntry("word/$file")) { throw "Image part '$file' is in use." }
    $relation = $Relations.CreateElement('Relationship', $relationNs)
    $relation.SetAttribute('Id', $id)
    $relation.SetAttribute('Type', "$officeRelationNs/image")
    $relation.SetAttribute('Target', $file)
    [void] $Relations.DocumentElement.AppendChild($relation)
    $stream = $Zip.CreateEntry("word/$file").Open()
    try { $stream.Write($Image.Bytes, 0, $Image.Bytes.Length) } finally { $stream.Dispose() }

    $alt = ConvertTo-XmlText $Image.Alt
    @"
<w:r><w:drawing>
<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
           xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
           xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
           xmlns:r="$officeRelationNs">
  <wp:extent cx="$width" cy="$height"/>
  <wp:docPr id="$($Image.Id)" name="Markdown image $($Image.Id)" descr="$alt"/>
  <wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>
  <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
    <pic:pic>
      <pic:nvPicPr><pic:cNvPr id="0" name="Embedded PNG"/><pic:cNvPicPr/></pic:nvPicPr>
      <pic:blipFill><a:blip r:embed="$id"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
      <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="$width" cy="$height"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
    </pic:pic>
  </a:graphicData></a:graphic>
</wp:inline></w:drawing></w:r>
"@
}

function Read-Part($Zip, [string] $Name) {
    $entry = $Zip.GetEntry($Name)
    if ($null -eq $entry) { throw "Template is missing $Name." }
    $stream = $entry.Open()
    try {
        $document = [xml]::new()
        $document.PreserveWhitespace = $true
        $document.Load($stream)
        return ,$document
    } finally { $stream.Dispose() }
}

function Write-Part($Zip, [string] $Name, [xml] $Part) {
    $entry = $Zip.GetEntry($Name)
    if ($entry) { $entry.Delete() }
    $stream = $Zip.CreateEntry($Name).Open()
    try { $Part.Save($stream) } finally { $stream.Dispose() }
}

function Get-Namespaces([xml] $Part) {
    $manager = [Xml.XmlNamespaceManager]::new($Part.NameTable)
    $manager.AddNamespace('w', $wordNs)
    $manager.AddNamespace('wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing')
    return ,$manager
}

function Find-BodyMarker([xml] $Document, $Ns, [string] $Name) {
    foreach ($bookmark in $Document.SelectNodes('/w:document/w:body/w:p/w:bookmarkStart', $Ns)) {
        if ($bookmark.GetAttribute('name', $wordNs) -ceq $Name) { $bookmark.ParentNode }
    }
}

function Replace-BodyMarker([Xml.XmlElement] $Marker, [string] $Markup) {
    $fragment = $Marker.OwnerDocument.CreateDocumentFragment()
    $fragment.InnerXml = "<root xmlns:w=""$wordNs"">$Markup</root>"
    $wrapper = $fragment.FirstChild
    while ($wrapper.HasChildNodes) {
        [void] $Marker.ParentNode.InsertBefore($wrapper.FirstChild, $Marker)
    }
    [void] $Marker.ParentNode.RemoveChild($Marker)
}

function Set-MetadataControls([xml] $Part, $Config, $Values, $Found) {
    $ns = Get-Namespaces $Part
    foreach ($control in $Part.SelectNodes('//w:sdt[w:sdtPr/w:tag]', $ns)) {
        $tag = $control.SelectSingleNode('w:sdtPr/w:tag', $ns).GetAttribute('val', $wordNs)
        foreach ($mapping in $Config.metadataTags.PSObject.Properties) {
            if ($tag -cne $mapping.Value) { continue }
            $runs = $control.SelectNodes('w:sdtContent//w:t', $ns)
            if ($runs.Count -eq 0) { throw "Metadata control '$tag' must contain a text run." }
            $placeholder = $control.SelectSingleNode('w:sdtPr/w:showingPlcHdr', $ns)
            if ($placeholder) {
                [void] $placeholder.ParentNode.RemoveChild($placeholder)
                $placeholderStyle = $runs[0].ParentNode.SelectSingleNode('w:rPr/w:rStyle[@w:val="PlaceholderText"]', $ns)
                if ($placeholderStyle) { [void] $placeholderStyle.ParentNode.RemoveChild($placeholderStyle) }
            }
            $runs[0].InnerText = $Values.($mapping.Name)
            for ($r = 1; $r -lt $runs.Count; $r++) { $runs[$r].InnerText = '' }
            $Found[$mapping.Name]++
        }
    }
}

function Get-TocInstruction($Config, $StyleNames) {
    $styles = [Collections.Generic.List[string]]::new()
    $custom = $false
    for ($level = 1; $level -le $Config.tocDepth; $level++) {
        $id = $Config.styles.headings[$level - 1]
        if ($id -cne "Heading$level") { $custom = $true }
        $styles.Add($StyleNames[$id])
    }
    if (-not $custom) { return 'TOC \o "1-{0}" \h \z' -f $Config.tocDepth }

    $separator = [cultureinfo]::CurrentCulture.TextInfo.ListSeparator
    $styleLevels = for ($level = 1; $level -le $styles.Count; $level++) {
        $name = $styles[$level - 1]
        if ([string]::IsNullOrWhiteSpace($name) -or $name.Contains($separator) -or $name.Contains('"')) {
            throw "Heading style '$name' cannot be used in the Word contents field with list separator '$separator'."
        }
        $name
        $level
    }
    'TOC \t "{0}" \h \z' -f ($styleLevels -join $separator)
}

$mdPath = (Resolve-Path -LiteralPath $Markdown).ProviderPath
$configPath = (Resolve-Path -LiteralPath $TemplateConfig).ProviderPath
$configDir = [IO.Path]::GetDirectoryName($configPath)
$config = Get-Content -Raw -LiteralPath $configPath | ConvertFrom-Json
$template = (Resolve-Path -LiteralPath (Join-Path $configDir $config.template)).ProviderPath
$mdDir = [IO.Path]::GetDirectoryName($mdPath)
if (-not $Metadata) { $Metadata = [IO.Path]::ChangeExtension($mdPath, '.metadata.json') }
if (-not $Output) { $Output = [IO.Path]::ChangeExtension($mdPath, '.docx') }
$metadataPath = (Resolve-Path -LiteralPath $Metadata).ProviderPath
$values = Get-Content -Raw -LiteralPath $metadataPath | ConvertFrom-Json
$destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
foreach ($inputPath in @($mdPath, $configPath, $metadataPath, $template)) {
    if ($destination -ieq $inputPath) { throw 'The output path must differ from every input path.' }
}
if ([IO.Path]::GetExtension($destination) -ine '.docx') { throw 'Specify a .docx output path.' }
if ((Test-Path -LiteralPath $destination) -and -not $Force) {
    throw "Output exists. Specify -Force to replace it: $destination"
}
foreach ($key in 'title', 'release', 'marking') {
    if ($values.PSObject.Properties.Name -notcontains $key -or $values.$key -isnot [string] -or
        [string]::IsNullOrWhiteSpace($values.$key) -or $values.$key -match '[\r\n]') {
        throw "Metadata '$key' must contain a single line of text."
    }
}
if ($config.tocDepth -lt 1 -or $config.tocDepth -gt $config.styles.headings.Count -or
    $config.styles.headings.Count -ne $config.styles.tocEntries.Count) {
    throw 'The TOC depth must match the configured heading and TOC styles.'
}
foreach ($kind in 'table', 'figure') {
    if ($config.captions.$kind.label -notmatch '^[A-Za-z][A-Za-z0-9_]*$' -or
        $config.captions.$kind.position -notin 'above', 'below') {
        throw "Use a one-word Word caption label and an above or below position for $kind."
    }
}
if ($config.captions.table.label -ieq $config.captions.figure.label) { throw 'Table and figure labels must differ.' }

$lines = [IO.File]::ReadAllLines($mdPath, $utf8)
$headingPattern = '^(#{1,3})[ \t]+(.+)$'
$imagePattern = '^!\[(?<alt>[^\]]*)\]\((?:<(?<source>[^>]+)>|(?<source>[^)\s]+))(?:[ \t]+(?:"[^"]*"|''[^'']*''))?\)$'
$imageStartPattern = '(?<!\\)!\[[^\]]*\]\('
$bulletPattern = '^[-*+][ \t]+(.+)$'
$paragraph = [Collections.Generic.List[string]]::new()
$blocks = [Collections.Generic.List[object]]::new()
for ($i = 0; $i -lt $lines.Length; $i++) {
    $line = $lines[$i].Trim()
    $delimiter = @()
    if ($line.Contains('|') -and $i + 1 -lt $lines.Length -and $lines[$i + 1].Contains('|')) {
        $delimiter = @(Split-TableRow $lines[$i + 1])
    }
    $isTable = $delimiter.Count -gt 0 -and @($delimiter -notmatch '^:?-+:?$').Count -eq 0
    $isImage = $line -match $imagePattern
    $isBlock = $line -eq '' -or $line -eq '<!-- pagebreak -->' -or $line -match $headingPattern -or
        $isImage -or $isTable -or $line -match $bulletPattern
    if ($isBlock -and $paragraph.Count -gt 0) {
        $blocks.Add(@{ Kind = 'body'; Text = $paragraph -join ' ' })
        $paragraph.Clear()
    }
    if ($line -eq '') { continue }
    if (-not $isImage -and ($line -replace '\x60[^\x60]+\x60', '') -match $imageStartPattern) {
        throw "Put the image on its own line (line $($i + 1))."
    }
    if ($line -eq '<!-- pagebreak -->') {
        $blocks.Add(@{ Kind = 'break' })
    } elseif ($line -match $headingPattern) {
        $headingText = $Matches[2].Trim() -replace '[ \t]+#+$', ''
        $blocks.Add(@{ Kind = 'heading'; Level = $Matches[1].Length; Text = $headingText })
    } elseif ($line -match $bulletPattern) {
        $blocks.Add(@{ Kind = 'bullet'; Text = $Matches[1] })
    } elseif ($line -match $imagePattern) {
        $alt = $Matches['alt']
        $source = $Matches['source']
        $lineNumber = $i + 1
        $caption = $alt
        if ($i + 1 -lt $lines.Length -and $lines[$i + 1] -match '^Figure:\s*(\S.*)$') {
            $caption = $Matches[1].Trim()
            $i++
        }
        if ([string]::IsNullOrWhiteSpace($caption)) {
            throw "Image on line $lineNumber needs alt text or a Figure: caption immediately below it."
        }
        if ([string]::IsNullOrWhiteSpace($alt)) { $alt = $caption }
        try {
            if ($source -match '^data:image/png;base64,(.+)$') {
                $bytes = [Convert]::FromBase64String($Matches[1])
            } else {
                $imagePath = [Uri]::UnescapeDataString($source)
                if ($imagePath -match '^[a-z][a-z0-9+.-]*:' -or [IO.Path]::IsPathRooted($imagePath)) {
                    throw 'Use a path relative to the Markdown file or an inline PNG data URI.'
                }
                $bytes = [IO.File]::ReadAllBytes((Join-Path $mdDir $imagePath))
            }
            $size = Get-PngSize $bytes
        } catch { throw "Image on line $lineNumber could not be embedded. $($_.Exception.Message)" }
        $blocks.Add(@{ Kind = 'figure'; Alt = $alt; Text = $caption; Bytes = $bytes; Size = $size })
    } elseif ($isTable) {
        $lineNumber = $i + 1
        $row = @(Split-TableRow $line)
        if ($delimiter.Count -ne $row.Count) {
            throw "Table on line $lineNumber has different column counts in its header and separator row."
        }
        $alignments = foreach ($cell in $delimiter) {
            if ($cell -match '^:.*:$') { 'center' }
            elseif ($cell.EndsWith(':')) { 'right' }
            elseif ($cell.StartsWith(':')) { 'left' }
            else { '' }
        }
        $rows = [Collections.Generic.List[object]]::new()
        $rows.Add($row)
        $i += 2
        while ($i -lt $lines.Length -and $lines[$i].Contains('|') -and $lines[$i] -notmatch '^Table:') {
            if (($lines[$i] -replace '\x60[^\x60]+\x60', '') -match $imageStartPattern) {
                throw "Image on line $($i + 1) is inside a table row. Put the image on its own line."
            }
            $cells = @(Split-TableRow $lines[$i])
            if ($cells.Count -ne $row.Count) { throw "Table row on line $($i + 1) has the wrong number of cells." }
            $rows.Add($cells)
            $i++
        }
        if ($i -ge $lines.Length -or $lines[$i] -notmatch '^Table:\s*(\S.*)$') {
            throw "Table on line $lineNumber needs a Table: caption immediately below it."
        }
        $blocks.Add(@{ Kind = 'table'; Text = $Matches[1].Trim(); Rows = $rows.ToArray(); Alignments = @($alignments) })
    } elseif ($line -match '^(!\[|#{4,}\s|~~~|\x60{3,}|>|(?:Figure|Table):|[0-9]+[.)]\s|<)') {
        throw "Unsupported Markdown or misplaced caption on line $($i + 1): $line"
    } else {
        $paragraph.Add($line)
    }
}
if ($paragraph.Count -gt 0) { $blocks.Add(@{ Kind = 'body'; Text = $paragraph -join ' ' }) }
if (-not ($blocks | Where-Object { $_.Kind -ne 'break' } | Select-Object -First 1)) {
    throw 'The Markdown file has no document content.'
}

$outputDir = [IO.Path]::GetDirectoryName($destination)
[void] [IO.Directory]::CreateDirectory($outputDir)
$temp = Join-Path $outputDir ('.word-' + [guid]::NewGuid().ToString('N') + '.tmp')
try {
    $sourceStream = [IO.File]::OpenRead($template)
    try {
        $tempStream = [IO.File]::Open($temp, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write)
        try { $sourceStream.CopyTo($tempStream) } finally { $tempStream.Dispose() }
    } finally { $sourceStream.Dispose() }
    $zip = [IO.Compression.ZipFile]::Open($temp, [IO.Compression.ZipArchiveMode]::Update)
    try {
        $doc = Read-Part $zip 'word/document.xml'
        $ns = Get-Namespaces $doc
        $rels = Read-Part $zip 'word/_rels/document.xml.rels'
        $contentTypes = Read-Part $zip '[Content_Types].xml'
        $styleDoc = Read-Part $zip 'word/styles.xml'
        $styleNs = Get-Namespaces $styleDoc
        $styleNames = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)
        foreach ($styleNode in $styleDoc.SelectNodes('/w:styles/w:style', $styleNs)) {
            $styleNameNode = $styleNode.SelectSingleNode('w:name', $styleNs)
            $styleName = ''
            if ($styleNameNode) { $styleName = $styleNameNode.GetAttribute('val', $wordNs) }
            $styleNames[$styleNode.GetAttribute('styleId', $wordNs)] = $styleName
        }
        foreach ($style in $config.styles.PSObject.Properties.Value) {
            foreach ($id in $style) {
                if (-not $styleNames.ContainsKey($id)) { throw "Configured style '$id' is missing from the template." }
            }
        }
        $markers = @{}
        foreach ($bookmark in $config.bookmarks.PSObject.Properties) {
            $markerMatches = @(Find-BodyMarker $doc $ns $bookmark.Value)
            if ($markerMatches.Count -ne 1) { throw "Expected one body paragraph with bookmark '$($bookmark.Value)'." }
            if ($markerMatches[0].SelectSingleNode('w:pPr/w:sectPr', $ns)) {
                throw "Bookmark '$($bookmark.Value)' shares a paragraph with a section break."
            }
            $markers[$bookmark.Name] = $markerMatches[0]
        }
        $found = @{ title = 0; release = 0; marking = 0 }
        Set-MetadataControls $doc $config $values $found
        $storyNames = @($zip.Entries.FullName -match '^word/(header|footer)\d+\.xml$')
        foreach ($name in $storyNames) {
            $story = Read-Part $zip $name
            Set-MetadataControls $story $config $values $found
            Write-Part $zip $name $story
        }
        foreach ($key in $found.Keys) {
            if ($found[$key] -eq 0) { throw "No template control found for '$key'." }
        }
        $nextId = 1000
        foreach ($occupied in $doc.SelectNodes('//w:bookmarkStart | //wp:docPr', $ns)) {
            $rawId = $occupied.GetAttribute('id', $wordNs)
            if (-not $rawId) { $rawId = $occupied.GetAttribute('id') }
            $nextId = [Math]::Max($nextId, [int] $rawId + 1)
        }
        $allIndexes = @{
            contents = [Collections.Generic.List[object]]::new()
            tables = [Collections.Generic.List[object]]::new()
            figures = [Collections.Generic.List[object]]::new()
        }
        $body = [Text.StringBuilder]::new()
        $bodyBreak = $markers.body.SelectSingleNode('w:pPr/w:pageBreakBefore', $ns)
        $newPage = $null -ne $bodyBreak -and $bodyBreak.GetAttribute('val', $wordNs) -notin 'false', '0', 'off'
        foreach ($block in $blocks) {
            switch ($block.Kind) {
                'break' { $newPage = $true; continue }
                'heading' {
                    $entryText = [regex]::Replace($block.Text, $inlinePattern, '${bold}${italic}${code}')
                    $entry = New-Entry ($nextId++) $entryText $config.styles.tocEntries[$block.Level - 1]
                    if ($block.Level -le $config.tocDepth) { $allIndexes.contents.Add($entry) }
                    $runs = (New-BookmarkStart $entry) + (ConvertTo-InlineRuns $block.Text) + (New-BookmarkEnd $entry)
                    [void] $body.Append((New-Paragraph $config.styles.headings[$block.Level - 1] $runs -NewPage:$newPage))
                }
                { $_ -in 'table', 'figure' } {
                    $kind = $block.Kind
                    $list = $allIndexes[$kind + 's']
                    $caption = $config.captions.$kind
                    $above = $caption.position -eq 'above'
                    $number = $list.Count + 1
                    $entry = New-Entry ($nextId++) "$($caption.label) $number. $($block.Text)" $config.styles.exhibitEntries
                    $list.Add($entry)
                    $captionStyle = $config.styles.($kind + 'Caption')
                    $captionXml = New-Caption $entry $caption.label $number $block.Text $captionStyle -NewPage:($above -and $newPage)
                    if ($above) { [void] $body.Append($captionXml) }
                    if ($kind -eq 'table') {
                        if ($newPage -and -not $above) { [void] $body.Append((New-Paragraph $config.styles.body '' -NewPage)) }
                        [void] $body.Append((New-Table $block.Rows $block.Alignments $config))
                    } else {
                        $image = @{ Id = $nextId++; Bytes = $block.Bytes; Alt = $block.Alt; Size = $block.Size }
                        $drawing = Add-Image $image $rels $zip $config
                        [void] $body.Append((New-Paragraph $config.styles.image $drawing -NewPage:($newPage -and -not $above)))
                    }
                    if (-not $above) { [void] $body.Append($captionXml) }
                }
                default {
                    [void] $body.Append((New-Paragraph $config.styles.($block.Kind) (ConvertTo-InlineRuns $block.Text) -NewPage:$newPage))
                }
            }
            if ($block.Kind -ne 'break') { $newPage = $false }
        }
        Replace-BodyMarker $markers.body $body.ToString()
        $toc = New-Index (Get-TocInstruction $config $styleNames) ($allIndexes.contents.ToArray()) $config.styles.tocEntries[0]
        $listTables = New-Index ('TOC \h \z \c "{0}"' -f $config.captions.table.label) ($allIndexes.tables.ToArray()) $config.styles.exhibitEntries
        $listFigures = New-Index ('TOC \h \z \c "{0}"' -f $config.captions.figure.label) ($allIndexes.figures.ToArray()) $config.styles.exhibitEntries
        Replace-BodyMarker $markers.contents ($toc -join '')
        Replace-BodyMarker $markers.tables ($listTables -join '')
        Replace-BodyMarker $markers.figures ($listFigures -join '')
        $pngTypes = @($contentTypes.DocumentElement.SelectNodes('*[@Extension="png"]'))
        if ($allIndexes.figures.Count -gt 0 -and $pngTypes.Count -eq 0) {
            $type = $contentTypes.CreateElement('Default', $contentTypeNs)
            $type.SetAttribute('Extension', 'png')
            $type.SetAttribute('ContentType', 'image/png')
            [void] $contentTypes.DocumentElement.PrependChild($type)
        }
        $core = Read-Part $zip 'docProps/core.xml'
        $coreNs = [Xml.XmlNamespaceManager]::new($core.NameTable)
        $coreNs.AddNamespace('dc', 'http://purl.org/dc/elements/1.1/')
        $title = $core.SelectSingleNode('//dc:title', $coreNs)
        if ($title) { $title.InnerText = $values.title }
        Write-Part $zip 'docProps/core.xml' $core
        Write-Part $zip 'word/document.xml' $doc
        Write-Part $zip 'word/_rels/document.xml.rels' $rels
        Write-Part $zip '[Content_Types].xml' $contentTypes
    } finally { $zip.Dispose() }
    [IO.File]::Move($temp, $destination, $Force.IsPresent)
} finally {
    if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
}

Write-Host "Created $destination"
