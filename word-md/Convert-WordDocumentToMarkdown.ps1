#requires -Version 7.0
<#
.SYNOPSIS
Converts a Word .docx body to UTF-8 Markdown without installing Word.
.EXAMPLE
./Convert-WordDocumentToMarkdown.ps1 report.docx -ExtractImages
.EXAMPLE
./Convert-WordDocumentToMarkdown.ps1 report.docx notes/report.md -Force
.DESCRIPTION
Defaults to a sibling .md file. -ExtractImages saves embedded images in
<output stem>_media or -MediaDirectory. Otherwise only image descriptions
are retained. -Force permits replacement of existing output files.
Headers, footers, notes, page layout and complex fields are not reproduced.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory,Position=0)][string]$InputPath,
    [Parameter(Position=1)][string]$OutputPath,
    [switch]$ExtractImages,
    [string]$MediaDirectory,
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
$w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

function Read-Part($Zip, $Name) {
    $entry = $Zip.GetEntry($Name)
    if (!$entry) { return }
    $stream = $entry.Open()
    try {
        $xml = [xml]::new()
        $xml.XmlResolver = $null
        $reader = [Xml.XmlReader]::Create($stream, [Xml.XmlReaderSettings]@{
            DtdProcessing = 'Prohibit'
            MaxCharactersInDocument = 100000000
        })
        try { $xml.Load($reader) } finally { $reader.Dispose() }
        return $xml
    } finally { $stream.Dispose() }
}

function Get-Val($Node, $XPath) {
    $item = $Node.SelectSingleNode($XPath,$ns)
    if ($item) { $item.GetAttribute('val',$w) }
}

function New-WordDocumentIndex($Zip) {
    $index = @{ Links=@{}; Styles=@{}; Numbers=@{}; Formats=@{}; Images=@{} }
    $rels = Read-Part $Zip 'word/_rels/document.xml.rels'
    if ($rels) {
        foreach ($rel in $rels.DocumentElement.ChildNodes) {
            $index.Links[$rel.Id] = $rel
        }
    }
    $styles = Read-Part $Zip 'word/styles.xml'
    if ($styles) {
        foreach ($style in $styles.SelectNodes('//w:style',$ns)) {
            $index.Styles[$style.GetAttribute('styleId',$w)] = $style
        }
    }
    $numbers = Read-Part $Zip 'word/numbering.xml'
    if ($numbers) {
        foreach ($num in $numbers.SelectNodes('//w:num',$ns)) {
            $index.Numbers[$num.GetAttribute('numId',$w)] = Get-Val $num 'w:abstractNumId'
        }
        foreach ($level in $numbers.SelectNodes('//w:abstractNum/w:lvl',$ns)) {
            $id = $level.ParentNode.GetAttribute('abstractNumId',$w)
            $index.Formats["$id/$($level.GetAttribute('ilvl',$w))"] = Get-Val $level 'w:numFmt'
        }
    }
    return $index
}

function Read-Image($Node) {
    $alt = $Node.SelectSingleNode('.//*[local-name()="docPr"]/@descr | .//@alt')
    $id = $Node.SelectSingleNode('.//a:blip/@r:embed | .//v:imagedata/@r:id',$ns)
    $label = if ($alt) { $alt.Value } else { 'Image' }
    $part = $null
    if ($ExtractImages -and $id) {
        $rel = $index.Links[$id.Value]
        if ($rel -and $rel.TargetMode -ne 'External' -and $rel.Type -match '/image$') {
            $uri = [uri]::new([uri]'https://package/word/document.xml',$rel.Target)
            $part = [uri]::UnescapeDataString($uri.AbsolutePath.TrimStart('/'))
            $ext = [IO.Path]::GetExtension($part)
            if (!$zip.GetEntry($part) -or $ext -notmatch '^\.(png|jpe?g|gif|bmp|tiff?|webp|emf|wmf|svg)$') {
                $part = $null
            } elseif (!$index.Images.ContainsKey($part)) {
                $name = 'image-{0:D3}{1}' -f ($index.Images.Count+1),$ext
                $index.Images[$part] = [IO.Path]::Combine($MediaDirectory,$name)
            }
        }
    }
    if ($ExtractImages -and !$part) { Write-Warning "Cannot extract image: $label" }
    [pscustomobject]@{Text=$label; Part=$part; Image=$true}
}

function Read-Runs($Paragraph) {
    foreach ($run in $Paragraph.SelectNodes('w:r | w:hyperlink/w:r | w:ins/w:r | w:fldSimple/w:r | w:sdt/w:sdtContent/w:r',$ns)) {
        $link = $null
        if ($run.ParentNode.LocalName -eq 'hyperlink') {
            $id = $run.ParentNode.GetAttribute('id',$ns.LookupNamespace('r'))
            $anchor = $run.ParentNode.GetAttribute('anchor',$w)
            $target = $index.Links[$id].Target
            if ($target -match '^(https?://|mailto:)') { $link = $target }
            elseif ($anchor) { $link = "#$anchor" }
        }
        $bold = $run.SelectSingleNode('w:rPr/w:b',$ns)
        $italic = $run.SelectSingleNode('w:rPr/w:i',$ns)
        $style = Get-Val $run 'w:rPr/w:rStyle'
        foreach ($node in $run.ChildNodes) {
            switch ($node.LocalName) {
                't' {
                    [pscustomobject]@{
                        Text=$node.InnerText
                        Bold=($bold -and $bold.GetAttribute('val',$w) -notmatch '^(0|false|off)$')
                        Italic=($italic -and $italic.GetAttribute('val',$w) -notmatch '^(0|false|off)$')
                        Code=($style -match 'Code|Verbatim')
                        Link=$link
                    }
                }
                'tab' { [pscustomobject]@{Text="`t"} }
                'br' { [pscustomobject]@{Text="`n"; Page=($node.GetAttribute('type',$w) -eq 'page')} }
                'cr' { [pscustomobject]@{Text="`n"} }
                'drawing' { Read-Image $node }
                'pict' { Read-Image $node }
            }
        }
    }
}

function Read-WordDocument($Document) {
    $metadata = [ordered]@{}
    $blocks = [Collections.Generic.List[object]]::new()
    foreach ($node in $Document.SelectNodes('/w:document/w:body/* | /w:document/w:body/w:sdt/w:sdtContent/*',$ns)) {
        if ($node.LocalName -eq 'tbl') {
            $rows = foreach ($row in $node.SelectNodes('w:tr',$ns)) {
                $cells = foreach ($cell in $row.SelectNodes('w:tc',$ns)) {
                    $paras = foreach ($p in $cell.SelectNodes('w:p',$ns)) {
                        @{Runs=@(Read-Runs $p)}
                    }
                    @{Paragraphs=@($paras)}
                }
                @{Cells=@($cells)}
            }
            if ($rows) { $blocks.Add(@{Type='Table'; Rows=@($rows)}) }
            continue
        }
        if ($node.LocalName -ne 'p') { continue }
        $style = [string](Get-Val $node 'w:pPr/w:pStyle')
        $definition = if ($style) { $index.Styles[$style] }
        $name = if ($definition) { (Get-Val $definition 'w:name') -replace '\s','' }
        if (!$name) { $name = $style }
        if ($name -match '^(TOC\d*|TOCHeading|TableofFigures|FrontMatterTitle|DocumentType)$') { continue }
        $runs = @(Read-Runs $node)
        $plain = ($runs.Text -join '').Trim()
        if ($name -match '^(Title|CoverMarking|CoverRelease|CoverStatus|CoverDocumentNumber|CoverPreparedBy|CoverApprovedBy)$' -and !$blocks.Count) {
            $key = ($name -replace '^Cover','' -creplace '([a-z])([A-Z])','$1_$2').ToLowerInvariant()
            if ($key -eq 'release') { $plain = $plain -replace '^Release\s+','' }
            $metadata[$key] = $plain
            continue
        }
        $before = $node.SelectSingleNode('w:pPr/w:pageBreakBefore',$ns)
        if (($runs.Page -contains $true) -or ($blocks.Count -and $before -and $before.GetAttribute('val',$w) -notmatch '^(0|false|off)$')) {
            $blocks.Add(@{Type='Page'})
        }
        if (!$plain) { continue }
        $block = @{Type='Paragraph'; Runs=$runs}
        $num = Get-Val $node 'w:pPr/w:numPr/w:numId'
        if (!$num -and $definition) { $num = Get-Val $definition 'w:pPr/w:numPr/w:numId' }
        if ($name -match '^Heading([1-6])$') {
            $block.Type='Heading'
            $block.Level=[int]$Matches[1]
        } elseif (($num -and $num -ne '0') -or $name -match '^List(Bullet|Number)') {
            $block.Type='List'
            $block.Level=[Math]::Clamp([int](Get-Val $node 'w:pPr/w:numPr/w:ilvl'),0,8)
            $format = if ($num) { $index.Formats["$($index.Numbers[$num])/$($block.Level)"] }
            $block.Ordered = if ($format) { $format -ne 'bullet' } else { $name -match 'Number' }
        } elseif ($name -match '^(Table|Figure)Caption$') {
            $block.Type=$Matches[1]+'Caption'
            $block.Caption=$plain -replace '^(Table|Figure)\s+[\d.-]+[:.]?\s*',''
        } elseif ($name -match '^(Quote|IntenseQuote)$') { $block.Type='Quote' }
        $blocks.Add($block)
    }
    @{Metadata=$metadata; Blocks=$blocks; Images=$index.Images}
}

function Format-Runs($Runs, $Images, $Directory) {
    $pieces = foreach ($run in $Runs) {
        if ($run.Page) { continue }
        $value = $run.Text -replace '([\\`*_\[\]<>])','\$1'
        if ($run.Image) {
            if ($run.Part) {
                $relative = [IO.Path]::GetRelativePath($Directory,$Images[$run.Part]).Replace('\','/')
                $url = (($relative.Split('/') | ForEach-Object { [uri]::EscapeDataString($_) }) -join '/')
                "![$value]($url)"
            } else { "\[$value\]" }
            continue
        }
        if ($run.Code) {
            $value = '`' + $run.Text.Replace('`','``') + '`'
        } elseif ($run.Bold -or $run.Italic) {
            $mark = '*' * (2*[int]$run.Bold + [int]$run.Italic)
            $value = $value -replace '^(\s*)(\S.*?)(\s*)$', ('$1'+$mark+'$2'+$mark+'$3')
        }
        if ($run.Link) { $value = "[$value](<$($run.Link.Replace('>','%3E'))>)" }
        $value
    }
    (($pieces -join '').Trim() -replace "`n","<br>") -replace '^([#>+-]) ','\$1 '
}

function ConvertTo-MarkdownDocument($Model,$Directory) {
    $lines = [Collections.Generic.List[string]]::new()
    if ($Model.Metadata.Count) {
        $lines.Add('---')
        foreach ($pair in $Model.Metadata.GetEnumerator()) {
            $lines.Add("$($pair.Key): $(ConvertTo-Json -InputObject $pair.Value -Compress)")
        }
        $lines.Add('---')
    }
    $previous = ''
    $pending = $null
    foreach ($block in $Model.Blocks) {
        $kind = $block.Type
        if ($pending -and $kind -ne 'Table') {
            $lines.Add($pending)
            $pending = $null
        }
        if ($kind -eq 'TableCaption' -and $previous -ne 'Table') {
            $pending = "Table: $($block.Caption)"
            continue
        }
        if ($lines.Count -and !($kind -eq 'List' -and $previous -eq 'List') -and $kind -notlike '*Caption') {
            $lines.Add('')
        }
        $value = Format-Runs $block.Runs $Model.Images $Directory
        switch ($kind) {
            Heading { $lines.Add(('#' * $block.Level) + ' ' + $value) }
            Quote { $lines.Add("> $value") }
            Page { $lines.Add('<!-- pagebreak -->') }
            FigureCaption { $lines.Add("Figure: $($block.Caption)") }
            TableCaption { $lines.Add("Table: $($block.Caption)") }
            List {
                $marker = if ($block.Ordered) { '1. ' } else { '- ' }
                $lines.Add(('    ' * $block.Level) + $marker + $value)
            }
            Table {
                $width = ($block.Rows | ForEach-Object { $_.Cells.Count } | Measure-Object -Maximum).Maximum
                $first = $true
                foreach ($row in $block.Rows) {
                    $cells = for ($i=0; $i -lt $width; $i++) {
                        $parts = foreach ($para in $row.Cells[$i].Paragraphs) {
                            Format-Runs $para.Runs $Model.Images $Directory
                        }
                        ($parts -join '<br>').Replace('|','\|')
                    }
                    $lines.Add('| ' + ($cells -join ' | ') + ' |')
                    if ($first) {
                        $lines.Add('|' + (' --- |' * $width))
                        $first = $false
                    }
                }
                if ($pending) { $lines.Add($pending); $pending=$null }
            }
            default { $lines.Add($value) }
        }
        $previous=$kind
    }
    if ($pending) { $lines.Add($pending) }
    ($lines -join "`n").TrimEnd() + "`n"
}

function Resolve-LocalPath([string]$Path) {
    $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
}

$source = Resolve-LocalPath $InputPath
if ([IO.Path]::GetExtension($source) -ne '.docx' -or ![IO.File]::Exists($source)) {
    throw "Expected an existing .docx file: $source"
}
if (!$OutputPath) { $OutputPath = [IO.Path]::ChangeExtension($source,'.md') }
$destination = Resolve-LocalPath $OutputPath
if ([IO.Path]::GetExtension($destination) -notin '.md','.markdown') { throw 'Output must end in .md or .markdown.' }
$directory = [IO.Path]::GetDirectoryName($destination)
if ($MediaDirectory) { $MediaDirectory = Resolve-LocalPath $MediaDirectory }
else { $MediaDirectory = [IO.Path]::Combine($directory, [IO.Path]::GetFileNameWithoutExtension($destination) + '_media') }
if (!$PSCmdlet.ShouldProcess($destination,"Convert $source and save associated files")) { return }

$zip = [IO.Compression.ZipFile]::OpenRead($source)
try {
    $doc = Read-Part $zip 'word/document.xml'
    if (!$doc -or $doc.DocumentElement.NamespaceURI -ne $w) { throw 'Missing or unsupported Word document XML.' }
    $ns = [Xml.XmlNamespaceManager]::new($doc.NameTable)
    $ns.AddNamespace('w',$w)
    $ns.AddNamespace('r','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $ns.AddNamespace('a','http://schemas.openxmlformats.org/drawingml/2006/main')
    $ns.AddNamespace('v','urn:schemas-microsoft-com:vml')
    $index = New-WordDocumentIndex $zip
    $model = Read-WordDocument $doc
    $markdown = ConvertTo-MarkdownDocument $model $directory
    foreach ($path in @($destination) + @($model.Images.Values)) {
        if ([IO.Directory]::Exists($path)) { throw "A directory exists at $path" }
        if (!$Force -and [IO.File]::Exists($path)) { throw "Already exists: $path. Use -Force to replace." }
    }
    [void][IO.Directory]::CreateDirectory($directory)
    if ($model.Images.Count) { [void][IO.Directory]::CreateDirectory($MediaDirectory) }
    foreach ($image in $model.Images.GetEnumerator()) {
        [IO.Compression.ZipFileExtensions]::ExtractToFile($zip.GetEntry($image.Key),$image.Value,[bool]$Force)
    }
    $temp = [IO.Path]::Combine($directory,[IO.Path]::GetRandomFileName())
    try {
        [IO.File]::WriteAllText($temp,$markdown)
        [IO.File]::Move($temp,$destination,[bool]$Force)
    } finally { [IO.File]::Delete($temp) }
    Get-Item -LiteralPath $destination
} finally { $zip.Dispose() }
