#requires -Version 7.0
<#
.SYNOPSIS
Converts a Word .docx body to UTF-8 Markdown without installing Word.
.EXAMPLE
./Convert-WordDocumentToMarkdown.ps1 report.docx -ExtractImages
.EXAMPLE
./Convert-WordDocumentToMarkdown.ps1 report.docx notes/report.md -Force
.EXAMPLE
./Convert-WordDocumentToMarkdown.ps1 report.docx -ExtractImages -Split
.DESCRIPTION
Defaults to a sibling .md file and .review.yaml file. Word comments are kept in the YAML sidecar,
with their selected text and nearby context; comments are not inserted into Markdown.
-ExtractImages saves embedded images in
<output stem>_media or -MediaDirectory. Otherwise only image descriptions
are retained. -Split writes md-word's split form: the output file holds the
frontmatter and the lists of parts, and each top-level heading starts a part in
<output stem>_parts or -PartsDirectory. -Force permits replacement of existing output files.
Headers, footers, notes, page layout and complex fields are not reproduced.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory,Position=0)][string]$InputPath,
    [Parameter(Position=1)][string]$OutputPath,
    [switch]$ExtractImages,
    [string]$MediaDirectory,
    [string]$ReviewFile,
    [switch]$Split,
    [string]$PartsDirectory,
    [string]$TemplateConfig,
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
$w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

# Cover content controls written by md-word, by their case-sensitive tag, and the frontmatter field each fills.
$metadataTags = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
$metadataTags['DocTitle'] = 'title'
$metadataTags['Release'] = 'release'
$metadataTags['Marking'] = 'marking'
$metadataTags['DocumentNumber'] = 'document_number'
$metadataTags['PreparedBy'] = 'prepared_by'
$metadataTags['ApprovedBy'] = 'approved_by'
$metadataFields = 'title','release','marking','document_number','prepared_by','approved_by'
$requiredMetadata = 'title','release','marking'
# Older covers without content controls: the paragraph style names the field.
$coverStyles = @{
    Title='title'; CoverMarking='marking'; CoverRelease='release'; CoverStatus='status'
    CoverDocumentNumber='document_number'; CoverPreparedBy='prepared_by'; CoverApprovedBy='approved_by'
}
# md-word puts the release and every optional row in the CoverRelease style, so the label decides the field.
$coverLabels = @{ 'Release'='release'; 'Document number'='document_number'; 'Prepared by'='prepared_by'; 'Approved by'='approved_by' }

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
    $index = @{ Links=@{}; Styles=@{}; Numbers=@{}; Formats=@{}; Starts=@{}; Images=@{} }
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
        # Formats["<numId>/<ilvl>"] holds each level's numFmt and lvlText, with any w:lvlOverride applied.
        $abstract = @{}
        foreach ($level in $numbers.SelectNodes('//w:abstractNum/w:lvl',$ns)) {
            $id = $level.ParentNode.GetAttribute('abstractNumId',$w)
            $abstract["$id/$($level.GetAttribute('ilvl',$w))"] = @{ Format = Get-Val $level 'w:numFmt'; Text = Get-Val $level 'w:lvlText'; Start = Get-Val $level 'w:start' }
        }
        foreach ($num in $numbers.SelectNodes('//w:num',$ns)) {
            $numId = $num.GetAttribute('numId',$w)
            $abstractId = Get-Val $num 'w:abstractNumId'
            $index.Numbers[$numId] = $abstractId
            foreach ($key in @($abstract.Keys)) {
                if ($key -like "$abstractId/*") {
                    $index.Formats["$numId/$($key.Split('/')[1])"] = $abstract[$key]
                    if ($abstract[$key].Start) { $index.Starts["$numId/$($key.Split('/')[1])"] = [int]$abstract[$key].Start }
                }
            }
            # md-word starts each list at its first typed number with a start override.
            foreach ($override in $num.SelectNodes('w:lvlOverride[w:startOverride]',$ns)) {
                $index.Starts["$numId/$($override.GetAttribute('ilvl',$w))"] = [int](Get-Val $override 'w:startOverride')
            }
            foreach ($level in $num.SelectNodes('w:lvlOverride/w:lvl',$ns)) {
                $index.Formats["$numId/$($level.ParentNode.GetAttribute('ilvl',$w))"] = @{ Format = Get-Val $level 'w:numFmt'; Text = Get-Val $level 'w:lvlText' }
            }
        }
    }
    return $index
}

# Where a node is, for warnings: its paragraph number in word/document.xml, counting table cells.
function Get-NodeLocation($Node) {
    $paragraph = $Node
    while ($paragraph -and $paragraph.LocalName -ne 'p') { $paragraph = $paragraph.ParentNode }
    $number = 0
    if (!$paragraph -or !$paragraphNumbers.TryGetValue($paragraph, [ref] $number)) { return 'word/document.xml' }
    $cell = $paragraph.SelectSingleNode('ancestor::w:tc', $ns)
    if ($cell) { "word/document.xml paragraph $number (table cell)" } else { "word/document.xml paragraph $number" }
}

# The visible text of a node: text runs, with tabs and line breaks as spaces.
function Get-NodeText($Node) {
    $parts = foreach ($item in $Node.SelectNodes('.//w:t | .//w:tab | .//w:br | .//w:cr', $ns)) {
        if ($item.LocalName -eq 't') { $item.InnerText } else { ' ' }
    }
    $parts -join ''
}

function Get-CommentEvents($Node) {
    foreach ($child in $Node.ChildNodes) {
        if ($child.NodeType -ne [Xml.XmlNodeType]::Element) { continue }
        if ($child.LocalName -in 'commentRangeStart','commentRangeEnd','t','tab','br','cr') { $child; continue }
        Get-CommentEvents $child
    }
}

function Normalize-AnchorText([string] $Text) {
    if (!$Text) { return '' }
    $text = $Text -replace '\A---\r?\n.*?\r?\n---\r?\n', ''
    $text = [regex]::Replace($text, '<!--.*?-->', ' ', [Text.RegularExpressions.RegexOptions]::Singleline)
    $text = [regex]::Replace($text, '!\[([^\]]*)\]\([^)]*\)', '$1')
    $text = [regex]::Replace($text, '\[([^\]]+)\]\((?:<[^>]*>|[^)]*)\)', '$1')
    $text = $text -replace '<br\s*/?>', ' '
    $text = $text -replace '(?m)^\s*(?:#{1,7}\s+|>\s+|[-+*]\s+|1\.\s+)', ''
    $text = [regex]::Replace($text, '(?<!\\)[*_~`]', '')
    $text = $text -replace '\\([\\`*_~\[\]<>|])', '$1'
    $text = [regex]::Replace($text, '(?m)^\s*\|?\s*:?-{3,}:?\s*(?:\|\s*:?-{3,}:?\s*)+\|?\s*$', ' ')
    $text = $text.Replace('|', ' ')
    [regex]::Replace($text, '\s+', ' ').Trim()
}

function Test-CommentAnchorInMarkdown([string] $Markdown, [string] $Quote, [string] $Prefix, [string] $Suffix) {
    $text = Normalize-AnchorText $Markdown
    $needle = Normalize-AnchorText $Quote
    if (!$needle) { return @{ Matches = 0; ContextMatches = 0 } }
    $before = Normalize-AnchorText $Prefix
    $after = Normalize-AnchorText $Suffix
    $positions = [Collections.Generic.List[int]]::new()
    $offset = 0
    while (($position = $text.IndexOf($needle, $offset, [StringComparison]::Ordinal)) -ge 0) {
        $positions.Add($position)
        $offset = $position + [Math]::Max(1, $needle.Length)
    }
    $contextMatches = 0
    foreach ($position in $positions) {
        $left = Normalize-AnchorText ($text.Substring(0, $position))
        $right = Normalize-AnchorText ($text.Substring($position + $needle.Length))
        $prefixFits = !$before -or $left.EndsWith($before, [StringComparison]::Ordinal)
        $suffixFits = !$after -or $right.StartsWith($after, [StringComparison]::Ordinal)
        if ($prefixFits -and $suffixFits) { $contextMatches++ }
    }
    @{ Matches = $positions.Count; ContextMatches = $contextMatches }
}

# Reads the comment part through its package relationship. Anchors use the selected plain text plus
# nearby context, which survives line wrapping and Markdown formatting better than a line number.
function Read-WordComments($Zip, $Document, [string] $Markdown) {
    $relationship = $index.Links.Values | Where-Object { $_.Type -match '/comments$' } | Select-Object -First 1
    if (!$relationship -or $relationship.TargetMode -eq 'External') { return @() }
    $partName = Resolve-PartName $relationship.Target
    $part = Read-Part $Zip $partName
    if (!$part) { Write-Warning "The Word comments relationship points to missing '$partName'."; return @() }

    $ranges = @{}
    $bodyText = [Text.StringBuilder]::new()
    foreach ($paragraph in $Document.SelectNodes('/w:document/w:body//w:p', $ns)) {
        foreach ($event in Get-CommentEvents $paragraph) {
            $id = $event.GetAttribute('id', $w)
            if ($event.LocalName -eq 'commentRangeStart') {
                if (!$ranges.ContainsKey($id)) { $ranges[$id] = @{ Start = $bodyText.Length; End = $null } }
                else { Write-Warning "Word comment $id has more than one range start; its anchor may be ambiguous." }
            } elseif ($event.LocalName -eq 'commentRangeEnd') {
                if ($ranges.ContainsKey($id)) { $ranges[$id].End = $bodyText.Length }
                else { $ranges[$id] = @{ Start = $null; End = $bodyText.Length } }
            } else {
                switch ($event.LocalName) {
                    't' { [void] $bodyText.Append($event.InnerText) }
                    'tab' { [void] $bodyText.Append("`t") }
                    { $_ -in 'br','cr' } { [void] $bodyText.Append("`n") }
                }
            }
        }
        [void] $bodyText.Append("`n")
    }
    $text = $bodyText.ToString()
    $threads = Read-CommentThreads $Zip $part
    $comments = [Collections.Generic.List[object]]::new()
    $byId = @{}
    foreach ($comment in $part.SelectNodes('//w:comment', $ns)) {
        $id = $comment.GetAttribute('id', $w)
        $paragraphs = foreach ($paragraph in $comment.SelectNodes('.//w:p', $ns)) { Get-NodeText $paragraph }
        $record = [ordered]@{
            id = $id
            author = $comment.GetAttribute('author', $w)
            initials = $comment.GetAttribute('initials', $w)
            date = $comment.GetAttribute('date', $w)
            text = $paragraphs -join "`n"
        }
        # A reply belongs to its thread, whose anchor is the first comment's, so it gets no anchor of its own.
        $thread = $threads[$id]
        $root = if ($thread -and $thread.Root) { $byId[$thread.Root] }
        if ($thread -and $thread.Root -and !$root) {
            Write-Warning "Word comment $id is a reply to a comment that comes after it or is missing; it was kept as a comment of its own."
        }
        if ($root) {
            if (!$root.Contains('replies')) { $root.replies = [Collections.Generic.List[object]]::new() }
            $root.replies.Add($record)
            continue
        }
        if ($thread -and $thread.Done) { $record.resolved = $true }
        $byId[$id] = $record
        $range = $ranges[$id]
        if ($range -and $null -ne $range.Start -and $null -ne $range.End -and $range.End -ge $range.Start) {
            $start = [int]$range.Start
            $end = [int]$range.End
            $record.anchor = [ordered]@{
                file = [IO.Path]::GetFileName($destination)
                quote = $text.Substring($start, $end - $start)
                prefix = $text.Substring([Math]::Max(0, $start - 40), [Math]::Min(40, $start))
                suffix = $text.Substring($end, [Math]::Min(40, $text.Length - $end))
            }
            $match = Test-CommentAnchorInMarkdown $Markdown $record.anchor.quote $record.anchor.prefix $record.anchor.suffix
            if ($match.Matches -eq 0) {
                $record.unmappedReason = 'The selected text was not found in the generated Markdown; review the quote and context manually.'
                Write-Warning "Word comment $id selected text was not found in the generated Markdown; it was saved with context for manual repair."
            } elseif ($match.ContextMatches -eq 0) {
                $record.unmappedReason = 'The selected text was found, but its surrounding context did not match the generated Markdown; review the anchor manually.'
                Write-Warning "Word comment $id selected text context did not match the generated Markdown; it was saved with context for manual repair."
            } elseif ($match.ContextMatches -gt 1) {
                $record.unmappedReason = 'The selected text appears more than once and its context does not identify one occurrence; review the anchor manually.'
                Write-Warning "Word comment $id selected text is ambiguous in the generated Markdown; it was saved with context for manual repair."
            }
        } else {
            $record.anchor = $null
            $record.unmappedReason = 'The Word comment has no complete text range in the document body.'
            Write-Warning "Word comment $id has no complete text range in the document body; it was saved without an anchor."
        }
        $comments.Add($record)
    }
    $comments.ToArray()
}

# Word keeps replies and resolved status in commentsExtended.xml, keyed by the w14:paraId of each comment's last
# paragraph. Returns, by comment ID: Root, the ID of the thread's first comment for a reply, and Done, for a
# resolved comment. Word nests replies one level deep, so a reply to a reply goes to the same first comment.
function Read-CommentThreads($Zip, $CommentsPart) {
    $threads = @{}
    $relationship = $index.Links.Values | Where-Object { $_.Type -match '/commentsExtended$' } | Select-Object -First 1
    if (!$relationship -or $relationship.TargetMode -eq 'External') { return $threads }
    $extended = Read-Part $Zip (Resolve-PartName $relationship.Target)
    if (!$extended) { return $threads }
    $w14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
    $w15 = 'http://schemas.microsoft.com/office/word/2012/wordml'
    $idByPara = @{}
    foreach ($comment in $CommentsPart.SelectNodes('//w:comment', $ns)) {
        $paragraphs = $comment.SelectNodes('.//w:p', $ns)
        if (!$paragraphs.Count) { continue }
        $para = $paragraphs[$paragraphs.Count - 1].GetAttribute('paraId', $w14)
        if ($para) { $idByPara[$para.ToUpperInvariant()] = $comment.GetAttribute('id', $w) }
    }
    $parentByPara = @{}
    foreach ($entry in $extended.GetElementsByTagName('commentEx', $w15)) {
        $para = $entry.GetAttribute('paraId', $w15).ToUpperInvariant()
        $id = $idByPara[$para]
        if (!$id) { continue }
        $parent = $entry.GetAttribute('paraIdParent', $w15).ToUpperInvariant()
        if ($parent) { $parentByPara[$para] = $parent }
        $threads[$id] = @{ Root = $null; Done = $entry.GetAttribute('done', $w15) -match '^(1|true|on)$' }
    }
    foreach ($para in $parentByPara.Keys) {
        # Follow parents up to the first comment that exists, stopping at a loop. A reply whose own parent is
        # missing gets '?', so it is kept as a comment of its own and its replies stay with it.
        $seen = [Collections.Generic.HashSet[string]]::new()
        $current = $para
        while ($parentByPara.ContainsKey($current) -and $idByPara.ContainsKey($parentByPara[$current]) -and $seen.Add($current)) {
            $current = $parentByPara[$current]
        }
        $threads[$idByPara[$para]].Root = if ($current -ne $para) { $idByPara[$current] } else { '?' }
    }
    $threads
}

function ConvertTo-ReviewYaml($Comments) {
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add('version: 1')
    $lines.Add('exclusions: []')
    if (!$Comments.Count) { $lines.Add('comments: []'); return ($lines -join "`n") + "`n" }
    $lines.Add('comments:')
    foreach ($comment in $Comments) {
        $lines.Add("  - id: $($comment.id | ConvertTo-Json -Compress)")
        $lines.Add("    author: $($comment.author | ConvertTo-Json -Compress)")
        $lines.Add("    initials: $($comment.initials | ConvertTo-Json -Compress)")
        $lines.Add("    date: $($comment.date | ConvertTo-Json -Compress)")
        $lines.Add("    text: $($comment.text | ConvertTo-Json -Compress)")
        if ($comment.anchor) {
            $lines.Add('    anchor:')
            foreach ($key in 'file','quote','prefix','suffix') { $lines.Add("      ${key}: $($comment.anchor[$key] | ConvertTo-Json -Compress)") }
        } else {
            $lines.Add('    anchor: null')
            $lines.Add("    unmappedReason: $($comment.unmappedReason | ConvertTo-Json -Compress)")
        }
        if ($comment.anchor -and $comment.unmappedReason) {
            $lines.Add("    unmappedReason: $($comment.unmappedReason | ConvertTo-Json -Compress)")
        }
        if ($comment.resolved) { $lines.Add('    resolved: true') }
        if ($comment.replies) {
            $lines.Add('    replies:')
            foreach ($reply in $comment.replies) {
                $lines.Add("      - id: $($reply.id | ConvertTo-Json -Compress)")
                foreach ($key in 'author','initials','date','text') { $lines.Add("        ${key}: $($reply[$key] | ConvertTo-Json -Compress)") }
            }
        }
    }
    ($lines -join "`n") + "`n"
}

function Resolve-PartName([string] $Target) {
    $uri = [uri]::new([uri]'https://package/word/document.xml', $Target)
    [uri]::UnescapeDataString($uri.AbsolutePath.TrimStart('/'))
}

# Keeps the first populated value for a field. A content control (priority 2) beats a cover style (priority 1).
function Add-CoverValue($Cover, [string] $Key, [string] $Value, [int] $Priority, $Node) {
    $value = $Value.Trim()
    if ($value -match '[\r\n]') { $value = $value -replace '\s*[\r\n]+\s*', ' ' }
    if (!$value) { return }
    $existing = $Cover[$Key]
    if (!$existing -or $Priority -gt $existing.Priority) {
        $Cover[$Key] = @{ Value = $value; Priority = $Priority; Node = $Node }
    } elseif ($Priority -eq $existing.Priority -and $existing.Value -cne $value) {
        Write-Warning "$(Get-NodeLocation $Node): the cover gives '$Key' twice. Kept '$($existing.Value)' from $(Get-NodeLocation $existing.Node) and ignored '$value'. Check the value in the frontmatter."
    }
}

# Reads cover values from one paragraph before the body starts. Returns $true if the paragraph belongs to the cover.
function Read-CoverParagraph($Node, [string] $StyleName, $Cover) {
    $controls = @(foreach ($control in $Node.SelectNodes('.//w:sdt[w:sdtPr/w:tag]', $ns)) {
        $tag = $control.SelectSingleNode('w:sdtPr/w:tag', $ns).GetAttribute('val', $w)
        if ($metadataTags.ContainsKey($tag)) { @{ Key = $metadataTags[$tag]; Control = $control } }
    })
    if ($controls.Count) { $Cover.Seen = $true }
    foreach ($item in $controls) {
        $content = $item.Control.SelectSingleNode('w:sdtContent', $ns)
        $text = if ($content) { (Get-NodeText $content).Trim() } else { '' }
        $placeholder = $item.Control.SelectSingleNode('w:sdtPr/w:showingPlcHdr', $ns) -or $text -match '^\[[^\]]*\]$'
        if ($placeholder) { $Cover.Placeholders[$item.Key] = $item.Control; continue }
        Add-CoverValue $Cover $item.Key $text 2 $item.Control
    }
    $inGroup = $Node.SelectSingleNode('ancestor::w:sdt[starts-with(w:sdtPr/w:tag/@w:val,"mdword:optional:")]', $ns)
    if ($inGroup) { $Cover.Seen = $true }
    $key = $coverStyles[$StyleName]
    if ($controls.Count) { return [bool]($key -or $inGroup) }
    if ($inGroup) { return $true }
    if (!$key) { return $false }
    $Cover.Seen = $true
    $text = (Get-NodeText $Node).Trim()
    if ($key -ne 'title' -and $key -ne 'marking' -and $text -match '^(?<label>Release|Document number|Prepared by|Approved by)\s*:?\s+(?<value>\S.*)$') {
        $key = $coverLabels[$Matches.label]
        $text = $Matches.value
    }
    if ($key -eq 'status') {
        if ($text -and !$Cover.Status) { $Cover.Status = @{ Value = $text; Node = $Node } }
    } else {
        Add-CoverValue $Cover $key $text 1 $Node
    }
    $true
}

# md-word marks a draft with a VML watermark shape in the headers the document's sections use.
function Test-DraftWatermark($Document) {
    $relationNs = $ns.LookupNamespace('r')
    foreach ($reference in $Document.SelectNodes('//w:sectPr/w:headerReference', $ns)) {
        $rel = $index.Links[$reference.GetAttribute('id', $relationNs)]
        if (!$rel -or $rel.TargetMode -eq 'External') { continue }
        $header = Read-Part $zip (Resolve-PartName $rel.Target)
        if ($header -and $header.SelectSingleNode("//*[local-name()='shape' and starts-with(@id,'DraftWatermark')]/*[local-name()='textpath' and @string='DRAFT']")) {
            return $true
        }
    }
    $false
}

# Turns the cover values into frontmatter fields, warning about anything md-word would reject or lose.
function Resolve-CoverMetadata($Cover, $Document) {
    $metadata = [ordered]@{}
    foreach ($key in $metadataFields) {
        if ($Cover[$key]) { $metadata[$key] = $Cover[$key].Value; continue }
        if (!$Cover.Seen -or $key -notin $requiredMetadata) { continue }
        $reason = if ($Cover.Placeholders[$key]) { 'still shows its placeholder' } else { 'was not found' }
        Write-Warning "The Word cover's '$key' $reason. The converter could not write this field to the Markdown output; add '${key}: ...' to the output's YAML frontmatter before converting with md-word."
    }
    $draft = $false
    if ($Cover.Status) {
        if ($Cover.Status.Value.Trim() -ieq 'draft') { $draft = $true }
        else { Write-Warning "$(Get-NodeLocation $Cover.Status.Node): cover status '$($Cover.Status.Value)' was left out. md-word only accepts 'status: draft'; leave it out for a finished document." }
    }
    if (Test-DraftWatermark $Document) {
        if ($Cover.Status -and !$draft) { Write-Warning "The headers carry md-word's DRAFT watermark but the cover status is '$($Cover.Status.Value)'. Kept 'status: draft'; remove it if the document is final." }
        $draft = $true
    }
    if ($draft) { $metadata['status'] = 'draft' }
    $metadata
}

function Read-Image($Node) {
    $alt = $Node.SelectSingleNode('.//*[local-name()="docPr"]/@descr | .//@alt')
    $id = $Node.SelectSingleNode('.//a:blip/@r:embed | .//v:imagedata/@r:id',$ns)
    $label = if ($alt) { $alt.Value } else { 'Image' }
    $part = $null
    $png = $false
    if ($ExtractImages) {
        $rel = if ($id) { $index.Links[$id.Value] }
        $problem = $null
        if (!$rel -or $rel.Type -notmatch '/image$') { $problem = 'its relationship is missing' }
        elseif ($rel.TargetMode -eq 'External') { $problem = 'it links to an external file, which is not downloaded' }
        else {
            $part = Resolve-PartName $rel.Target
            $ext = [IO.Path]::GetExtension($part)
            if (!$zip.GetEntry($part)) { $problem = 'its file is missing from the document' }
            elseif ($ext -notmatch '^\.(png|jpe?g|gif|bmp|tiff?|webp|emf|wmf|svg)$') { $problem = "its format ($ext) is not supported" }
        }
        if ($problem) {
            $part = $null
            Write-Warning "$(Get-NodeLocation $Node): image '$label' was not extracted because $problem. Its description was kept as text; add the picture as a PNG if it is needed."
        } else {
            if (!$index.Images.ContainsKey($part)) {
                $name = 'image-{0:D3}{1}' -f ($index.Images.Count+1),$ext.ToLowerInvariant()
                $index.Images[$part] = [IO.Path]::Combine($MediaDirectory,$name)
            }
            # md-word embeds PNG only, so any other format is saved but not linked.
            $png = $ext -ieq '.png'
            if (!$png) {
                $saved = [IO.Path]::GetRelativePath($directory, $index.Images[$part]).Replace('\','/')
                Write-Warning "$(Get-NodeLocation $Node): image '$label' is $($ext.TrimStart('.').ToUpperInvariant()), which md-word cannot embed. It was saved as $saved but not linked; convert it to PNG and add ![$label](<path>.png)."
            }
        }
    }
    [pscustomobject]@{Text=$label; Part=$part; Png=$png; Image=$true}
}

# Reads a paragraph's runs in order. Fields are tracked as they open and close, so a REF field or an internal
# link becomes one Reference item holding the runs Word shows for it. Other fields keep their shown text.
function Read-Runs($Paragraph) {
    $state = @{ Fields = [Collections.Generic.List[object]]::new(); Out = [Collections.Generic.List[object]]::new() }
    Read-RunContainer $Paragraph $state $null
    # A field still open at the end of the paragraph, such as a contents field spanning paragraphs, keeps its text.
    while ($state.Fields.Count) { Close-RunField $state $false }
    $state.Out
}

# Adds an item to the innermost open field, or to the paragraph when no field is open. Text that arrives while
# a field's instruction is being read, such as the result of a field nested there, joins the instruction.
function Add-RunItem($State, $Item) {
    if (!$State.Fields.Count) { $State.Out.Add($Item); return }
    $field = $State.Fields[$State.Fields.Count - 1]
    if ($field.Phase -eq 'result') { $field.Result.Add($Item) }
    elseif ($Item.Text) { [void] $field.Instruction.Append($Item.Text) }
}

function Read-RunContainer($Node, $State, $Link) {
    foreach ($child in $Node.ChildNodes) {
        switch ($child.LocalName) {
            'r' { Read-Run $child $State $Link }
            'ins' { Read-RunContainer $child $State $Link }
            'sdt' { foreach ($content in $child.SelectNodes('w:sdtContent', $ns)) { Read-RunContainer $content $State $Link } }
            'fldSimple' {
                $State.Fields.Add(@{ Kind = 'Field'; Instruction = [Text.StringBuilder]::new($child.GetAttribute('instr', $w)); Phase = 'result'; Result = [Collections.Generic.List[object]]::new(); Node = $child })
                Read-RunContainer $child $State $Link
                Close-RunField $State $true
            }
            'hyperlink' {
                $id = $child.GetAttribute('id', $ns.LookupNamespace('r'))
                $anchor = $child.GetAttribute('anchor', $w)
                $target = if ($id) { $index.Links[$id].Target }
                if ($target -match '^(https?://|mailto:)') { Read-RunContainer $child $State $target }
                elseif ($anchor) {
                    $State.Fields.Add(@{ Kind = 'Link'; Bookmark = $anchor; Phase = 'result'; Result = [Collections.Generic.List[object]]::new(); Node = $child })
                    Read-RunContainer $child $State $null
                    Close-RunField $State $true
                } else { Read-RunContainer $child $State $null }
            }
        }
    }
}

# Fonts that mark inline code. md-word sets Consolas directly on the run, with no character style.
$codeFonts = '^(Consolas|Courier( New)?|Cascadia (Code|Mono)|Lucida (Console|Sans Typewriter)|Menlo|Monaco|Source Code Pro|DejaVu Sans Mono|Liberation Mono|.*\bMono(space)?\b.*)$'

# Whether a run property such as w:b or w:strike is on: present, and not switched off with val 0, false or off.
function Test-RunProperty($Run, [string] $Name) {
    $property = $Run.SelectSingleNode("w:rPr/w:$Name", $ns)
    $property -and $property.GetAttribute('val', $w) -notmatch '^(0|false|off)$'
}

function Read-Run($Run, $State, $Link) {
    $style = Get-Val $Run 'w:rPr/w:rStyle'
    $font = $Run.SelectSingleNode('w:rPr/w:rFonts', $ns)
    $fontName = if ($font) { @($font.GetAttribute('ascii', $w), $font.GetAttribute('hAnsi', $w)) | Where-Object { $_ } | Select-Object -First 1 }
    $code = $style -match 'Code|Verbatim' -or $fontName -match $codeFonts
    foreach ($node in $Run.ChildNodes) {
        switch ($node.LocalName) {
            'fldChar' {
                switch ($node.GetAttribute('fldCharType', $w)) {
                    'begin' { $State.Fields.Add(@{ Kind = 'Field'; Instruction = [Text.StringBuilder]::new(); Phase = 'instruction'; Result = [Collections.Generic.List[object]]::new(); Node = $Run }) }
                    'separate' {
                        $open = @($State.Fields | Where-Object Kind -eq 'Field')
                        if ($open.Count) { $open[-1].Phase = 'result' }
                    }
                    'end' {
                        # An end with no begin in this paragraph closes a field that started earlier; ignore it.
                        if (@($State.Fields | Where-Object Kind -eq 'Field').Count) { Close-RunField $State $true }
                    }
                }
            }
            'instrText' {
                if ($State.Fields.Count -and $State.Fields[$State.Fields.Count - 1].Phase -eq 'instruction') {
                    [void] $State.Fields[$State.Fields.Count - 1].Instruction.Append($node.InnerText)
                }
            }
            't' {
                Add-RunItem $State ([pscustomobject]@{
                    Text=$node.InnerText
                    Bold=(Test-RunProperty $Run 'b')
                    Italic=(Test-RunProperty $Run 'i')
                    Strike=((Test-RunProperty $Run 'strike') -or (Test-RunProperty $Run 'dstrike'))
                    Code=$code
                    Link=$Link
                })
            }
            'tab' { Add-RunItem $State ([pscustomobject]@{Text="`t"}) }
            # md-word's posted captions join the chapter and number with one, as in Table 2-1.
            'noBreakHyphen' { Add-RunItem $State ([pscustomobject]@{Text=[string][char]0x2011}) }
            'br' { Add-RunItem $State ([pscustomobject]@{Text="`n"; Page=($node.GetAttribute('type',$w) -eq 'page')}) }
            'cr' { Add-RunItem $State ([pscustomobject]@{Text="`n"}) }
            'drawing' { Add-RunItem $State (Read-Image $node) }
            'pict' { Add-RunItem $State (Read-Image $node) }
        }
    }
}

# Closes the innermost open field. A REF field or an internal link becomes a Reference item, resolved once every
# heading and caption is known. Anything else passes on the runs Word shows for it. Complete is false for a
# field the paragraph ends inside.
function Close-RunField($State, [bool] $Complete) {
    $field = $State.Fields[$State.Fields.Count - 1]
    $State.Fields.RemoveAt($State.Fields.Count - 1)
    $runs = @($field.Result)
    $reference = $null
    if ($field.Kind -eq 'Link') {
        # A picture or page break inside the link cannot become a reference; keep the runs.
        if (!@($runs | Where-Object { $_.Image -or $_.Page }).Count) {
            $reference = @{ Kind = 'Link'; Bookmark = $field.Bookmark; Switches = '' }
        }
    } elseif ($field.Instruction.ToString() -match '^\s*REF\s+(?:"(?<name>[^"]*)"|(?<name>[^\s\\"]+))(?<switches>.*)$') {
        $reference = @{ Kind = 'Field'; Bookmark = $Matches['name']; Switches = $Matches['switches'].Trim() }
        if (!$Complete) { $reference.Problem = 'is not closed within its paragraph' }
        elseif ($field.Phase -ne 'result') { $reference.Problem = 'has no shown text' }
    }
    if (!$reference) {
        foreach ($item in $runs) { Add-RunItem $State $item }
        return
    }
    Add-RunItem $State ([pscustomobject]@{
        Reference = $reference
        Runs = $runs
        Text = (@($runs | Where-Object { !$_.Image } | ForEach-Object Text) -join '')
        Node = $field.Node
    })
}

# md-word writes # to ####### (seven levels, an md-word extension). Keep in step with $maxHeadingDepth in
# md-word/TemplateConfig.ps1; a test checks that they match.
$maxHeadingLevel = 7

# A style and the styles it is based on, nearest first. Stops at a missing definition or a cycle.
function Get-StyleChain([string] $StyleId) {
    $seen = [Collections.Generic.HashSet[string]]::new()
    $id = $StyleId
    while ($id -and $seen.Add($id)) {
        $style = $index.Styles[$id]
        if (!$style) { break }
        $style
        $id = Get-Val $style 'w:basedOn'
    }
}

# The heading level of a paragraph, or $null for body text. A direct outline level wins, then a Heading N
# style, then an outline level inherited through the style chain. Outline level 9 means body text.
function Get-HeadingLevel($Node, [string] $StyleId, [string] $StyleName) {
    $outline = Get-Val $Node 'w:pPr/w:outlineLvl'
    if ($null -eq $outline) {
        if ($StyleName -match '^Heading(\d+)$' -or $StyleId -match '^Heading(\d+)$') { return [int]$Matches[1] }
        foreach ($style in Get-StyleChain $StyleId) {
            $outline = Get-Val $style 'w:pPr/w:outlineLvl'
            if ($null -ne $outline) { break }
        }
    }
    if ($outline -match '^\d+$' -and [int]$outline -lt 9) { return [int]$outline + 1 }
}

# The list level a paragraph is numbered with, from its own w:numPr or else its style chain, or $null.
# A numId of 0 switches numbering off.
function Get-ParagraphNumbering($Node, [string] $StyleId) {
    $numPr = $Node.SelectSingleNode('w:pPr/w:numPr', $ns)
    $numId = if ($numPr) { Get-Val $numPr 'w:numId' }
    $ilvl = if ($numPr) { Get-Val $numPr 'w:ilvl' }
    if ($null -eq $numId) {
        foreach ($style in Get-StyleChain $StyleId) {
            $styleNumPr = $style.SelectSingleNode('w:pPr/w:numPr', $ns)
            if (!$styleNumPr) { continue }
            $numId = Get-Val $styleNumPr 'w:numId'
            if ($null -eq $ilvl) { $ilvl = Get-Val $styleNumPr 'w:ilvl' }
            if ($null -ne $numId) { break }
        }
    }
    if (!$numId -or $numId -eq '0') { return }
    if ($ilvl -notmatch '^\d+$') { $ilvl = '0' }
    $level = $index.Formats["$numId/$ilvl"]
    if ($level) { @{ Level = [int]$ilvl; Format = $level.Format; Text = $level.Text } }
}

# md-word labels appendices with a list whose first level reads "Appendix %1" in capital letters.
function Test-AppendixHeading($Node, [string] $StyleId) {
    $numbering = Get-ParagraphNumbering $Node $StyleId
    $numbering -and $numbering.Level -eq 0 -and $numbering.Format -eq 'upperLetter' -and $numbering.Text -eq 'Appendix %1'
}

# md-word needs every heading's parent before it, and appendices after the body.
function Test-HeadingOrder($Blocks) {
    $previous = 0
    $inAppendix = $false
    $counts = [int[]]::new($maxHeadingLevel + 1)
    $appendixCount = 0
    $letter = ''
    foreach ($block in $Blocks) {
        if ($block.Type -ne 'Heading') { continue }
        if ($block.Level -gt $previous + 1) {
            $problem = if ($previous) { "has no level $($previous + 1) heading before it" } else { 'comes before any level 1 heading' }
            Write-Warning "$(Get-NodeLocation $block.Source): heading '$($block.Text)' is level $($block.Level) but $problem. md-word needs each parent before its children: add the missing heading or change this level."
        }
        if ($block.Appendix) { $inAppendix = $true }
        elseif ($block.Level -eq 1 -and $inAppendix) {
            Write-Warning "$(Get-NodeLocation $block.Source): heading '$($block.Text)' follows an appendix. md-word needs appendices at the end: move it before the first appendix or make it an appendix."
        }
        $previous = $block.Level
    }
}

# A caption's title without its generated label: "Table B-1: Port list" becomes "Port list". Accepts decimal,
# dotted, hyphenated and lettered chapter numbers. Returns '' when only a label is left.
function Get-CaptionTitle([string] $Text) {
    $text = $Text.Trim()
    if ($text -match '^(Table|Figure)\s+(?:[A-Z]{1,3}[-.\u2011]?)?\d+(?:[.\-\u2011]\d+)*[.:]?$') { return '' }
    $text -replace '^(Table|Figure)\s+(?:[A-Z]{1,3}[-.\u2011]?)?\d+(?:[.\-\u2011]\d+)*(?:\s*[.:]\s*|\s+[-\u2013\u2014]\s+|\s+)(?=\S)', ''
}

# The name md-word gives a heading or caption, from its visible text: lower case, punctuation removed, spaces
# changed to hyphens. "Required ports" becomes required-ports. Keep in step with ConvertTo-ReferenceName in
# md-word/Convert-MarkdownToWord.ps1, which first removes Markdown formatting; a test checks that they match.
function ConvertTo-ReferenceName([string] $Text) {
    ($Text.ToLowerInvariant() -replace '[^\p{L}\p{Nd}\s-]', '' -replace '\s+', '-' -replace '-{2,}', '-').Trim('-')
}

# Splits a typed section number or appendix label from the start of a heading, as md-word does. A number counts
# only when it has as many parts as the heading has levels, so "## 2026 results" keeps its year. Keep in step
# with Split-HeadingNumber in md-word/Convert-MarkdownToWord.ps1; a test checks that they match.
function Split-HeadingNumber([string] $Text, [int] $Level) {
    if ($Level -eq 1 -and $Text -match '^(?<prefix>Appendix(?:[ \t]+(?<letter>[A-Z]))?)(?<sep>[ \t]*:[ \t]*)(?<rest>\S.*)$') {
        return @{ Kind = 'appendix'; Prefix = $Matches['prefix']; Separator = $Matches['sep']; Rest = $Matches['rest'] }
    }
    $first = if ($Level -eq 1) { '[0-9]+' } else { '(?:[0-9]+|[A-Z])' }
    if ($Text -match ('^(?<prefix>' + $first + '(?:\.[0-9]+){' + ($Level - 1) + '}\.?)(?<sep>[ \t]+)(?<rest>\S.*)$')) {
        return @{ Kind = 'number'; Prefix = $Matches['prefix']; Separator = $Matches['sep']; Rest = $Matches['rest'] }
    }
    @{ Kind = ''; Prefix = ''; Separator = ''; Rest = $Text }
}

# Whether a paragraph is kept with the next one, directly or through its style: a caption above its exhibit.
function Test-KeepWithNext($Node, [string] $StyleId) {
    $keep = $Node.SelectSingleNode('w:pPr/w:keepNext', $ns)
    if (!$keep) {
        foreach ($style in Get-StyleChain $StyleId) {
            $keep = $style.SelectSingleNode('w:pPr/w:keepNext', $ns)
            if ($keep) { break }
        }
    }
    $keep -and $keep.GetAttribute('val', $w) -notmatch '^(0|false|off)$'
}

# Attaches each caption to the table or picture beside it, so it can be written on the line below. A caption
# kept with the next paragraph looks forward first; any other looks back first. A caption with no free
# exhibit beside it stays as ordinary text.
function Resolve-Captions($Blocks) {
    $result = [Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $Blocks.Count; $i++) {
        $block = $Blocks[$i]
        if ($block.Type -notin 'TableCaption', 'FigureCaption') { $result.Add($block); continue }
        $kind = if ($block.Type -eq 'TableCaption') { 'Table' } else { 'Figure' }
        $previous = if ($result.Count) { $result[$result.Count - 1] }
        $next = if ($i + 1 -lt $Blocks.Count) { $Blocks[$i + 1] }
        $candidates = if ($block.Above) { $next, $previous } else { $previous, $next }
        $target = $null
        $unlinked = $false
        foreach ($candidate in $candidates) {
            if ($kind -eq 'Figure' -and $candidate -and $candidate.HasImage -and !$candidate.ImageOnly) { $unlinked = $true }
            if (!$candidate -or $candidate.ContainsKey('Caption')) { continue }
            $fits = if ($kind -eq 'Table') { $candidate.Type -eq 'Table' } else { $candidate.Type -eq 'Paragraph' -and $candidate.ImageOnly }
            if ($fits) { $target = $candidate; break }
        }
        if ($target -and $block.Caption) {
            $target.Caption = $block.Caption
            $target.CaptionSource = $block.Source
            $target.CaptionRuns = $block.Runs
            $target.CaptionText = $block.Text
            continue
        }
        $reason = if (!$block.Caption) { 'has no title after its label' }
            elseif ($unlinked) { 'belongs to a picture that is not linked in the Markdown' }
            else { "has no $($kind.ToLowerInvariant()) beside it" }
        Write-Warning "$(Get-NodeLocation $block.Source): caption '$($block.Text)' $reason, so it was kept as ordinary text. In Markdown, put a '${kind}: Title' line directly below the $($kind.ToLowerInvariant())."
        $block.Type = 'Paragraph'
        $block.Remove('Caption')
        # Remembered so a reference to this caption can say why it was not kept as one.
        $block.LostCaption = $kind
        $result.Add($block)
    }
    , $result
}

# A paragraph's own left indent in twentieths of a point, or $null when it has none.
function Get-DirectIndent($Node) {
    $ind = $Node.SelectSingleNode('w:pPr/w:ind', $ns)
    if (!$ind) { return }
    foreach ($name in 'left', 'start') { if ($ind.HasAttribute($name, $w)) { return [int]$ind.GetAttribute($name, $w) } }
}

# The left indent a style gives, through the styles it is based on, or 0.
function Get-StyleIndent([string] $StyleId) {
    foreach ($style in Get-StyleChain $StyleId) {
        $ind = $style.SelectSingleNode('w:pPr/w:ind', $ns)
        if (!$ind) { continue }
        foreach ($name in 'left', 'start') { if ($ind.HasAttribute($name, $w)) { return [int]$ind.GetAttribute($name, $w) } }
    }
    0
}

# The list depth md-word indented a command, code block, note or checklist to. md-word indents such a paragraph
# by its own style's indent plus the indent of the List Continue style for that depth. $null when the paragraph
# has no indent of its own.
function Get-ListDepth($Node, [string] $StyleId) {
    $direct = Get-DirectIndent $Node
    if ($null -eq $direct) { return }
    if ($null -eq $script:listTextIndents) {
        $script:listTextIndents = @{}
        foreach ($style in $index.Styles.Values) {
            if ((Get-Val $style 'w:name') -match '^List Continue(?: (\d))?$') {
                $script:listTextIndents[$(if ($Matches[1]) { [int]$Matches[1] } else { 1 })] = Get-StyleIndent $style.GetAttribute('styleId', $w)
            }
        }
    }
    $extra = $direct - (Get-StyleIndent $StyleId)
    if ($extra -le 0) { return }
    $best = $null
    foreach ($depth in $script:listTextIndents.Keys) {
        if ($null -eq $best -or [Math]::Abs($script:listTextIndents[$depth] - $extra) -lt [Math]::Abs($script:listTextIndents[$best] - $extra)) { $best = $depth }
    }
    if ($null -eq $best) { 1 } else { $best }
}
$listTextIndents = $null

# The body elements that sit in a landscape section. A section ends at a paragraph holding a w:sectPr, which
# describes the section it ends; the w:sectPr at the end of the body describes the last one. md-word writes
# <!-- landscape-begin --> and <!-- landscape-end --> as such sections.
function Get-LandscapeNodes($Document, $BodyNodes) {
    $set = [Collections.Generic.HashSet[object]]::new()
    $group = [Collections.Generic.List[object]]::new()
    $isLandscape = {
        param($section)
        $size = if ($section) { $section.SelectSingleNode('w:pgSz', $ns) }
        if (!$size) { return $false }
        $size.GetAttribute('orient', $w) -eq 'landscape' -or ($size.HasAttribute('w', $w) -and $size.HasAttribute('h', $w) -and [int]$size.GetAttribute('w', $w) -gt [int]$size.GetAttribute('h', $w))
    }
    foreach ($node in $BodyNodes) {
        $group.Add($node)
        $section = $node.SelectSingleNode('w:pPr/w:sectPr', $ns)
        if ($section) {
            if (& $isLandscape $section) { foreach ($item in $group) { [void]$set.Add($item) } }
            $group.Clear()
        }
    }
    if (& $isLandscape $Document.SelectSingleNode('/w:document/w:body/w:sectPr', $ns)) { foreach ($item in $group) { [void]$set.Add($item) } }
    , $set
}

# The headings and captions md-word can refer to, found from what will be written, with the bookmarks in them.
# Each target has the name md-word will give it. Names are counted across distinct targets, so two bookmarks on
# one caption are not a clash.
function Get-ReferenceTargets($Document, $Blocks) {
    $targets = @{
        Paragraphs = [Collections.Generic.Dictionary[Xml.XmlNode,object]]::new()
        Blocks = [Collections.Generic.Dictionary[Xml.XmlNode,object]]::new()
        Bookmarks = [Collections.Generic.Dictionary[string,Xml.XmlNode]]::new([StringComparer]::Ordinal)
        Names = @{}
    }
    $inAppendix = $false
    $counts = [int[]]::new($maxHeadingLevel + 1)
    $appendixCount = 0
    $letter = ''
    foreach ($block in $Blocks) {
        if ($block.Source -is [Xml.XmlNode] -and !$targets.Blocks.ContainsKey($block.Source)) { $targets.Blocks[$block.Source] = $block }
        $target = $null
        if ($block.Type -eq 'Heading') {
            $text = $block.Text
            if ($block.Appendix) { $inAppendix = $true }
            if ($block.Appendix -and $text -notmatch '^Appendix(\s+[A-Z])?\s*:') { $text = "Appendix: $text" }
            $parts = Split-HeadingNumber $text $block.Level
            # Whether md-word writes "Section " before a reference to this heading: for an appendix subsection,
            # a heading with a typed number, and a heading the template numbers. Not for an appendix itself,
            # which shows "Appendix A", or an unnumbered heading, which shows its text.
            $prefix = if ($inAppendix) { $block.Level -gt 1 }
                else { $parts.Kind -eq 'number' -or [bool](Get-ParagraphNumbering $block.Source ([string](Get-Val $block.Source 'w:pPr/w:pStyle'))) }
            # md-word's number for the heading, as a reference to it shows it: "3.2", "Appendix A" or "A.1".
            if ($block.Appendix) {
                $appendixCount++
                $letter = ([string][char](65 + (($appendixCount - 1) % 26))) * [int][Math]::Ceiling($appendixCount / 26)
            }
            $counts[$block.Level]++
            for ($k = $block.Level + 1; $k -lt $counts.Count; $k++) { $counts[$k] = 0 }
            $number = if (!$inAppendix) { $counts[1..$block.Level] -join '.' }
                elseif ($block.Level -eq 1) { "Appendix $letter" }
                else { "$letter." + ($counts[2..$block.Level] -join '.') }
            $shown = @($block.Text, $number)
            if ($parts.Kind -eq 'number') { $shown += $parts.Prefix.TrimEnd('.') }
            $target = @{ Kind = 'heading'; Name = ConvertTo-ReferenceName $parts.Rest; Text = $block.Text; Source = $block.Source; Prefix = $prefix; Shown = $shown }
        } elseif ($block.ContainsKey('Caption') -and $block.CaptionSource) {
            $kind = if ($block.Type -eq 'Table') { 'table' } else { 'figure' }
            # A reference to a caption shows its label and number, such as "Table B-1".
            $label = $block.CaptionText.Trim()
            $label = ($label.Substring(0, $label.Length - $block.Caption.Length) -replace '[\s.:\-\u2013\u2014]+$', '').Trim()
            $target = @{ Kind = $kind; Name = ConvertTo-ReferenceName $block.Caption; Text = $block.CaptionText; Source = $block.CaptionSource; Prefix = $false; Shown = @($label) }
        }
        if (!$target) { continue }
        $targets.Paragraphs[$target.Source] = $target
        if ($target.Name) {
            if (!$targets.Names.ContainsKey($target.Name)) { $targets.Names[$target.Name] = [Collections.Generic.List[object]]::new() }
            $targets.Names[$target.Name].Add($target)
        }
    }
    foreach ($bookmark in $Document.SelectNodes('/w:document/w:body//w:bookmarkStart', $ns)) {
        $name = $bookmark.GetAttribute('name', $w)
        if (!$name -or $targets.Bookmarks.ContainsKey($name)) { continue }
        # A bookmark between paragraphs belongs to the paragraph after it.
        $paragraph = $bookmark.SelectSingleNode('ancestor::w:p[1]', $ns)
        if (!$paragraph) { $paragraph = $bookmark.SelectSingleNode('following::w:p[1]', $ns) }
        if ($paragraph) { $targets.Bookmarks[$name] = $paragraph }
    }
    $targets
}

# Decides what one Reference item becomes: [@name] when it names exactly one heading or caption md-word can
# refer to, otherwise its shown text, with a warning saying why and what to do. Context is 'heading' or
# 'caption' where md-word does not allow references.
function Resolve-ReferenceItem($Item, $Targets, [string] $Context) {
    $reference = $Item.Reference
    $where = Get-NodeLocation $Item.Node
    $shown = $Item.Text.Trim()
    $what = if ($reference.Kind -eq 'Link') { "the link '$shown'" } else { "the cross-reference '$shown'" }
    $keep = "Its text was kept; replace it with [@name] if it should be a live reference."
    $problem = $null
    $paragraph = $null
    $target = $null
    if ($reference.Problem) { $problem = "$what $($reference.Problem)." }
    elseif (!$reference.Bookmark) { $problem = "$what names no bookmark." }
    elseif ($Context) {
        $problem = "$what is in a $Context, where md-word does not allow references."
        $keep = 'Its text was kept; move the reference into the text below if it should stay live.'
    }
    elseif ($reference.Switches -match '\\[pfdPFD](?![A-Za-z])') {
        # \p shows "above" or "below", \f a note number and \d a separator; [@name] cannot keep any of them.
        $problem = "$what uses the REF switch $($Matches[0]), which md-word cannot reproduce."
    }
    elseif ($reference.Kind -eq 'Link' -and $reference.Bookmark -like '_Toc*') {
        $problem = "$what goes to a contents bookmark Word made ('$($reference.Bookmark)'), not to a reference md-word can write."
    }
    elseif (!$Targets.Bookmarks.TryGetValue($reference.Bookmark, [ref] $paragraph)) {
        $problem = "$what points to bookmark '$($reference.Bookmark)', which is not in the document."
    } elseif (!$Targets.Paragraphs.TryGetValue($paragraph, [ref] $target)) {
        $block = $null
        if ($Targets.Blocks.TryGetValue($paragraph, [ref] $block) -and $block.LostCaption) {
            $problem = "$what points to $($block.LostCaption.ToLowerInvariant()) caption '$($block.Text)', which was kept as ordinary text, so there is no $($block.LostCaption.ToLowerInvariant()) to refer to."
        } else {
            $problem = "$what points to bookmark '$($reference.Bookmark)', which is not on a heading or caption md-word can refer to."
        }
    } elseif (!$target.Name) {
        $problem = "$what points to $($target.Kind) '$($target.Text)', which has no letters or digits to name it by."
    } elseif ($Targets.Names[$target.Name].Count -gt 1) {
        $problem = "$what points to $($target.Kind) '$($target.Text)', but more than one heading or caption is named '$($target.Name)'. Reword one of them, then add [@$($target.Name)]."
        $keep = 'Its text was kept.'
    }
    if (!$problem -and $reference.Kind -eq 'Link') {
        # [@name] shows md-word's own wording, so a link with other words keeps them, as text.
        $words = $shown -replace '\s+', ' '
        if ($target.Prefix -and $words -match '^Section[ \u00A0](.+)$') { $words = $Matches[1] }
        if ($words -cnotin @($target.Shown | ForEach-Object { ([string] $_).Trim() -replace '\s+', ' ' })) {
            $problem = "$what goes to $($target.Kind) '$($target.Text)', but [@$($target.Name)] would show md-word's wording instead of '$shown'."
            $keep = "Its words were kept as text; replace them with [@$($target.Name)] if a live reference matters more than the wording."
        }
    }
    if ($problem) {
        Write-Warning "${where}: $problem $keep"
        return
    }
    $Item | Add-Member -NotePropertyName Name -NotePropertyValue $target.Name -Force
    $Item | Add-Member -NotePropertyName Target -NotePropertyValue $target -Force
}

# Resolves every Reference item in a list of runs, including those inside a reference kept as text. md-word
# writes "Section " as text just before a reference to most headings, and writes it again from [@name], so
# that text is taken out of the run before the reference. It stays when md-word would not write it again.
function Resolve-ReferenceRuns($Runs, $Targets, [string] $Context) {
    for ($i = 0; $i -lt $Runs.Count; $i++) {
        $item = $Runs[$i]
        if (!$item.Reference) { continue }
        Resolve-ReferenceItem $item $Targets $Context
        if (!$item.Name) { Resolve-ReferenceRuns $item.Runs $Targets $Context; continue }
        $item | Add-Member -NotePropertyName Prefix -NotePropertyValue '' -Force
        $previous = if ($i) { $Runs[$i - 1] }
        if ($item.Target.Prefix -and $previous -and !$previous.Reference -and !$previous.Image -and $previous.Text -match '(?:^|(?<=\s))Section[ \u00A0]$') {
            $item.Prefix = $previous.Text.Substring($previous.Text.Length - 8)
            $previous.Text = $previous.Text.Substring(0, $previous.Text.Length - 8)
        }
    }
}

function Resolve-References($Document, $Blocks) {
    $targets = Get-ReferenceTargets $Document $Blocks
    foreach ($block in $Blocks) {
        if ($block.Type -eq 'Table') {
            foreach ($row in $block.Rows) { foreach ($cell in $row.Cells) { foreach ($para in $cell.Paragraphs) { Resolve-ReferenceRuns $para.Runs $targets '' } } }
        }
        if ($block.Runs) { Resolve-ReferenceRuns $block.Runs $targets $(if ($block.Type -eq 'Heading') { 'heading' } else { '' }) }
        if ($block.CaptionRuns) { Resolve-ReferenceRuns $block.CaptionRuns $targets 'caption' }
    }
}

# md-word fills a posted template's values into content controls tagged mdword:<field>, on the cover and in the
# headers and footers. Returns each field's first value, in the order found, or an empty map for other documents.
function Read-PostedValues($Document) {
    $values = [ordered]@{}
    $parts = [Collections.Generic.List[object]]::new()
    $parts.Add($Document)
    $relationNs = $ns.LookupNamespace('r')
    $seen = @{}
    foreach ($reference in $Document.SelectNodes('//w:sectPr/w:headerReference | //w:sectPr/w:footerReference', $ns)) {
        $rel = $index.Links[$reference.GetAttribute('id', $relationNs)]
        if (!$rel -or $rel.TargetMode -eq 'External' -or $seen.ContainsKey($rel.Target)) { continue }
        $seen[$rel.Target] = $true
        $part = Read-Part $zip (Resolve-PartName $rel.Target)
        if ($part) { $parts.Add($part) }
    }
    foreach ($part in $parts) {
        $partNs = [Xml.XmlNamespaceManager]::new($part.NameTable)
        $partNs.AddNamespace('w', $w)
        foreach ($control in $part.SelectNodes('//w:sdt[starts-with(w:sdtPr/w:tag/@w:val,"mdword:")]', $partNs)) {
            $field = $control.SelectSingleNode('w:sdtPr/w:tag', $partNs).GetAttribute('val', $w).Substring(7)
            # The appendix letter is numbering, and an optional group holds other controls.
            if ($field -eq 'appendix-letter' -or $field -like 'optional:*' -or $values.Contains($field)) { continue }
            $content = $control.SelectSingleNode('w:sdtContent', $partNs)
            $text = if ($content) { ((Get-NodeText $content) -replace '\s*[\r\n]+\s*', ' ').Trim() } else { '' }
            if ($text) { $values[$field] = $text }
        }
    }
    $values
}

# A document typed into a template as posted has no tags: its values sit where the prepared template has its
# tagged controls. Reads every paragraph of the prepared template's cover, headers and footers as a pattern: its
# fixed text, with a gap for each field. Returns the patterns and each part's paragraphs, or $null without a
# posted -TemplateConfig.
function Read-TemplatePatterns([string] $ConfigPath) {
    if (!$ConfigPath) { return }
    $config = Get-Content -Raw -LiteralPath $ConfigPath | ConvertFrom-Json -AsHashtable
    if ($config['layout'] -ne 'posted') { throw "-TemplateConfig must be a template prepared from a posted template, with layout 'posted': $ConfigPath" }
    $templatePath = [IO.Path]::Combine([IO.Path]::GetDirectoryName($ConfigPath), $config['template'])
    if (![IO.File]::Exists($templatePath)) { throw "The prepared template named in $ConfigPath was not found: $templatePath" }
    $templateZip = [IO.Compression.ZipFile]::OpenRead($templatePath)
    try {
        $patterns = [Collections.Generic.List[object]]::new()
        foreach ($entry in $templateZip.Entries) {
            $kind = switch -regex ($entry.FullName) { '^word/document\.xml$' { 'cover' } '^word/(header|footer)\d*\.xml$' { 'margin' } default { $null } }
            if (!$kind) { continue }
            $part = Read-Part $templateZip $entry.FullName
            foreach ($item in (Get-PartParagraphs $part $kind)) {
                $segments = [Collections.Generic.List[object]]::new()
                foreach ($node in $item.Paragraph.SelectNodes('.//w:t | .//w:tab | .//w:br | .//w:cr | .//w:sdt[starts-with(w:sdtPr/w:tag/@w:val,"mdword:")]', $ns)) {
                    $control = $node.SelectSingleNode('ancestor::w:sdt[starts-with(w:sdtPr/w:tag/@w:val,"mdword:")][1]', $ns)
                    if ($node.LocalName -eq 'sdt') {
                        if ($node.SelectSingleNode('ancestor::w:sdt[starts-with(w:sdtPr/w:tag/@w:val,"mdword:")]', $ns)) { continue }
                        $field = $node.SelectSingleNode('w:sdtPr/w:tag', $ns).GetAttribute('val', $w).Substring(7)
                        $content = $node.SelectSingleNode('w:sdtContent', $ns)
                        $segments.Add(@{ Field = $field; Placeholder = (Format-PatternText (Get-PatternText $content)) })
                    } elseif (!$control) {
                        $segments.Add(@{ Text = $(switch ($node.LocalName) { 't' { $node.InnerText } 'tab' { "`t" } default { ' ' } }) })
                    }
                }
                $literal = (Format-PatternText (@($segments | Where-Object { $_.ContainsKey('Text') } | ForEach-Object Text) -join ''))
                $fields = @($segments | Where-Object { $_.ContainsKey('Field') })
                if (!$fields.Count -and !$literal) { continue }
                # Each gap takes any text but a tab, so fields a tab apart stay apart. Spaces match any spacing.
                $regex = (@(foreach ($segment in $segments) {
                    if ($segment.ContainsKey('Field')) { "(?<f$([array]::IndexOf($fields, $segment))>[^\t]*?)" }
                    else { [regex]::Escape((Format-PatternText $segment.Text -KeepEdges)) -replace '\\ ', ' *' -replace '(\\t)+', ' *\t[\t ]*' }
                }) -join '')
                $patterns.Add(@{
                    Kind = $kind; Style = $item.Style; Cell = $item.Cell; Occurrence = $item.Occurrence
                    Fields = $fields; Regex = [regex]::new("^ *$regex *$"); Literal = $literal; Guidance = $item.Highlighted
                })
            }
        }
        # Each appendix letter's heading styles, in level order: their outline levels are not reliable.
        $appendixLevels = @{}
        $families = if ($config['appendices']) { $config['appendices']['families'] }
        if ($families) { foreach ($family in $families.Values) { for ($l = 0; $l -lt @($family).Count; $l++) { $appendixLevels[@($family)[$l]] = $l + 1 } } }
        @{ Patterns = $patterns; Fields = @($config['metadataTags'].Keys); AppendixLevels = $appendixLevels }
    } finally { $templateZip.Dispose() }
}

# A paragraph's text for matching it with a template: text runs, with each tab kept and each break as a space.
function Get-PatternText($Node) {
    (@(foreach ($item in $Node.SelectNodes('.//w:t | .//w:tab | .//w:br | .//w:cr', $ns)) {
        switch ($item.LocalName) { 't' { $item.InnerText } 'tab' { "`t" } default { ' ' } }
    }) -join '')
}

# Text compared between a template and a document: spaces and breaks as one space, tabs as one tab with no spaces
# beside them, trimmed unless KeepEdges.
function Format-PatternText([string] $Text, [switch] $KeepEdges) {
    $text = $Text -replace '[ \r\n\u00A0]+', ' ' -replace ' ?\t[\t ]*', "`t"
    if ($KeepEdges) { $text } else { $text.Trim() }
}

# The paragraphs of one part that can hold fields: in the document, those of the cover, the first section; in a
# header or footer, all of them. Each has its style, its table cell when in a cover table, and its place among the
# part's paragraphs of that style.
function Get-PartParagraphs($Part, [string] $Kind) {
    $paragraphs = if ($Kind -eq 'cover') {
        $nodes = foreach ($node in $Part.SelectNodes('/w:document/w:body/*', $ns)) {
            $node
            if ($node.SelectSingleNode('w:pPr/w:sectPr', $ns)) { break }
        }
        @($nodes | ForEach-Object { if ($_.LocalName -eq 'p') { $_ } else { $_.SelectNodes('.//w:p', $ns) } })
    } else { @($Part.SelectNodes('//w:p', $ns)) }
    $tables = @($Part.SelectNodes('/w:document/w:body/w:tbl', $ns))
    $seen = @{}
    foreach ($paragraph in $paragraphs) {
        $style = [string]$paragraph.SelectSingleNode('w:pPr/w:pStyle', $ns)?.GetAttribute('val', $w)
        $cell = $null
        $tc = $paragraph.SelectSingleNode('ancestor::w:tc[1]', $ns)
        if ($tc -and $Kind -eq 'cover') {
            $table = $tc.SelectSingleNode('ancestor::w:tbl[last()]', $ns)
            $row = $tc.SelectSingleNode('ancestor::w:tr[1]', $ns)
            $cell = '{0}/{1}/{2}' -f [array]::IndexOf($tables, $table), @($row.SelectNodes('preceding-sibling::w:tr', $ns)).Count, @($tc.SelectNodes('preceding-sibling::w:tc', $ns)).Count
        }
        $seen[$style] = 1 + [int]$seen[$style]
        @{ Paragraph = $paragraph; Style = $style; Cell = $cell; Occurrence = $seen[$style]
           Text = Format-PatternText (Get-PatternText $paragraph)
           Highlighted = [bool]$paragraph.SelectSingleNode('.//w:rPr/w:highlight', $ns) }
    }
}

# Reads the values typed into a document made from a posted template, at the places the patterns give. A value
# that still shows its placeholder was never filled in and is left out. Warns about cover text the template does
# not have, so nothing is lost without notice.
function Read-HandWrittenValues($Document, $Template) {
    $values = [ordered]@{}
    $places = @{ cover = @(Get-PartParagraphs $Document 'cover'); margin = [Collections.Generic.List[object]]::new() }
    $relationNs = $ns.LookupNamespace('r')
    $seen = @{}
    foreach ($reference in $Document.SelectNodes('//w:sectPr/w:headerReference | //w:sectPr/w:footerReference', $ns)) {
        $rel = $index.Links[$reference.GetAttribute('id', $relationNs)]
        if (!$rel -or $rel.TargetMode -eq 'External' -or $seen.ContainsKey($rel.Target)) { continue }
        $seen[$rel.Target] = $true
        $part = Read-Part $zip (Resolve-PartName $rel.Target)
        if ($part) { foreach ($item in (Get-PartParagraphs $part 'margin')) { $places.margin.Add($item) } }
    }
    $used = [Collections.Generic.HashSet[object]]::new()
    foreach ($pattern in $Template.Patterns) {
        $candidates = @($places[$pattern.Kind] | Where-Object { !$used.Contains($_.Paragraph) -and $_.Text })
        $matched = $null
        if ($pattern.Cell) { $matched = $candidates | Where-Object { $_.Cell -eq $pattern.Cell } | Select-Object -First 1 }
        if (!$matched -and !$pattern.Cell) {
            # Text alone cannot place a paragraph that is all one field, so that needs the same style and order.
            $sameStyle = @($candidates | Where-Object { $_.Style -eq $pattern.Style -and !$_.Cell })
            $matched = if ($pattern.Literal) { $sameStyle | Where-Object { $pattern.Regex.IsMatch($_.Text) } | Select-Object -First 1 }
                       else { $sameStyle | Where-Object { $_.Occurrence -eq $pattern.Occurrence } | Select-Object -First 1 }
        }
        if (!$matched) { continue }
        $match = $pattern.Regex.Match($matched.Text)
        if (!$match.Success) { continue }
        [void] $used.Add($matched.Paragraph)
        for ($f = 0; $f -lt $pattern.Fields.Count; $f++) {
            $field = $pattern.Fields[$f]
            $value = $match.Groups["f$f"].Value.Trim()
            if (!$value -or $value -ceq $field.Placeholder) { continue }
            if (!$values.Contains($field.Field)) { $values[$field.Field] = $value }
            elseif ($values[$field.Field] -cne $value) {
                $where = if ($pattern.Kind -eq 'cover') { Get-NodeLocation $matched.Paragraph } else { 'A header or footer' }
                Write-Warning "${where}: '$($field.Field)' is '$($values[$field.Field])' in one place and '$value' in another. Kept the first; check the frontmatter."
            }
        }
    }
    # In the template's own order, as md-word lists the fields.
    $ordered = [ordered]@{}
    foreach ($field in $Template.Fields) { if ($values.Contains($field)) { $ordered[$field] = $values[$field] } }
    $values = $ordered
    foreach ($item in $places.cover) {
        if (!$item.Text -or $used.Contains($item.Paragraph)) { continue }
        # Only a paragraph with fixed text can recognise one; a paragraph that is all one field would match anything.
        $known = $Template.Patterns | Where-Object { $_.Kind -eq 'cover' -and $_.Literal -and $_.Regex.IsMatch($item.Text) } | Select-Object -First 1
        if ($known -and $known.Guidance) { Write-Warning "$(Get-NodeLocation $item.Paragraph): the cover still has the template's guidance '$($item.Text)'. It was left out." }
        elseif (!$known) { Write-Warning "$(Get-NodeLocation $item.Paragraph): the cover has text the template does not: '$($item.Text)'. md-word writes the template's cover, so this text was left out. Keep it in the Markdown if it matters." }
    }
    $values
}

# The cover, contents and lists of a posted template: every body element up to the section that holds the last
# contents or list field. Empty unless no heading comes before that point, so a body is never taken for it.
function Get-OpeningNodes($BodyNodes) {
    $last = -1
    for ($i = 0; $i -lt $BodyNodes.Count; $i++) {
        $instructions = @($BodyNodes[$i].SelectNodes('.//w:instrText', $ns) | ForEach-Object InnerText) + @($BodyNodes[$i].SelectNodes('.//w:fldSimple/@w:instr', $ns) | ForEach-Object Value)
        if ($instructions -match '^\s*TOC\b') { $last = $i }
    }
    $nodes = [Collections.Generic.HashSet[Xml.XmlNode]]::new()
    if ($last -lt 0) { return ,$nodes }
    $end = -1
    for ($i = $last; $i -lt $BodyNodes.Count; $i++) {
        if ($BodyNodes[$i].SelectSingleNode('w:pPr/w:sectPr', $ns)) { $end = $i; break }
    }
    if ($end -lt 0) { return ,$nodes }
    for ($i = 0; $i -le $end; $i++) {
        $node = $BodyNodes[$i]
        if ($node.LocalName -eq 'p') {
            $style = [string](Get-Val $node 'w:pPr/w:pStyle')
            $definition = if ($style) { $index.Styles[$style] }
            $name = if ($definition) { (Get-Val $definition 'w:name') -replace '\s','' } else { $style }
            if ($name -notmatch '^(TOC|TableofFigures)' -and (Get-HeadingLevel $node $style $name)) { return ,[Collections.Generic.HashSet[Xml.XmlNode]]::new() }
        }
        [void] $nodes.Add($node)
    }
    ,$nodes
}

# The revision record of a posted template: a table whose header names a revision and a date. Each row below the
# header becomes one entry of the frontmatter revisions list, with md-word's names for the columns.
function Read-RevisionRecord($Table) {
    $rows = @($Table.SelectNodes('w:tr', $ns))
    if ($rows.Count -lt 1) { return }
    $headers = @($rows[0].SelectNodes('w:tc', $ns) | ForEach-Object { (Get-NodeText $_).Trim() })
    if (!($headers -match '(?i)^rev') -or !($headers -match '(?i)date')) { return }
    $columns = foreach ($text in $headers) {
        switch -regex ($text) {
            '(?i)authori[sz]' { 'authorization'; break }
            '(?i)date' { 'date'; break }
            '(?i)^rev' { 'revision'; break }
            '(?i)affect|pages' { 'affected'; break }
            '(?i)author|by$' { 'author'; break }
            '(?i)change|description' { 'change'; break }
            default { ($text.ToLowerInvariant() -replace '[^a-z0-9]+', '_').Trim('_') }
        }
    }
    $entries = [Collections.Generic.List[object]]::new()
    for ($r = 1; $r -lt $rows.Count; $r++) {
        $cells = @($rows[$r].SelectNodes('w:tc', $ns))
        $entry = [ordered]@{}
        for ($c = 0; $c -lt $cells.Count -and $c -lt $columns.Count; $c++) {
            $text = ((Get-NodeText $cells[$c]) -replace '\s*[\r\n]+\s*', ' ').Trim()
            if ($text) { $entry[$columns[$c]] = $text }
        }
        # The template's own sample row, with a date never filled in, is not a revision.
        if ($entry.Contains('date') -and $entry['date'] -cmatch 'MM|DD|YY') { continue }
        if ($entry.Count) { $entries.Add($entry) }
    }
    ,$entries.ToArray()
}

# Removes the first Length characters of text from a paragraph's runs, such as the typed "Appendix A - " of a
# posted appendix title.
function Remove-RunPrefix($Runs, [int] $Length) {
    $left = $Length
    foreach ($run in $Runs) {
        if ($left -le 0 -or $run.Image -or $run.Reference) { $run; continue }
        $text = [string]$run.Text
        if ($text.Length -le $left) { $left -= $text.Length; continue }
        $copy = $run.PSObject.Copy()
        $copy.Text = $text.Substring($left)
        $left = 0
        $copy
    }
}

function Read-WordDocument($Document) {
    $cover = @{ Placeholders = @{}; Status = $null; Seen = $false }
    $blocks = [Collections.Generic.List[object]]::new()
    $bodyNodes = @($Document.SelectNodes('/w:document/w:body/* | /w:document/w:body/w:sdt/w:sdtContent/*',$ns))
    $landscape = Get-LandscapeNodes $Document $bodyNodes
    # A document md-word made from a posted template: its values come from tagged controls, its opening pages are
    # left out, its appendix titles are typed, and its revision record becomes the frontmatter revisions list.
    $posted = Read-PostedValues $Document
    # A document typed into the posted template by hand has no tags: its values are read at the template's places.
    if (!$posted.Count -and $templatePatterns) { $posted = Read-HandWrittenValues $Document $templatePatterns }
    $isPosted = $posted.Count -gt 0 -or [bool]$templatePatterns
    $opening = [Collections.Generic.HashSet[Xml.XmlNode]]::new()
    if ($isPosted) { $opening = Get-OpeningNodes $bodyNodes }
    $revisions = $null
    $postedAppendix = $false; $appendixShift = 1
    foreach ($node in $bodyNodes) {
        if ($opening.Contains($node)) { continue }
        if ($node.LocalName -eq 'tbl' -and $isPosted -and $null -eq $revisions) {
            $record = Read-RevisionRecord $node
            if ($null -ne $record) { $revisions = $record; continue }
        }
        if ($node.LocalName -eq 'tbl') {
            $rows = foreach ($row in $node.SelectNodes('w:tr',$ns)) {
                $cells = foreach ($cell in $row.SelectNodes('w:tc',$ns)) {
                    $paras = foreach ($p in $cell.SelectNodes('w:p',$ns)) {
                        @{Runs=@(Read-Runs $p)}
                    }
                    $align = switch -Regex ([string](Get-Val $cell 'w:p/w:pPr/w:jc')) { '^(left|start)$' { 'Left' } '^center$' { 'Center' } '^(right|end)$' { 'Right' } }
                    @{Paragraphs=@($paras); Source=$cell.SelectSingleNode('w:p', $ns); Align=$align}
                }
                @{Cells=@($cells)}
            }
            if ($rows) { $blocks.Add(@{Type='Table'; Rows=@($rows); Source=$node}) }
            continue
        }
        if ($node.LocalName -ne 'p') { continue }
        $style = [string](Get-Val $node 'w:pPr/w:pStyle')
        $definition = if ($style) { $index.Styles[$style] }
        $name = if ($definition) { (Get-Val $definition 'w:name') -replace '\s','' }
        if (!$name) { $name = $style }
        if ($name -match '^(TOC\d*|TOCHeading|TableofFigures|FrontMatterTitle|DocumentType)$') { continue }
        if (!$blocks.Count -and (Read-CoverParagraph $node $name $cover)) { continue }
        $runs = @(Read-Runs $node)
        # md-word writes a code block as one paragraph with a break per line, so two such paragraphs are two
        # blocks. Other Word documents may use one paragraph per line, so consecutive code paragraphs without
        # breaks make one block, empty lines included.
        if ($name -match '^(CodeBlock|HTMLPreformatted)$') {
            $code = (@($runs | Where-Object { !$_.Page } | ForEach-Object Text) -join '').TrimEnd()
            $lineByLine = !$code.Contains("`n")
            $last = if ($blocks.Count) { $blocks[$blocks.Count - 1] }
            if ($lineByLine -and $last -and $last.Type -eq 'Code' -and $last.LineByLine) { $last.Code += "`n$code"; continue }
            if ($code.Trim()) { $blocks.Add(@{ Type = 'Code'; Code = $code; Source = $node; Text = $code; Runs = @(); LineByLine = $lineByLine; ListDepth = Get-ListDepth $node $style }) }
            continue
        }
        # md-word writes each command line as its own paragraph in Word's macro style, an empty line included.
        if ($name -eq 'macro') {
            $command = @($runs | Where-Object { !$_.Page } | ForEach-Object Text) -join ''
            $blocks.Add(@{ Type = 'Command'; Code = $command.TrimEnd(); Source = $node; Text = $command; Runs = @(); ListDepth = Get-ListDepth $node $style })
            continue
        }
        $plain = ($runs.Text -join '').Trim()
        $before = $node.SelectSingleNode('w:pPr/w:pageBreakBefore',$ns)
        if (($runs.Page -contains $true) -or ($blocks.Count -and $before -and $before.GetAttribute('val',$w) -notmatch '^(0|false|off)$')) {
            $blocks.Add(@{Type='Page'})
        }
        if (!$plain) { continue }
        # In a document typed into a posted template, a paragraph that is mostly highlighted is usually the
        # template's guidance for the writer. The posted templates' guidance can end in a note that is bold and
        # not highlighted, so most of the text is enough. It is kept, so nothing is lost, with a warning.
        if ($templatePatterns) {
            $marked = 0; $all = 0
            foreach ($textRun in $node.SelectNodes('.//w:r[w:t]', $ns)) {
                $length = (($textRun.SelectNodes('w:t', $ns) | ForEach-Object InnerText) -join '' -replace '\s', '').Length
                $all += $length
                if ($textRun.SelectSingleNode('w:rPr/w:highlight[@w:val!="none"]', $ns)) { $marked += $length }
            }
            if ($all -and $marked * 2 -gt $all) {
                $shown = if ($plain.Length -gt 60) { $plain.Substring(0, 60) + '...' } else { $plain }
                Write-Warning "$(Get-NodeLocation $node): '$shown' is highlighted, as the template's guidance is. It was kept; delete it from the Markdown if it is guidance."
            }
        }
        # Source is the w:p element, so later steps can match bookmarks to what was written.
        $block = @{Type='Paragraph'; Runs=$runs; Source=$node; Text=$plain}
        $num = Get-Val $node 'w:pPr/w:numPr/w:numId'
        if (!$num -and $definition) { $num = Get-Val $definition 'w:pPr/w:numPr/w:numId' }
        $level = Get-HeadingLevel $node $style $name
        $fromFamilies = $templatePatterns -and $style -and $templatePatterns.AppendixLevels.ContainsKey($style)
        if ($fromFamilies) { $level = $templatePatterns.AppendixLevels[$style] }
        # A posted appendix title is an unnumbered paragraph, "Appendix A - Title", and the chapters under it are
        # the appendix's top headings. The title's style has no outline level, so each heading after it moves down
        # one level, or outline level 1 with the headings' styles a level down already.
        $appendixTitle = $isPosted -and !$fromFamilies -and (!$level -or $level -eq 1) -and $name -match 'Appendix' -and $plain -match '^(Appendix\s+[A-Z]{1,2}\s*[\u2013\u2014-]\s*)\S'
        if ($appendixTitle) {
            $block.Runs = @(Remove-RunPrefix $runs $Matches[1].Length)
            $block.Text = $plain.Substring($Matches[1].Length)
            $block.Type = 'Heading'
            $block.Level = 1
            $block.Appendix = $true
            $postedAppendix = $true
            $appendixShift = if ($level) { 0 } else { 1 }
        } elseif ($level) {
            # The template's families give each style its level in the appendix, below the title.
            if ($postedAppendix) { $level += if ($fromFamilies) { 1 } else { $appendixShift } }
            if ($level -gt $maxHeadingLevel) {
                Write-Warning "$(Get-NodeLocation $node): heading level $level is deeper than md-word's $maxHeadingLevel levels and was written as level $maxHeadingLevel. Move '$plain' under a shallower parent if the hierarchy matters."
                $level = $maxHeadingLevel
            }
            $block.Type='Heading'
            $block.Level=$level
            $block.Appendix = $level -eq 1 -and ($plain -match '^Appendix(\s+[A-Z])?\s*:' -or (Test-AppendixHeading $node $style))
        } elseif (($num -and $num -ne '0') -or $name -match '^List(Bullet|Number)') {
            # md-word shows depth by style, List Bullet 2 or List Number 3, and keeps every step at list level 0.
            # Other documents use list levels, so a style without a number takes its depth from the level.
            $block.Type='List'
            $ilvl = [Math]::Clamp([int](Get-Val $node 'w:pPr/w:numPr/w:ilvl'),0,8)
            $block.Depth = if ($name -match '^List(Bullet|Number)(\d)$') { [int]$Matches[2] } else { $ilvl + 1 }
            $format = if ($num) { $index.Formats["$num/$ilvl"].Format }
            $block.Ordered = if ($format) { $format -ne 'bullet' } else { $name -match 'Number' }
            $block.NumId = $num
            $block.Start = if ($num -and $index.Starts.ContainsKey("$num/$ilvl")) { $index.Starts["$num/$ilvl"] } else { 1 }
        } elseif ($name -match '^ListContinue(\d?)$') {
            # A paragraph that belongs to the list item at this depth.
            $block.Type = 'ListText'
            $block.Depth = if ($Matches[1]) { [int]$Matches[1] } else { 1 }
        } elseif ($name -match '^(Table|Figure)Caption$' -or ($name -match '^caption' -and $plain -match '^(Table|Figure)\s')) {
            $block.Type=$Matches[1]+'Caption'
            $block.Caption=Get-CaptionTitle (Join-BrokenLines $plain $node 'caption')
            $block.Above=Test-KeepWithNext $node $style
        } elseif ($name -match '^(Quote|IntenseQuote)$') { $block.Type='Quote' }
        else {
            # md-word writes a task as a Checklist paragraph that starts with a box and a tab.
            if ($plain -match '^[\u2610\u2611\u2612]\s') {
                $block.Type = 'Check'
                $block.Checked = $plain[0] -ne [char]0x2610
            }
            $block.ListDepth = Get-ListDepth $node $style
        }
        # A picture paragraph can take a Figure caption only if every picture in it is written as a PNG link.
        $pictures = @($runs | Where-Object Image)
        $block.HasImage = $pictures.Count -gt 0 -and !(@($runs | Where-Object { !$_.Image }).Text -join '').Trim()
        $block.ImageOnly = $block.HasImage -and !@($pictures | Where-Object { !$_.Png }).Count
        $blocks.Add($block)
    }
    $blocks = Resolve-Captions $blocks
    Test-HeadingOrder $blocks
    Resolve-References $Document $blocks
    $metadata = Resolve-CoverMetadata $cover $Document
    if ($isPosted) {
        # The revision and release date are md-word's, taken from the last revision, so they are not fields.
        foreach ($field in $posted.Keys) {
            if ($field -in 'revision', 'release_date' -or $metadata.Contains($field)) { continue }
            $metadata[$field] = $posted[$field]
        }
        if (!$metadata.Contains('title')) {
            Write-Warning "The Word cover has no title. Add 'title: ...' to the output's YAML frontmatter before converting with md-word."
        }
        if ($revisions) { $metadata['revisions'] = $revisions }
        if ($metadata.Contains('title')) {
            $ordered = [ordered]@{ title = $metadata['title'] }
            foreach ($key in $metadata.Keys) { if ($key -ne 'title') { $ordered[$key] = $metadata[$key] } }
            $metadata = $ordered
        }
    }
    @{Metadata=$metadata; Blocks=$blocks; Images=$index.Images; Landscape=$landscape; Posted=$isPosted}
}

# Escapes Markdown punctuation in plain text.
function Format-Text([string] $Text) { $Text -replace '([\\`*_\[\]<>])','\$1' }

# The runs to write, with each reference kept as text replaced by the runs Word shows for it.
function Expand-ReferenceRuns($Runs) {
    foreach ($run in $Runs) {
        if ($run.Reference -and !$run.Name) { Expand-ReferenceRuns $run.Runs } else { $run }
    }
}

# A resolved reference is written as a marker first. The marker becomes [@name] in the Markdown, and the text
# Word showed when comment anchors are matched, because comments quote Word's text. See Expand-ReferenceMarkers.
$referenceMarks = [Collections.Generic.List[object]]::new()
$referenceMarkPattern = "$([char]0xE000)(\d+)$([char]0xE001)"

function Expand-ReferenceMarkers([string] $Text, [switch] $Shown) {
    [regex]::Replace($Text, $referenceMarkPattern, {
        param($match)
        $mark = $referenceMarks[[int] $match.Groups[1].Value]
        if ($Shown) { Format-Text $mark.Shown } else { "[@$($mark.Name)]" }
    })
}

# Joins neighbouring text runs with the same formatting, so text Word split into several runs is written as one
# code span or one bold phrase.
function Join-SimilarRuns($Runs) {
    $previous = $null
    foreach ($run in $Runs) {
        $text = $run.PSObject.Properties['Bold'] -and !$run.Reference -and !$run.Image
        if ($text -and $previous -and $previous.Bold -eq $run.Bold -and $previous.Italic -eq $run.Italic -and
            $previous.Strike -eq $run.Strike -and $previous.Code -eq $run.Code -and $previous.Link -eq $run.Link) {
            $previous.Text += $run.Text
            continue
        }
        if ($previous) { $previous }
        $previous = if ($text) { [pscustomobject]@{ Text = $run.Text; Bold = $run.Bold; Italic = $run.Italic; Strike = $run.Strike; Code = $run.Code; Link = $run.Link } } else { $null }
        if (!$text) { $run }
    }
    if ($previous) { $previous }
}

# Inline code in a span of backticks longer than any run of backticks inside, padded with a space where the code
# starts or ends with a backtick, as CommonMark requires.
function Format-InlineCode([string] $Text) {
    $longest = (@([regex]::Matches($Text, '`+') | ForEach-Object Length) + 0 | Measure-Object -Maximum).Maximum
    $fence = '`' * ($longest + 1)
    $pad = if ($Text.StartsWith('`') -or $Text.EndsWith('`')) { ' ' } else { '' }
    "$fence$pad$Text$pad$fence"
}

function Format-Runs($Runs, $Images, $Directory) {
    $pieces = foreach ($run in (Join-SimilarRuns @(Expand-ReferenceRuns $Runs))) {
        if ($run.Page) { continue }
        if ($run.Reference) {
            $referenceMarks.Add(@{ Name = $run.Name; Shown = $run.Prefix + $run.Text })
            "$([char]0xE000)$($referenceMarks.Count - 1)$([char]0xE001)"
            continue
        }
        $value = $run.Text -replace '([\\`*_\[\]<>])','\$1'
        if ($run.Image) {
            if ($run.Png) {
                $relative = [IO.Path]::GetRelativePath($Directory,$Images[$run.Part]).Replace('\','/')
                $url = (($relative.Split('/') | ForEach-Object { [uri]::EscapeDataString($_) }) -join '/')
                "![$value]($url)"
            } else { "\[$value\]" }
            continue
        }
        if ($run.Code -and $run.Text.Trim()) {
            $value = Format-InlineCode $run.Text
        } elseif ($run.Bold -or $run.Italic -or $run.Strike) {
            $mark = ('*' * (2*[int]$run.Bold + [int]$run.Italic)) + $(if ($run.Strike) { '~~' } else { '' })
            $close = -join $mark.ToCharArray()[($mark.Length - 1)..0]
            $value = $value -replace '^(\s*)(\S.*?)(\s*)$', ('$1' + $mark + '$2' + $close + '$3')
        }
        if ($run.Link) { $value = "[$value](<$($run.Link.Replace('>','%3E'))>)" }
        $value
    }
    # Line breaks stay as new lines here; each kind of block writes them as it can. A line that would start a
    # heading, quote, list item or numbered step in Markdown is escaped, at the start and after every break.
    $text = ($pieces -join '').Trim() -replace '[ \t]*\n[ \t]*', "`n"
    $text -replace '(?m)^([#>+-]) ', '\$1 ' -replace '(?m)^(\d+)([.)]) ', '$1\$2 '
}

# Writes a block's line breaks as Markdown hard breaks: a backslash at the end of the line, with the next line
# indented by Indent so it stays inside a list item or quote.
function Format-HardBreaks([string] $Text, [string] $Indent = '') {
    $Text.Replace("`n", "\`n$Indent")
}

# Where md-word cannot hold a line break (headings, captions, table cells), a space stands in, with a warning.
function Join-BrokenLines([string] $Text, $Node, [string] $What) {
    if (!$Text.Contains("`n")) { return $Text }
    Write-Warning "$(Get-NodeLocation $Node): the $What '$($Text -replace '\s*\n\s*', ' / ')' has a line break, which md-word cannot hold there. It was written as a space; split the text if the break matters."
    $Text -replace '\s*\n\s*', ' '
}

# The list a table or picture belongs to when it sits inside a numbered list: md-word does not indent it, but
# the same list carries on after it. Returns the open item it belongs under, or $null. Only blocks that can sit
# inside a list item may come between it and the list's next item.
function Find-ListOwner($Blocks, [int] $At, $Open) {
    for ($j = $At + 1; $j -lt $Blocks.Count; $j++) {
        $next = $Blocks[$j]
        if ($next.Type -eq 'List') {
            for ($k = $Open.Count - 1; $k -ge 0; $k--) { if ($Open[$k].NumId -and $Open[$k].NumId -eq $next.NumId) { return $Open[$k] } }
            return
        }
        $inside = $next.Type -in 'Table', 'ListText', 'Page' -or $null -ne $next.ListDepth -or ($next.Type -eq 'Paragraph' -and $next.HasImage)
        if (!$inside) { return }
    }
}

function ConvertTo-MarkdownDocument($Model,$Directory) {
    $lines = [Collections.Generic.List[string]]::new()
    if ($Model.Metadata.Count) {
        $lines.Add('---')
        foreach ($pair in $Model.Metadata.GetEnumerator()) {
            # Single-quoted YAML keeps values such as 000123 and 2.10 exactly as written.
            if ($pair.Value -is [array]) {
                # A list of entries, such as the revisions, each a set of single-line values.
                $lines.Add("$($pair.Key):")
                foreach ($entry in $pair.Value) {
                    $first = $true
                    foreach ($item in $entry.GetEnumerator()) {
                        $lead = if ($first) { '  - ' } else { '    ' }
                        $lines.Add("$lead$($item.Key): '$(([string]$item.Value).Replace("'", "''"))'")
                        $first = $false
                    }
                }
                continue
            }
            $lines.Add("$($pair.Key): '$($pair.Value.Replace("'", "''"))'")
        }
        $lines.Add('---')
    }
    # The list items still open, outermost first. Each knows its depth and the indent of its content, so
    # anything that belongs to it is indented to match. Numbers count on per list, from its start.
    $open = [Collections.Generic.List[object]]::new()
    $numbers = @{}
    $lastTopList = $null
    $previous = ''
    $inLandscape = $false
    $blocks = $Model.Blocks
    for ($i = 0; $i -lt $blocks.Count; $i++) {
        $block = $blocks[$i]
        $kind = $block.Type
        # A landscape section is fenced with md-word's markers. A page break has no element of its own and stays
        # in the section it is in. The markers end any list.
        $wantLandscape = if ($block.Source -and $Model.Landscape) { $Model.Landscape.Contains($block.Source) } else { $inLandscape }
        if ($wantLandscape -ne $inLandscape) {
            if ($lines.Count) { $lines.Add('') }
            $lines.Add($(if ($wantLandscape) { '<!-- landscape-begin -->' } else { '<!-- landscape-end -->' }))
            $inLandscape = $wantLandscape
            $open.Clear()
            $previous = 'Marker'
            if ($kind -eq 'Page') { continue }
        }
        # Which open item this block belongs to, if any, and the indent that gives it.
        $owner = $null
        if ($kind -eq 'List') {
            while ($open.Count -and $open[$open.Count - 1].Depth -ge $block.Depth) { $open.RemoveAt($open.Count - 1) }
        } elseif ($open.Count) {
            $depth = if ($kind -eq 'ListText') { $block.Depth } elseif ($null -ne $block.ListDepth) { $block.ListDepth } else { $null }
            if ($null -ne $depth) {
                while ($open.Count -gt 1 -and $open[$open.Count - 1].Depth -gt $depth) { $open.RemoveAt($open.Count - 1) }
                $owner = $open[$open.Count - 1]
            } elseif ($kind -eq 'Table' -or ($kind -eq 'Paragraph' -and $block.HasImage) -or $kind -eq 'Page') {
                $owner = Find-ListOwner $blocks $i $open
                if ($owner) { while ($open[$open.Count - 1] -ne $owner) { $open.RemoveAt($open.Count - 1) } }
            }
            if (!$owner) { $open.Clear() }
        }
        $indent = if ($kind -eq 'List') { if ($open.Count) { $open[$open.Count - 1].Content } else { '' } } elseif ($owner) { $owner.Content } else { '' }

        $together = ($kind -eq 'List' -and $previous -eq 'List') -or ($kind -eq 'Command' -and $previous -eq 'Command') -or ($kind -eq 'Check' -and $previous -eq 'Check')
        if ($lines.Count -and !$together) {
            $lines.Add('')
        }
        $out = [Collections.Generic.List[string]]::new()
        $value = Format-Runs $block.Runs $Model.Images $Directory
        switch ($kind) {
            Heading {
                # The appendix letter comes from numbering, so md-word can assign it again by order.
                $value = Join-BrokenLines $value $block.Source 'heading'
                if ($block.Appendix -and $value -notmatch '^Appendix(\s+[A-Z])?\s*:') { $value = "Appendix: $value" }
                $out.Add(('#' * $block.Level) + ' ' + $value)
            }
            Quote { $out.Add('> ' + (Format-HardBreaks $value '> ')) }
            Check {
                $box = if ($block.Checked) { '- [x] ' } else { '- [ ] ' }
                $out.Add($box + (Format-HardBreaks ($value -replace '^[\u2610\u2611\u2612]\s*', '') (' ' * $box.Length)))
            }
            Page { $out.Add('<!-- pagebreak -->') }
            Command {
                # md-word keeps everything after "> " exactly, so the command is not escaped.
                foreach ($line in ($block.Code -split "`n")) { $out.Add($(if ($line) { "> $line" } else { '>' })) }
            }
            Code {
                # The text exactly as stored, inside a fence longer than any run of backticks in it.
                $longest = (@([regex]::Matches($block.Code, '`+') | ForEach-Object Length) + 2 | Measure-Object -Maximum).Maximum
                $fence = '`' * ($longest + 1)
                $out.Add($fence)
                foreach ($line in ($block.Code.TrimEnd() -split "`n")) { $out.Add($line) }
                $out.Add($fence)
            }
            List {
                if ($block.Ordered) {
                    # md-word numbers adjacent ordered lists as one, so a second list cannot restart on its own.
                    if (!$open.Count -and $previous -eq 'List' -and $lastTopList -and $lastTopList.Ordered -and $block.NumId -and $lastTopList.NumId -ne $block.NumId) {
                        Write-Warning "$(Get-NodeLocation $block.Source): the numbered list starting '$($block.Text)' directly follows another one. md-word numbers them as one list; put a line of text between them if this one should start again at 1."
                    }
                    $key = if ($block.NumId) { "$($block.NumId)/$($block.Depth)" } else { "depth/$($block.Depth)/$i" }
                    if (!$numbers.ContainsKey($key)) { $numbers[$key] = $block.Start }
                    $marker = "$($numbers[$key]). "
                    $numbers[$key]++
                } else { $marker = '- ' }
                $out.Add($marker + (Format-HardBreaks $value (' ' * $marker.Length)))
                $item = @{ Depth = $block.Depth; Content = $indent + (' ' * $marker.Length); NumId = $block.NumId; Ordered = $block.Ordered }
                if (!$open.Count) { $lastTopList = $item }
                $open.Add($item)
            }
            Table {
                $width = ($block.Rows | ForEach-Object { $_.Cells.Count } | Measure-Object -Maximum).Maximum
                # md-word bolds every header cell itself, so header text that is bold throughout is written plain.
                $header = @($block.Rows[0].Cells | ForEach-Object { $_.Paragraphs.Runs } | Where-Object { $_ -and $_.PSObject.Properties['Bold'] -and ([string]$_.Text).Trim() })
                $plainHeader = $block.Rows.Count -gt 1 -and $header.Count -and !@($header | Where-Object { !$_.Bold }).Count
                # A column is aligned when every cell in it is aligned the same way, as md-word writes it.
                $aligns = for ($c=0; $c -lt $width; $c++) {
                    $seen = @($block.Rows | ForEach-Object { if ($c -lt $_.Cells.Count) { [string]$_.Cells[$c].Align } } | Select-Object -Unique)
                    if ($seen.Count -eq 1 -and $seen[0]) { $seen[0] } else { '' }
                }
                $first = $true
                foreach ($row in $block.Rows) {
                    $cells = for ($c=0; $c -lt $width; $c++) {
                        $cell = $row.Cells[$c]
                        $parts = foreach ($para in $cell.Paragraphs) {
                            $runs = if ($first -and $plainHeader) {
                                foreach ($run in $para.Runs) { if ($run.PSObject.Properties['Bold']) { $copy = $run.PSObject.Copy(); $copy.Bold = $false; $copy } else { $run } }
                            } else { $para.Runs }
                            $text = Format-Runs @($runs) $Model.Images $Directory
                            if ($text) { $text }
                        }
                        (Join-BrokenLines (@($parts) -join "`n") $cell.Source 'table cell').Replace('|','\|')
                    }
                    $out.Add('| ' + ($cells -join ' | ') + ' |')
                    if ($first) {
                        $out.Add('|' + (($aligns | ForEach-Object { switch ($_) { Left { ' :--- |' } Center { ' :---: |' } Right { ' ---: |' } default { ' --- |' } } }) -join ''))
                        $first = $false
                    }
                }
                if ($block.Caption) { $out.Add("Table: $(Format-Text $block.Caption)") }
            }
            default {
                $out.Add((Format-HardBreaks $value))
                if ($block.Caption) { $out.Add("Figure: $(Format-Text $block.Caption)") }
            }
        }
        # Every line of the block is indented to the item it belongs to, the lines after a break included.
        foreach ($text in $out) { foreach ($line in ($text -split "`n")) { $lines.Add($(if ($line) { $indent + $line } else { '' })) } }
        $previous=$kind
    }
    if ($inLandscape) { $lines.Add(''); $lines.Add('<!-- landscape-end -->') }
    ($lines -join "`n").TrimEnd() + "`n"
}

# Cuts a converted document into md-word's split form: one part for each top-level heading, in order. Returns the
# frontmatter lines and the parts, or $null when there is no top-level heading to split at. A heading inside a code
# fence or a landscape block does not start a part, because md-word does not let a landscape block cross files.
# Text before the first heading goes into the first section. Appendix headings lose their prefix, because their
# place in the appendices list makes them appendices.
function Split-MarkdownDocument([string] $Text) {
    $lines = $Text.TrimEnd() -split "`n"
    $front = @()
    $start = 0
    if ($lines[0] -ceq '---') {
        for ($k = 1; $k -lt $lines.Count; $k++) { if ($lines[$k] -ceq '---') { $front = @($lines[1..($k - 1)] | Where-Object { $_ -ne $null }); $start = $k + 1; break } }
        if ($k -eq 1) { $front = @() }
    }
    $parts = [Collections.Generic.List[object]]::new()
    $opening = [Collections.Generic.List[string]]::new()
    $current = $null
    $fence = $null
    $landscape = $false
    $inAppendices = $false
    for ($k = $start; $k -lt $lines.Count; $k++) {
        $line = $lines[$k]
        if ($fence) {
            if ($line -match '^\s*(`{3,}|~{3,})\s*$' -and $Matches[1][0] -eq $fence[0] -and $Matches[1].Length -ge $fence.Length) { $fence = $null }
        } elseif ($line -match '^\s*(`{3,}|~{3,})') {
            $fence = $Matches[1]
        } elseif ($line -match '^<!--\s*landscape-begin\s*-->$') {
            $landscape = $true
        } elseif ($line -match '^<!--\s*landscape-end\s*-->$') {
            $landscape = $false
        } elseif (!$landscape -and $line -match '^# (?<title>\S.*)$') {
            $heading = Split-HeadingNumber $Matches['title'] 1
            $inAppendices = $inAppendices -or $heading.Kind -eq 'appendix'
            if ($inAppendices -and $heading.Kind -eq 'appendix') { $line = "# $($heading.Rest)" }
            $name = ConvertTo-ReferenceName (Normalize-AnchorText (Expand-ReferenceMarkers $heading.Rest -Shown))
            $current = @{ Appendix = $inAppendices; Name = $name; Lines = [Collections.Generic.List[string]]::new() }
            if ($opening.Count -and !($opening -match '\S')) { $opening.Clear() }
            if ($opening.Count) {
                if ($inAppendices) { $parts.Add(@{ Appendix = $false; Name = 'opening'; Lines = $opening }) }
                else { $current.Lines.AddRange($opening) }
                $opening = [Collections.Generic.List[string]]::new()
            }
            $parts.Add($current)
        }
        if ($current) { $current.Lines.Add($line) } else { $opening.Add($line) }
    }
    if (!$parts.Count) { return $null }
    foreach ($group in $true, $false) {
        $members = @($parts | Where-Object { $_.Appendix -eq $group })
        $width = [Math]::Max(2, "$($members.Count)".Length)
        for ($n = 0; $n -lt $members.Count; $n++) {
            $name = $members[$n].Name
            if ($name.Length -gt 40) { $name = $name.Substring(0, 40).TrimEnd('-') }
            if (!$name) { $name = 'section' }
            $members[$n].File = $(if ($group) { 'appendix-' } else { '' }) + ($n + 1).ToString("D$width") + "-$name.md"
            $members[$n].Text = (($members[$n].Lines -join "`n").Trim("`n") + "`n")
        }
    }
    [pscustomobject] @{ Front = $front; Parts = $parts }
}

# The main file of a split document: the frontmatter and the lists of parts, and no text of its own.
function ConvertTo-SplitMain($Front, $Parts, [string] $Folder) {
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add('---')
    foreach ($line in $Front) { $lines.Add($line) }
    foreach ($group in @(@('sections', $false), @('appendices', $true))) {
        $members = @($Parts | Where-Object { $_.Appendix -eq $group[1] })
        if (!$members) { continue }
        $lines.Add("$($group[0]):")
        foreach ($part in $members) { $lines.Add("  - '$("$Folder/$($part.File)".Replace("'", "''"))'") }
    }
    $lines.Add('---')
    ($lines -join "`n") + "`n"
}

# Names the part that holds each comment's text in its anchor, as a path from the main file. A comment whose text
# no single part holds keeps the main file's name and is marked for manual repair.
function Set-CommentPart($Comments, $Parts, [string] $Folder) {
    $shown = @($Parts | ForEach-Object { Expand-ReferenceMarkers $_.Text -Shown })
    foreach ($comment in $Comments) {
        if (!$comment.anchor) { continue }
        $found = @(for ($n = 0; $n -lt $Parts.Count; $n++) {
            $match = Test-CommentAnchorInMarkdown $shown[$n] $comment.anchor.quote $comment.anchor.prefix $comment.anchor.suffix
            if ($match.Matches) { @{ Part = $Parts[$n]; Context = $match.ContextMatches } }
        })
        $chosen = @($found | Where-Object { $_.Context -eq 1 })
        if ($chosen.Count -ne 1) { $chosen = $found }
        if ($chosen.Count -eq 1) {
            $comment.anchor.file = "$Folder/$($chosen[0].Part.File)"
        } elseif (!$comment.Contains('unmappedReason')) {
            $comment.unmappedReason = 'The selected text could not be placed in one part of the split document; review the anchor manually.'
            Write-Warning "Word comment $($comment.id) could not be placed in one part of the split document; it was saved with context for manual repair."
        }
    }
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
$reviewDestination = if ($ReviewFile) { Resolve-LocalPath $ReviewFile } else { [IO.Path]::ChangeExtension($destination, '.review.yaml') }
if ([IO.Path]::GetFullPath($reviewDestination) -eq [IO.Path]::GetFullPath($source)) { throw 'The review sidecar cannot replace the source Word document.' }
if ([IO.Path]::GetExtension($reviewDestination) -notin '.yaml','.yml') { throw 'The review sidecar path must end in .yaml or .yml.' }
if ([IO.Path]::GetFullPath($reviewDestination) -eq [IO.Path]::GetFullPath($destination)) { throw 'The review sidecar must be a separate YAML file.' }
$directory = [IO.Path]::GetDirectoryName($destination)
$reviewDirectory = [IO.Path]::GetDirectoryName($reviewDestination)
if ($MediaDirectory) { $MediaDirectory = Resolve-LocalPath $MediaDirectory }
else { $MediaDirectory = [IO.Path]::Combine($directory, [IO.Path]::GetFileNameWithoutExtension($destination) + '_media') }
if ($PartsDirectory) { $PartsDirectory = Resolve-LocalPath $PartsDirectory }
else { $PartsDirectory = [IO.Path]::Combine($directory, [IO.Path]::GetFileNameWithoutExtension($destination) + '_parts') }
if ($PartsDirectory -and !$Split -and $PSBoundParameters.ContainsKey('PartsDirectory')) { throw '-PartsDirectory needs -Split.' }
$partsFolder = [IO.Path]::GetRelativePath($directory, $PartsDirectory).Replace('\','/')
if ($Split -and ($partsFolder -eq '.' -or $partsFolder.StartsWith('../') -or $partsFolder -eq '..' -or [IO.Path]::IsPathRooted($partsFolder))) {
    throw 'The parts folder must be inside the folder of the Markdown file.'
}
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
    $paragraphNumbers = [Collections.Generic.Dictionary[Xml.XmlNode,int]]::new()
    foreach ($paragraph in $doc.SelectNodes('/w:document/w:body//w:p', $ns)) { $paragraphNumbers[$paragraph] = $paragraphNumbers.Count + 1 }
    $index = New-WordDocumentIndex $zip
    $templatePatterns = if ($TemplateConfig) { Read-TemplatePatterns (Resolve-LocalPath $TemplateConfig) }
    $model = Read-WordDocument $doc
    # Parts of a split document sit in their own folder, so their picture links start from there.
    $marked = ConvertTo-MarkdownDocument $model $(if ($Split) { $PartsDirectory } else { $directory })
    $markdown = Expand-ReferenceMarkers $marked
    # Comments quote Word's text, so anchors are matched where each reference reads as Word showed it.
    $model.Comments = @(Read-WordComments $zip $doc (Expand-ReferenceMarkers $marked -Shown))
    $pieces = if ($Split) { Split-MarkdownDocument $marked }
    $partFiles = @{}
    if ($Split -and !$pieces) {
        Write-Warning 'The document has no top-level heading to split at, so it was saved as one file.'
        $markdown = Expand-ReferenceMarkers (ConvertTo-MarkdownDocument $model $directory)
    } elseif ($pieces) {
        Set-CommentPart $model.Comments $pieces.Parts $partsFolder
        $markdown = ConvertTo-SplitMain $pieces.Front $pieces.Parts $partsFolder
        foreach ($part in $pieces.Parts) { $partFiles[[IO.Path]::Combine($PartsDirectory, $part.File)] = Expand-ReferenceMarkers $part.Text }
    }
    $reviewYaml = ConvertTo-ReviewYaml $model.Comments
    foreach ($path in @($destination, $reviewDestination) + @($model.Images.Values) + @($partFiles.Keys)) {
        if ([IO.Directory]::Exists($path)) { throw "A directory exists at $path" }
        if (!$Force -and [IO.File]::Exists($path)) { throw "Already exists: $path. Use -Force to replace." }
    }
    [void][IO.Directory]::CreateDirectory($directory)
    [void][IO.Directory]::CreateDirectory($reviewDirectory)
    if ($model.Images.Count) { [void][IO.Directory]::CreateDirectory($MediaDirectory) }
    if ($partFiles.Count) { [void][IO.Directory]::CreateDirectory($PartsDirectory) }
    foreach ($part in $partFiles.GetEnumerator()) {
        $partTemp = [IO.Path]::Combine($PartsDirectory, [IO.Path]::GetRandomFileName())
        try {
            [IO.File]::WriteAllText($partTemp, $part.Value)
            [IO.File]::Move($partTemp, $part.Key, [bool]$Force)
        } finally { [IO.File]::Delete($partTemp) }
    }
    foreach ($image in $model.Images.GetEnumerator()) {
        [IO.Compression.ZipFileExtensions]::ExtractToFile($zip.GetEntry($image.Key),$image.Value,[bool]$Force)
    }
    $temp = [IO.Path]::Combine($directory,[IO.Path]::GetRandomFileName())
    $reviewTemp = [IO.Path]::Combine($reviewDirectory,[IO.Path]::GetRandomFileName())
    try {
        [IO.File]::WriteAllText($temp,$markdown)
        [IO.File]::WriteAllText($reviewTemp,$reviewYaml,[Text.UTF8Encoding]::new($false))
        [IO.File]::Move($temp,$destination,[bool]$Force)
        [IO.File]::Move($reviewTemp,$reviewDestination,[bool]$Force)
    } finally {
        [IO.File]::Delete($temp)
        [IO.File]::Delete($reviewTemp)
    }
    Get-Item -LiteralPath $destination
} finally { $zip.Dispose() }
