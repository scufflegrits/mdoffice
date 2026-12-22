#Requires -Version 7
<#
.SYNOPSIS
Prepares a template exactly as it was posted for download, so md-word can convert with it.

.DESCRIPTION
A posted template has no tags or bookmarks: values that change between documents are placeholder text,
and the body holds sample content and guidance. This script never changes the downloaded file. It writes,
into -OutputFolder:

- posted.docx: a byte-for-byte copy of the downloaded file. Its SHA-256 is recorded in template.json.
- template.docx: the prepared copy. Each placeholder on the cover and in the headers and footers is in a
  content control tagged with its field name, highlighted guidance there is removed, the contents and the
  two lists become bookmarked paragraphs, and the sample body and appendix are removed.
- template.json: the map the converter reads, as for a hand-prepared template, plus the posted layout:
  fields, chapter-numbered captions, appendix heading families, the sample table layout and the
  revision record table.
- extraction-report.json: what was found, and anything to check.

Field names come from the text beside each placeholder, such as 'Document number' for a number under that
heading. -Answers names a JSON file that renames fields, keeps a placeholder as fixed text, or chooses styles:

    { "fields": { "identifier": "document_number", "report": "report_number" },
      "styles": { "bullet": ["BulletDot", "BulletDash"] } }

A field renamed to null stays as fixed text.

.EXAMPLE
pwsh Initialize-PostedTemplate.ps1 -Template ./posted-sample/posted-template.docx -OutputFolder ../md-portal/templates/sample-report
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string] $Template,
    [Parameter(Mandatory)] [string] $OutputFolder,
    [string] $Answers,
    [switch] $Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$relNs = 'http://schemas.openxmlformats.org/package/2006/relationships'
$officeRelNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$utf8 = [Text.UTF8Encoding]::new($false)
$report = [ordered] @{ fields = [Collections.Generic.List[object]]::new(); removedGuidance = [Collections.Generic.List[string]]::new(); notes = [Collections.Generic.List[string]]::new() }

function Read-Part($Zip, [string] $Name) {
    $entry = $Zip.GetEntry($Name)
    if (-not $entry) { return $null }
    $reader = [IO.StreamReader]::new($entry.Open(), $utf8)
    try { $xml = [xml]::new(); $xml.PreserveWhitespace = $true; $xml.LoadXml($reader.ReadToEnd()); return ,$xml } finally { $reader.Dispose() }
}
function Write-Part($Zip, [string] $Name, [xml] $Part) {
    $entry = $Zip.GetEntry($Name)
    if ($entry) { $entry.Delete() }
    $stream = $Zip.CreateEntry($Name, [IO.Compression.CompressionLevel]::Optimal).Open()
    try { $writer = [IO.StreamWriter]::new($stream, $utf8); $writer.Write($Part.OuterXml); $writer.Flush() } finally { $stream.Dispose() }
}
function New-Ns([xml] $Part) {
    $ns = [Xml.XmlNamespaceManager]::new($Part.NameTable)
    $ns.AddNamespace('w', $wordNs)
    $ns.AddNamespace('r', $officeRelNs)
    $ns.AddNamespace('rel', $relNs)
    return ,$ns
}
function Get-Val($Node, [string] $XPath, $Ns, [string] $Attribute = 'val') {
    if (-not $Node) { return $null }
    $found = $Node.SelectSingleNode($XPath, $Ns)
    if ($found) { $found.GetAttribute($Attribute, $wordNs) }
}
function Get-Text($Node, $Ns) { (@($Node.SelectNodes('.//w:t', $Ns)) | ForEach-Object { $_.InnerText }) -join '' }
function ConvertTo-FieldName([string] $Label) {
    $name = ($Label.ToLowerInvariant() -replace '\([^)]*\)', '' -replace '[^a-z0-9]+', '_').Trim('_')
    if ($name.Length -gt 40) { $name = $name.Substring(0, 40).Trim('_') }
    $name
}

# --- Inputs ---------------------------------------------------------------------------------------
$templatePath = (Resolve-Path -LiteralPath $Template).ProviderPath
if ([IO.Path]::GetExtension($templatePath) -ine '.docx') { throw 'Provide the posted template as a .docx file.' }
$outDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFolder)
$outputs = 'template.docx', 'template.json', 'posted.docx', 'extraction-report.json' | ForEach-Object { Join-Path $outDir $_ }
foreach ($path in $outputs) {
    if ($path -ieq $templatePath) { throw 'The output folder must not hold the downloaded file under an output name. Choose another folder.' }
    if ((Test-Path -LiteralPath $path) -and -not $Force) { throw "Output exists. Use -Force to replace it: $path" }
}
$answerData = @{ fields = @{}; styles = @{} }
if ($Answers) {
    $parsed = Get-Content -Raw -LiteralPath $Answers | ConvertFrom-Json -AsHashtable
    foreach ($key in $parsed.Keys) {
        if ($key -notin 'fields', 'styles', 'requiredFields') { throw "Unknown answer '$key'. Use fields, styles or requiredFields." }
        $answerData[$key] = $parsed[$key]
    }
}
# Common words for the same value. Answers come first.
$aliases = @{ identifier = 'document_number'; document_no = 'document_number'; doc_number = 'document_number'; poc = 'point_of_contact' }

[void] [IO.Directory]::CreateDirectory($outDir)
$temp = Join-Path $outDir ('.prepare-' + [guid]::NewGuid().ToString('N') + '.tmp')
Copy-Item -LiteralPath $templatePath -Destination $temp
try {
    $zip = [IO.Compression.ZipFile]::Open($temp, [IO.Compression.ZipArchiveMode]::Update)
    try {
        $doc = Read-Part $zip 'word/document.xml'
        $ns = New-Ns $doc
        $styles = Read-Part $zip 'word/styles.xml'
        $styleNs = New-Ns $styles
        $numbering = Read-Part $zip 'word/numbering.xml'
        $numberingNs = if ($numbering) { New-Ns $numbering } else { $null }
        $docRels = Read-Part $zip 'word/_rels/document.xml.rels'
        $relsNs = New-Ns $docRels
        $body = $doc.SelectSingleNode('/w:document/w:body', $ns)

        $styleById = @{}
        $styleByName = @{}
        foreach ($style in $styles.SelectNodes('/w:styles/w:style', $styleNs)) {
            $id = $style.GetAttribute('styleId', $wordNs)
            $styleById[$id] = $style
            $name = Get-Val $style 'w:name' $styleNs
            if ($name) { $styleByName[$name] = $id }
        }
        function Get-StyleProperty([string] $Id, [string] $XPath, [string] $Attribute = 'val') {
            $seen = @{}
            while ($Id -and $styleById.ContainsKey($Id) -and -not $seen.ContainsKey($Id)) {
                $seen[$Id] = $true
                $value = Get-Val $styleById[$Id] $XPath $styleNs $Attribute
                if ($null -ne $value) { return $value }
                $Id = Get-Val $styleById[$Id] 'w:basedOn' $styleNs
            }
        }
        function Get-ParagraphStyle($Paragraph) { Get-Val $Paragraph 'w:pPr/w:pStyle' $ns }

        # --- Sections -----------------------------------------------------------------------------
        $breaks = @($body.SelectNodes('w:p[w:pPr/w:sectPr]', $ns))
        if ($breaks.Count -lt 2) { throw 'Expected a cover section and a section for the contents before the body. The template has fewer section breaks.' }
        $topLevel = @($body.ChildNodes | Where-Object { $_.NodeType -eq 'Element' -and $_.LocalName -ne 'sectPr' })
        $finalSection = $body.SelectSingleNode('w:sectPr', $ns)

        # The section that holds the contents field ends with the break before the body.
        $tocParagraphs = @($body.SelectNodes('w:p[w:r/w:instrText[starts-with(normalize-space(.), "TOC")]]', $ns))
        if ($tocParagraphs.Count -eq 0) { throw 'The template has no Table of Contents field.' }
        $indexEnd = $null
        foreach ($break in $breaks) {
            if ([array]::IndexOf($topLevel, $break) -gt [array]::IndexOf($topLevel, $tocParagraphs[-1])) { $indexEnd = $break; break }
        }
        if (-not $indexEnd) { throw 'The contents and lists need a section of their own, ending before the body.' }
        $indexPos = [array]::IndexOf($topLevel, $indexEnd)
        $bodyEnd = @($breaks | Where-Object { [array]::IndexOf($topLevel, $_) -gt $indexPos })
        $sample = @($topLevel | Select-Object -Skip ($indexPos + 1))

        # --- Captions, from the sample's SEQ fields -------------------------------------------------
        $captions = @{}
        # A paragraph as a list of fields and text, in order. Word writes a field either as runs (begin, instruction,
        # separate, result, end) or as one fldSimple element.
        function Get-Tokens($Paragraph) {
            $tokens = [Collections.Generic.List[object]]::new()
            $depth = 0; $instruction = ''
            foreach ($node in $Paragraph.ChildNodes) {
                if ($node.NodeType -ne 'Element') { continue }
                if ($node.LocalName -eq 'fldSimple') {
                    if ($depth -eq 0) { $tokens.Add(@{ Kind = 'field'; Instruction = $node.GetAttribute('instr', $wordNs).Trim() }) }
                    continue
                }
                if ($node.LocalName -ne 'r') { continue }
                $char = Get-Val $node 'w:fldChar' $ns 'fldCharType'
                if ($char -eq 'begin') { $depth++; if ($depth -eq 1) { $instruction = '' }; continue }
                if ($char -eq 'separate') { continue }
                if ($char -eq 'end') {
                    $depth--
                    if ($depth -eq 0) { $tokens.Add(@{ Kind = 'field'; Instruction = $instruction.Trim() }) }
                    continue
                }
                $instrNode = $node.SelectSingleNode('w:instrText', $ns)
                if ($instrNode) { if ($depth -eq 1) { $instruction += $instrNode.InnerText }; continue }
                if ($depth -gt 0) { continue }
                if ($node.SelectSingleNode('w:noBreakHyphen', $ns)) { $tokens.Add(@{ Kind = 'text'; Text = [string] [char] 0x2011 }) }
                $text = Get-Text $node $ns
                if ($text) { $tokens.Add(@{ Kind = 'text'; Text = $text }) }
            }
            , $tokens.ToArray()
        }
        foreach ($p in $sample | Where-Object { $_.LocalName -eq 'p' }) {
            $tokens = Get-Tokens $p
            $seq = @($tokens | Where-Object { $_.Kind -eq 'field' -and $_.Instruction -match '^SEQ\s+(?<label>[A-Za-z][A-Za-z0-9_]*)' })
            if ($seq.Count -eq 0) { continue }
            [void] ($seq[0].Instruction -match '^SEQ\s+(?<label>[A-Za-z][A-Za-z0-9_]*)')
            $label = $Matches['label']
            if ($captions.ContainsKey($label)) { continue }
            $previous = $p.PreviousSibling
            while ($previous -and $previous.NodeType -ne 'Element') { $previous = $previous.PreviousSibling }
            $next = $p.NextSibling
            while ($next -and $next.NodeType -ne 'Element') { $next = $next.NextSibling }
            # Between the chapter field and the SEQ field: the chapter separator. After the SEQ field: the title separator.
            $stage = 'before'; $chapterSeparator = ''; $afterSeq = ''; $hasChapter = $false
            foreach ($token in $tokens) {
                if ($token.Kind -eq 'field') {
                    if ($token.Instruction -match '^STYLEREF') { $stage = 'chapter'; $hasChapter = $true }
                    elseif ($token.Instruction -match '^SEQ') { $stage = 'after' }
                    continue
                }
                if ($stage -eq 'chapter') { $chapterSeparator += $token.Text }
                elseif ($stage -eq 'after') { $afterSeq += $token.Text }
            }
            $titleSeparator = if ($afterSeq -match '^([\s.:\-\u2013\u2014]*)') { $Matches[1] } else { ' ' }
            if (-not $titleSeparator) { $titleSeparator = ' ' }
            $instr = if ($hasChapter) { 'STYLEREF' } else { '' }
            $position = if ($next -and ($next.LocalName -eq 'tbl' -or ($next.LocalName -eq 'p' -and $next.SelectSingleNode('.//w:drawing | .//w:pict', $ns)))) { 'above' }
                elseif ($next -and $next.LocalName -eq 'p' -and $label -match 'Fig' -and -not $next.SelectSingleNode('.//w:t', $ns) -and $previous -and $previous.LocalName -ne 'p') { 'above' }
                else { 'below' }
            if ($previous -and $previous.LocalName -eq 'tbl') { $position = 'below' }
            if ($next -and $next.LocalName -eq 'tbl') { $position = 'above' }
            $captions[$label] = [ordered] @{
                Label = $label; Style = Get-ParagraphStyle $p; Position = $position
                Chapter = $hasChapter; ChapterSeparator = $chapterSeparator; TitleSeparator = $titleSeparator
                Previous = $previous; Next = $next
            }
        }
        $tableLabel = @($captions.Keys | Where-Object { $_ -match '^Tab' }) | Select-Object -First 1
        $figureLabel = @($captions.Keys | Where-Object { $_ -match '^Fig' }) | Select-Object -First 1
        if (-not $tableLabel -or -not $figureLabel) { throw 'The sample body needs one table caption and one figure caption with SEQ fields, to show how captions are numbered.' }
        $tableCaption = $captions[$tableLabel]; $figureCaption = $captions[$figureLabel]

        # --- Indexes --------------------------------------------------------------------------------
        $indexes = [ordered] @{}
        foreach ($p in $tocParagraphs) {
            # The field's own instruction ends at its separator. Entries after it hold fields of their own.
            $instr = ''
            foreach ($run in $p.SelectNodes('w:r', $ns)) {
                if ((Get-Val $run 'w:fldChar' $ns 'fldCharType') -eq 'separate') { break }
                $node = $run.SelectSingleNode('w:instrText', $ns)
                if ($node) { $instr += $node.InnerText }
            }
            $instr = $instr.Trim()
            $kind = if ($instr -match "\\c\s+""?$tableLabel""?" -or $instr -match [regex]::Escape($styleById[$tableCaption.Style].SelectSingleNode('w:name', $styleNs).GetAttribute('val', $wordNs))) { 'tables' }
                elseif ($instr -match "\\c\s+""?$figureLabel""?" -or $instr -match [regex]::Escape($styleById[$figureCaption.Style].SelectSingleNode('w:name', $styleNs).GetAttribute('val', $wordNs))) { 'figures' }
                else { 'contents' }
            if ($indexes.Contains($kind)) { throw "The template has two fields for the $kind." }
            # The field runs from this paragraph to the one with its matching end.
            $last = $p; $depth = 0; $done = $false
            $cursor = $p
            while ($cursor -and -not $done) {
                foreach ($char in $cursor.SelectNodes('.//w:fldChar', $ns)) {
                    $type = $char.GetAttribute('fldCharType', $wordNs)
                    if ($type -eq 'begin') { $depth++ } elseif ($type -eq 'end') { $depth--; if ($depth -eq 0) { $done = $true; break } }
                }
                $last = $cursor
                if (-not $done) { do { $cursor = $cursor.NextSibling } while ($cursor -and $cursor.NodeType -ne 'Element') }
            }
            $bookmark = @{ contents = 'ContentsStart'; tables = 'TablesStart'; figures = 'FiguresStart' }[$kind]
            $marker = $doc.CreateElement('w', 'p', $wordNs)
            $marker.InnerXml = "<w:pPr xmlns:w=""$wordNs""><w:pStyle w:val=""$(Get-ParagraphStyle $p)""/></w:pPr><w:bookmarkStart xmlns:w=""$wordNs"" w:id=""9011$($indexes.Count)"" w:name=""$bookmark""/><w:bookmarkEnd xmlns:w=""$wordNs"" w:id=""9011$($indexes.Count)""/>"
            [void] $body.InsertBefore($marker, $p)
            $cursor = $p
            while ($true) {
                $following = $cursor.NextSibling
                [void] $body.RemoveChild($cursor)
                if ($cursor -eq $last) { break }
                $cursor = $following
            }
            $indexes[$kind] = @{ Instruction = $instr; Bookmark = $bookmark }
        }
        foreach ($kind in 'contents', 'tables', 'figures') { if (-not $indexes.Contains($kind)) { throw "The template has no field for its $kind." } }

        # --- Styles from the sample body ------------------------------------------------------------
        $used = @{}
        foreach ($p in $sample | ForEach-Object { if ($_.LocalName -eq 'p') { $_ } }) {
            $id = Get-ParagraphStyle $p
            if ($id) { $used[$id] = 1 + [int] $used[$id] }
        }
        $headings = [Collections.Generic.List[string]]::new()
        for ($level = 1; $level -le 7; $level++) {
            $id = $styleByName["heading $level"]
            if (-not $id) { break }
            $headings.Add($id)
        }
        if ($headings.Count -eq 0) { throw 'The template has no Heading 1 style.' }
        $tocEntries = [Collections.Generic.List[string]]::new()
        for ($level = 1; $level -le $headings.Count; $level++) {
            $id = $styleByName["toc $level"]
            if (-not $id) { break }
            $tocEntries.Add($id)
        }
        $tocDepth = if ($indexes.contents.Instruction -match '\\o\s+"1-(\d)"') { [int] $Matches[1] } else { 3 }
        $tocDepth = [Math]::Min($tocDepth, [Math]::Min($headings.Count, $tocEntries.Count))
        $bodyStyle = if ($styleByName.ContainsKey('Body Text') -and $used.ContainsKey($styleByName['Body Text'])) { $styleByName['Body Text'] } else {
            ($used.GetEnumerator() | Where-Object { $_.Key -notin $headings } | Sort-Object Value -Descending | Select-Object -First 1).Key }
        $exhibitEntries = $styleByName['table of figures']
        if (-not $exhibitEntries) { throw "The template has no 'table of figures' style for the lists of tables and figures." }

        # A list style is one whose numbering is a single level, linked to the style itself.
        function Get-ListKind([string] $Id) {
            $numId = Get-StyleProperty $Id 'w:pPr/w:numPr/w:numId'
            if (-not $numId -or $numId -eq '0' -or -not $numbering) { return $null }
            $abstractId = $numbering.SelectSingleNode("/w:numbering/w:num[@w:numId='$numId']/w:abstractNumId", $numberingNs)
            if (-not $abstractId) { return $null }
            $abstract = $numbering.SelectSingleNode("/w:numbering/w:abstractNum[@w:abstractNumId='$($abstractId.GetAttribute('val', $wordNs))']", $numberingNs)
            $level = Get-StyleProperty $Id 'w:pPr/w:numPr/w:ilvl'
            $lvl = $abstract.SelectSingleNode("w:lvl[@w:ilvl='$(if ($level) { $level } else { 0 })']", $numberingNs)
            if (-not $lvl) { return $null }
            $format = Get-Val $lvl 'w:numFmt' $numberingNs
            $indent = [int] (Get-Val $lvl 'w:pPr/w:ind' $numberingNs 'left')
            $styleIndent = Get-StyleProperty $Id 'w:pPr/w:ind' 'left'
            if ($styleIndent) { $indent = [int] $styleIndent }
            @{ Format = $format; Indent = $indent; Text = Get-Val $lvl 'w:lvlText' $numberingNs }
        }
        $bulletCandidates = @(); $stepCandidates = @()
        foreach ($id in $styleById.Keys) {
            if ($styleById[$id].GetAttribute('type', $wordNs) -ne 'paragraph' -or $id -in $headings) { continue }
            $kind = Get-ListKind $id
            if (-not $kind) { continue }
            # Lists inside table cells and appendix headings are not body lists.
            $name = Get-Val $styleById[$id] 'w:name' $styleNs
            if ($name -match '(?i)table|appendix|heading|toc') { continue }
            if ($kind.Format -eq 'bullet') { $bulletCandidates += @{ Id = $id; Indent = $kind.Indent; Used = $used.ContainsKey($id) } }
            elseif ($kind.Format -eq 'decimal' -and $kind.Text -match '^%1[.)]$') { $stepCandidates += @{ Id = $id; Indent = $kind.Indent; Used = $used.ContainsKey($id) } }
        }
        # One style per indent, preferring the ones the sample uses, then the lower ID for a stable choice.
        function Select-ListStyles($Candidates, [int] $Max) {
            $chosen = [Collections.Generic.List[string]]::new()
            # Names such as Bullet1, Bullet2 give the level. Otherwise the indent does.
            $byName = @($Candidates | Where-Object { $_.Id -match '^\D*\d\D*$' }).Count -eq @($Candidates).Count
            $key = if ($byName) { { [int] ($_.Id -replace '\D', '') } } else { { $_.Indent } }
            foreach ($group in ($Candidates | Group-Object $key | Sort-Object { [int] $_.Name })) {
                $pick = $group.Group | Sort-Object @{ Expression = { -not $_.Used } }, @{ Expression = { $_.Id } } | Select-Object -First 1
                $chosen.Add($pick.Id)
                if ($chosen.Count -eq $Max) { break }
            }
            $chosen.ToArray()
        }
        $bullets = @(Select-ListStyles $bulletCandidates 3)
        $steps = @(Select-ListStyles ($stepCandidates | Where-Object { $_.Used }) 1)
        if ($steps.Count -eq 0) { $steps = @(Select-ListStyles $stepCandidates 1) }
        if (@($bulletCandidates).Count -gt $bullets.Count) { $report.notes.Add("Bullet styles chosen by indent: $($bullets -join ', '). Others: $((@($bulletCandidates.Id) | Where-Object { $_ -notin $bullets } | Sort-Object) -join ', '). Choose with styles.bullet in -Answers.") }
        if (@($stepCandidates).Count -gt $steps.Count) { $report.notes.Add("Step style chosen: $($steps -join ', '). Others: $((@($stepCandidates.Id) | Where-Object { $_ -notin $steps } | Sort-Object) -join ', '). Choose with styles.steps in -Answers.") }

        # The picture paragraph is the one beside the figure caption.
        $imageNode = if ($figureCaption.Position -eq 'below') { $figureCaption.Previous } else { $figureCaption.Next }
        $imageStyle = if ($imageNode -and $imageNode.LocalName -eq 'p') { Get-ParagraphStyle $imageNode }
        if (-not $imageStyle) { $imageStyle = $bodyStyle }

        # --- Tables: the sample table beside the table caption ----------------------------------------
        $sampleTable = if ($tableCaption.Position -eq 'above') { $tableCaption.Next } else { $tableCaption.Previous }
        if (-not $sampleTable -or $sampleTable.LocalName -ne 'tbl') { throw 'The table caption in the sample body must sit directly beside its table.' }
        $rows = @($sampleTable.SelectNodes('w:tr', $ns))
        $headerCell = Get-ParagraphStyle ($rows[0].SelectSingleNode('w:tc/w:p', $ns))
        $cellStyle = if ($rows.Count -gt 1) { Get-ParagraphStyle ($rows[1].SelectSingleNode('w:tc[last()]/w:p', $ns)) } else { $headerCell }
        $tableProperties = $sampleTable.SelectSingleNode('w:tblPr', $ns).CloneNode($true)
        foreach ($drop in @($tableProperties.SelectNodes('w:tblStyle | w:tblW | w:tblLayout | w:tblInd', $ns))) { [void] $tableProperties.RemoveChild($drop) }
        $repeatHeader = [bool] $rows[0].SelectSingleNode('w:trPr/w:tblHeader', $ns)
        $tableStyle = Get-Val $sampleTable 'w:tblPr/w:tblStyle' $ns

        # --- Appendices -----------------------------------------------------------------------------
        $families = [ordered] @{}
        $familyAbstract = @{}
        if ($numbering) {
            foreach ($abstract in $numbering.SelectNodes('/w:numbering/w:abstractNum', $numberingNs)) {
                $lvl0 = $abstract.SelectSingleNode("w:lvl[@w:ilvl='0']", $numberingNs)
                $text = Get-Val $lvl0 'w:lvlText' $numberingNs
                if ($text -cnotmatch '^(?<letter>[A-Z])%1\.?$') { continue }
                $letter = $Matches['letter']
                $levelStyles = [Collections.Generic.List[string]]::new()
                for ($l = 0; $l -lt 9; $l++) {
                    $styleId = Get-Val $abstract "w:lvl[@w:ilvl='$l']/w:pStyle" $numberingNs
                    if (-not $styleId -or -not $styleById.ContainsKey($styleId)) { break }
                    $levelStyles.Add($styleId)
                }
                if ($levelStyles.Count -eq 0) { continue }
                # Two lists can claim a letter. The one the sample appendix uses wins, then the deeper one.
                if ($families.Contains($letter)) {
                    $current = $families[$letter]
                    $currentUsed = $used.ContainsKey($current[0]); $newUsed = $used.ContainsKey($levelStyles[0])
                    if ($currentUsed -or (-not $newUsed -and $current.Count -ge $levelStyles.Count)) { continue }
                }
                $families[$letter] = $levelStyles.ToArray()
            }
        }
        $appendixConfig = $null
        if ($families.Count -gt 0) {
            $sorted = [ordered] @{}
            foreach ($letter in @($families.Keys | Sort-Object)) { $sorted[$letter] = $families[$letter] }
            $families = $sorted
            # The title paragraph is the unnumbered one just before the sample appendix's first chapter.
            $titleStyle = $null; $titleFormat = 'Appendix {letter} {dash} {title}'
            foreach ($p in $sample | Where-Object { $_.LocalName -eq 'p' }) {
                $text = Get-Text $p $ns
                if ($text -match '^(?<word>Appendix)\s+(?<letter>[A-Z])(?<sep>\s*[\u2013\u2014:\-]\s*)(?<title>\S.*)$') {
                    $titleStyle = Get-ParagraphStyle $p
                    $titleFormat = $Matches['word'] + ' {letter}' + $Matches['sep'] + '{title}'
                    break
                }
            }
            if (-not $titleStyle) { $report.notes.Add('No appendix title paragraph was found in the sample, such as "Appendix A - Title". Appendix titles use the first chapter style.') }
            # Each appendix heading style needs the outline level of its level, so the contents and the navigation
            # pane place it. A title style at outline level 1 puts the appendix titles in the contents too, with
            # each heading one level below; a title style with no outline level leaves them out. The converter
            # does not change the template's styles, so this is for the template's owners.
            function Format-OutlineLevel($Outline) { if ($null -eq $Outline -or [int] $Outline -ge 9) { 'none' } else { "$([int] $Outline + 1)" } }
            $wrongLevels = [Collections.Generic.List[string]]::new()
            $below = 0
            if ($titleStyle) {
                $titleOutline = Get-StyleProperty $titleStyle 'w:pPr/w:outlineLvl'
                if ("$titleOutline" -eq '0') { $below = 1 }
                elseif ((Format-OutlineLevel $titleOutline) -ne 'none') {
                    $wrongLevels.Add("$(Get-Val $styleById[$titleStyle] 'w:name' $styleNs) ($(Format-OutlineLevel $titleOutline), should be 1 or none)")
                }
            }
            $expectedLevel = @{}
            foreach ($letter in $families.Keys) {
                for ($i = 0; $i -lt $families[$letter].Count; $i++) {
                    $id = $families[$letter][$i]
                    $expectedLevel[$id] = $i + 1 + $below
                    $outline = Get-StyleProperty $id 'w:pPr/w:outlineLvl'
                    if ("$outline" -ne "$($i + $below)") {
                        $wrongLevels.Add("$(Get-Val $styleById[$id] 'w:name' $styleNs) ($(Format-OutlineLevel $outline), should be $($i + 1 + $below))")
                    }
                }
            }
            if ($wrongLevels.Count) {
                $report.appendixOutlineLevels = $wrongLevels.ToArray()
                $report.notes.Add("$($wrongLevels.Count) appendix heading styles do not have the outline level of their level, so the contents and the navigation pane put those headings at the wrong level or leave them out: $($wrongLevels -join ', '). Ask the template owners to set each style's outline level (Modify Style, Format, Paragraph, Outline level).")
            }
            # The contents field's style list (\t "Style,level,...") places the styles it names whatever their
            # outline level, so an appendix style listed at another level than its own is misplaced.
            $listedWrong = [Collections.Generic.List[string]]::new()
            if ($indexes.contents.Instruction -match '\\t\s+"([^"]*)"') {
                $pairs = $Matches[1] -split ','
                for ($k = 0; $k + 1 -lt $pairs.Count; $k += 2) {
                    $id = $styleByName[$pairs[$k].Trim()]
                    if ($id -and $expectedLevel.ContainsKey($id) -and "$($pairs[$k + 1].Trim())" -ne "$($expectedLevel[$id])") {
                        $listedWrong.Add("$($pairs[$k].Trim()) (listed at $($pairs[$k + 1].Trim()), outline level $($expectedLevel[$id]))")
                    }
                }
            }
            if ($listedWrong.Count) {
                $report.contentsStyleLevels = $listedWrong.ToArray()
                $report.notes.Add("$($listedWrong.Count) styles are listed in the contents field at another level than their outline level, so the contents put those headings at the wrong level: $($listedWrong -join ', '). Ask the template owners to remove them from the field's style list (\t).")
            }
            # The appendix section's settings, and the letter typed before the page number in its footer.
            $appendixSection = if ($bodyEnd.Count -gt 0) { $finalSection } else { $null }
            $letterTagged = $false
            if ($appendixSection) {
                foreach ($reference in $appendixSection.SelectNodes('w:footerReference', $ns)) {
                    $target = $docRels.SelectSingleNode("/rel:Relationships/rel:Relationship[@Id='$($reference.GetAttribute('id', $officeRelNs))']", $relsNs).GetAttribute('Target')
                    $footer = Read-Part $zip "word/$target"
                    $footerNs = New-Ns $footer
                    foreach ($instr in $footer.SelectNodes('//w:instrText[normalize-space(.)="PAGE" or starts-with(normalize-space(.), "PAGE ")]', $footerNs)) {
                        # Walk back from the field's begin to the text just before it.
                        $run = $instr.ParentNode
                        $begin = $run.PreviousSibling
                        while ($begin -and -not ($begin.LocalName -eq 'r' -and $begin.SelectSingleNode('w:fldChar[@w:fldCharType="begin"]', $footerNs))) { $begin = $begin.PreviousSibling }
                        $before = if ($begin) { $begin.PreviousSibling } else { $null }
                        while ($before -and -not ($before.LocalName -eq 'r' -and $before.SelectSingleNode('w:t', $footerNs))) { $before = $before.PreviousSibling }
                        if (-not $before) { continue }
                        $t = $before.SelectSingleNode('w:t', $footerNs)
                        if ($t.InnerText -cnotmatch '(?<lead>.*?)(?<letter>[A-Z])$') { continue }
                        $lead = $Matches['lead']
                        $t.InnerText = $lead
                        [void] $t.SetAttribute('xml:space', 'preserve')
                        $sdt = $footer.CreateElement('w', 'sdt', $wordNs)
                        $rPr = $before.SelectSingleNode('w:rPr', $footerNs)
                        $rPrXml = if ($rPr) { $rPr.OuterXml } else { '' }
                        $sdt.InnerXml = "<w:sdtPr xmlns:w=""$wordNs""><w:alias w:val=""Appendix letter""/><w:tag w:val=""mdword:appendix-letter""/><w:text/></w:sdtPr><w:sdtContent xmlns:w=""$wordNs""><w:r>$rPrXml<w:t>A</w:t></w:r></w:sdtContent>"
                        [void] $before.ParentNode.InsertAfter($sdt, $before)
                        $letterTagged = $true
                    }
                    Write-Part $zip "word/$target" $footer
                }
            }
            if ($appendixSection -and -not $letterTagged) { $report.notes.Add('The appendix footer has no letter before its page number. Appendix pages will show the page number alone.') }
            $appendixConfig = [ordered] @{
                titleStyle = $titleStyle
                titleFormat = $titleFormat
                families = $families
                section = if ($appendixSection) { $appendixSection.OuterXml } else { $null }
                letterTag = if ($letterTagged) { 'mdword:appendix-letter' } else { $null }
            }
        }

        # --- Revision record table --------------------------------------------------------------------
        $revisionRecord = $null
        $headingStyles = @($headings) + @($families.Values | ForEach-Object { $_ })
        $lastHeading = $null
        foreach ($node in $sample) {
            if ($node.LocalName -eq 'p' -and (Get-ParagraphStyle $node) -in $headingStyles) { $lastHeading = Get-Text $node $ns; continue }
            if ($node.LocalName -ne 'tbl') { continue }
            $headerTexts = @($node.SelectNodes('w:tr[1]/w:tc', $ns) | ForEach-Object { (Get-Text $_ $ns).Trim() })
            if (-not ($headerTexts -match '(?i)^rev') -or -not ($headerTexts -match '(?i)date')) { continue }
            $columns = foreach ($text in $headerTexts) {
                switch -regex ($text) {
                    '(?i)authori[sz]' { 'authorization'; break }
                    '(?i)date' { 'date'; break }
                    '(?i)^rev' { 'revision'; break }
                    '(?i)affect|pages' { 'affected'; break }
                    '(?i)author|by$' { 'author'; break }
                    '(?i)change|description' { 'change'; break }
                    default { ConvertTo-FieldName $text }
                }
            }
            $copy = $node.CloneNode($true)
            # Keep the header row and one row to copy for each revision.
            $copyRows = @($copy.SelectNodes('w:tr', $ns))
            for ($i = 2; $i -lt $copyRows.Count; $i++) { [void] $copy.RemoveChild($copyRows[$i]) }
            if ($copyRows.Count -lt 2) { throw 'The revision record table needs a row under its header to copy for each revision.' }
            foreach ($t in $copyRows[1].SelectNodes('.//w:t', $ns)) { $t.InnerText = '' }
            $revisionRecord = [ordered] @{ heading = $lastHeading; columns = @($columns); table = $copy.OuterXml }
            break
        }
        if (-not $revisionRecord) { $report.notes.Add('No revision record table was found in the sample body: a table whose header has a revision column and a date column.') }

        # --- Tables the sample leaves uncaptioned, such as the abbreviations, and the headings they are under ---
        $uncaptioned = [Collections.Generic.List[object]]::new()
        $lastHeading = $null
        foreach ($node in $sample) {
            if ($node.LocalName -eq 'p' -and (Get-ParagraphStyle $node) -in $headingStyles) { $lastHeading = Get-Text $node $ns; continue }
            if ($node.LocalName -ne 'tbl' -or -not $lastHeading) { continue }
            $neighbour = if ($tableCaption.Position -eq 'above') { $node.PreviousSibling } else { $node.NextSibling }
            if ($neighbour -and $neighbour.LocalName -eq 'p' -and (Get-ParagraphStyle $neighbour) -eq $tableCaption.Style) { continue }
            $headerTexts = @($node.SelectNodes('w:tr[1]/w:tc', $ns) | ForEach-Object { (Get-Text $_ $ns).Trim() })
            if (($headerTexts -match '(?i)^rev') -and ($headerTexts -match '(?i)date')) { continue }
            if (@($uncaptioned | Where-Object { $_.heading -eq $lastHeading }).Count) { continue }
            $tableRows = @($node.SelectNodes('w:tr', $ns))
            $plainHeader = Get-ParagraphStyle ($tableRows[0].SelectSingleNode('w:tc/w:p', $ns))
            $plainCell = if ($tableRows.Count -gt 1) { Get-ParagraphStyle ($tableRows[1].SelectSingleNode('w:tc[last()]/w:p', $ns)) } else { $plainHeader }
            $uncaptioned.Add([ordered] @{ heading = $lastHeading; headerCell = $plainHeader; cell = $plainCell })
        }

        # --- Remove the sample body and appendix, and mark where the body goes ------------------------
        $bodySection = if ($bodyEnd.Count -gt 0) { $bodyEnd[0].SelectSingleNode('w:pPr/w:sectPr', $ns).CloneNode($true) } else { $finalSection.CloneNode($true) }
        foreach ($node in $sample) { [void] $body.RemoveChild($node) }
        $marker = $doc.CreateElement('w', 'p', $wordNs)
        $marker.InnerXml = "<w:pPr xmlns:w=""$wordNs""><w:pStyle w:val=""$bodyStyle""/></w:pPr><w:bookmarkStart xmlns:w=""$wordNs"" w:id=""90010"" w:name=""BodyStart""/><w:bookmarkEnd xmlns:w=""$wordNs"" w:id=""90010""/>"
        [void] $body.InsertBefore($marker, $finalSection)
        [void] $body.ReplaceChild($doc.ImportNode($bodySection, $true), $finalSection)

        # --- Placeholders on the cover and in the headers and footers --------------------------------
        $placeholderPattern = [regex]::new(
            '(?<date>MM/DD/Y{2,4})' +
            '|(?<=\bRev(?:ision)?\.?\s+)(?<revision>#{2,}|0{3})' +
            '|\[(?<bracket>[^\[\]\r\n]{1,40})\]' +
            '|(?<unknown>\?{3,})' +
            '|(?<person>First\s+Last(?:,\s*X{3}-X{3}-X{4})?)' +
            '|(?<year>\bYYYY\b)' +
            '|(?<code>\b[A-Z0-9][A-Z0-9-]*(?:#{2,}|X{3,})[A-Z0-9#X-]*|(?<![\w#])#{2,}[A-Z0-9#X-]*)')
        $fieldOrder = [Collections.Generic.List[string]]::new()
        $placeholdersSeen = @{}
        function Get-Label($Paragraph, [string] $Before) {
            $label = ($Before -replace '[\s:]+$', '').Trim()
            # Only the last few words before the placeholder name it, as in 'Point of contact: First Last'.
            $words = @($label -split '\s+' | Where-Object { $_ })
            if ($words.Count -gt 4) { $label = ($words | Select-Object -Last 4) -join ' ' }
            if ($label) { return $label }
            # In a table, the cell above names the value under it.
            $cell = $Paragraph.ParentNode
            if ($cell.LocalName -ne 'tc') { return '' }
            $row = $cell.ParentNode
            $index = @($row.SelectNodes('w:tc', $ns)).IndexOf($cell)
            $above = $row.PreviousSibling
            while ($above -and $above.LocalName -ne 'tr') { $above = $above.PreviousSibling }
            if (-not $above) { return '' }
            $aboveCells = @($above.SelectNodes('w:tc', $ns))
            if ($index -ge $aboveCells.Count) { return '' }
            ((Get-Text $aboveCells[$index] $ns) -replace '[\s:]+$', '').Trim()
        }
        function Resolve-FieldName([Text.RegularExpressions.Match] $Match, [string] $Label) {
            if ($Match.Groups['date'].Success) { return 'release_date' }
            if ($Match.Groups['revision'].Success) { return 'revision' }
            if ($Match.Groups['year'].Success) { return 'copyright_year' }
            $name = if ($Match.Groups['bracket'].Success) { ConvertTo-FieldName $Match.Groups['bracket'].Value } else { ConvertTo-FieldName $Label }
            if (-not $name) { $name = 'value' }
            $name
        }
        function Set-Placeholders([xml] $Part, $PartNs, [string] $PartName, $Paragraphs) {
            foreach ($p in @($Paragraphs)) {
                # Highlighted text is guidance for the writer. A paragraph of nothing else goes; otherwise only the guidance.
                $highlighted = @($p.SelectNodes('w:r[w:rPr/w:highlight and w:t]', $PartNs))
                $textRuns = @($p.SelectNodes('w:r[w:t]', $PartNs))
                if ($highlighted.Count -gt 0) {
                    $report.removedGuidance.Add("${PartName}: " + (($highlighted | ForEach-Object { $_.SelectSingleNode('w:t', $PartNs).InnerText }) -join ''))
                    if ($highlighted.Count -eq $textRuns.Count -and $p.ParentNode.LocalName -ne 'tc') { [void] $p.ParentNode.RemoveChild($p); continue }
                    foreach ($run in $highlighted) { [void] $p.RemoveChild($run) }
                }
                # The paragraph's direct runs, as one string. Anything that is not plain text blocks a match.
                $runs = @($p.SelectNodes('w:r', $PartNs))
                $text = [Text.StringBuilder]::new(); $owners = [Collections.Generic.List[object]]::new(); $shown = [Collections.Generic.List[string]]::new()
                foreach ($run in $runs) {
                    $children = @($run.ChildNodes | Where-Object { $_.NodeType -eq 'Element' -and $_.LocalName -ne 'rPr' })
                    if ($children.Count -eq 1 -and $children[0].LocalName -eq 't') {
                        $value = $children[0].InnerText
                        [void] $text.Append($value)
                        for ($i = 0; $i -lt $value.Length; $i++) { $owners.Add(@($run, $i)); $shown.Add([string] $value[$i]) }
                    } else {
                        # What a reader sees there, for labels: its text, with a tab as a break between labels.
                        $seen = ''
                        foreach ($child in $children) { if ($child.LocalName -eq 't') { $seen += $child.InnerText } elseif ($child.LocalName -in 'tab', 'br', 'ptab') { $seen += "`t" } }
                        [void] $text.Append([char] 0xFFFF); $owners.Add(@($null, 0)); $shown.Add($seen)
                    }
                }
                $all = $text.ToString()
                $found = @($placeholderPattern.Matches($all) | Where-Object { $_.Value -notmatch '\uFFFF' })
                [array]::Reverse($found)
                foreach ($match in $found) {
                    $label = Get-Label $p ((($shown | Select-Object -First $match.Index) -join '') -replace '(?s).*\t', '')
                    $name = Resolve-FieldName $match $label
                    if ($answerData.fields.ContainsKey($name)) { $name = $answerData.fields[$name] }
                    elseif ($aliases.ContainsKey($name)) { $name = $aliases[$name] }
                    $report.fields.Add([ordered] @{ part = $PartName; placeholder = $match.Value; label = $label; field = $name })
                    if (-not $name) { continue }
                    if (-not $placeholdersSeen.ContainsKey($name)) { $placeholdersSeen[$name] = $true; $fieldOrder.Add($name) }
                    # Split the runs at the placeholder's edges, then wrap the runs inside it in a tagged control.
                    $startRun, $startOffset = $owners[$match.Index]
                    $endRun, $endOffset = $owners[$match.Index + $match.Length - 1]
                    $endOffset++
                    function Split-Run($Run, [int] $Offset) {
                        $t = $Run.SelectSingleNode('w:t', $PartNs)
                        $value = $t.InnerText
                        if ($Offset -le 0 -or $Offset -ge $value.Length) { return $Run }
                        $copy = $Run.CloneNode($true)
                        $t.InnerText = $value.Substring(0, $Offset); [void] $t.SetAttribute('xml:space', 'preserve')
                        $copyT = $copy.SelectSingleNode('w:t', $PartNs)
                        $copyT.InnerText = $value.Substring($Offset); [void] $copyT.SetAttribute('xml:space', 'preserve')
                        [void] $Run.ParentNode.InsertAfter($copy, $Run)
                        return $copy
                    }
                    if ($startRun -eq $endRun) {
                        $tail = Split-Run $endRun $endOffset
                        $first = Split-Run $startRun $startOffset
                        $last = $first
                    } else {
                        [void] (Split-Run $endRun $endOffset)
                        $last = $endRun
                        $first = Split-Run $startRun $startOffset
                    }
                    $sdt = $Part.CreateElement('w', 'sdt', $wordNs)
                    $sdt.InnerXml = "<w:sdtPr xmlns:w=""$wordNs""><w:alias w:val=""$name""/><w:tag w:val=""mdword:$name""/><w:text/></w:sdtPr><w:sdtContent xmlns:w=""$wordNs""/>"
                    [void] $p.InsertBefore($sdt, $first)
                    $content = $sdt.SelectSingleNode('w:sdtContent', $PartNs)
                    $cursor = $first
                    while ($true) {
                        $next = $cursor.NextSibling
                        [void] $content.AppendChild($cursor)
                        if ($cursor -eq $last) { break }
                        $cursor = $next
                    }
                }
            }
        }
        $coverEnd = [array]::IndexOf($topLevel, $breaks[0])
        $coverParagraphs = foreach ($node in $topLevel[0..$coverEnd]) {
            if ($node.LocalName -eq 'p') { $node } elseif ($node.LocalName -eq 'tbl') { $node.SelectNodes('.//w:p', $ns) }
        }
        Set-Placeholders $doc $ns 'cover' $coverParagraphs
        foreach ($entry in @($zip.Entries | Where-Object { $_.FullName -match '^word/(header|footer)\d+\.xml$' } | Sort-Object FullName)) {
            $story = Read-Part $zip $entry.FullName
            $storyNs = New-Ns $story
            Set-Placeholders $story $storyNs ([IO.Path]::GetFileNameWithoutExtension($entry.FullName)) $story.SelectNodes('//w:p', $storyNs)
            Write-Part $zip $entry.FullName $story
        }
        if (-not $placeholdersSeen.ContainsKey('title')) { throw 'No title placeholder was found on the cover, such as [TITLE]. Name one with fields in -Answers.' }

        # --- Page width, from the body section --------------------------------------------------------
        $size = $bodySection.SelectSingleNode('w:pgSz', $ns); $margin = $bodySection.SelectSingleNode('w:pgMar', $ns)
        $width = [int] $size.GetAttribute('w', $wordNs) - [int] $margin.GetAttribute('left', $wordNs) - [int] $margin.GetAttribute('right', $wordNs) - [int] ($margin.GetAttribute('gutter', $wordNs) -as [int])
        Write-Part $zip 'word/document.xml' $doc
    } finally { $zip.Dispose() }

    # --- Settings ---------------------------------------------------------------------------------
    $styleAnswers = $answerData.styles
    function Get-Answer([string] $Role, $Default) { if ($styleAnswers.ContainsKey($Role)) { $styleAnswers[$Role] } else { $Default } }
    $stylesConfig = [ordered] @{
        body = Get-Answer body $bodyStyle
        headings = @(Get-Answer headings $headings.ToArray())
        bullet = @(Get-Answer bullet $bullets)
        steps = @(Get-Answer steps $steps)
        image = Get-Answer image $imageStyle
        cell = Get-Answer cell $cellStyle
        headerCell = Get-Answer headerCell $headerCell
        tableCaption = Get-Answer tableCaption $tableCaption.Style
        figureCaption = Get-Answer figureCaption $figureCaption.Style
        tocEntries = @(Get-Answer tocEntries $tocEntries.ToArray())
        exhibitEntries = Get-Answer exhibitEntries $exhibitEntries
    }
    if ($styleById.ContainsKey('Hyperlink')) { $stylesConfig.link = 'Hyperlink' }
    foreach ($role in @($styleAnswers.Keys)) { if (-not $stylesConfig.Contains($role)) { $stylesConfig[$role] = $styleAnswers[$role] } }
    foreach ($role in @($stylesConfig.Keys)) {
        if (@($stylesConfig[$role]).Count -eq 0 -or ($stylesConfig[$role] -is [array] -and $stylesConfig[$role].Count -eq 0)) { $stylesConfig.Remove($role); continue }
        foreach ($id in @($stylesConfig[$role])) { if (-not $styleById.ContainsKey($id)) { throw "Style '$id' for styles.$role is not in the template." } }
    }
    if (-not $stylesConfig.Contains('steps')) { $report.notes.Add('No numbered step style was found. Map steps in the template supplement.') }
    $missing = @('command', 'code', 'note', 'caution', 'warning', 'checklist', 'listText') | Where-Object { -not $stylesConfig.Contains($_) }
    if ($missing) { $report.notes.Add("The template has no styles for $($missing -join ', '). A template supplement can add them.") }
    [string[]] $required = if ($answerData.ContainsKey('requiredFields')) { @($answerData.requiredFields) } else { @('title') }
    $metadataTags = [ordered] @{}
    foreach ($name in $fieldOrder) { $metadataTags[$name] = "mdword:$name" }
    $hash = (Get-FileHash -LiteralPath $templatePath -Algorithm SHA256).Hash.ToLowerInvariant()
    $config = [ordered] @{
        template = 'template.docx'
        posted = [ordered] @{ file = 'posted.docx'; sha256 = $hash }
        layout = 'posted'
        metadataTags = $metadataTags
        requiredFields = @($required)
        # These come from the last entry in the revisions list, never from a field of their own.
        derivedFields = [ordered] @{ revision = 'revision'; release_date = 'date' }
        bookmarks = [ordered] @{ contents = 'ContentsStart'; tables = 'TablesStart'; figures = 'FiguresStart'; body = 'BodyStart' }
        indexes = [ordered] @{ contents = $indexes.contents.Instruction; tables = $indexes.tables.Instruction; figures = $indexes.figures.Instruction }
        styles = $stylesConfig
        tocDepth = $tocDepth
        repeatTableHeader = $repeatHeader
        captions = [ordered] @{
            table = [ordered] @{ label = $tableLabel; position = $tableCaption.Position }
            figure = [ordered] @{ label = $figureLabel; position = $figureCaption.Position }
            numbering = if ($tableCaption.Chapter) { 'chapter' } else { 'document' }
            chapterSeparator = if ($tableCaption.ChapterSeparator) { $tableCaption.ChapterSeparator } else { '-' }
            titleSeparator = $tableCaption.TitleSeparator
        }
        tables = [ordered] @{ layout = 'content'; properties = $tableProperties.OuterXml; style = $tableStyle }
        appendices = $appendixConfig
        revisionRecord = $revisionRecord
        uncaptionedTables = @($uncaptioned)
        pageWidthInches = [Math]::Round($width / 1440, 2)
        maxImageWidthInches = $null
        maxImageHeightInches = $null
    }
    if (-not $config.tables.style) { $config.tables.Remove('style') }

    $jsonTemp = Join-Path $outDir ('.prepare-' + [guid]::NewGuid().ToString('N') + '.json')
    $reportTemp = Join-Path $outDir ('.prepare-' + [guid]::NewGuid().ToString('N') + '.json')
    $postedTemp = Join-Path $outDir ('.prepare-' + [guid]::NewGuid().ToString('N') + '.docx')
    try {
        [IO.File]::WriteAllText($jsonTemp, ($config | ConvertTo-Json -Depth 8), $utf8)
        [IO.File]::WriteAllText($reportTemp, ($report | ConvertTo-Json -Depth 6), $utf8)
        Copy-Item -LiteralPath $templatePath -Destination $postedTemp
        Move-Item -LiteralPath $postedTemp -Destination $outputs[2] -Force
        Move-Item -LiteralPath $temp -Destination $outputs[0] -Force
        Move-Item -LiteralPath $jsonTemp -Destination $outputs[1] -Force
        Move-Item -LiteralPath $reportTemp -Destination $outputs[3] -Force
    } finally {
        foreach ($path in $jsonTemp, $reportTemp, $postedTemp) { if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force } }
    }
} finally {
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force }
}

Write-Information "Prepared $($outputs[0])" -InformationAction Continue
foreach ($field in $report.fields) {
    $target = if ($field.field) { $field.field } else { '(kept as text)' }
    Write-Information ("  {0,-8} {1,-28} -> {2}" -f $field.part, $field.placeholder, $target) -InformationAction Continue
}
foreach ($note in $report.notes) { Write-Warning $note }
