#Requires -Version 7.0

[CmdletBinding(DefaultParameterSetName='Convert', PositionalBinding=$false)]
param(
    [Parameter(Mandatory, ParameterSetName='ConvertFinish', Position=0)]
    [Parameter(Mandatory, ParameterSetName='Convert', Position=0)] [string] $Markdown,
    [Parameter(ParameterSetName='ConvertFinish', Position=1)]
    [Parameter(Mandatory, ParameterSetName='Convert', Position=1)] [string] $TemplateConfig,
    [Parameter(ParameterSetName='ConvertFinish')]
    [Parameter(ParameterSetName='Convert')] [string] $Metadata,
    [Parameter(ParameterSetName='ConvertFinish')]
    [Parameter(ParameterSetName='Convert')] [string] $ReviewFile,
    [Parameter(ParameterSetName='ConvertFinish')]
    [Parameter(ParameterSetName='Convert')] [switch] $NoReviewFile,
    [Parameter(ParameterSetName='ConvertFinish')]
    [Parameter(ParameterSetName='Convert')] [string] $Output,
    [Parameter(ParameterSetName='ConvertFinish')]
    [Parameter(ParameterSetName='Convert')] [switch] $Force,
    [Parameter(ParameterSetName='ConvertFinish')]
    [Parameter(ParameterSetName='Convert')] [string] $BrowserPath,
    [Parameter(ParameterSetName='ConvertFinish')]
    [Parameter(ParameterSetName='Convert')] [string] $DiagramFolder,
    # Reports every problem as JSON and creates nothing. Exit code 0: no problems, 2: problems, 1: the check failed.
    [Parameter(ParameterSetName='ConvertFinish')]
    [Parameter(ParameterSetName='Convert')] [switch] $Check,
    # Adds a DRAFT watermark to every page. It can add the watermark, but never remove one that status: draft asks for.
    [Parameter(ParameterSetName='ConvertFinish')]
    [Parameter(ParameterSetName='Convert')] [switch] $Draft,
    # Leaves out the template supplement beside the template JSON, so the document has the official template's look.
    [Parameter(ParameterSetName='ConvertFinish')]
    [Parameter(ParameterSetName='Convert')] [switch] $NoSupplement,
    [Parameter(Mandatory, ParameterSetName='ConvertFinish')]
    [Parameter(Mandatory, ParameterSetName='FinishOnly')]
    [switch] $Finish,
    [Parameter(Mandatory, ParameterSetName='FinishOnly')] [string] $Document
)

Set-StrictMode -Version Latest
. "$PSScriptRoot/TemplateConfig.ps1"
$ErrorActionPreference = 'Stop'

$manualSteps = 'In Word press Ctrl+A then F9, update each entire list, update fields in each header and footer with F9, and save.'
if ($Check -and $Finish) { throw 'Use -Check or -Finish separately.' }
# With -Finish, a lone positional path names the saved DOCX. PowerShell binds
# position zero before it knows whether a second path will follow.
if ($PSCmdlet.ParameterSetName -eq 'ConvertFinish' -and !$TemplateConfig) {
    $conversionOptions = 'TemplateConfig','Metadata','ReviewFile','NoReviewFile','Output','Force','BrowserPath','DiagramFolder','Check','Draft','NoSupplement'
    if (!$Finish -or $Markdown -notlike '*.docx' -or ($PSBoundParameters.Keys | Where-Object { $_ -in $conversionOptions })) {
        throw 'Conversion requires -TemplateConfig. For an existing file use -Finish -Document file.docx.'
    }
    $Document = $Markdown
}
if ($Document) {
    if (!$Finish) { throw 'Specify -Finish to update an existing document.' }
    . (Join-Path $PSScriptRoot Finish-WordDocument.ps1)
    $path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Document)
    $finishResult = Invoke-WordFinish -Path $path
    if ($finishResult.status -ne 'updated') { $finishResult.instructions = $manualSteps }
    $finishResult | ConvertTo-Json -Compress
    return
}

$wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$relationNs = 'http://schemas.openxmlformats.org/package/2006/relationships'
$contentTypeNs = 'http://schemas.openxmlformats.org/package/2006/content-types'
$officeRelationNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$utf8 = [Text.UTF8Encoding]::new($false, $true)
# Filled in just before the body is written: what each [@name] shows, and the bookmark its field points at.
$referenceFields = @{}

# Inline Markdown: emphasis, code, escapes, entities, links, references and line breaks. Lines that end in a hard
# line break carry a private-use character instead of the break, U+E000 for two spaces and U+E001 for a backslash.
$inlineTokenRegex = [regex]::new(
    '\\(?<esc>[!-/:-@\[-\x60{-~])|(?<ticks>\x60+)|(?<brk>[\uE000\uE001])' +
    '|(?<ent>&(?:#[0-9]{1,7}|#[xX][0-9a-fA-F]{1,6}|[A-Za-z][A-Za-z0-9]{1,31});)' +
    '|<(?<auto>[A-Za-z][A-Za-z0-9+.-]{1,31}:[^\s<>]*|[A-Za-z0-9.!#$%&''*+/=?^_\x60{|}~-]+@[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?)*)>' +
    '|\[@(?<ref>[^\]\s]+)\]|(?<open>\[)' +
    '|(?<=^|[\s*_~(\uE000\uE001])(?<bare>(?:https?://|www\.)[^\s<\uE000\uE001]*[^\s<?!.,:;*_~''")\]\uE000\uE001])' +
    '|(?<delim>\*+|_+|~+)')
$linkTailRegex = [regex]::new('\G\([ \t]*(?:<(?<url>[^<>]*)>|(?<url>[^\s()<>]*(?:\([^\s()<>]*\)[^\s()<>]*)*))(?:[ \t]+(?:"[^"]*"|''[^'']*''|\([^)]*\)))?[ \t]*\)')
$linkLabelRegex = [regex]::new('\G\[(?<label>[^\[\]]*)\]')
$inlineSpecials = [char[]] '\`*_~&<['
$webAddressPattern = '^(?:https?://|mailto:|www\.)'
# Links defined elsewhere, as [label]: address lines, by their label in lower case.
$linkDefinitions = @{}
# Filled in just before the body is written: the document's relationships, and the one made for each link address.
$linkRelations = $null
$linkIds = @{}

function ConvertTo-LinkLabel([string] $Label) {
    ($Label.Trim() -replace '\s+', ' ').ToLowerInvariant()
}

# Reads a link that starts with [ at $Start: [text](address), [text][label], [text][] or [label]. Returns its text,
# address and end, or nothing when it is not a link, so the [ is ordinary text.
function Find-InlineLink([string] $Text, [int] $Start) {
    $depth = 0
    $k = $Start
    for (; $k -lt $Text.Length; $k++) {
        $c = $Text[$k]
        if ($c -eq '\') { $k++ }
        elseif ($c -eq '[') { $depth++ }
        elseif ($c -eq ']') { $depth--; if ($depth -eq 0) { break } }
    }
    if ($k -ge $Text.Length) { return $null }
    $label = $Text.Substring($Start + 1, $k - $Start - 1)
    $after = $k + 1
    $tail = $script:linkTailRegex.Match($Text, $after)
    if ($tail.Success) { return @{ Label = $label; Url = $tail.Groups['url'].Value; End = $after + $tail.Length } }
    $named = $script:linkLabelRegex.Match($Text, $after)
    $key = ConvertTo-LinkLabel $label
    $end = $after
    if ($named.Success) {
        if ($named.Groups['label'].Value.Trim()) { $key = ConvertTo-LinkLabel $named.Groups['label'].Value }
        $end = $after + $named.Length
    }
    if ($key -and $script:linkDefinitions.ContainsKey($key)) { return @{ Label = $label; Url = $script:linkDefinitions[$key]; End = $end } }
    $null
}

# Marks which * _ and ~ runs open and close bold, italics and strikethrough, following the CommonMark rules,
# so 2 * 3 * 4 and snake_case_name stay as typed.
function Resolve-Emphasis($Tokens) {
    for ($c = 0; $c -lt $Tokens.Count; $c++) {
        $closer = $Tokens[$c]
        if ($closer.T -ne 'delim' -or -not $closer.Close) { continue }
        while ($closer.N -gt 0) {
            $found = -1
            for ($o = $c - 1; $o -ge 0; $o--) {
                $opener = $Tokens[$o]
                if ($opener.T -ne 'delim' -or -not $opener.Open -or $opener.N -eq 0 -or $opener.C -ne $closer.C) { continue }
                if ($closer.C -eq '~') {
                    if ($opener.Orig -ne 2 -or $closer.Orig -ne 2) { continue }
                } elseif (($opener.Close -or $closer.Open) -and ($opener.Orig + $closer.Orig) % 3 -eq 0 -and
                    -not ($opener.Orig % 3 -eq 0 -and $closer.Orig % 3 -eq 0)) {
                    continue
                }
                $found = $o
                break
            }
            if ($found -lt 0) { break }
            $opener = $Tokens[$found]
            $use = if ($closer.C -ne '~' -and ($opener.N -lt 2 -or $closer.N -lt 2)) { 1 } else { 2 }
            $kind = if ($closer.C -eq '~') { 'Strike' } elseif ($use -eq 2) { 'Bold' } else { 'Italic' }
            $opener.N -= $use
            $closer.N -= $use
            $opener.Opens.Add($kind)
            $closer.Closes.Add($kind)
            for ($k = $found + 1; $k -lt $c; $k++) {
                if ($Tokens[$k].T -eq 'delim') { $Tokens[$k].Open = $false; $Tokens[$k].Close = $false }
            }
        }
    }
}

function ConvertTo-InlineSegment([string] $Text, $State) {
    @{ Text = $Text; Bold = $State.Bold -gt 0; Italic = $State.Italic -gt 0; Strike = $State.Strike -gt 0; Code = $false; Link = $null; Ref = $null; Break = $false }
}

# Splits a paragraph's text into pieces that each have one format: text, code, a link, a [@name] reference or a line break.
function ConvertFrom-InlineMarkdown([string] $Text) {
    $segments = [Collections.Generic.List[hashtable]]::new()
    $state = @{ Bold = 0; Italic = 0; Strike = 0 }
    if ($Text.IndexOfAny($script:inlineSpecials) -lt 0 -and $Text -notmatch '[\uE000\uE001]|https?://|www\.') {
        if ($Text) { $segments.Add((ConvertTo-InlineSegment $Text $state)) }
        return , $segments
    }
    $tokens = [Collections.Generic.List[hashtable]]::new()
    $pos = 0
    while ($pos -lt $Text.Length) {
        $m = $script:inlineTokenRegex.Match($Text, $pos)
        if (-not $m.Success) { $tokens.Add(@{ T = 'text'; S = $Text.Substring($pos) }); break }
        if ($m.Index -gt $pos) { $tokens.Add(@{ T = 'text'; S = $Text.Substring($pos, $m.Index - $pos) }) }
        $pos = $m.Index + $m.Length
        $g = $m.Groups
        if ($g['esc'].Success) {
            $tokens.Add(@{ T = 'text'; S = $g['esc'].Value })
        } elseif ($g['ticks'].Success) {
            $n = $g['ticks'].Length
            $close = [regex]::Match($Text.Substring($pos), '(?<!\x60)\x60{' + $n + '}(?!\x60)')
            if ($close.Success) {
                $code = $Text.Substring($pos, $close.Index) -replace '[\uE000\uE001]', ' '
                if ($code.Length -ge 2 -and $code.StartsWith(' ') -and $code.EndsWith(' ') -and $code.Trim()) { $code = $code.Substring(1, $code.Length - 2) }
                $tokens.Add(@{ T = 'code'; S = $code })
                $pos += $close.Index + $n
            } else {
                $tokens.Add(@{ T = 'text'; S = $g['ticks'].Value })
            }
        } elseif ($g['brk'].Success) {
            $tokens.Add(@{ T = 'break' })
        } elseif ($g['ent'].Success) {
            $decoded = [Net.WebUtility]::HtmlDecode($g['ent'].Value) -replace '[\x00-\x08\x0B\x0C\x0E-\x1F]', ([string] [char] 0xFFFD)
            $tokens.Add(@{ T = 'text'; S = $decoded })
        } elseif ($g['auto'].Success) {
            $target = $g['auto'].Value
            $url = if ($target -match '^[A-Za-z][A-Za-z0-9+.-]*:') { $target } else { "mailto:$target" }
            $tokens.Add(@{ T = 'link'; Url = $url; Segments = @(ConvertTo-InlineSegment $target @{ Bold = 0; Italic = 0; Strike = 0 }) })
        } elseif ($g['ref'].Success) {
            $tokens.Add(@{ T = 'ref'; S = $g['ref'].Value; Raw = $m.Value })
        } elseif ($g['bare'].Success) {
            $target = $g['bare'].Value
            $url = if ($target.StartsWith('www.')) { "http://$target" } else { $target }
            $tokens.Add(@{ T = 'link'; Url = $url; Segments = @(ConvertTo-InlineSegment $target @{ Bold = 0; Italic = 0; Strike = 0 }) })
        } elseif ($g['open'].Success) {
            $link = Find-InlineLink $Text $m.Index
            if ($link) {
                $tokens.Add(@{ T = 'link'; Url = $link.Url; Segments = (ConvertFrom-InlineMarkdown $link.Label) })
                $pos = $link.End
            } else {
                $tokens.Add(@{ T = 'text'; S = '[' })
            }
        } else {
            $run = $g['delim'].Value
            $before = if ($m.Index -gt 0) { $Text[$m.Index - 1] } else { ' ' }
            $after = if ($pos -lt $Text.Length) { $Text[$pos] } else { ' ' }
            $spaceBefore = [char]::IsWhiteSpace($before) -or $before -in [char] 0xE000, [char] 0xE001
            $spaceAfter = [char]::IsWhiteSpace($after) -or $after -in [char] 0xE000, [char] 0xE001
            $markBefore = [char]::IsPunctuation($before) -or [char]::IsSymbol($before)
            $markAfter = [char]::IsPunctuation($after) -or [char]::IsSymbol($after)
            $left = -not $spaceAfter -and (-not $markAfter -or $spaceBefore -or $markBefore)
            $right = -not $spaceBefore -and (-not $markBefore -or $spaceAfter -or $markAfter)
            if ($run[0] -eq '_') {
                $canOpen = $left -and (-not $right -or $markBefore)
                $canClose = $right -and (-not $left -or $markAfter)
            } else {
                $canOpen = $left
                $canClose = $right
            }
            $tokens.Add(@{ T = 'delim'; C = [string] $run[0]; N = $run.Length; Orig = $run.Length; Open = $canOpen; Close = $canClose
                Opens = [Collections.Generic.List[string]]::new(); Closes = [Collections.Generic.List[string]]::new() })
        }
    }
    Resolve-Emphasis $tokens
    foreach ($token in $tokens) {
        switch ($token.T) {
            'text' { $segments.Add((ConvertTo-InlineSegment $token.S $state)) }
            'code' { $segment = ConvertTo-InlineSegment $token.S $state; $segment.Code = $true; $segments.Add($segment) }
            'break' { $segment = ConvertTo-InlineSegment '' $state; $segment.Break = $true; $segments.Add($segment) }
            'ref' { $segment = ConvertTo-InlineSegment $token.Raw $state; $segment.Ref = $token.S; $segments.Add($segment) }
            'link' {
                foreach ($inner in $token.Segments) {
                    $segment = $inner.Clone()
                    $segment.Link = $token.Url
                    $segment.Bold = $segment.Bold -or $state.Bold -gt 0
                    $segment.Italic = $segment.Italic -or $state.Italic -gt 0
                    $segment.Strike = $segment.Strike -or $state.Strike -gt 0
                    $segments.Add($segment)
                }
            }
            'delim' {
                foreach ($kind in $token.Closes) { $state[$kind]-- }
                if ($token.N -gt 0) { $segments.Add((ConvertTo-InlineSegment ($token.C * $token.N) $state)) }
                foreach ($kind in $token.Opens) { $state[$kind]++ }
            }
        }
    }
    , $segments
}

# The text a reader sees, without formatting. Used for names, captions and the table of contents.
function Get-InlinePlainText([string] $Text, [switch] $IncludeReferences) {
    $plain = [Text.StringBuilder]::new()
    foreach ($segment in (ConvertFrom-InlineMarkdown $Text)) {
        if ($segment.Break) { [void] $plain.Append(' ') }
        elseif (-not $segment.Ref) { [void] $plain.Append($segment.Text) }
        elseif ($IncludeReferences) {
            $target = $script:referenceFields[$segment.Ref.ToLowerInvariant()]
            if ($target) { [void] $plain.Append($target.Prefix).Append($target.Result) }
            else { [void] $plain.Append($segment.Text) }
        }
    }
    $plain.ToString()
}

function Get-LinkRelation([string] $Url) {
    if ($Url.StartsWith('www.')) { $Url = "http://$Url" }
    if (-not $script:linkIds.ContainsKey($Url)) {
        $id = "rIdMarkdownLink$($script:linkIds.Count + 1)"
        $relation = $script:linkRelations.CreateElement('Relationship', $script:relationNs)
        $relation.SetAttribute('Id', $id)
        $relation.SetAttribute('Type', "$script:officeRelationNs/hyperlink")
        $relation.SetAttribute('Target', $Url)
        $relation.SetAttribute('TargetMode', 'External')
        [void] $script:linkRelations.DocumentElement.AppendChild($relation)
        $script:linkIds[$Url] = $id
    }
    $script:linkIds[$Url]
}

function ConvertTo-InlineRun([string] $Text, [switch] $Bold) {
    $runs = [Text.StringBuilder]::new()
    foreach ($segment in (ConvertFrom-InlineMarkdown $Text)) {
        if ($segment.Break) { [void] $runs.Append('<w:r><w:br/></w:r>'); continue }
        $properties = ''
        if ($segment.Code) { $properties += '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>' }
        if ($Bold -or $segment.Bold) { $properties += '<w:b/>' }
        if ($segment.Italic) { $properties += '<w:i/>' }
        if ($segment.Strike) { $properties += '<w:strike/>' }
        if ($segment.Ref) {
            $target = $script:referenceFields[$segment.Ref.ToLowerInvariant()]
            if ($target) { [void] $runs.Append((Format-ReferenceField $target $properties)) }
            else { [void] $runs.Append((Format-WordTextRun $segment.Text $properties)) }
        } elseif ($segment.Link -and $script:linkRelations) {
            $style = '<w:rStyle w:val="{0}"/>' -f (ConvertTo-XmlText $script:config.styles.link)
            [void] $runs.Append(('<w:hyperlink xmlns:r="{0}" r:id="{1}" w:history="1">{2}</w:hyperlink>' -f
                $script:officeRelationNs, (Get-LinkRelation $segment.Link), (Format-WordTextRun $segment.Text ($style + $properties))))
        } elseif ($segment.Text) {
            [void] $runs.Append((Format-WordTextRun $segment.Text $properties))
        }
    }
    $runs.ToString()
}

# Returns the message for a link that cannot work in Word, or nothing. Only web and email links can: a link to
# another file or a heading would be broken once the document leaves this folder.
function Get-LinkProblem([string] $Text) {
    $pattern = '(?<![!\\])\[(?<text>(?:[^\[\]]|\[[^\[\]]*\])*)\](?:\((?:<(?<url>[^<>]*)>|(?<url>[^\s()]*))|\[(?<label>[^\[\]]*)\])?'
    foreach ($m in [regex]::Matches($Text, $pattern)) {
        if ($m.Groups['text'].Value.StartsWith('@') -or $m.Groups['text'].Value.StartsWith('^')) { continue }
        if ($m.Groups['url'].Success) {
            $url = $m.Groups['url'].Value
        } else {
            $named = $m.Groups['label'].Success -and $m.Groups['label'].Value.Trim()
            $label = if ($named) { $m.Groups['label'].Value } else { $m.Groups['text'].Value }
            $key = ConvertTo-LinkLabel $label
            if (-not $script:linkDefinitions.ContainsKey($key)) {
                if ($m.Groups['label'].Success) {
                    return "No link is defined as [$label]. Add a line such as '[$label]: https://example.com' to the file."
                }
                continue
            }
            $url = $script:linkDefinitions[$key]
        }
        if ($url -notmatch $script:webAddressPattern) {
            if ($url.StartsWith('#')) {
                return "The link to '$url' would not work in Word. To refer to a heading, table or figure, use [@name] instead."
            }
            return "The link to '$url' would not work in Word. Only links to web and email addresses are supported."
        }
    }
}

function ConvertTo-XmlText([string] $Text) {
    [Security.SecurityElement]::Escape($Text)
}

function Format-WordTextRun([string] $Text, [string] $Properties = '') {
    if ($Properties) { $Properties = "<w:rPr>$Properties</w:rPr>" }
    '<w:r>{0}<w:t xml:space="preserve">{1}</w:t></w:r>' -f $Properties, (ConvertTo-XmlText $Text)
}

function Format-WordParagraph([string] $Style, [string] $Runs, [switch] $NewPage, [string] $Alignment, [string] $Numbering, [int] $Indent, [switch] $KeepNext) {
    $properties = ''
    if ($KeepNext) { $properties += '<w:keepNext/>' }
    if ($NewPage) { $properties += '<w:pageBreakBefore/>' }
    if ($Numbering) { $properties += $Numbering }
    if ($Indent -gt 0) { $properties += '<w:ind w:left="{0}"/>' -f $Indent }
    if ($Alignment) { $properties += '<w:jc w:val="{0}"/>' -f $Alignment }
    '<w:p><w:pPr><w:pStyle w:val="{0}"/>{1}</w:pPr>{2}</w:p>' -f (ConvertTo-XmlText $Style), $properties, $Runs
}

# A command is kept exactly as typed. It is never read as Markdown.
function Format-CommandRun([string] $Text) {
    $parts = $Text -split "`t"
    $runs = for ($n = 0; $n -lt $parts.Count; $n++) {
        if ($n -gt 0) { '<w:r><w:tab/></w:r>' }
        if ($parts[$n]) { Format-WordTextRun $parts[$n] }
    }
    $runs -join ''
}

# Follows a style and the styles it is based on, and returns the first value the selector finds.
function Get-StyleValue($StyleDoc, $Ns, [string] $StyleId, [string] $XPath, [string] $Attribute) {
    $seen = @{}
    while ($StyleId -and -not $seen.ContainsKey($StyleId)) {
        $seen[$StyleId] = $true
        $style = $StyleDoc.SelectSingleNode("/w:styles/w:style[@w:styleId='$StyleId']", $Ns)
        if (-not $style) { return $null }
        $node = $style.SelectSingleNode($XPath, $Ns)
        if ($node -and $node.HasAttribute($Attribute, $script:wordNs)) { return $node.GetAttribute($Attribute, $script:wordNs) }
        $based = $style.SelectSingleNode('w:basedOn', $Ns)
        $StyleId = if ($based) { $based.GetAttribute('val', $script:wordNs) } else { $null }
    }
    $null
}

function Format-FieldStart([string] $Instruction) {
    '<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> {0} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' -f (ConvertTo-XmlText $Instruction)
}

# A live reference. Word shows the number now and updates it when the fields are refreshed.
function Format-ReferenceField($Target, [string] $Properties) {
    $runs = ''
    if ($Target.Prefix) { $runs += Format-WordTextRun $Target.Prefix $Properties }
    $runs += Format-FieldStart ('REF {0} {1}' -f $Target.Bookmark, $Target.Switches)
    $runs += Format-WordTextRun $Target.Result $Properties
    $runs + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
}

# Turns a heading or caption into the name used to refer to it: lower case, punctuation removed,
# spaces changed to hyphens. "Required ports" becomes required-ports.
function ConvertTo-ReferenceName([string] $Text) {
    $plain = Get-InlinePlainText $Text
    ($plain.ToLowerInvariant() -replace '[^\p{L}\p{Nd}\s-]', '' -replace '\s+', '-' -replace '-{2,}', '-').Trim('-')
}

# Splits a typed section number or appendix label from the start of a heading. A number counts only when it has
# as many parts as the heading has levels, so "## 2026 results" keeps its year.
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

# Returns the names of the [@name] references in a line, leaving out anything inside backticks.
# The [@name] references in a line, read the same way as the text that goes into Word, so one inside code or
# after a backslash is not a reference.
function Find-Reference([string] $Line) {
    if (-not $Line.Contains('[@')) { return }
    foreach ($segment in (ConvertFrom-InlineMarkdown $Line)) { if ($segment.Ref) { $segment.Ref } }
}

# The number of single-letter changes that turn one name into another, used to suggest a likely name.
function Get-EditDistance([string] $A, [string] $B) {
    $previous = [int[]] (0..$B.Length)
    for ($x = 1; $x -le $A.Length; $x++) {
        $current = [int[]]::new($B.Length + 1)
        $current[0] = $x
        for ($y = 1; $y -le $B.Length; $y++) {
            $cost = if ($A[$x - 1] -ceq $B[$y - 1]) { 0 } else { 1 }
            $current[$y] = [Math]::Min([Math]::Min($previous[$y] + 1, $current[$y - 1] + 1), $previous[$y - 1] + $cost)
        }
        $previous = $current
    }
    $previous[$B.Length]
}

function Format-BookmarkStart($Entry) {
    '<w:bookmarkStart w:id="{0}" w:name="{1}"/>' -f $Entry.Id, $Entry.Bookmark
}

function Format-BookmarkEnd($Entry) {
    '<w:bookmarkEnd w:id="{0}"/>' -f $Entry.Id
}

function ConvertTo-IndexEntry([int] $Id, [string] $Text, [string] $Style) {
    [pscustomobject] @{
        Id = $Id
        Text = $Text
        Style = $Style
        Bookmark = "Entry$Id"
    }
}

function Format-WordIndex([string] $Instruction, [object[]] $Entries, [string] $FallbackStyle) {
    $fieldEnd = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    $start = Format-FieldStart $Instruction
    if ($Entries.Count -eq 0) {
        return Format-WordParagraph $FallbackStyle ($start + (Format-WordTextRun 'No entries') + $fieldEnd)
    }
    for ($i = 0; $i -lt $Entries.Count; $i++) {
        $entry = $Entries[$i]
        $runs = ''
        if ($i -eq 0) { $runs += $start }
        $runs += '<w:hyperlink w:anchor="{0}">{1}</w:hyperlink>' -f $entry.Bookmark, (Format-WordTextRun $entry.Text)
        # Word resolves the page numbers when it refreshes the index.
        $runs += '<w:r><w:tab/></w:r><w:fldSimple w:instr=" PAGEREF {0} \h " w:dirty="true"/>' -f $entry.Bookmark
        if ($i -eq $Entries.Count - 1) { $runs += $fieldEnd }
        Format-WordParagraph $entry.Style $runs
    }
}

function Format-WordCaption($Entry, [string] $Label, [string] $Number, [string] $ChapterStyle, [string] $Text, [string] $Style, [switch] $NewPage, $Reference, [switch] $KeepNext, $Chapter) {
    $runs = Format-BookmarkStart $Entry
    # A reference shows "Table 3", so its bookmark covers only the label and number, not the caption text.
    if ($Reference) { $runs += Format-BookmarkStart $Reference }
    $runs += Format-WordTextRun "$Label "
    $sequence = "SEQ $Label \* ARABIC"
    $titleSeparator = '. '
    if ($Chapter) {
        # Numbered within its chapter, as a posted template does: Table 2-1, or Table A2-1 in an appendix, where the
        # appendix letter is typed and the chapter number comes from the nearest chapter heading.
        # Word's \s switches follow only its built-in Heading styles. An appendix chapter has a style of its own,
        # so the chapter field names that style and shows its whole number, A2, and the chapter heading holds
        # hidden fields that restart the counts. Tried in Word on 2026-12-18: a restart on the first caption
        # went wrong once captions were moved or copied.
        $styleName = if ($Chapter.ContainsKey('StyleName')) { $Chapter.StyleName } else { $null }
        if ($styleName) {
            $runs += (Format-FieldStart "STYLEREF ""$styleName"" \n") + (Format-WordTextRun "$($Chapter.Letter)$($Chapter.Number)") + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        } else {
            $runs += (Format-FieldStart 'STYLEREF 1 \s') + (Format-WordTextRun $Chapter.Number) + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            $sequence += ' \s 1'
        }
        $runs += if ($Chapter.Separator -ceq [string] [char] 0x2011) { '<w:r><w:noBreakHyphen/></w:r>' } else { Format-WordTextRun $Chapter.Separator }
        $Number = $Chapter.Count
        $titleSeparator = $Chapter.TitleSeparator
    } elseif ($ChapterStyle) {
        $letter, $Number = $Number -split '-', 2
        $runs += (Format-FieldStart "STYLEREF $ChapterStyle \s") + (Format-WordTextRun $letter)
        $runs += '<w:r><w:fldChar w:fldCharType="end"/></w:r>' + (Format-WordTextRun '-')
        $sequence += ' \s 1'
    }
    $runs += (Format-FieldStart $sequence) + (Format-WordTextRun $Number)
    $runs += '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    if ($Reference) { $runs += Format-BookmarkEnd $Reference }
    $runs += (Format-WordTextRun "$titleSeparator$Text") + (Format-BookmarkEnd $Entry)
    Format-WordParagraph $Style $runs -NewPage:$NewPage -KeepNext:$KeepNext
}

# Keep the template's heading styles and TOC levels. A separate multilevel list
# supplies chapter letters without advancing the template's body numbering.
function Add-AppendixList($Numbering, $Ns, [int] $Id) {
    $abstractId = 0
    foreach ($node in $Numbering.SelectNodes('/w:numbering/w:abstractNum', $Ns)) {
        $abstractId = [Math]::Max($abstractId, 1 + [int] $node.GetAttribute('abstractNumId', $script:wordNs))
    }
    $root = $Numbering.DocumentElement
    $definition = $Numbering.CreateElement('w', 'abstractNum', $script:wordNs)
    [void] $definition.SetAttribute('abstractNumId', $script:wordNs, "$abstractId")
    $levels = for ($level = 0; $level -lt $maxHeadingDepth; $level++) {
        $format = if ($level -eq 0) { 'upperLetter' } else { 'decimal' }
        $pattern = if ($level -eq 0) { 'Appendix %1' } else { (1..($level + 1) | ForEach-Object { "%$_" }) -join '.' }
        '<w:lvl w:ilvl="{0}"><w:start w:val="1"/><w:numFmt w:val="{1}"/><w:suff w:val="space"/><w:lvlText w:val="{2}"/></w:lvl>' -f $level,$format,$pattern
    }
    $first = $root.SelectSingleNode('w:num | w:numIdMacAtCleanup', $Ns)
    [void] $root.InsertBefore($definition, $first)
    $definition.InnerXml = '<w:multiLevelType w:val="multilevel"/>' + ($levels -join '')
    $list = $Numbering.CreateElement('w', 'num', $script:wordNs)
    [void] $list.SetAttribute('numId', $script:wordNs, "$Id")
    [void] $root.InsertBefore($list, $root.SelectSingleNode('w:numIdMacAtCleanup', $Ns))
    $list.InnerXml = '<w:abstractNumId w:val="{0}"/>' -f $abstractId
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

# Shares $Total among columns in proportion to their weights, but gives each at least its minimum.
# A column below its minimum is fixed there and the rest is shared again among the others, so a table
# whose words all fit keeps its proportional widths exactly. Minimums that cannot all fit are scaled down.
function Get-ColumnShare([double[]] $Weights, [double[]] $Minimums, [double] $Total) {
    $count = $Weights.Count
    $minimumTotal = ($Minimums | Measure-Object -Sum).Sum
    if ($minimumTotal -ge $Total) { return @($Minimums | ForEach-Object { $_ * $Total / $minimumTotal }) }
    $fixed = [bool[]]::new($count)
    while ($true) {
        $left = $Total
        $weight = 0.0
        for ($i = 0; $i -lt $count; $i++) { if ($fixed[$i]) { $left -= $Minimums[$i] } else { $weight += $Weights[$i] } }
        $shares = for ($i = 0; $i -lt $count; $i++) { if ($fixed[$i]) { $Minimums[$i] } else { $left * $Weights[$i] / $weight } }
        $short = @(for ($i = 0; $i -lt $count; $i++) { if (!$fixed[$i] -and $shares[$i] -lt $Minimums[$i]) { $i } })
        if ($short.Count -eq 0) { return @($shares) }
        foreach ($i in $short) { $fixed[$i] = $true }
    }
}

# The header row keeps with the first body row, so it is never left alone at the foot of a page.
# -KeepWithCaption keeps the last row with a caption written below the table.
function Format-WordTable([object[]] $Rows, [string[]] $Alignments, $Config, [switch] $KeepWithCaption, [string] $HeaderStyle, [string] $CellStyle) {
    $columns = $Rows[0].Count
    # Use the longest visible cell, including the header. The square root and
    # length bounds keep even very long descriptions within a 4:1 width ratio.
    $weights = [double[]]::new($columns)
    $minimums = [double[]]::new($columns)
    $tableWidth = [int] ($Config.pageWidthInches * 1440)
    for ($column = 0; $column -lt $columns; $column++) {
        $length = 6
        $word = 0.0
        for ($r = 0; $r -lt $Rows.Count; $r++) {
            $text = Get-InlinePlainText $Rows[$r][$column] -IncludeReferences
            $length = [Math]::Max($length, $text.Length)
            # Word breaks lines at spaces and after hyphens, so the longest piece between them cannot wrap.
            # Bold header text is about a tenth wider.
            $longest = ($text -split '(?<=-)|\s+' | Measure-Object -Property Length -Maximum).Maximum
            $word = [Math]::Max($word, $longest * $(if ($r -eq 0) { 1.1 } else { 1.0 }))
        }
        $weights[$column] = [Math]::Sqrt([Math]::Min(96, $length))
        # About 115 twips a character in a table cell, plus 216 twips of cell padding, and never most of the table.
        $minimums[$column] = [Math]::Min(0.45 * $tableWidth, $word * 115 + 216)
    }
    $shares = Get-ColumnShare -Weights $weights -Minimums $minimums -Total $tableWidth
    $widths = [int[]]::new($columns)
    $cumulative = 0.0
    $left = 0
    $xml = [Text.StringBuilder]::new()
    $contentLayout = $Config.PSObject.Properties['tables'] -and $Config.tables.layout -eq 'content'
    if ($contentLayout) {
        # A posted template's own tables: no table style, sized to their contents, with the sample table's borders.
        $properties = $Config.tables.properties -replace '\s+xmlns:w="[^"]*"', '' -replace '^<w:tblPr>', '' -replace '</w:tblPr>$', ''
        [void] $xml.Append(('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>{0}</w:tblPr><w:tblGrid>' -f $properties))
    } else {
        $style = ConvertTo-XmlText $Config.styles.table
        [void] $xml.Append(('<w:tbl><w:tblPr><w:tblStyle w:val="{0}"/><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:noVBand="1"/></w:tblPr><w:tblGrid>' -f $style))
    }
    $headerStyle = if ($HeaderStyle) { $HeaderStyle } elseif ($Config.styles.PSObject.Properties['headerCell']) { $Config.styles.headerCell } else { $Config.styles.cell }
    $bodyCellStyle = if ($CellStyle) { $CellStyle } else { $Config.styles.cell }
    for ($i = 0; $i -lt $columns; $i++) {
        # Round boundaries so column widths sum to the section width in twips.
        $cumulative += $shares[$i]
        $right = [int] [Math]::Round($cumulative)
        $widths[$i] = $right - $left
        $left = $right
        [void] $xml.Append(('<w:gridCol w:w="{0}"/>' -f $widths[$i]))
    }
    [void] $xml.Append('</w:tblGrid>')
    for ($r = 0; $r -lt $Rows.Count; $r++) {
        [void] $xml.Append('<w:tr><w:trPr><w:cantSplit/>')
        if ($r -eq 0 -and $Config.repeatTableHeader) { [void] $xml.Append('<w:tblHeader/>') }
        [void] $xml.Append('</w:trPr>')
        for ($column = 0; $column -lt $columns; $column++) {
            $runs = ConvertTo-InlineRun $Rows[$r][$column] -Bold:($r -eq 0)
            $keep = ($r -eq 0 -and $Rows.Count -gt 1) -or ($KeepWithCaption -and $r -eq $Rows.Count - 1)
            [void] $xml.Append(('<w:tc><w:tcPr><w:tcW w:w="{0}" w:type="dxa"/></w:tcPr>' -f $widths[$column]))
            $cellStyle = if ($r -eq 0) { $headerStyle } else { $bodyCellStyle }
            [void] $xml.Append((Format-WordParagraph $cellStyle $runs -Alignment $Alignments[$column] -KeepNext:$keep))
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

# Reserve 0.93 inches for caption lines and paragraph spacing. The same margins
# apply when the paper rotates. Width limits apply only in portrait. Height limits apply in both orientations.
function Get-PageConfig($Config, $Section, $Ns, [switch] $Landscape) {
    $page = $Config.PSObject.Copy()
    $size = if ($Section) { $Section.SelectSingleNode('w:pgSz', $Ns) }
    $margins = if ($Section) { $Section.SelectSingleNode('w:pgMar', $Ns) }
    if (!$size -or !$margins) {
        if (!$Landscape -and $Config.maxImageWidthInches -and $Config.maxImageHeightInches) { return $page }
        throw 'Automatic figure sizing and landscape pages need a page size and margins in the body section.'
    }
    $width = [int] $size.GetAttribute('w', $script:wordNs)
    $height = [int] $size.GetAttribute('h', $script:wordNs)
    if ($Landscape -and $width -lt $height) { $width, $height = $height, $width }
    foreach ($side in 'left','right','gutter') { $width -= [int] $margins.GetAttribute($side, $script:wordNs) }
    foreach ($side in 'top','bottom') { $height -= [Math]::Abs([int] $margins.GetAttribute($side, $script:wordNs)) }
    $availableWidth = $width / 1440.0
    $availableHeight = $height / 1440.0 - 0.93
    if ($availableWidth -le 0 -or $availableHeight -le 0) { throw 'The page margins leave no room for a figure and caption.' }
    if ($Landscape) { $page.pageWidthInches = $availableWidth }
    $page.maxImageWidthInches = $availableWidth
    $page.maxImageHeightInches = $availableHeight
    foreach ($key in 'maxImageWidthInches','maxImageHeightInches') {
        if ($null -ne $Config.$key) {
            if ([double] $Config.$key -le 0) { throw "$key must be positive or null." }
            if ($Landscape -and $key -eq 'maxImageWidthInches') { continue }
            $page.$key = [Math]::Min([double] $Config.$key, [double] $page.$key)
        }
    }
    return $page
}

# Stores each different picture once. $Stored maps a picture's SHA-256 hash to its relationship ID,
# so every later use of the same picture points at the copy already in the file.
function Add-Image($Image, $Relations, $Zip, $Config, [hashtable] $Stored) {
    $size = $Image.Size
    $widthLimit = [double] $Config.maxImageWidthInches * 914400
    $heightLimit = [double] $Config.maxImageHeightInches * 914400
    $scale = [Math]::Min(9525.0, [Math]::Min($widthLimit / $size.Width, $heightLimit / $size.Height))
    $width = [long] ($size.Width * $scale)
    $height = [long] ($size.Height * $scale)
    $hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([byte[]] $Image.Bytes))
    $id = $Stored[$hash]
    if (-not $id) {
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
        $Stored[$hash] = $id
    }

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

# The VML shape Word itself uses for a watermark: faint grey text at 45 degrees, centred behind the page text.
function Format-WatermarkRun([int] $Number) {
    $shapeType = '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles><o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype>'
    $style = 'position:absolute;margin-left:0;margin-top:0;width:412.4pt;height:164.95pt;rotation:315;z-index:-251655168;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin'
    $shape = '<v:shape id="DraftWatermark{0}" o:spid="_x0000_s{1}" type="#_x0000_t136" style="{2}" o:allowincell="f" fillcolor="silver" stroked="f"><v:fill opacity=".25"/><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="DRAFT"/><w10:wrap anchorx="margin" anchory="margin"/></v:shape>' -f $Number, (4096 + $Number), $style
    '<w:r xmlns:w="{0}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word"><w:rPr><w:noProof/></w:rPr><w:pict>{1}{2}</w:pict></w:r>' -f $script:wordNs, $shapeType, $shape
}

# Puts the watermark in every header the document uses. Word keeps a watermark in the header, so a section with
# no header of its own, such as the cover, gets one that holds only the watermark. Later sections without their own
# header inherit it, so every page is covered. The template file itself is never changed.
function Add-DraftWatermark($Zip, [xml] $Document, $Ns, [xml] $Relations, [xml] $ContentTypes) {
    $headerType = "$script:officeRelationNs/header"
    $targets = @{}
    foreach ($relation in $Relations.DocumentElement.ChildNodes) {
        if ($relation.LocalName -eq 'Relationship' -and $relation.GetAttribute('Type') -eq $headerType) { $targets[$relation.GetAttribute('Id')] = $relation.GetAttribute('Target') }
    }
    $sections = @($Document.SelectNodes('//w:sectPr', $Ns))
    $headers = [Collections.Generic.List[string]]::new()
    if ($sections.Count -gt 0) {
        $first = $sections[0]
        $added = $null
        foreach ($type in 'default', 'first', 'even') {
            if ($first.SelectSingleNode("w:headerReference[@w:type='$type']", $Ns)) { continue }
            if (-not $added) {
                # A new header that holds only the watermark, with no visible text.
                $number = 1
                while ($Zip.GetEntry("word/header$number.xml")) { $number++ }
                $added = @{ Name = "header$number.xml"; Id = "rIdDraftHeader$number" }
                $part = [xml] ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="{0}"><w:p/></w:hdr>' -f $script:wordNs)
                Write-Part -Zip $Zip -Name "word/$($added.Name)" -Part $part
                $relation = $Relations.CreateElement('Relationship', $script:relationNs)
                $relation.SetAttribute('Id', $added.Id)
                $relation.SetAttribute('Type', $headerType)
                $relation.SetAttribute('Target', $added.Name)
                [void] $Relations.DocumentElement.AppendChild($relation)
                $override = $ContentTypes.CreateElement('Override', $script:contentTypeNs)
                $override.SetAttribute('PartName', "/word/$($added.Name)")
                $override.SetAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml')
                [void] $ContentTypes.DocumentElement.AppendChild($override)
                $targets[$added.Id] = $added.Name
            }
            $reference = $Document.CreateElement('w', 'headerReference', $script:wordNs)
            [void] $reference.SetAttribute('type', $script:wordNs, $type)
            [void] $reference.SetAttribute('id', $script:officeRelationNs, $added.Id)
            [void] $first.PrependChild($reference)
        }
    }
    foreach ($section in $sections) {
        foreach ($reference in $section.SelectNodes('w:headerReference', $Ns)) {
            $target = $targets[$reference.GetAttribute('id', $script:officeRelationNs)]
            if ($target -and -not $headers.Contains($target)) { $headers.Add($target) }
        }
    }
    $count = 0
    foreach ($target in $headers) {
        $name = 'word/' + ($target -replace '^/?word/', '')
        $part = Read-Part $Zip $name
        $partNs = Get-WordNamespace $part
        # The shape is anchored in the first paragraph, so the header's own lines do not move.
        $paragraph = $part.SelectSingleNode('//w:p', $partNs)
        if (-not $paragraph) { $paragraph = $part.DocumentElement.AppendChild($part.CreateElement('w', 'p', $script:wordNs)) }
        $fragment = [xml] (Format-WatermarkRun (++$count))
        $run = $part.ImportNode($fragment.DocumentElement, $true)
        $properties = $paragraph.SelectSingleNode('w:pPr', $partNs)
        if ($properties) { [void] $paragraph.InsertAfter($run, $properties) } else { [void] $paragraph.PrependChild($run) }
        Write-Part -Zip $Zip -Name $name -Part $part
    }
}

function Get-WordNamespace([xml] $Part) {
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

function Assert-CoverSection($Contents, $Ns) {
    if (!$Contents.SelectSingleNode('preceding-sibling::w:p/w:pPr/w:sectPr', $Ns)) {
        throw 'The template cover needs its own section. Insert a Next Page section break after the cover, before the Table of Contents heading. A page break alone would count the cover as page i.'
    }
}

# Turns a copy of the body's section settings into those of a later section: it does not restart the page
# numbers, starts on a new page and has no different first page, so numbering runs on through landscape pages.
function ConvertTo-FollowingSection([Xml.XmlElement] $Section, $Ns) {
    $numbering = $Section.SelectSingleNode('w:pgNumType', $Ns)
    if ($numbering) { [void] $numbering.RemoveAttribute('start', $script:wordNs) }
    foreach ($name in 'w:titlePg', 'w:type') {
        $node = $Section.SelectSingleNode($name, $Ns)
        if ($node) { [void] $Section.RemoveChild($node) }
    }
}

# Chapter numbering belongs to the section, so Word can use it in page references too.
function Get-PageNumbering($Section, $Ns) {
    $page = $Section.SelectSingleNode('w:pgNumType', $Ns)
    if (!$page) {
        $page = $Section.OwnerDocument.CreateElement('w', 'pgNumType', $script:wordNs)
        $next = $Section.SelectSingleNode('w:cols | w:formProt | w:vAlign | w:noEndnote | w:titlePg | w:textDirection | w:bidi | w:rtlGutter | w:docGrid | w:printerSettings | w:sectPrChange', $Ns)
        [void] $Section.InsertBefore($page, $next)
    }
    return $page
}

function Format-SectionPage($Section, $Ns, [string] $Format, [int] $Start) {
    $page = Get-PageNumbering $Section $Ns
    [void] $page.SetAttribute('fmt', $script:wordNs, $Format)
    foreach ($attr in 'start','chapStyle','chapSep') { [void] $page.RemoveAttribute($attr, $script:wordNs) }
    if ($Start) { [void] $page.SetAttribute('start', $script:wordNs, [string] $Start) }
}

function Format-AppendixPage($Section, $Ns, [bool] $Restart) {
    $page = Get-PageNumbering $Section $Ns
    [void] $page.SetAttribute('fmt', $script:wordNs, 'decimal')
    [void] $page.SetAttribute('chapStyle', $script:wordNs, '1')
    [void] $page.SetAttribute('chapSep', $script:wordNs, 'hyphen')
    if ($Restart) { [void] $page.SetAttribute('start', $script:wordNs, '1') }
}

# Turns section settings sideways. The margins stay as they are, so the header and footer keep their distance from the edge.
function ConvertTo-LandscapeSection([Xml.XmlElement] $Section, $Ns) {
    $size = $Section.SelectSingleNode('w:pgSz', $Ns)
    $width = $size.GetAttribute('w', $script:wordNs)
    $height = $size.GetAttribute('h', $script:wordNs)
    if ([int] $width -lt [int] $height) {
        [void] $size.SetAttribute('w', $script:wordNs, $height)
        [void] $size.SetAttribute('h', $script:wordNs, $width)
    }
    [void] $size.SetAttribute('orient', $script:wordNs, 'landscape')
}

# Each appendix of a posted template has its own copy of the appendix footer, with its letter before the page
# number. Returns the new relationship ID for each footer type the section uses.
function Copy-AppendixFooter($Zip, $Section, $Ns, [xml] $Relations, [xml] $ContentTypes, [string] $Letter, [string] $Tag) {
    $ids = @{}
    $relationNs = [Xml.XmlNamespaceManager]::new($Relations.NameTable)
    $relationNs.AddNamespace('rel', $script:relationNs)
    foreach ($reference in $Section.SelectNodes('w:footerReference', $Ns)) {
        $type = $reference.GetAttribute('type', $script:wordNs)
        $relation = $Relations.SelectSingleNode("/rel:Relationships/rel:Relationship[@Id='$($reference.GetAttribute('id', $script:officeRelationNs))']", $relationNs)
        if (-not $relation) { throw "The appendix section's $type footer is missing from the template." }
        $footer = Read-Part $Zip "word/$($relation.GetAttribute('Target'))"
        $footerNs = Get-WordNamespace $footer
        if ($Tag) {
            foreach ($control in $footer.SelectNodes("//w:sdt[w:sdtPr/w:tag/@w:val='$Tag']", $footerNs)) {
                $texts = $control.SelectNodes('w:sdtContent//w:t', $footerNs)
                if ($texts.Count -gt 0) { $texts[0].InnerText = $Letter; for ($t = 1; $t -lt $texts.Count; $t++) { $texts[$t].InnerText = '' } }
            }
        }
        $name = "footerAppendix$Letter$type.xml"
        Write-Part -Zip $Zip -Name "word/$name" -Part $footer
        $id = "rIdMdAppendix$Letter$type"
        $new = $Relations.CreateElement('Relationship', $script:relationNs)
        [void] $new.SetAttribute('Id', $id)
        [void] $new.SetAttribute('Type', $relation.GetAttribute('Type'))
        [void] $new.SetAttribute('Target', $name)
        [void] $Relations.DocumentElement.AppendChild($new)
        $override = $ContentTypes.CreateElement('Override', $script:contentTypeNs)
        [void] $override.SetAttribute('PartName', "/word/$name")
        [void] $override.SetAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml')
        [void] $ContentTypes.DocumentElement.AppendChild($override)
        $ids[$type] = $id
    }
    $ids
}

function Set-BodyMarkerContent {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '',
        Justification = 'This helper only updates the in-memory document XML.')]
    param([Xml.XmlElement] $Marker, [string] $Markup)

    $fragment = $Marker.OwnerDocument.CreateDocumentFragment()
    $fragment.InnerXml = "<root xmlns:w=""$wordNs"">$Markup</root>"
    $wrapper = $fragment.FirstChild
    while ($wrapper.HasChildNodes) {
        [void] $Marker.ParentNode.InsertBefore($wrapper.FirstChild, $Marker)
    }
    [void] $Marker.ParentNode.RemoveChild($Marker)
}

function Set-MetadataValue {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '',
        Justification = 'This helper only updates in-memory XML and conversion counters.')]
    param([xml] $Part, $Config, $Values, $Found)

    $ns = Get-WordNamespace $Part
    # Only explicitly tagged groups own the entire row, including its label.
    foreach ($field in $optionalMetadataTags.Keys) {
        if ($Values.PSObject.Properties[$field] -and $Config.metadataTags.PSObject.Properties[$field]) { continue }
        foreach ($row in $Part.SelectNodes("//w:sdt[w:sdtPr/w:tag[@w:val='mdword:optional:$field']]", $ns)) {
            [void] $row.ParentNode.RemoveChild($row)
        }
    }
    foreach ($control in $Part.SelectNodes('//w:sdt[w:sdtPr/w:tag]', $ns)) {
        $tag = $control.SelectSingleNode('w:sdtPr/w:tag', $ns).GetAttribute('val', $wordNs)
        foreach ($mapping in $Config.metadataTags.PSObject.Properties) {
            if ($tag -cne $mapping.Value) { continue }
            if ($optionalMetadataTags.Contains($mapping.Name) -and !$Values.PSObject.Properties[$mapping.Name]) {
                [void] $control.ParentNode.RemoveChild($control)
                break
            }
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
    # A posted template's own contents field is kept exactly as it is.
    if ($Config.PSObject.Properties['indexes'] -and $Config.indexes.contents) { return $Config.indexes.contents }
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

# Problems in the document are collected, not thrown, so they can all be reported at once.
# Problems with the setup, such as a broken template, still stop at once.
$problems = [Collections.Generic.List[object]]::new()
# Which file and line each line of the joined document came from. Empty until the parts are joined.
$sourceOfLine = $null
$fileLineOf = $null
$sources = $null
# A line number is counted in the joined document. It is turned back into the file and line it came from,
# because a split document is read as one.
function Add-Problem([object] $Line, [string] $Message, [string] $File) {
    if (-not $File) {
        $File = $script:mdName
        if ($null -ne $Line -and $script:sourceOfLine) {
            $File = $script:sources[$script:sourceOfLine[[int] $Line - 1]].File
            $Line = $script:fileLineOf[[int] $Line - 1]
        }
    }
    $script:problems.Add([pscustomobject] [ordered] @{ file = $File; line = $Line; message = $Message })
}

# Describes a line of the joined document for a message, naming its file when that differs from the other line's.
function Get-LineLabel([int] $Index, [int] $From) {
    $label = "line $($script:fileLineOf[$Index])"
    if ($script:sourceOfLine[$Index] -ne $script:sourceOfLine[$From]) { $label += " of $($script:sources[$script:sourceOfLine[$Index]].File)" }
    $label
}

# Reads the YAML frontmatter at the top of the file, if there is one. Returns the values as text,
# exactly as typed, so a release such as 1.0 is never read as a number, and the index of the closing line.
function Read-Frontmatter([string[]] $Lines, [string[]] $Fields, [string[]] $ListFields = @(), [string[]] $OptionalFields = @(), [string[]] $RecordFields = @()) {
    $allFields = @($Fields) + @($OptionalFields) + @($ListFields) + @($RecordFields)
    $fieldLines = @{}
    $itemLines = @{}
    if ($Lines.Length -eq 0 -or $Lines[0].TrimEnd() -cne '---') { return $null }
    $end = -1
    for ($n = 1; $n -lt $Lines.Length; $n++) {
        if ($Lines[$n].TrimEnd() -ceq '---') { $end = $n; break }
    }
    $values = [ordered] @{}
    if ($end -lt 0) {
        # Without the closing line, nothing after it can be checked sensibly.
        Add-Problem 1 'The frontmatter has no closing --- line. Add one after the last field.'
        return @{ Values = $values; End = $Lines.Length - 1; FieldLines = $fieldLines; ItemLines = $itemLines }
    }
    try {
        Import-Module powershell-yaml -ErrorAction Stop
    } catch {
        throw 'Reading frontmatter needs the powershell-yaml module. Install it in PowerShell 7 with: Install-Module -Name powershell-yaml -Scope CurrentUser'
    }
    $yaml = [YamlDotNet.RepresentationModel.YamlStream]::new()
    try {
        $yaml.Load([IO.StringReader]::new(($Lines[1..($end - 1)] -join "`n")))
    } catch {
        $problem = $_.Exception
        while ($problem.InnerException) { $problem = $problem.InnerException }
        $line = 2
        if ($problem.PSObject.Properties['Start'] -and $problem.Start) { $line = [int] $problem.Start.Line + 1 }
        $reason = $problem.Message -replace '^\(Line: [^)]*\): ', ''
        Add-Problem $line "The frontmatter is not valid YAML: $reason"
        return @{ Values = $values; End = $end; FieldLines = $fieldLines; ItemLines = $itemLines }
    }
    if ($end -gt 1 -and $yaml.Documents.Count -gt 0) {
        $root = $yaml.Documents[0].RootNode
        if ($root -isnot [YamlDotNet.RepresentationModel.YamlMappingNode]) {
            Add-Problem 2 "The frontmatter must be a list of fields, such as 'title: Server Installation'."
            return @{ Values = $values; End = $end; FieldLines = $fieldLines; ItemLines = $itemLines }
        }
        foreach ($entry in $root.Children.GetEnumerator()) {
            $line = [int] $entry.Key.Start.Line + 1
            $name = [string] $entry.Key
            if ($allFields -cnotcontains $name) {
                Add-Problem $line "Unknown field '$name'. The fields are $($allFields -join ', ')."
                continue
            }
            $fieldLines[$name] = $line
            $value = $entry.Value
            if ($RecordFields -ccontains $name) {
                # A list of entries, each a set of single-line values, such as one revision per entry.
                $records = [Collections.Generic.List[object]]::new()
                $recordLines = [Collections.Generic.List[int]]::new()
                $valid = $value -is [YamlDotNet.RepresentationModel.YamlSequenceNode] -and @($value.Children).Count -gt 0
                if ($valid) {
                    foreach ($item in $value.Children) {
                        if ($item -isnot [YamlDotNet.RepresentationModel.YamlMappingNode]) { $valid = $false; break }
                        $record = [ordered] @{}
                        foreach ($pair in $item.Children.GetEnumerator()) {
                            $text = if ($pair.Value -is [YamlDotNet.RepresentationModel.YamlScalarNode]) { [string] $pair.Value.Value } else { $null }
                            if ($null -eq $text -or $text -match '[\r\n]') {
                                Add-Problem ([int] $pair.Key.Start.Line + 1) "'$([string] $pair.Key)' in '$name' must be a single line of text."
                                $text = ''
                            }
                            $record[[string] $pair.Key] = $text
                        }
                        $records.Add($record)
                        $recordLines.Add([int] $item.Start.Line + 1)
                    }
                }
                if (-not $valid) {
                    Add-Problem $line "'$name' must be a list of entries, each starting with '- ', such as '- revision: A'."
                    continue
                }
                $values[$name] = $records.ToArray()
                $itemLines[$name] = $recordLines.ToArray()
                continue
            }
            if ($ListFields -ccontains $name) {
                # A list of file names, one per line, each starting with "- ".
                $items = @()
                if ($value -is [YamlDotNet.RepresentationModel.YamlSequenceNode]) {
                    $items = @($value.Children | Where-Object { $_ -is [YamlDotNet.RepresentationModel.YamlScalarNode] -and $_.Value -and $_.Value -notmatch '[\r\n]' })
                }
                if ($items.Count -eq 0 -or $items.Count -ne @($value.Children).Count) {
                    Add-Problem $line "'$name' must be a list of file names, each on its own line starting with '- '."
                    continue
                }
                $values[$name] = @($items | ForEach-Object { [string] $_.Value })
                $itemLines[$name] = @($items | ForEach-Object { [int] $_.Start.Line + 1 })
                continue
            }
            $text = ''
            if ($value -is [YamlDotNet.RepresentationModel.YamlScalarNode]) {
                $text = [string] $value.Value
                # Plain ~ and null mean "no value" in YAML.
                if ($value.Style -eq 'Plain' -and $text -in '~', 'null', 'Null', 'NULL') { $text = '' }
            }
            if ($value -isnot [YamlDotNet.RepresentationModel.YamlScalarNode] -or
                [string]::IsNullOrWhiteSpace($text) -or $text -match '[\r\n]') {
                Add-Problem $line "'$name' must be a single line of text."
                $values[$name] = $null
                continue
            }
            $values[$name] = $text
        }
    }
    foreach ($field in $Fields) {
        if (-not $values.Contains($field)) {
            Add-Problem 1 "The frontmatter has no '$field'. Add a line such as '${field}: ...' between the --- lines."
        }
    }
    @{ Values = $values; End = $end; FieldLines = $fieldLines; ItemLines = $itemLines }
}

# The styles in a Word file's styles.xml, by ID.
function Get-WordStyle([string] $DocxPath, [string] $Label) {
    $zip = [IO.Compression.ZipFile]::OpenRead($DocxPath)
    try {
        if (-not $zip.GetEntry('word/styles.xml')) { throw "$Label has no styles." }
        $part = Read-Part $zip 'word/styles.xml'
    } finally { $zip.Dispose() }
    $styleNs = Get-WordNamespace $part
    $found = [Collections.Generic.Dictionary[string, Xml.XmlElement]]::new([StringComparer]::Ordinal)
    foreach ($node in $part.SelectNodes('/w:styles/w:style', $styleNs)) { $found[$node.GetAttribute('styleId', $script:wordNs)] = $node }
    , $found
}

# A template supplement is a group's own styles, in supplement.json and a Word file beside the template JSON. Its styles
# and feature map win over the template's. Returns $null when there is none. Anything wrong with it is a setup problem,
# like a broken template, so it stops at once. See "Template supplements" in CLAUDE.md.
function Read-Supplement([string] $ConfigDir, [string] $Template, $Config) {
    $path = Join-Path $ConfigDir 'supplement.json'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return $null }
    try {
        $data = Get-Content -Raw -LiteralPath $path | ConvertFrom-Json -AsHashtable
    } catch { throw "The template supplement supplement.json is not valid JSON. $($_.Exception.Message)" }
    if ($data -isnot [Collections.IDictionary]) { throw 'The template supplement supplement.json must hold a JSON object.' }
    foreach ($key in $data.Keys) {
        if ($key -cnotin 'styleFile', 'copyStyles', 'styles') {
            throw "The template supplement has an unknown setting '$key'. It can have styleFile, copyStyles and styles."
        }
    }
    $styleFile = if ($data.Contains('styleFile')) { [string] $data['styleFile'] } else { 'supplement.docx' }
    $docx = if ([IO.Path]::IsPathRooted($styleFile)) { $styleFile } else { Join-Path $ConfigDir $styleFile }
    if (-not (Test-Path -LiteralPath $docx -PathType Leaf)) { throw "The template supplement names $styleFile, but there is no such file beside it." }
    $features = if ($data.Contains('styles')) { $data['styles'] } else { @{} }
    if ($features -isnot [Collections.IDictionary]) { throw "The template supplement's styles must map each feature to a style, such as { `"horizontalLine`": `"GroupDivider`" }." }
    $wanted = @(if ($data.Contains('copyStyles')) { $data['copyStyles'] })
    foreach ($id in $wanted + @($features.Values | ForEach-Object { $_ })) {
        if ($id -isnot [string] -or $id -notmatch '^[^''"<>&]+$') { throw "The template supplement has a style ID that is not a plain name: '$id'." }
    }

    $supplementStyles = Get-WordStyle $docx $styleFile
    $templateStyles = Get-WordStyle $Template 'The template'
    $templateIdsByName = @{}
    foreach ($id in $templateStyles.Keys) {
        $nameNode = $templateStyles[$id].SelectSingleNode('w:name', (Get-WordNamespace $templateStyles[$id].OwnerDocument))
        if ($nameNode) { $templateIdsByName[$nameNode.GetAttribute('val', $script:wordNs).ToLowerInvariant()] = $id }
    }

    # The listed styles, then anything they are based on or linked to that the template lacks.
    $copy = [Collections.Generic.List[string]]::new()
    $queue = [Collections.Generic.Queue[string]]::new([string[]] $wanted)
    while ($queue.Count -gt 0) {
        $id = $queue.Dequeue()
        if ($copy.Contains($id)) { continue }
        if (-not $supplementStyles.ContainsKey($id)) { throw "The template supplement copies a style '$id', but $styleFile has no style with that ID." }
        $node = $supplementStyles[$id]
        $nodeNs = Get-WordNamespace $node.OwnerDocument
        $type = $node.GetAttribute('type', $script:wordNs)
        if ($type -notin 'paragraph', 'character') {
            throw "The template supplement copies '$id', a $type style. Only paragraph and character styles can be copied so far."
        }
        if ($node.SelectSingleNode('w:pPr/w:numPr', $nodeNs)) {
            throw "The template supplement copies '$id', a list style with numbering. Copying list styles is not supported yet."
        }
        $nameNode = $node.SelectSingleNode('w:name', $nodeNs)
        if ($nameNode) {
            $name = $nameNode.GetAttribute('val', $script:wordNs)
            $sameName = $templateIdsByName[$name.ToLowerInvariant()]
            if ($sameName -and $sameName -cne $id) {
                throw "The template supplement's style '$id' is named '$name', like the template's style '$sameName'. Give it the ID '$sameName' to override that style, or another name to add a new one."
            }
        }
        $copy.Add($id)
        foreach ($link in 'basedOn', 'next', 'link') {
            $linkNode = $node.SelectSingleNode("w:$link", $nodeNs)
            if (-not $linkNode) { continue }
            $other = $linkNode.GetAttribute('val', $script:wordNs)
            if ($templateStyles.ContainsKey($other) -or $copy.Contains($other)) { continue }
            if (-not $supplementStyles.ContainsKey($other)) {
                throw "The template supplement's style '$id' refers to '$other' ($link), which neither the template nor $styleFile has."
            }
            $queue.Enqueue($other)
        }
    }

    # Anything the converter formats can be mapped, including features the template's JSON does not mention.
    $known = @($Config.styles.PSObject.Properties.Name) + @('body', 'headings', 'bullet', 'steps', 'listText', 'command', 'code',
        'note', 'caution', 'warning', 'checklist', 'link', 'table', 'cell', 'image', 'tableCaption', 'figureCaption', 'tocEntries',
        'exhibitEntries', 'horizontalLine')
    $overridesFeatures = [Collections.Generic.List[string]]::new()
    $addsFeatures = [Collections.Generic.List[string]]::new()
    foreach ($feature in @($features.Keys | Sort-Object)) {
        if ($feature -cnotin $known) {
            throw "The template supplement maps '$feature', which the converter does not format. Check the spelling against the template's JSON."
        }
        foreach ($id in @($features[$feature])) {
            if (-not $templateStyles.ContainsKey($id) -and -not $copy.Contains($id)) {
                throw "The template supplement maps $feature to '$id', which neither the template nor copyStyles has. Add '$id' to copyStyles."
            }
        }
        if ($Config.styles.PSObject.Properties.Name -ccontains $feature) { $overridesFeatures.Add($feature) } else { $addsFeatures.Add($feature) }
        $Config.styles | Add-Member -NotePropertyName $feature -NotePropertyValue $features[$feature] -Force
    }

    $nodes = @{}
    foreach ($id in $copy) { $nodes[$id] = $supplementStyles[$id] }
    [pscustomobject] @{
        Copy = $copy.ToArray()
        Nodes = $nodes
        Summary = [ordered] @{
            file = 'supplement.json'
            overridesStyles = @($copy | Where-Object { $templateStyles.ContainsKey($_) } | Sort-Object)
            addsStyles = @($copy | Where-Object { -not $templateStyles.ContainsKey($_) } | Sort-Object)
            overridesFeatures = $overridesFeatures.ToArray()
            addsFeatures = $addsFeatures.ToArray()
        }
    }
}

# One line for people, saying what the supplement changed.
function Format-SupplementSummary($Summary) {
    $parts = [Collections.Generic.List[string]]::new()
    if ($Summary.overridesStyles.Count) { $parts.Add("overrides the styles $($Summary.overridesStyles -join ', ')") }
    if ($Summary.addsStyles.Count) { $parts.Add("adds the styles $($Summary.addsStyles -join ', ')") }
    if ($Summary.overridesFeatures.Count) { $parts.Add("changes the style used for $($Summary.overridesFeatures -join ', ')") }
    if ($Summary.addsFeatures.Count) { $parts.Add("adds a style for $($Summary.addsFeatures -join ', ')") }
    if ($parts.Count -eq 0) { return 'Used the template supplement, which changes nothing.' }
    "Used the template supplement, which $($parts -join '; ')."
}

$mdPath = (Resolve-Path -LiteralPath $Markdown).ProviderPath
$mdName = [IO.Path]::GetFileName($mdPath)
$mdDir = [IO.Path]::GetDirectoryName($mdPath)
if ($ReviewFile -and $NoReviewFile) { throw 'Use -ReviewFile or -NoReviewFile, not both.' }
$defaultReviewFile = [IO.Path]::ChangeExtension($mdPath, '.review.yaml')
$reviewPath = $null
if ($ReviewFile) {
    if (-not (Test-Path -LiteralPath $ReviewFile -PathType Leaf)) { throw "The review sidecar was not found: $ReviewFile" }
    $reviewPath = (Resolve-Path -LiteralPath $ReviewFile).ProviderPath
} elseif (Test-Path -LiteralPath $defaultReviewFile -PathType Leaf) {
    $reviewPath = $defaultReviewFile
} elseif (-not $NoReviewFile) {
    $message = "No review sidecar was found at '$defaultReviewFile'."
    if ($Check) {
        throw "$message Use -ReviewFile to select one, or -NoReviewFile to check without sidecar exclusions."
    }
    if ([Console]::IsInputRedirected) {
        throw "$message This run has no interactive prompt. Use -ReviewFile to select one, or -NoReviewFile to proceed without sidecar exclusions."
    }
    $choices = [System.Management.Automation.Host.ChoiceDescription[]] @(
        [System.Management.Automation.Host.ChoiceDescription]::new('&Proceed', 'Convert without sidecar exclusions.')
        [System.Management.Automation.Host.ChoiceDescription]::new('&Cancel', 'Stop without creating a Word file.')
    )
    try {
        $answer = $Host.UI.PromptForChoice('Review sidecar not found', "$message Proceed without sidecar exclusions?", $choices, 1)
    } catch {
        throw "$message This host cannot prompt. Use -ReviewFile to select one, or -NoReviewFile to proceed without sidecar exclusions."
    }
    if ($answer -ne 0) { throw 'Conversion cancelled because no review sidecar was selected.' }
}
$configPath = (Resolve-Path -LiteralPath $TemplateConfig).ProviderPath
$configDir = [IO.Path]::GetDirectoryName($configPath)
$config = Get-Content -Raw -LiteralPath $configPath | ConvertFrom-Json
$templateInput = $config.template
if (-not [IO.Path]::IsPathRooted($templateInput)) { $templateInput = Join-Path $configDir $templateInput }
$template = (Resolve-Path -LiteralPath $templateInput).ProviderPath
if ($Check) {
    $templateZip = [IO.Compression.ZipFile]::OpenRead($template)
    try {
        $templateDoc = Read-Part $templateZip 'word/document.xml'
        $templateNs = Get-WordNamespace $templateDoc
        $contents = @(Find-BodyMarker -Document $templateDoc -Ns $templateNs -Name $config.bookmarks.contents)
        if ($contents.Count -ne 1) { throw "Expected one body paragraph with bookmark '$($config.bookmarks.contents)'." }
        Assert-CoverSection $contents[0] $templateNs
    } finally { $templateZip.Dispose() }
}
$supplement = if ($NoSupplement) { $null } else { Read-Supplement -ConfigDir $configDir -Template $template -Config $config }
if (-not $Output) { $Output = [IO.Path]::ChangeExtension($mdPath, '.docx') }
$lines = [IO.File]::ReadAllLines($mdPath, $utf8)
$metadataFields = 'title', 'release', 'marking'
$frontmatterOptional = @('status') + @($optionalMetadataTags.Keys)
$recordFields = @()
# A posted template names its own fields. Only those in requiredFields must be given; the revision and release
# date come from the last revision, never from fields of their own.
$fieldMode = [bool] $config.PSObject.Properties['requiredFields']
$derivedFields = @()
if ($fieldMode) {
    $metadataFields = @($config.requiredFields)
    if ($config.PSObject.Properties['derivedFields']) { $derivedFields = @($config.derivedFields.PSObject.Properties.Name) }
    $optionalMetadataTags = [ordered] @{}
    foreach ($mapping in $config.metadataTags.PSObject.Properties) {
        if ($metadataFields -cnotcontains $mapping.Name) { $optionalMetadataTags[$mapping.Name] = $mapping.Value }
    }
    $frontmatterOptional = @('status') + @($optionalMetadataTags.Keys | Where-Object { $derivedFields -cnotcontains $_ })
    $recordFields = @('revisions')
}
$frontmatter = Read-Frontmatter -Lines $lines -Fields $metadataFields -ListFields 'sections', 'appendices' -OptionalFields $frontmatterOptional -RecordFields $recordFields
$metadataPath = $null
$values = $null
if ($frontmatter) {
    # Two sources could disagree, so a document must use only one.
    $companion = $Metadata
    if (-not $companion) { $companion = [IO.Path]::ChangeExtension($mdPath, '.metadata.json') }
    if ($Metadata -or (Test-Path -LiteralPath $companion)) {
        Add-Problem $null "The document has frontmatter and also a metadata file, $([IO.Path]::GetFileName($companion)). Use one or the other. Delete the metadata file to use the frontmatter."
    }
    $values = [pscustomobject] $frontmatter.Values
    if ($fieldMode -and $frontmatter.Values.Contains('revisions') -and $frontmatter.Values['revisions']) {
        $latest = @($frontmatter.Values['revisions'])[-1]
        foreach ($field in $derivedFields) {
            $column = $config.derivedFields.$field
            if ($latest.Contains($column) -and $latest[$column]) { $values | Add-Member -NotePropertyName $field -NotePropertyValue $latest[$column] -Force }
        }
    }
    # A draft is marked as one on every page. Leaving status out means a finished document.
    if ($frontmatter.Values.Contains('status') -and $frontmatter.Values['status'] -and $frontmatter.Values['status'] -cne 'draft') {
        Add-Problem $frontmatter.FieldLines['status'] "'status' can only be draft. Remove the line for a finished document."
    }
    # The frontmatter is not part of the document. Blank lines keep every later line number the same.
    for ($n = 0; $n -le $frontmatter.End; $n++) { $lines[$n] = '' }
} else {
    if (-not $Metadata) { $Metadata = [IO.Path]::ChangeExtension($mdPath, '.metadata.json') }
    if (-not (Test-Path -LiteralPath $Metadata)) {
        Add-Problem $null "The document has no frontmatter, and there is no metadata file beside it. Add frontmatter with $($metadataFields -join ', ') at the top of the file."
    } else {
        $metadataPath = (Resolve-Path -LiteralPath $Metadata).ProviderPath
        $metadataName = [IO.Path]::GetFileName($metadataPath)
        try {
            $values = Get-Content -Raw -LiteralPath $metadataPath | ConvertFrom-Json
        } catch {
            Add-Problem $null "The metadata file is not valid JSON. $($_.Exception.Message)" -File $metadataName
        }
        if ($values) {
            foreach ($key in ($metadataFields + @($optionalMetadataTags.Keys))) {
                if ($optionalMetadataTags.Contains($key) -and $values.PSObject.Properties.Name -notcontains $key) { continue }
                if ($values.PSObject.Properties.Name -notcontains $key -or $values.$key -isnot [string] -or
                    [string]::IsNullOrWhiteSpace($values.$key) -or $values.$key -match '[\r\n]') {
                    Add-Problem $null "'$key' must contain a single line of text." -File $metadataName
                }
            }
            if ($values.PSObject.Properties.Name -contains 'status' -and $values.status -cne 'draft') {
                Add-Problem $null "'status' can only be draft. Remove it for a finished document." -File $metadataName
            }
        }
    }
}
$destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
if (-not $Check) {
    foreach ($inputPath in @($mdPath, $configPath, $metadataPath, $template)) {
        if ($destination -ieq $inputPath) { throw 'The output path must differ from every input path.' }
    }
    if ([IO.Path]::GetExtension($destination) -ine '.docx') { throw 'Specify a .docx output path.' }
    if ((Test-Path -LiteralPath $destination) -and -not $Force) {
        throw "Output exists. Specify -Force to replace it: $destination"
    }
}
Assert-HeadingConfig $config
# A posted template's layout, when its config describes one.
$postedLayout = $config.PSObject.Properties['layout'] -and $config.layout -eq 'posted'
$chapterCaptions = $config.captions.PSObject.Properties['numbering'] -and $config.captions.numbering -eq 'chapter'
$familyAppendices = $config.PSObject.Properties['appendices'] -and $config.appendices -and $config.appendices.families
foreach ($kind in 'table', 'figure') {
    if ($config.captions.$kind.label -notmatch '^[A-Za-z][A-Za-z0-9_]*$' -or
        $config.captions.$kind.position -notin 'above', 'below') {
        throw "Use a one-word Word caption label and an above or below position for $kind."
    }
}
if ($config.captions.table.label -ieq $config.captions.figure.label) { throw 'Table and figure labels must differ.' }

$headingPattern = '^(#+)[ \t]+(.+)$'
$imagePattern = '^!\[(?<alt>[^\]]*)\]\((?:<(?<source>[^>]+)>|(?<source>[^)\s]+))(?:[ \t]+(?:"[^"]*"|''[^'']*''))?\)$'
$imageStartPattern = '(?<!\\)!\[[^\]]*\][\[(]'
# Markdown that this converter cannot show in Word. Each one stops the conversion, so it never appears as stray text.
$horizontalLinePattern = '^([-*_])(?:[ \t]*\1){2,}[ \t]*$'
$underlinePattern = '^(?:=+|-+)[ \t]*$'
$footnotePattern = '\[\^[^\]]+\]'
# A tag such as <u> or </span>. Web and email addresses in angle brackets are Markdown, not HTML.
$htmlPattern = '</?[A-Za-z][A-Za-z0-9-]*(?:[ \t][^<>]*)?/?>'

# Returns the message for Markdown in a line of text that cannot be converted, or nothing.
function Get-UnsupportedText([string] $Text) {
    $plain = $Text -replace '\x60[^\x60]+\x60', ''
    if ($plain -match $footnotePattern) { return 'Footnotes are not supported yet. Put the note in the text instead.' }
    if ($plain -match '<!--.*?(?:-->|$)') {
        $comment = $Matches[0].Trim()
        if ($comment -match '^<!--\s*(?:pagebreak|landscape-begin|landscape-end|word-exclude-begin|word-exclude-end)\s*-->$') {
            return "Put $comment on a line of its own, with nothing else on the line."
        }
        return "The converter does not know the comment $comment. The comments it knows are <!-- pagebreak -->, <!-- landscape-begin --> and <!-- landscape-end -->."
    }
    if ($plain -match $htmlPattern) { return "HTML is not supported: $($Matches[0]). Use Markdown instead." }
    Get-LinkProblem $plain
}
$paragraph = [Collections.Generic.List[string]]::new()
$itemPattern = '^(?<indent> *)(?:(?<number>[0-9]{1,9})[.)]|(?<bullet>[-*+]))(?:(?<space>[ ]{1,4})(?<text>.*))?$'
$fencePattern = '^(?<indent> {0,3})(?<mark>\x60{3,}|~{3,})'
$notePattern = '^(?i:(?<kind>note|caution|warning)):[ \t]+\S'

# Returns whether a line closes the code block that the given fence opened.
function Test-FenceEnd([string] $Line, [string] $Mark) {
    $Line.Trim() -match ('^' + [regex]::Escape($Mark.Substring(0, 1)) + '{' + $Mark.Length + ',}$')
}

# Removes text that is kept out of Word, such as a contents list for people reading the Markdown file.
# The lines are blanked, not removed, so every later line number stays the same. Markers inside a code
# block are ordinary text. A marker without its partner is reported, and nothing is left out for it,
# because a missing end would otherwise drop the rest of the file without a word.
function Skip-ExcludedText([string[]] $Lines, [int] $First, [int] $Last) {
    $markerPattern = '^<!--\s*word-exclude-(?<end>begin|end)\s*-->$'
    $fenceMark = $null
    $begin = -1
    for ($n = $First; $n -le $Last; $n++) {
        $text = $Lines[$n].Trim()
        if ($fenceMark) {
            if (Test-FenceEnd $text $fenceMark) { $fenceMark = $null }
        } elseif ($text -match '^(?<mark>\x60{3,}|~{3,})') {
            $fenceMark = $Matches['mark']
        } elseif ($text -match $markerPattern) {
            if ($Matches['end'] -eq 'begin') {
                if ($begin -ge 0) {
                    Add-Problem ($begin + 1) 'This <!-- word-exclude-begin --> line has no <!-- word-exclude-end --> line before the next begin line. Add one where the left-out text ends.'
                    $Lines[$begin] = ''
                }
                $begin = $n
            } elseif ($begin -lt 0) {
                Add-Problem ($n + 1) 'This <!-- word-exclude-end --> line has no <!-- word-exclude-begin --> line above it.'
                $Lines[$n] = ''
            } else {
                for ($k = $begin; $k -le $n; $k++) { $Lines[$k] = '' }
                $begin = -1
            }
        }
    }
    if ($begin -ge 0) {
        Add-Problem ($begin + 1) 'This <!-- word-exclude-begin --> line has no <!-- word-exclude-end --> line after it, so the rest of the file would be left out of Word. Add one where the left-out text ends.'
        $Lines[$begin] = ''
    }
}

function Get-ReviewProperty($Node, [string] $Name) {
    if ($Node -isnot [YamlDotNet.RepresentationModel.YamlMappingNode]) { return }
    foreach ($entry in $Node.Children.GetEnumerator()) {
        if ($entry.Key -is [YamlDotNet.RepresentationModel.YamlScalarNode] -and $entry.Key.Value -ceq $Name) {
            return ,$entry.Value
        }
    }
}

function Get-ReviewScalar($Node, [string] $Name, [string] $Path, [switch] $AllowEmpty) {
    if ($Node -isnot [YamlDotNet.RepresentationModel.YamlScalarNode]) {
        throw "Review sidecar '$Path': '$Name' must be a text value."
    }
    $value = [string] $Node.Value
    if (!$AllowEmpty -and [string]::IsNullOrWhiteSpace($value)) {
        throw "Review sidecar '$Path': '$Name' must not be empty."
    }
    $value
}

# A sidecar entry identifies an exact, unique, whole-line span in one source file. Blank matched lines
# rather than removing them, so diagnostics retain their original line numbers.
function Apply-ReviewSidecar([string] $Path, [string[]] $Lines, $Sources) {
    if (!$Path) { return @() }
    try { Import-Module powershell-yaml -ErrorAction Stop }
    catch { throw "Reading review sidecars needs the powershell-yaml module. Install it in PowerShell 7 with: Install-Module -Name powershell-yaml -Scope CurrentUser" }

    $sidecarName = [IO.Path]::GetFileName($Path)
    try {
        $yaml = [YamlDotNet.RepresentationModel.YamlStream]::new()
        $yaml.Load([IO.StringReader]::new([IO.File]::ReadAllText($Path, $utf8)))
    } catch {
        $problem = $_.Exception
        while ($problem.InnerException) { $problem = $problem.InnerException }
        throw "Review sidecar '$sidecarName' is not valid YAML. $($problem.Message)"
    }
    if ($yaml.Documents.Count -ne 1) { throw "Review sidecar '$sidecarName' must contain one YAML document." }
    $root = $yaml.Documents[0].RootNode
    if ($root -isnot [YamlDotNet.RepresentationModel.YamlMappingNode]) { throw "Review sidecar '$sidecarName' must be a YAML mapping." }
    foreach ($entry in $root.Children.GetEnumerator()) {
        if ($entry.Key -isnot [YamlDotNet.RepresentationModel.YamlScalarNode] -or $entry.Key.Value -cnotin 'version', 'exclusions', 'comments') {
            throw "Review sidecar '$sidecarName' has an unknown top-level field. Use only 'version', 'exclusions', and 'comments'."
        }
    }
    $version = Get-ReviewScalar (Get-ReviewProperty $root 'version') 'version' $sidecarName
    if ($version -cne '1') { throw "Review sidecar '$sidecarName' uses unsupported version '$version'. Expected version 1." }
    $entries = Get-ReviewProperty $root 'exclusions'
    if ($entries -isnot [YamlDotNet.RepresentationModel.YamlSequenceNode]) { throw "Review sidecar '$sidecarName': 'exclusions' must be a list." }
    $comments = Get-ReviewProperty $root 'comments'
    if ($null -ne $comments -and $comments -isnot [YamlDotNet.RepresentationModel.YamlSequenceNode]) { throw "Review sidecar '$sidecarName': 'comments' must be a list." }

    $ids = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $pathComparison = if ($IsWindows) { [StringComparison]::OrdinalIgnoreCase } else { [StringComparison]::Ordinal }
    $excludedLines = [Collections.Generic.HashSet[int]]::new()
    $applied = [Collections.Generic.List[string]]::new()
    foreach ($entry in $entries.Children) {
        if ($entry -isnot [YamlDotNet.RepresentationModel.YamlMappingNode]) { throw "Review sidecar '$sidecarName': each exclusion must be a mapping." }
        foreach ($property in $entry.Children.GetEnumerator()) {
            if ($property.Key -isnot [YamlDotNet.RepresentationModel.YamlScalarNode] -or $property.Key.Value -cnotin 'id', 'file', 'match') {
                throw "Review sidecar '$sidecarName': exclusion entries use only 'id', 'file', and 'match'."
            }
        }
        $id = Get-ReviewScalar (Get-ReviewProperty $entry 'id') 'id' $sidecarName
        if ($id -notmatch '^[A-Za-z0-9][A-Za-z0-9._-]*$') { throw "Review sidecar '$sidecarName': exclusion id '$id' may contain only letters, numbers, dots, underscores and hyphens." }
        if (!$ids.Add($id)) { throw "Review sidecar '$sidecarName': exclusion id '$id' is repeated." }
        $file = (Get-ReviewScalar (Get-ReviewProperty $entry 'file') 'file' $sidecarName) -replace '\\', '/'
        if ([IO.Path]::IsPathRooted($file)) { throw "Review sidecar '$sidecarName': exclusion '$id' must use a path relative to the Markdown file." }
        $matchText = Get-ReviewScalar (Get-ReviewProperty $entry 'match') 'match' $sidecarName
        $matchLines = @($matchText.Replace("`r`n", "`n").Replace("`r", "`n").Split("`n"))
        if ($matchLines.Count -gt 1 -and $matchLines[-1] -ceq '') { $matchLines = @($matchLines[0..($matchLines.Count - 2)]) }
        if (!$matchLines.Count -or @($matchLines | Where-Object { ![string]::IsNullOrWhiteSpace($_) }).Count -eq 0) {
            throw "Review sidecar '$sidecarName': exclusion '$id' must match at least one nonblank line."
        }
        $targetPath = [IO.Path]::GetFullPath((Join-Path $mdDir $file))
        $sourceIndex = -1
        for ($source = 0; $source -lt $Sources.Count; $source++) {
            if ([IO.Path]::GetFullPath($Sources[$source].Path).Equals($targetPath, $pathComparison)) { $sourceIndex = $source; break }
        }
        if ($sourceIndex -lt 0) { throw "Review sidecar '$sidecarName': exclusion '$id' names '$file', which is not part of this document." }
        $first = $Sources[$sourceIndex].First
        $last = if ($sourceIndex + 1 -lt $Sources.Count) { $Sources[$sourceIndex + 1].First - 1 } else { $Lines.Length - 1 }
        $matches = [Collections.Generic.List[int]]::new()
        for ($start = $first; $start -le ($last - $matchLines.Count + 1); $start++) {
            $same = $true
            for ($offset = 0; $offset -lt $matchLines.Count; $offset++) {
                if ($Lines[$start + $offset] -cne $matchLines[$offset]) { $same = $false; break }
            }
            if ($same) { $matches.Add($start) }
        }
        if ($matches.Count -eq 0) { throw "Review sidecar '$sidecarName': exclusion '$id' no longer matches text in '$file'. Update or remove the stale entry." }
        if ($matches.Count -gt 1) { throw "Review sidecar '$sidecarName': exclusion '$id' matches more than once in '$file'. Make the matched text unique." }
        $start = $matches[0]
        for ($offset = 0; $offset -lt $matchLines.Count; $offset++) {
            $line = $start + $offset
            if (!$excludedLines.Add($line)) { throw "Review sidecar '$sidecarName': exclusion '$id' overlaps another exclusion." }
        }
        for ($offset = 0; $offset -lt $matchLines.Count; $offset++) { $Lines[$start + $offset] = '' }
        $applied.Add($id)
    }
    $applied.ToArray()
}
# A long document can be split into parts. The main file lists them under 'sections' in its frontmatter, and they are
# read as one document, so numbers and names work across all of them. Every line keeps its own file and line number.
$sources = [Collections.Generic.List[object]]::new()
$sources.Add(@{ File = $mdName; Dir = $mdDir; First = 0; Path = $mdPath })
$allLines = [Collections.Generic.List[string]]::new([string[]] $lines)
$sourceList = [Collections.Generic.List[int]]::new()
$numberList = [Collections.Generic.List[int]]::new()
for ($n = 0; $n -lt $lines.Length; $n++) { $sourceList.Add(0); $numberList.Add($n + 1) }
$hasParts = $frontmatter -and $frontmatter.Values.Contains('sections')
$listed = @{ $mdPath = $true }
foreach ($group in 'sections', 'appendices') {
    if (!$frontmatter -or !$frontmatter.Values.Contains($group)) { continue }
    $entries = @($frontmatter.Values[$group])
    for ($k = 0; $k -lt $entries.Count; $k++) {
        $entry = $entries[$k]
        $entryLine = $frontmatter.ItemLines[$group][$k]
        $partPath = [IO.Path]::GetFullPath($entry, $mdDir)
        if ($partPath -ieq $mdPath) {
            Add-Problem $entryLine "'$entry' is the main file itself. List only the parts."
            continue
        }
        if ($listed.ContainsKey($partPath)) {
            Add-Problem $entryLine "'$entry' is listed more than once. Each part can appear only once."
            continue
        }
        $listed[$partPath] = $true
        if (-not (Test-Path -LiteralPath $partPath -PathType Leaf)) {
            Add-Problem $entryLine "The part '$entry' was not found. Paths are relative to $mdName."
            continue
        }
        $partLines = [IO.File]::ReadAllLines($partPath, $utf8)
        $display = [IO.Path]::GetRelativePath($mdDir, $partPath) -replace '\\', '/'
        if ($partLines.Length -gt 0 -and $partLines[0].TrimEnd() -ceq '---') {
            # Only the main file has frontmatter. Leave this out, so the rest of the part can still be checked.
            Add-Problem 1 "Only the main file, $mdName, has frontmatter. Move these fields there, or remove them." -File $display
            $close = 0
            for ($m = 1; $m -lt $partLines.Length; $m++) { if ($partLines[$m].TrimEnd() -ceq '---') { $close = $m; break } }
            for ($m = 0; $m -le $close; $m++) { $partLines[$m] = '' }
        }
        $sources.Add(@{ File = $display; Dir = [IO.Path]::GetDirectoryName($partPath); First = $allLines.Count; Appendix = $group -eq 'appendices'; Path = $partPath })
        for ($m = 0; $m -lt $partLines.Length; $m++) {
            $allLines.Add($partLines[$m])
            $sourceList.Add($sources.Count - 1)
            $numberList.Add($m + 1)
        }
    }
}
$lines = $allLines.ToArray()
$sourceOfLine = $sourceList.ToArray()
$fileLineOf = $numberList.ToArray()
$fileStarts = [Collections.Generic.HashSet[int]]::new()
for ($k = 0; $k -lt $sources.Count; $k++) {
    $last = if ($k + 1 -lt $sources.Count) { $sources[$k + 1].First - 1 } else { $lines.Length - 1 }
    if ($k -gt 0) { [void] $fileStarts.Add($sources[$k].First) }
    Skip-ExcludedText -Lines $lines -First $sources[$k].First -Last $last
}
$reviewExclusions = @(Apply-ReviewSidecar -Path $reviewPath -Lines $lines -Sources $sources)
# Links can be defined anywhere in a file, as [label]: address lines, and used as [text][label] or [label].
# The definitions are read first, then blanked, so they do not appear in Word and line numbers stay the same.
$definitionPattern = '^ {0,3}\[(?<label>[^\]\[^@][^\]\[]*)\]:[ \t]*(?:<(?<url>[^<>]*)>|(?<url>\S+))(?:[ \t]+(?:"[^"]*"|''[^'']*''|\([^)]*\)))?[ \t]*$'
for ($k = 0; $k -lt $sources.Count; $k++) {
    $last = if ($k + 1 -lt $sources.Count) { $sources[$k + 1].First - 1 } else { $lines.Length - 1 }
    $fenceMark = $null
    $afterBreak = $true
    for ($n = $sources[$k].First; $n -le $last; $n++) {
        $text = $lines[$n].Trim()
        if ($fenceMark) {
            if (Test-FenceEnd $text $fenceMark) { $fenceMark = $null }
            continue
        }
        if ($text -match '^(?<mark>\x60{3,}|~{3,})') { $fenceMark = $Matches['mark']; continue }
        # A definition cannot interrupt a paragraph, as in the VS Code preview.
        if ($afterBreak -and $lines[$n] -match $definitionPattern) {
            $key = ConvertTo-LinkLabel $Matches['label']
            $url = $Matches['url']
            if ($linkDefinitions.ContainsKey($key) -and $linkDefinitions[$key] -ne $url) {
                Add-Problem ($n + 1) "The link [$($Matches['label'])] is already defined with a different address. Give one of them another name."
            } elseif (-not $linkDefinitions.ContainsKey($key)) {
                $linkDefinitions[$key] = $url
            }
            $lines[$n] = ''
            continue
        }
        $afterBreak = $text -eq ''
    }
}
# An image can use a defined address too, as ![alt][label] on its own line.
$fenceMark = $null
for ($n = 0; $n -lt $lines.Length; $n++) {
    $text = $lines[$n].Trim()
    if ($fenceMark) {
        if ((Test-FenceEnd $text $fenceMark) -or $fileStarts.Contains($n + 1)) { $fenceMark = $null }
        continue
    }
    if ($text -match '^(?<mark>\x60{3,}|~{3,})') { $fenceMark = $Matches['mark']; continue }
    if ($lines[$n] -notmatch '^(?<indent>[ \t]*)!\[(?<alt>[^\]]*)\]\[(?<label>[^\]]*)\][ \t]*$') { continue }
    $label = if ($Matches['label'].Trim()) { $Matches['label'] } else { $Matches['alt'] }
    $key = ConvertTo-LinkLabel $label
    if ($linkDefinitions.ContainsKey($key)) {
        $lines[$n] = '{0}![{1}](<{2}>)' -f $Matches['indent'], $Matches['alt'], $linkDefinitions[$key]
    } else {
        Add-Problem ($n + 1) "No image is defined as [$label]. Add a line such as '[$label]: images/picture.png' to the file."
        $lines[$n] = ''
        if ($n + 1 -lt $lines.Length -and $lines[$n + 1] -match '^Figure:') { $lines[$n + 1] = '' }
    }
}
# The first visible heading in a listed appendix supplies its title.
$appendixStarts = [Collections.Generic.HashSet[int]]::new()
for ($k = 1; $k -lt $sources.Count; $k++) {
    if (!$sources[$k].Appendix) { continue }
    $first = $sources[$k].First
    $end = if ($k + 1 -lt $sources.Count) { $sources[$k + 1].First } else { $lines.Length }
    while ($first -lt $end -and !$lines[$first].Trim()) { $first++ }
    if ($first -ge $end -or $lines[$first] -notmatch '^ {0,3}#[ \t]+\S') {
        Add-Problem ($first - $sources[$k].First + 1) 'Start each appendix file with a # heading.' -File $sources[$k].File
    } else {
        [void] $appendixStarts.Add($first)
    }
}
if ($hasParts) {
    $mainEnd = if ($sources.Count -gt 1) { $sources[1].First } else { $lines.Length }
    for ($n = 0; $n -lt $mainEnd; $n++) {
        if ($lines[$n].Trim() -ne '') {
            Add-Problem ($n + 1) 'This main file lists its sections, so it has no text of its own. Move this text into one of the section files.'
            break
        }
    }
}

# Works out which lines belong to a list item, before anything else is read. Text indented under a step or
# bullet belongs to it, as in the VS Code preview. Each line is stored without that indent, so the rest of the
# reading works as it does outside a list. A step records whether it starts a new list, so Word restarts at 1.
# Lines inside a code block are never read as list items.
$listDepth = [int[]]::new($lines.Length)
$itemAt = @{}
$contentIndents = [Collections.Generic.List[int]]::new()
$openKinds = [Collections.Generic.List[string]]::new()
$previousInList = $false
$fence = $null
for ($n = 0; $n -lt $lines.Length; $n++) {
    if ($fileStarts.Contains($n)) {
        # Each part starts fresh: a list or code block never runs on into the next file.
        $contentIndents.Clear()
        $openKinds.Clear()
        $fence = $null
        $previousInList = $false
    }
    $raw = $lines[$n]
    while ($raw -match '^( *)\t') { $raw = $raw.Substring(0, $Matches[1].Length) + '    ' + $raw.Substring($Matches[1].Length + 1) }
    $indent = $raw.Length - $raw.TrimStart(' ').Length
    if ($fence) {
        $lines[$n] = if ($raw.Trim() -eq '') { '' } else { $raw.Substring([Math]::Min($indent, $fence.Strip)) }
        $listDepth[$n] = $fence.Depth
        if (Test-FenceEnd $raw $fence.Mark) { $fence = $null; $previousInList = $false }
        continue
    }
    if ($raw.Trim() -eq '') { $previousInList = $previousInList -and $contentIndents.Count -gt 0; continue }
    $isItem = $raw -match $itemPattern -and $raw.Trim() -notmatch $horizontalLinePattern
    $itemMatch = $Matches
    $continues = -not $isItem -and $previousInList -and $lines[$n - 1].Trim() -ne '' -and
        $raw.TrimStart() -notmatch '^(#|>|\||!\[|\x60{3}|~{3})' -and $raw.TrimStart() -notmatch $notePattern
    if (-not $continues) {
        while ($contentIndents.Count -gt 0 -and $indent -lt $contentIndents[-1]) { $contentIndents.RemoveAt($contentIndents.Count - 1) }
    }
    $base = if ($contentIndents.Count -gt 0) { $contentIndents[-1] } else { 0 }
    # Four spaces more than the text around it make a code line, not a new item.
    if ($isItem -and $indent -ge $base + 4) { $isItem = $false }
    if ($isItem) {
        $depth = $contentIndents.Count + 1
        $kind = if ($itemMatch['number']) { 'step' } else { 'bullet' }
        $text = [string] $itemMatch['text']
        $checked = $false
        if ($kind -eq 'bullet' -and $text -match '^\[(?<box>[ xX])\](?:[ \t]+(?<rest>.*))?$') {
            $kind = 'check'
            $checked = $Matches['box'] -ne ' '
            $text = [string] $Matches['rest']
        }
        $marker = if ($itemMatch['number']) { $itemMatch['number'].Length + 1 } else { 1 }
        $space = if ($itemMatch['space']) { $itemMatch['space'].Length } else { 1 }
        $contentIndents.Add($indent + $marker + $space)
        $parent = if ($depth -gt 1 -and $openKinds.Count -ge $depth - 1) { $openKinds[$depth - 2] } else { '' }
        $newList = $openKinds.Count -lt $depth -or $openKinds[$depth - 1] -ne $kind
        while ($openKinds.Count -ge $depth) { $openKinds.RemoveAt($openKinds.Count - 1) }
        $openKinds.Add($kind)
        $start = if ($itemMatch['number']) { [int] $itemMatch['number'] } else { 0 }
        $itemAt[$n] = @{ Kind = $kind; Depth = $depth; Start = $start; NewList = $newList; Parent = $parent; Checked = $checked }
        $lines[$n] = $text
        $listDepth[$n] = $depth
        $previousInList = $true
    } elseif ($contentIndents.Count -gt 0) {
        $depth = $contentIndents.Count
        while ($openKinds.Count -gt $depth) { $openKinds.RemoveAt($openKinds.Count - 1) }
        $lines[$n] = if ($continues) { $raw.TrimStart() } else { $raw.Substring([Math]::Min($indent, $base)) }
        $listDepth[$n] = $depth
        $previousInList = $true
    } else {
        $openKinds.Clear()
        $previousInList = $false
    }
    if (-not $isItem -and $lines[$n] -match $fencePattern) {
        $fence = @{ Mark = $Matches['mark']; Depth = $listDepth[$n]; Strip = $base + $Matches['indent'].Length }
        if ($contentIndents.Count -eq 0) { $fence.Strip = $Matches['indent'].Length }
    }
}

# Adds a line to the paragraph. Two spaces or a backslash at the end of a line break the line there.
function Add-ParagraphLine([int] $Index, [string] $Line) {
    if ($script:lines[$Index] -match '\S {2,}$') { $Line += [char] 0xE000 }
    elseif ($Line -match '(?<!\\)(?:\\\\)*\\$') { $Line = $Line.Substring(0, $Line.Length - 1) + [char] 0xE001 }
    $script:paragraph.Add($Line)
}

# Text that runs over several lines is joined into one paragraph. A paragraph can be body text, a step or a note.
$paragraphInfo = @{ Kind = 'body'; Depth = 0 }
function Close-Paragraph {
    if ($script:paragraph.Count -gt 0) {
        $block = $script:paragraphInfo.Clone()
        # A line that ends in a line break joins the next without a space. A break at the very end does nothing.
        $text = ($script:paragraph -join ' ') -replace '([\uE000\uE001]) ', '$1'
        if ($text.EndsWith([char] 0xE000)) { $text = $text.Substring(0, $text.Length - 1) }
        elseif ($text.EndsWith([char] 0xE001)) { $text = $text.Substring(0, $text.Length - 1) + '\' }
        $block.Text = $text
        $script:blocks.Add($block)
        $script:paragraph.Clear()
    }
    $script:paragraphInfo = @{ Kind = 'body'; Depth = 0 }
}

# A template without a style for something is not a mistake in the document, so the message says so, once.
$templateName = Split-Path -Leaf (Split-Path -Parent $configPath)
$reportedGaps = @{}
function Test-TemplateStyle([string] $Key, [string] $What, [int] $Line) {
    if ($script:config.styles.PSObject.Properties.Name -contains $Key) { return $true }
    if (-not $script:reportedGaps.ContainsKey($Key)) {
        $script:reportedGaps[$Key] = $true
        Add-Problem $Line "The template '$($script:templateName)' has no style for $What. This is not a mistake in the document. Ask the template owners to add one."
    }
    $false
}

$blocks = [Collections.Generic.List[object]]::new()
$references = [Collections.Generic.List[object]]::new()
$diagrams = [Collections.Generic.List[object]]::new()
$checkWarnings = [Collections.Generic.List[string]]::new()
foreach ($field in $optionalMetadataTags.Keys) {
    if ($values -and $values.PSObject.Properties[$field] -and !$config.metadataTags.PSObject.Properties[$field]) {
        $checkWarnings.Add("The template has no mapping for '$field'. Its value will be omitted from Word.")
    }
}
$appendixCount = 0
$appendix = ''
$headingCounts = [int[]]::new($maxHeadingDepth + 1)
# The line of an open <!-- landscape-begin -->, and how many blocks came before it.
$landscapeBegin = -1
$landscapeBlocks = 0
function Get-LandscapeEndMessage([int] $Index, [switch] $Before) {
    $where = if ($Before) { 'before the next begin line' } else { 'after it in the same file' }
    "This <!-- landscape-begin --> line has no <!-- landscape-end --> line $where. Add one where the landscape pages end."
}
for ($i = 0; $i -lt $lines.Length; $i++) {
    $line = $lines[$i].Trim()
    # The markers work with or without spaces inside the comment, like the exclude markers.
    if ($line -match '^<!--\s*(?<name>pagebreak|landscape-begin|landscape-end)\s*-->$') { $line = "<!-- $($Matches['name'].ToLowerInvariant()) -->" }
    $delimiter = @()
    if ($line.Contains('|') -and $i + 1 -lt $lines.Length -and $lines[$i + 1].Contains('|')) {
        $delimiter = @(Split-TableRow $lines[$i + 1])
    }
    $isTable = $delimiter.Count -gt 0 -and @($delimiter -notmatch '^:?-+:?$').Count -eq 0
    $isImage = $line -match $imagePattern
    $isCommand = $line.StartsWith('>')
    $isFence = $lines[$i] -match $fencePattern -and -not $itemAt.ContainsKey($i)
    # Four spaces at the start of a line make a code block, unless the line continues a paragraph.
    $isIndentedCode = $paragraph.Count -eq 0 -and $line -ne '' -and $lines[$i] -match '^ {4}' -and -not $itemAt.ContainsKey($i)
    $isMarker = $line -in '<!-- pagebreak -->', '<!-- landscape-begin -->', '<!-- landscape-end -->'
    $isBlock = $line -eq '' -or $isMarker -or $line -match $headingPattern -or
        $isImage -or $isTable -or $itemAt.ContainsKey($i) -or $isCommand -or $isFence -or $fileStarts.Contains($i) -or
        $line -match $notePattern -or $listDepth[$i] -ne $paragraphInfo.Depth
    if ($isBlock) { Close-Paragraph }
    # Landscape pages begin and end in the same file, so a part can be moved without breaking the next one.
    if ($fileStarts.Contains($i) -and $landscapeBegin -ge 0) {
        Add-Problem ($landscapeBegin + 1) (Get-LandscapeEndMessage $landscapeBegin)
        $landscapeBegin = -1
    }
    if ($itemAt.ContainsKey($i)) {
        $item = $itemAt[$i]
        $kindName = @{ step = 'steps'; bullet = 'bullets'; check = 'checklist items' }[$item.Kind]
        $styleKey = @{ step = 'steps'; bullet = 'bullet'; check = 'checklist' }[$item.Kind]
        $what = @{ step = 'numbered steps'; bullet = 'bullets'; check = 'checklists' }[$item.Kind]
        if (-not (Test-TemplateStyle -Key $styleKey -What $what -Line ($i + 1))) { continue }
        $levels = @($config.styles.$styleKey).Count
        if ($item.Kind -ne 'check' -and $item.Depth -gt $levels) {
            $unit = if ($levels -eq 1) { 'level' } else { 'levels' }
            $kindTitle = $kindName.Substring(0, 1).ToUpperInvariant() + $kindName.Substring(1)
            Add-Problem ($i + 1) "$kindTitle can be nested $levels $unit deep in this template. Move this one up a level."
            continue
        }
        if ($line -eq '') {
            Add-Problem ($i + 1) 'This list item has no text. Put the text on the same line as its number or bullet.'
            continue
        }
        $paragraphInfo = $item.Clone()
    }
    if ($isFence) {
        $mark = $Matches['mark']
        $start = $i
        $code = [Collections.Generic.List[string]]::new()
        $closed = $false
        for ($i++; $i -lt $lines.Length -and -not $fileStarts.Contains($i); $i++) {
            if (Test-FenceEnd $lines[$i] $mark) { $closed = $true; break }
            $code.Add($lines[$i])
        }
        if (-not $closed) {
            # Everything after an unclosed fence is code, so nothing more in this file can be checked sensibly.
            Add-Problem ($start + 1) "The code block has no closing $mark line. Add one after the last line of code."
            $i--
            continue
        }
        $info = $lines[$start].Trim().Substring($mark.Length).Trim()
        if (($info -split '\s+')[0] -eq 'mermaid') {
            $caption = ''
            $indentation = $lines[$start].Length - $lines[$start].TrimStart().Length
            if ($i + 1 -lt $lines.Length -and -not $fileStarts.Contains($i + 1) -and
                $listDepth[$i + 1] -eq $listDepth[$start] -and
                $lines[$i + 1] -match "^ {$indentation}Figure:\s*(\S.*)$") {
                $caption = $Matches[1].Trim()
                $i++
                if (@(Find-Reference $caption).Count -gt 0) {
                    Add-Problem ($i + 1) 'A caption cannot refer to anything. Move the reference into the text.'
                }
            } else {
                Add-Problem ($start + 1) 'Add a Figure: caption directly below the closing Mermaid fence, at the same indentation.'
            }
            $figure = @{
                Kind = 'figure'; Text = (Get-InlinePlainText $caption); Name = ConvertTo-ReferenceName $caption
                Source = $code -join "`n"; Index = $start; Line = $start + 1
                SourceFile = $sources[$sourceOfLine[$start]].File; SourceLine = $fileLineOf[$start]
            }
            $diagrams.Add($figure)
            $blocks.Add($figure)
            continue
        }
        if (Test-TemplateStyle -Key 'code' -What 'code blocks' -Line ($start + 1)) {
            $blocks.Add(@{ Kind = 'code'; Lines = $code.ToArray(); Depth = $listDepth[$start] })
        }
        continue
    }
    if ($isIndentedCode) {
        $start = $i
        $code = [Collections.Generic.List[string]]::new()
        while ($i -lt $lines.Length -and ($i -eq $start -or -not $fileStarts.Contains($i)) -and ($lines[$i].Trim() -eq '' -or $lines[$i] -match '^ {4}') -and
            -not $itemAt.ContainsKey($i) -and ($lines[$i].Trim() -eq '' -or $listDepth[$i] -eq $listDepth[$start])) {
            $code.Add($(if ($lines[$i].Trim() -eq '') { '' } else { $lines[$i].Substring(4) }))
            $i++
        }
        $i--
        while ($code.Count -gt 0 -and $code[-1] -eq '') { $code.RemoveAt($code.Count - 1) }
        if (Test-TemplateStyle -Key 'code' -What 'code blocks' -Line ($start + 1)) {
            $blocks.Add(@{ Kind = 'code'; Lines = $code.ToArray(); Depth = $listDepth[$start] })
        }
        continue
    }
    if ($isCommand) {
        if (-not (Test-TemplateStyle -Key 'command' -What 'commands' -Line ($i + 1))) { continue }
        # Everything after '> ' is kept exactly, because people paste commands.
        $command = $lines[$i].TrimStart().Substring(1)
        if ($command.StartsWith(' ')) { $command = $command.Substring(1) }
        $blocks.Add(@{ Kind = 'command'; Text = $command; Depth = $listDepth[$i] })
        continue
    }
    if ($line -eq '') { continue }
    if ($line -match $underlinePattern -and $paragraph.Count -gt 0) {
        # The line above would become a heading in the VS Code preview, but not in Word.
        Add-Problem $i 'Underlined headings are not supported. Put # at the start of the heading instead, and remove the line under it.'
        $paragraph.Clear()
        $paragraphInfo = @{ Kind = 'body'; Depth = 0 }
        continue
    }
    if ($line -match $horizontalLinePattern) {
        Close-Paragraph
        # A template supplement can give horizontal lines a style. Without one, there is no approved look for them.
        if ($config.styles.PSObject.Properties.Name -ccontains 'horizontalLine') {
            $blocks.Add(@{ Kind = 'horizontalLine'; Depth = $listDepth[$i] })
        } else {
            Add-Problem ($i + 1) 'Horizontal lines are not supported. Remove the line, or use <!-- pagebreak --> to start a new page.'
        }
        continue
    }
    if (-not $isMarker) {
        $unsupported = Get-UnsupportedText $line
        if ($unsupported) {
            Add-Problem ($i + 1) $unsupported
            continue
        }
    }
    if (-not $isImage -and ($line -replace '\x60[^\x60]+\x60', '') -match $imageStartPattern) {
        Add-Problem ($i + 1) 'Put the image on its own line.'
        continue
    }
    $lineReferences = @(Find-Reference $line)
    if ($lineReferences.Count -gt 0 -and $line -match $headingPattern) {
        Add-Problem ($i + 1) 'A heading cannot refer to anything. Move the reference into the text below it.'
        continue
    }
    foreach ($name in $lineReferences) { $references.Add(@{ Name = $name; Index = $i }) }
    if ($line -eq '<!-- pagebreak -->') {
        $blocks.Add(@{ Kind = 'break' })
    } elseif ($line -eq '<!-- landscape-begin -->') {
        if ($listDepth[$i] -gt 0) {
            Add-Problem ($i + 1) 'Landscape pages cannot start inside a list. Put <!-- landscape-begin --> on a line of its own, not indented under a list item.'
        } elseif ($landscapeBegin -ge 0) {
            Add-Problem ($landscapeBegin + 1) (Get-LandscapeEndMessage $landscapeBegin -Before)
            $landscapeBegin = $i
            $landscapeBlocks = $blocks.Count
        } else {
            $landscapeBegin = $i
            $landscapeBlocks = $blocks.Count
            $blocks.Add(@{ Kind = 'landscape'; Begin = $true })
        }
    } elseif ($line -eq '<!-- landscape-end -->') {
        if ($landscapeBegin -lt 0) {
            Add-Problem ($i + 1) 'This <!-- landscape-end --> line has no <!-- landscape-begin --> line above it.'
        } elseif ($listDepth[$i] -gt 0) {
            Add-Problem ($i + 1) 'Landscape pages cannot end inside a list. Put <!-- landscape-end --> on a line of its own, not indented under a list item.'
        } else {
            if (-not ($blocks.GetRange($landscapeBlocks, $blocks.Count - $landscapeBlocks) | Where-Object { $_.Kind -notin 'break', 'landscape' })) {
                Add-Problem ($landscapeBegin + 1) 'There is nothing between <!-- landscape-begin --> and <!-- landscape-end -->. Remove both lines, or put the wide content between them.'
            }
            $blocks.Add(@{ Kind = 'landscape'; Begin = $false })
            $landscapeBegin = -1
        }
    } elseif ($line -match $headingPattern) {
        $headingText = $Matches[2].Trim() -replace '[ \t]+#+$', ''
        $level = $Matches[1].Length
        if ($level -gt $maxHeadingDepth) {
            Add-Problem ($i + 1) "Headings support at most $maxHeadingDepth levels. Use 1 to $maxHeadingDepth # characters."
            continue
        }
        if ($familyAppendices -and $appendix -and $level -gt 1) {
            # In a posted template each appendix letter has its own heading styles: # is the title, ## a chapter.
            $family = @($config.appendices.families.$appendix)
            if ($level - 1 -gt $family.Count) {
                Add-Problem ($i + 1) "Appendix $appendix in this template has $($family.Count) heading levels under its title, ## to $('#' * ($family.Count + 1)). Choose a shallower heading."
                continue
            }
        } elseif ($level -gt $config.styles.headings.Count) {
            Add-Problem ($i + 1) "This template supports only $($config.styles.headings.Count) heading levels. Choose a shallower heading or a different template."
            continue
        }
        $parts = Split-HeadingNumber $headingText $level
        if ($level -eq 1) {
            $listedAppendix = $sourceOfLine[$i] -gt 0 -and $sources[$sourceOfLine[$i]].Appendix
            if ($listedAppendix -and !$appendixStarts.Contains($i)) {
                Add-Problem ($i + 1) 'Each appendix file has one # heading. Use ## for a subsection.'
            } elseif ($headingText -match '^Appendix(?:\s+[A-Z])?\s*:\s*$') {
                Add-Problem ($i + 1) 'Give the appendix a title after the colon.'
            } elseif ($parts.Kind -eq 'appendix' -or $appendixStarts.Contains($i)) {
                $appendixCount++
                # Word upperLetter numbering continues AA, BB, ... after Z.
                $appendix = ([string][char](65 + (($appendixCount - 1) % 26))) * [int][Math]::Ceiling($appendixCount / 26)
                if ($familyAppendices -and -not $config.appendices.families.PSObject.Properties[$appendix]) {
                    $letters = @($config.appendices.families.PSObject.Properties.Name)
                    Add-Problem ($i + 1) "This template has heading styles for appendices $($letters[0]) to $($letters[-1]) only, so it cannot have Appendix $appendix."
                }
            } elseif ($appendix) {
                Add-Problem ($i + 1) 'Only appendices may follow the first appendix. Use # Appendix: Title or ## for a subsection.'
            }
        }
        if ($appendix -and $level -gt 1 -and !$headingCounts[$level - 1]) {
            Add-Problem ($i + 1) 'This appendix heading skips a level. Add its parent heading first.'
        }
        $headingCounts[$level]++
        for ($k = $level + 1; $k -lt $headingCounts.Count; $k++) { $headingCounts[$k] = 0 }
        $number = $headingCounts[1..$level] -join '.'
        if ($appendix) {
            $number = if ($level -eq 1) { "Appendix $appendix" } elseif ($familyAppendices) { "$appendix" + ($headingCounts[2..$level] -join '.') } else { "$appendix." + ($headingCounts[2..$level] -join '.') }
            if ($parts.Prefix -and $parts.Prefix -ne 'Appendix' -and $parts.Prefix.TrimEnd('.') -ne $number) {
                $checkWarnings.Add("$($sources[$sourceOfLine[$i]].File), line $($fileLineOf[$i]). '$($parts.Prefix)' will be numbered '$number'.")
            }
        }
        $blocks.Add(@{ Kind = 'heading'; Level = $level; Text = $headingText; Parts = $parts; Number = $number
            Appendix = $appendix; Name = ConvertTo-ReferenceName $parts.Rest; Index = $i })
    } elseif ($line -match $imagePattern) {
        $alt = $Matches['alt']
        $source = $Matches['source']
        $lineNumber = $i + 1
        $caption = $alt
        if ($i + 1 -lt $lines.Length -and $lines[$i + 1] -match '^Figure:\s*(\S.*)$') {
            $caption = $Matches[1].Trim()
            $i++
            if (@(Find-Reference $caption).Count -gt 0) {
                Add-Problem ($i + 1) 'A caption cannot refer to anything. Move the reference into the text.'
                continue
            }
        }
        if ([string]::IsNullOrWhiteSpace($caption)) {
            Add-Problem $lineNumber 'The image needs alt text or a Figure: caption immediately below it.'
            continue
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
                # A path is relative to the file that contains the image, which matters in a split document.
                $imageFile = Join-Path $sources[$sourceOfLine[$i]].Dir $imagePath
                if (-not (Test-Path -LiteralPath $imageFile -PathType Leaf)) { throw "'$source' was not found." }
                $bytes = [IO.File]::ReadAllBytes($imageFile)
            }
            $size = Get-PngSize $bytes
        } catch {
            Add-Problem $lineNumber "The image could not be embedded. $($_.Exception.Message)"
            continue
        }
        $blocks.Add(@{ Kind = 'figure'; Alt = (Get-InlinePlainText $alt); Text = (Get-InlinePlainText $caption); Bytes = $bytes; Size = $size; Name = ConvertTo-ReferenceName $caption; Index = $lineNumber - 1 })
    } elseif ($isTable) {
        $lineNumber = $i + 1
        $row = @(Split-TableRow $line)
        # When the header itself is wrong, every row would look wrong too, so only the header is reported.
        $tableOk = $delimiter.Count -eq $row.Count
        if (-not $tableOk) {
            Add-Problem $lineNumber 'The table has different column counts in its header and separator row.'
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
        while ($i -lt $lines.Length -and -not $fileStarts.Contains($i) -and $lines[$i].Contains('|') -and $lines[$i] -notmatch '^Table:') {
            if (($lines[$i] -replace '\x60[^\x60]+\x60', '') -match $imageStartPattern) {
                Add-Problem ($i + 1) 'An image is inside a table row. Put the image on its own line.'
                $tableOk = $false
            }
            $unsupported = Get-UnsupportedText $lines[$i]
            if ($unsupported) {
                Add-Problem ($i + 1) $unsupported
                $tableOk = $false
            }
            foreach ($name in @(Find-Reference $lines[$i])) { $references.Add(@{ Name = $name; Index = $i }) }
            $cells = @(Split-TableRow $lines[$i])
            if ($tableOk -and $cells.Count -ne $row.Count) {
                $unit = if ($cells.Count -eq 1) { 'cell' } else { 'cells' }
                Add-Problem ($i + 1) "This table row has $($cells.Count) $unit, but the header has $($row.Count)."
            }
            $rows.Add($cells)
            $i++
        }
        if ($i -ge $lines.Length -or $lines[$i] -notmatch '^Table:\s*(\S.*)$') {
            # A posted template leaves some tables uncaptioned, such as its list of abbreviations, under headings
            # it names. Anywhere else a missing caption is still a mistake.
            $plainTable = $null
            if ($config.PSObject.Properties['uncaptionedTables'] -and $config.uncaptionedTables) {
                $section = $blocks | Where-Object { $_.Kind -eq 'heading' } | Select-Object -Last 1
                if ($section) {
                    $plainTable = @($config.uncaptionedTables) | Where-Object { (ConvertTo-ReferenceName $_.heading) -eq $section.Name } | Select-Object -First 1
                    # A word in capitals in the template's heading is a placeholder, as in "COMPANY Referenced
                    # Documents", so it matches whatever name the writer put there.
                    if (-not $plainTable) {
                        $plainTable = @($config.uncaptionedTables) | Where-Object {
                            $parts = @(($_.heading -split '\s+') | ForEach-Object {
                                if ($_ -cmatch '^\p{Lu}{3,}$') { '[\p{L}\p{Nd}-]+' } else { [regex]::Escape((ConvertTo-ReferenceName $_)) } } | Where-Object { $_ })
                            $section.Name -match "^$($parts -join '-')$"
                        } | Select-Object -First 1
                    }
                }
            }
            if ($plainTable) {
                if ($tableOk) {
                    $blocks.Add(@{ Kind = 'plainTable'; Rows = $rows.ToArray(); Alignments = @($alignments); HeaderCell = $plainTable.headerCell; Cell = $plainTable.cell; Index = $lineNumber - 1 })
                }
                $i--
                continue
            }
            Add-Problem $lineNumber 'The table needs a Table: caption immediately below it.'
            # Read the line after the table again, because it is not a caption.
            $i--
            continue
        }
        $caption = $Matches[1].Trim()
        if (@(Find-Reference $caption).Count -gt 0) {
            Add-Problem ($i + 1) 'A caption cannot refer to anything. Move the reference into the text.'
            continue
        }
        if ($tableOk) {
            $blocks.Add(@{ Kind = 'table'; Text = (Get-InlinePlainText $caption); Rows = $rows.ToArray(); Alignments = @($alignments); Name = ConvertTo-ReferenceName $caption; Index = $lineNumber - 1 })
        }
    } elseif ($line -match $notePattern) {
        $kind = $Matches['kind'].ToLowerInvariant()
        if (Test-TemplateStyle -Key $kind -What "$($kind)s" -Line ($i + 1)) {
            $paragraphInfo = @{ Kind = $kind; Depth = $listDepth[$i] }
            Add-ParagraphLine $i $line
        }
    } elseif ($line -match '^(!\[|#{4,}\s|~~~|\x60{3,}|>|(?:Figure|Table):|[0-9]+[.)]\s|<(?![A-Za-z][A-Za-z0-9+.-]*:|[^\s<>@]+@))') {
        Add-Problem ($i + 1) "Unsupported Markdown or misplaced caption: $line"
    } else {
        if ($paragraph.Count -eq 0 -and $paragraphInfo.Kind -eq 'body') {
            $paragraphInfo.Depth = $listDepth[$i]
            if ($listDepth[$i] -gt 0 -and -not (Test-TemplateStyle -Key 'listText' -What 'text inside lists' -Line ($i + 1))) { continue }
        }
        Add-ParagraphLine $i $line
    }
}
Close-Paragraph
if ($landscapeBegin -ge 0) { Add-Problem ($landscapeBegin + 1) (Get-LandscapeEndMessage $landscapeBegin) }
if ($problems.Count -eq 0 -and -not ($blocks | Where-Object { $_.Kind -notin 'break', 'landscape' } | Select-Object -First 1)) {
    Add-Problem $null 'The Markdown file has no document content.'
}

if ($diagrams.Count) {
    . (Join-Path $PSScriptRoot MermaidFigures.ps1)
    foreach ($warning in @(Test-DiagramStyle $diagrams)) { $checkWarnings.Add($warning) }
    Resolve-DiagramFigure $diagrams $DiagramFolder $BrowserPath $Check
}

# Every reference must name exactly one table, figure or heading. Two items may share a name if nothing refers to it.
$targets = @{}
foreach ($block in $blocks) {
    if ($block.Kind -in 'heading', 'table', 'figure' -and $block.Name) {
        if (-not $targets.ContainsKey($block.Name)) { $targets[$block.Name] = [Collections.Generic.List[object]]::new() }
        $targets[$block.Name].Add($block)
    }
}
if ($fieldMode -and $values) {
    # A missing optional value leaves its place blank. Say so, so a release can be checked for gaps.
    $missingDerived = @($derivedFields | Where-Object { -not $values.PSObject.Properties[$_] })
    foreach ($field in $optionalMetadataTags.Keys) {
        if ($derivedFields -ccontains $field -or $values.PSObject.Properties[$field]) { continue }
        $checkWarnings.Add("'$field' is not in the frontmatter, so its place in the template is left blank.")
    }
    if ($missingDerived.Count) {
        $checkWarnings.Add("There are no revisions, so the $(($missingDerived -replace '_', ' ') -join ' and ') $(if ($missingDerived.Count -gt 1) { 'are' } else { 'is' }) left blank. Add a revisions list to the frontmatter.")
    }
}
if ($config.PSObject.Properties['revisionRecord'] -and $config.revisionRecord) {
    $revisions = @(if ($frontmatter -and $frontmatter.Values.Contains('revisions')) { $frontmatter.Values['revisions'] })
    $columns = @($config.revisionRecord.columns)
    for ($r = 0; $r -lt $revisions.Count; $r++) {
        foreach ($key in $revisions[$r].Keys) {
            if ($columns -cnotcontains $key) {
                Add-Problem $frontmatter.ItemLines['revisions'][$r] "Unknown revision field '$key'. The revision record has $($columns -join ', ')."
            }
        }
    }
    # The table goes at the end of the section under the template's revision record heading.
    $recordName = ConvertTo-ReferenceName $config.revisionRecord.heading
    $recordAt = -1
    for ($k = 0; $k -lt $blocks.Count; $k++) {
        if ($blocks[$k].Kind -eq 'heading' -and -not $blocks[$k].Appendix -and $blocks[$k].Name -eq $recordName) { $recordAt = $k; break }
    }
    if ($recordAt -ge 0) {
        $insertAt = $blocks.Count
        for ($k = $recordAt + 1; $k -lt $blocks.Count; $k++) {
            if ($blocks[$k].Kind -eq 'heading' -and ($blocks[$k].Level -le $blocks[$recordAt].Level -or $blocks[$k].Appendix)) { $insertAt = $k; break }
        }
        $blocks.Insert($insertAt, @{ Kind = 'revisionRecord'; Entries = $revisions })
    } elseif ($revisions.Count) {
        Add-Problem $frontmatter.FieldLines['revisions'] "This template puts the revision record under a heading named '$($config.revisionRecord.heading)'. Add that heading where the record should appear."
    }
}
foreach ($reference in $references) {
    $name = $reference.Name.ToLowerInvariant()
    if (-not $targets.ContainsKey($name)) {
        $message = "No table, figure or heading is named '$($reference.Name)'."
        $closest = $targets.Keys | Sort-Object { Get-EditDistance $name $_ }, { $_ } | Select-Object -First 1
        if ($closest -and (Get-EditDistance $name $closest) -le [Math]::Max(2, [int] ($name.Length / 4))) { $message += " Did you mean '$closest'?" }
        Add-Problem ($reference.Index + 1) $message
    } elseif ($targets[$name].Count -gt 1) {
        $places = @($targets[$name] | ForEach-Object { Get-LineLabel $_.Index $reference.Index })
        $where = "$($places[0..($places.Count - 2)] -join ', ') and $($places[-1])"
        Add-Problem ($reference.Index + 1) "More than one item is named '$name', on $where. Reword one of them, so it is clear which one this refers to."
    } else {
        $targets[$name][0].Referenced = $true
    }
}

# Problems are found in several passes, so put them back in the order of the file. Whole-file problems come first.
$fileOrder = @{}
for ($k = 0; $k -lt $sources.Count; $k++) { $fileOrder[$sources[$k].File] = $k }
$problems = @($problems | Sort-Object -Stable -Property @{ Expression = { $fileOrder[$_.file] } }, @{ Expression = { if ($null -eq $_.line) { 0 } else { [int] $_.line } } })
if ($Check) {
    $result = [ordered] @{ problems = @($problems) }
    if ($checkWarnings.Count) { $result.warnings = $checkWarnings.ToArray() }
    if ($supplement) { $result.supplement = $supplement.Summary }
    if ($reviewPath) { $result.review = [ordered] @{ file = [IO.Path]::GetFileName($reviewPath); exclusions = $reviewExclusions.Count } }
    [pscustomobject] $result | ConvertTo-Json -Depth 3 -Compress
    if ($problems.Count -gt 0) { exit 2 }
    exit 0
}
foreach ($warning in $checkWarnings) { Write-Warning $warning }
if ($problems.Count -gt 0) {
    $list = foreach ($problem in $problems) {
        $where = $problem.file
        if ($problem.line) { $where += ", line $($problem.line)" }
        "${where}: $($problem.message)"
    }
    $heading = if ($problems.Count -eq 1) { 'No Word file was created.' } else { "No Word file was created. Fix these $($problems.Count) problems:" }
    throw ((@($heading) + $list) -join [Environment]::NewLine)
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
        $ns = Get-WordNamespace $doc
        $rels = Read-Part $zip 'word/_rels/document.xml.rels'
        $script:linkRelations = $rels
        $contentTypes = Read-Part $zip '[Content_Types].xml'
        $styleDoc = Read-Part $zip 'word/styles.xml'
        $styleNs = Get-WordNamespace $styleDoc
        if ($supplement) {
            # The supplement's styles replace the template's with the same ID, and the rest are added.
            foreach ($id in $supplement.Copy) {
                $imported = $styleDoc.ImportNode($supplement.Nodes[$id], $true)
                $existing = $styleDoc.SelectSingleNode("/w:styles/w:style[@w:styleId='$id']", $styleNs)
                if ($existing) { [void] $existing.ParentNode.ReplaceChild($imported, $existing) }
                else { [void] $styleDoc.DocumentElement.AppendChild($imported) }
            }
            Write-Part -Zip $zip -Name 'word/styles.xml' -Part $styleDoc
        }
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
            $markerMatches = @(Find-BodyMarker -Document $doc -Ns $ns -Name $bookmark.Value)
            if ($markerMatches.Count -ne 1) { throw "Expected one body paragraph with bookmark '$($bookmark.Value)'." }
            if ($markerMatches[0].SelectSingleNode('w:pPr/w:sectPr', $ns)) {
                throw "Bookmark '$($bookmark.Value)' shares a paragraph with a section break."
            }
            $markers[$bookmark.Name] = $markerMatches[0]
        }
        Assert-CoverSection $markers.contents $ns
        $found = @{ title = 0; release = 0; marking = 0 }
        if ($fieldMode) {
            $found = @{}
            foreach ($field in $metadataFields) { $found[$field] = 0 }
        }
        foreach ($field in $optionalMetadataTags.Keys) {
            if ($values.PSObject.Properties[$field] -and $config.metadataTags.PSObject.Properties[$field]) { $found[$field] = 0 }
        }
        Set-MetadataValue -Part $doc -Config $config -Values $values -Found $found
        $storyNames = @($zip.Entries.FullName -match '^word/(header|footer)\d+\.xml$')
        foreach ($name in $storyNames) {
            $story = Read-Part $zip $name
            Set-MetadataValue -Part $story -Config $config -Values $values -Found $found
            Write-Part -Zip $zip -Name $name -Part $story
        }
        foreach ($key in $found.Keys) {
            if ($found[$key] -eq 0) { throw "No template control found for '$key'." }
        }
        $isDraft = $Draft -or ($values.PSObject.Properties.Name -contains 'status' -and $values.status -ceq 'draft')
        if ($isDraft) { Add-DraftWatermark -Zip $zip -Document $doc -Ns $ns -Relations $rels -ContentTypes $contentTypes }
        $nextId = 1000
        $storedImages = @{}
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
        # Each list of steps gets its own Word numbering, pointing at the template's list, so it restarts at its first number.
        $stepLists = @{}
        $numbering = $null
        $hasSteps = $blocks.Kind -contains 'step'
        if ($hasSteps -or $appendixCount) {
            if (-not $zip.GetEntry('word/numbering.xml')) { throw "The template needs a numbering part for steps or appendices." }
            $numbering = Read-Part $zip 'word/numbering.xml'
            $numberingNs = Get-WordNamespace $numbering
            $nextNumId = 1
            foreach ($num in $numbering.SelectNodes('/w:numbering/w:num', $numberingNs)) {
                $nextNumId = [Math]::Max($nextNumId, [int] $num.GetAttribute('numId', $wordNs) + 1)
            }
        }
        if ($appendixCount -and -not $familyAppendices) {
            $appendixList = $nextNumId++
            Add-AppendixList -Numbering $numbering -Ns $numberingNs -Id $appendixList
            $chapterStyle = if ($config.styles.headings[0] -eq 'Heading1') { '1' } else { '"' + $styleNames[$config.styles.headings[0]] + '"' }
        }
        if ($hasSteps) {
            $stepStyles = @(foreach ($styleId in @($config.styles.steps)) {
                $numId = Get-StyleValue -StyleDoc $styleDoc -Ns $styleNs -StyleId $styleId -XPath 'w:pPr/w:numPr/w:numId' -Attribute 'val'
                $num = if ($numId) { $numbering.SelectSingleNode("/w:numbering/w:num[@w:numId='$numId']/w:abstractNumId", $numberingNs) }
                if (-not $num) { throw "Step style '$styleId' is not numbered in the template." }
                $level = Get-StyleValue -StyleDoc $styleDoc -Ns $styleNs -StyleId $styleId -XPath 'w:pPr/w:numPr/w:ilvl' -Attribute 'val'
                @{ Abstract = $num.GetAttribute('val', $wordNs); Level = if ($level) { [int] $level } else { 0 } }
            })
        }
        # Commands, notes, code and checklists inside a list line up with the text of the item they belong to.
        $listIndents = @(foreach ($styleId in @($config.styles.PSObject.Properties['listText'] | Where-Object { $_ } | ForEach-Object { $_.Value })) {
            [int] (Get-StyleValue -StyleDoc $styleDoc -Ns $styleNs -StyleId $styleId -XPath 'w:pPr/w:ind' -Attribute 'left')
        })
        # Give each referenced table, figure and heading a bookmark, and work out the number its references show
        # before Word refreshes the fields. Word's own numbers win once the fields are updated.
        # A template can number only its upper heading levels.
        $numberedLevels = @(foreach ($id in $config.styles.headings) {
            $numId = Get-StyleValue -StyleDoc $styleDoc -Ns $styleNs -StyleId $id -XPath 'w:pPr/w:numPr/w:numId' -Attribute 'val'
            $numId -and $numId -ne '0'
        })
        $chapter = ''
        $exhibitCounts = @{ table = 0; figure = 0 }
        # Captions numbered by chapter count within each body chapter, or each appendix chapter.
        $bodyChapter = 0
        $appendixChapter = 0
        foreach ($block in $blocks) {
            if ($block.Kind -eq 'heading' -and $block.Level -eq 1 -and $block.Appendix) {
                $chapter = $block.Appendix
                $exhibitCounts = @{ table = 0; figure = 0 }
                $appendixChapter = 0
            } elseif ($chapterCaptions -and $block.Kind -eq 'heading' -and $block.Level -eq 1) {
                $bodyChapter++
                $exhibitCounts = @{ table = 0; figure = 0 }
            } elseif ($chapterCaptions -and $block.Kind -eq 'heading' -and $block.Level -eq 2 -and $block.Appendix) {
                $appendixChapter++
                $exhibitCounts = @{ table = 0; figure = 0 }
            } elseif ($block.Kind -in 'table', 'figure' -and $chapterCaptions) {
                $count = ++$exhibitCounts[$block.Kind]
                $chapterNumber = if ($chapter) { $appendixChapter } else { $bodyChapter }
                $block.Chapter = @{ Letter = $chapter; Number = "$chapterNumber"; Count = "$count"
                    Separator = $config.captions.chapterSeparator; TitleSeparator = $config.captions.titleSeparator
                    StyleId = if ($chapter -and $familyAppendices) { @($config.appendices.families.$chapter)[0] } else { $null } }
                $block.Number = "$chapter$chapterNumber$($config.captions.chapterSeparator)$count"
            } elseif ($block.Kind -in 'table', 'figure') {
                $block.Number = ++$exhibitCounts[$block.Kind]
                if ($chapter) {
                    $block.Number = "$chapter-$($block.Number)"
                    $block.ChapterStyle = $chapterStyle
                }
            }
            if (-not ($block.ContainsKey('Referenced') -and $block.Referenced)) { continue }
            $block.Reference = ConvertTo-IndexEntry -Id ($nextId++) -Text '' -Style ''
            $block.Reference.Bookmark = "_Ref$($block.Reference.Id)"
            $field = @{ Bookmark = $block.Reference.Bookmark; Prefix = ''; Switches = '\h' }
            if ($block.Kind -ne 'heading') {
                $field.Result = "$($config.captions.($block.Kind).label) $($block.Number)"
            } elseif ($block.Appendix) {
                $field.Result = $block.Number
                $field.Switches = '\w \h'
                if ($block.Level -gt 1) { $field.Prefix = 'Section ' }
                # A posted template's appendix title is not numbered: the bookmark covers its typed "Appendix A".
                elseif ($familyAppendices) { $field.Switches = '\h' }
            } elseif ($numberedLevels[$block.Level - 1]) {
                # The template numbers its headings, so Word supplies the number of the heading's paragraph.
                $field.Prefix = 'Section '
                $field.Switches = '\r \h'
                $field.Result = $block.Number
            } elseif ($block.Parts.Kind -eq 'number') {
                # The headings are not numbered, so the reference points at the number typed in the heading.
                $field.Prefix = 'Section '
                $field.Result = $block.Parts.Prefix.TrimEnd('.')
                $block.Parts.Prefix = $field.Result
                $block.Parts.Separator = $block.Text.Substring($field.Result.Length, $block.Text.Length - $field.Result.Length - $block.Parts.Rest.Length)
            } else {
                $field.Result = Get-InlinePlainText $block.Text
            }
            $script:referenceFields[$block.Name] = $field
        }
        # Landscape pages are sections of their own. Each break is written as a paragraph with an empty placeholder for
        # its section settings, which are filled in once the body is in place, from the section the body sits in.
        $bodySection = $markers.body.SelectSingleNode('following-sibling::w:p/w:pPr/w:sectPr', $ns)
        if (-not $bodySection) { $bodySection = $doc.SelectSingleNode('/w:document/w:body/w:sectPr', $ns) }
        $hasFigures = $blocks.Kind -contains 'figure'
        # Keep the section break outside generated index fields so Word can rebuild them.
        # Reuse a template break immediately before the body when one exists.
        $opening = $markers.body.SelectSingleNode('preceding-sibling::*[1]/w:pPr/w:sectPr', $ns)
        if (!$opening) {
            $opening = $bodySection.CloneNode($true)
            $paragraph = $doc.CreateElement('w', 'p', $wordNs)
            $props = $paragraph.AppendChild($doc.CreateElement('w', 'pPr', $wordNs))
            [void] $props.AppendChild($opening)
            [void] $markers.body.ParentNode.InsertBefore($paragraph, $markers.body)
        }
        # All sections from the contents through the exhibit lists share Roman numbering. A posted template keeps its own.
        $start = 1
        $openingSections = if ($postedLayout) { @() } else { $markers.contents.SelectNodes('following-sibling::w:p/w:pPr/w:sectPr', $ns) }
        foreach ($end in $openingSections) {
            Format-SectionPage -Section $end -Ns $ns -Format lowerRoman -Start $start
            $start = 0
            if ($end -eq $opening) { break }
        }
        Format-SectionPage -Section $bodySection -Ns $ns -Format decimal -Start 1
        $sectionType = $bodySection.SelectSingleNode('w:type', $ns)
        if ($sectionType) { [void] $sectionType.SetAttribute('val', $wordNs, 'nextPage') }
        $portraitConfig = $config
        if ($hasFigures) {
            $portraitConfig = Get-PageConfig -Config $config -Section $bodySection -Ns $ns
        }
        $pageConfig = $portraitConfig
        if ($blocks.Kind -contains 'landscape') {
            $landscapeConfig = Get-PageConfig -Config $config -Section $bodySection -Ns $ns -Landscape
        }
        $lastContent = -1
        for ($k = 0; $k -lt $blocks.Count; $k++) { if ($blocks[$k].Kind -notin 'break', 'landscape') { $lastContent = $k } }
        $sectionBreaks = [Collections.Generic.List[bool]]::new()
        $sectionContent = $false
        $afterSectionBreak = $true
        $inLandscape = $false
        $landscapeLast = $false
        $chapterStarts = [Collections.Generic.HashSet[int]]::new()
        $chapterLetters = @{}
        $familyLists = @{}
        $blockIndex = -1
        $body = [Text.StringBuilder]::new()
        $newPage = $false
        foreach ($block in $blocks) {
            $blockIndex++
            $startsChapter = $block.Kind -eq 'heading' -and $block.Level -eq 1 -and $block.Appendix
            # A section break describes the section that ends here. Reuse a break
            # just emitted for an orientation change instead of adding a blank page.
            if ($startsChapter -or $block.Kind -eq 'landscape') {
                if ($block.Kind -eq 'landscape' -and !$block.Begin -and $blockIndex -gt $lastContent) {
                    $landscapeLast = $true
                } elseif ($sectionContent) {
                    [void] $body.Append(('<w:p><w:pPr><w:pStyle w:val="{0}"/><w:sectPr w:rsidR="MarkdownSection{1}"/></w:pPr></w:p>' -f
                        (ConvertTo-XmlText $config.styles.body), $sectionBreaks.Count))
                    $sectionBreaks.Add($inLandscape)
                    $afterSectionBreak = $true
                    $sectionContent = $false
                }
                if ($startsChapter) { [void] $chapterStarts.Add($sectionBreaks.Count); $chapterLetters[$sectionBreaks.Count] = $block.Appendix }
                if ($afterSectionBreak) { $newPage = $false }
            }
            switch ($block.Kind) {
                # A section break already starts a new page, so a page break straight after one would leave a blank page.
                'break' { if (-not $afterSectionBreak) { $newPage = $true }; continue }
                'landscape' {
                    $inLandscape = $block.Begin
                    $pageConfig = if ($block.Begin) { $landscapeConfig } else { $portraitConfig }
                    $sectionContent = $false
                    $newPage = $false
                    continue
                }
                'heading' {
                    # A template that numbers its headings shows Word's number, so a typed one would appear twice.
                    $headingList = ''
                    $headingStyle = $config.styles.headings[$block.Level - 1]
                    $tocLevel = $block.Level
                    if ($block.Appendix -and $familyAppendices -and $block.Level -eq 1) {
                        # The appendix title, such as "Appendix A - Title": typed, unnumbered and not in the contents.
                        $format = $config.appendices.titleFormat
                        $letterAt = $format.IndexOf('{letter}')
                        $rest = $format.Substring($letterAt + 8)
                        $titleAt = $rest.IndexOf('{title}')
                        $inner = Format-WordTextRun ($format.Substring(0, $letterAt) + $block.Appendix)
                        if ($block.ContainsKey('Reference')) { $inner = (Format-BookmarkStart $block.Reference) + $inner + (Format-BookmarkEnd $block.Reference) }
                        $runs = $inner + (Format-WordTextRun $rest.Substring(0, $titleAt)) + (ConvertTo-InlineRun $block.Parts.Rest) + (Format-WordTextRun $rest.Substring($titleAt + 7))
                        $titleStyle = if ($config.appendices.titleStyle) { $config.appendices.titleStyle } else { $config.styles.body }
                        [void] $body.Append((Format-WordParagraph $titleStyle $runs -NewPage:$newPage))
                        $newPage = $false
                        $sectionContent = $true; $afterSectionBreak = $false
                        continue
                    }
                    if ($block.Appendix -and $familyAppendices) {
                        # Each letter's own heading styles, with the level written out, because some name only the list.
                        $family = @($config.appendices.families.($block.Appendix))
                        $headingStyle = $family[$block.Level - 2]
                        $tocLevel = $block.Level - 1
                        if (-not $familyLists.ContainsKey($block.Appendix)) {
                            $familyLists[$block.Appendix] = Get-StyleValue -StyleDoc $styleDoc -Ns $styleNs -StyleId $family[0] -XPath 'w:pPr/w:numPr/w:numId' -Attribute 'val'
                        }
                        if ($familyLists[$block.Appendix]) {
                            $headingList = '<w:numPr><w:ilvl w:val="{0}"/><w:numId w:val="{1}"/></w:numPr>' -f ($block.Level - 2), $familyLists[$block.Appendix]
                        }
                    } elseif ($block.Appendix) {
                        $headingList = '<w:numPr><w:ilvl w:val="{0}"/><w:numId w:val="{1}"/></w:numPr>' -f ($block.Level - 1), $appendixList
                    }
                    $automatic = $block.Appendix -or ($numberedLevels[$block.Level - 1] -and $block.Parts.Kind -eq 'number')
                    $shown = if ($automatic) { $block.Parts.Rest } else { $block.Text }
                    $entryText = Get-InlinePlainText $shown
                    if ($block.Appendix) { $entryText = "$($block.Number) $entryText" }
                    $entryStyle = if ($tocLevel -le $config.tocDepth) { $config.styles.tocEntries[$tocLevel - 1] }
                    $entry = ConvertTo-IndexEntry -Id ($nextId++) -Text $entryText -Style $entryStyle
                    if ($tocLevel -le $config.tocDepth) { $allIndexes.contents.Add($entry) }
                    $inner = ConvertTo-InlineRun $shown
                    if ($block.ContainsKey('Reference')) {
                        $field = $script:referenceFields[$block.Name]
                        if (!$block.Appendix -and !$numberedLevels[$block.Level - 1] -and $block.Parts.Kind -eq 'number') {
                            # The bookmark covers only the typed number or appendix label, which is what references show.
                            $inner = (Format-BookmarkStart $block.Reference) + (Format-WordTextRun $field.Result) + (Format-BookmarkEnd $block.Reference) +
                                (ConvertTo-InlineRun ($block.Parts.Separator + $block.Parts.Rest))
                        } else {
                            $inner = (Format-BookmarkStart $block.Reference) + $inner + (Format-BookmarkEnd $block.Reference)
                        }
                    }
                    $runs = (Format-BookmarkStart $entry) + $inner + (Format-BookmarkEnd $entry)
                    if ($block.Appendix -and $familyAppendices -and $chapterCaptions -and $block.Level -eq 2) {
                        # Hidden fields that start this appendix chapter's table and figure counts again.
                        foreach ($label in @($config.captions.table.label, $config.captions.figure.label)) {
                            $runs += (Format-FieldStart "SEQ $label \r 0 \h") + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                        }
                    }
                    [void] $body.Append((Format-WordParagraph $headingStyle $runs -Numbering $headingList -NewPage:$newPage))
                }
                { $_ -in 'table', 'figure' } {
                    $kind = $block.Kind
                    $list = $allIndexes[$kind + 's']
                    $caption = $config.captions.$kind
                    $above = $caption.position -eq 'above'
                    $number = $block.Number
                    $titleSeparator = if ($block.ContainsKey('Chapter')) { $block.Chapter.TitleSeparator } else { '. ' }
                    $entry = ConvertTo-IndexEntry -Id ($nextId++) -Text "$($caption.label) $number$titleSeparator$($block.Text)" -Style $config.styles.exhibitEntries
                    $list.Add($entry)
                    $captionStyle = if ($kind -eq 'table') { $config.styles.tableCaption } else { $config.styles.figureCaption }
                    $captionArguments = @{
                        Entry = $entry
                        Label = $caption.label
                        Number = $number
                        ChapterStyle = $block['ChapterStyle']
                        Text = $block.Text
                        Style = $captionStyle
                        KeepNext = $above
                        NewPage = $above -and $newPage
                        Reference = if ($block.ContainsKey('Reference')) { $block.Reference } else { $null }
                        Chapter = if ($block.ContainsKey('Chapter')) { $block.Chapter } else { $null }
                    }
                    if ($captionArguments.Chapter -and $captionArguments.Chapter.StyleId -and -not $captionArguments.Chapter.ContainsKey('StyleName')) {
                        $captionArguments.Chapter.StyleName = Get-StyleValue -StyleDoc $styleDoc -Ns $styleNs -StyleId $captionArguments.Chapter.StyleId -XPath 'w:name' -Attribute 'val'
                    }
                    $captionXml = Format-WordCaption @captionArguments
                    if ($above) { [void] $body.Append($captionXml) }
                    if ($kind -eq 'table') {
                        if ($newPage -and -not $above) { [void] $body.Append((Format-WordParagraph $config.styles.body '' -NewPage)) }
                        [void] $body.Append((Format-WordTable -Rows $block.Rows -Alignments $block.Alignments -Config $pageConfig -KeepWithCaption:(!$above)))
                    } else {
                        $image = @{ Id = $nextId++; Bytes = $block.Bytes; Alt = $block.Alt; Size = $block.Size }
                        $drawing = Add-Image -Image $image -Relations $rels -Zip $zip -Config $pageConfig -Stored $storedImages
                        [void] $body.Append((Format-WordParagraph $config.styles.image $drawing -KeepNext:(!$above) -NewPage:($newPage -and -not $above)))
                    }
                    if (-not $above) { [void] $body.Append($captionXml) }
                }
                'plainTable' {
                    if ($newPage) { [void] $body.Append((Format-WordParagraph $config.styles.body '' -NewPage)) }
                    [void] $body.Append((Format-WordTable -Rows $block.Rows -Alignments $block.Alignments -Config $pageConfig -HeaderStyle $block.HeaderCell -CellStyle $block.Cell))
                }
                'revisionRecord' {
                    # The template's own table: its header row, then a copy of its empty row for each revision.
                    $record = [xml]::new()
                    $record.LoadXml($config.revisionRecord.table)
                    $recordNs = Get-WordNamespace $record
                    $prototype = @($record.DocumentElement.SelectNodes('w:tr', $recordNs))[1]
                    [void] $record.DocumentElement.RemoveChild($prototype)
                    $entries = @($block.Entries)
                    if ($entries.Count -eq 0) { $entries = @(@{}) }
                    $columns = @($config.revisionRecord.columns)
                    foreach ($revision in $entries) {
                        $row = $prototype.CloneNode($true)
                        $cells = @($row.SelectNodes('w:tc', $recordNs))
                        for ($c = 0; $c -lt $cells.Count -and $c -lt $columns.Count; $c++) {
                            $value = if ($revision.Contains($columns[$c])) { [string] $revision[$columns[$c]] } else { '' }
                            $texts = @($cells[$c].SelectNodes('.//w:t', $recordNs))
                            if ($texts.Count -gt 0) {
                                $texts[0].InnerText = $value
                                for ($t = 1; $t -lt $texts.Count; $t++) { $texts[$t].InnerText = '' }
                            } elseif ($value) {
                                $paragraph = $cells[$c].SelectSingleNode('w:p', $recordNs)
                                $run = $paragraph.AppendChild($record.CreateElement('w', 'r', $wordNs))
                                $text = $run.AppendChild($record.CreateElement('w', 't', $wordNs))
                                $text.InnerText = $value
                            }
                        }
                        [void] $record.DocumentElement.AppendChild($row)
                    }
                    [void] $body.Append(($record.DocumentElement.OuterXml -replace '\s+xmlns:w="[^"]*"', ''))
                }
                'step' {
                    $style = $stepStyles[$block.Depth - 1]
                    if ($block.NewList) {
                        if ($block.Parent -eq 'step' -and $style.Abstract -eq $stepStyles[$block.Depth - 2].Abstract) {
                            # One list holds every level, so Word restarts the sub-steps itself.
                            $stepLists[$block.Depth] = $stepLists[$block.Depth - 1]
                        } else {
                            $num = $numbering.CreateElement('w', 'num', $wordNs)
                            [void] $num.SetAttribute('numId', $wordNs, "$nextNumId")
                            $abstract = $num.AppendChild($numbering.CreateElement('w', 'abstractNumId', $wordNs))
                            [void] $abstract.SetAttribute('val', $wordNs, $style.Abstract)
                            $override = $num.AppendChild($numbering.CreateElement('w', 'lvlOverride', $wordNs))
                            [void] $override.SetAttribute('ilvl', $wordNs, "$($style.Level)")
                            $start = $override.AppendChild($numbering.CreateElement('w', 'startOverride', $wordNs))
                            [void] $start.SetAttribute('val', $wordNs, "$($block.Start)")
                            $cleanup = $numbering.SelectSingleNode('/w:numbering/w:numIdMacAtCleanup', $numberingNs)
                            if ($cleanup) { [void] $numbering.DocumentElement.InsertBefore($num, $cleanup) } else { [void] $numbering.DocumentElement.AppendChild($num) }
                            $stepLists[$block.Depth] = $nextNumId++
                        }
                    }
                    $numberingXml = '<w:numPr><w:ilvl w:val="{0}"/><w:numId w:val="{1}"/></w:numPr>' -f $style.Level, $stepLists[$block.Depth]
                    [void] $body.Append((Format-WordParagraph @($config.styles.steps)[$block.Depth - 1] (ConvertTo-InlineRun $block.Text) -NewPage:$newPage -Numbering $numberingXml))
                }
                'bullet' {
                    $style = @($config.styles.bullet)[$block.Depth - 1]
                    [void] $body.Append((Format-WordParagraph $style (ConvertTo-InlineRun $block.Text) -NewPage:$newPage))
                }
                default {
                    $styleKey = if ($block.Kind -eq 'check') { 'checklist' } else { $block.Kind }
                    $style = $config.styles.$styleKey
                    # A checklist item sits inside the item above it. Everything else sits inside the item at its own depth.
                    $depth = if ($block.ContainsKey('Depth')) { $block.Depth } else { 0 }
                    if ($block.Kind -eq 'check') { $depth-- }
                    $indent = 0
                    if ($depth -gt 0) {
                        if ($block.Kind -eq 'body') {
                            $style = @($config.styles.listText)[[Math]::Min($depth, @($config.styles.listText).Count) - 1]
                        } elseif ($listIndents.Count -gt 0) {
                            $indent = $listIndents[[Math]::Min($depth, $listIndents.Count) - 1] + [int] (Get-StyleValue -StyleDoc $styleDoc -Ns $styleNs -StyleId $style -XPath 'w:pPr/w:ind' -Attribute 'left')
                        }
                    }
                    $runs = switch ($block.Kind) {
                        'command' { Format-CommandRun $block.Text }
                        'code' { @($block.Lines | ForEach-Object { Format-CommandRun $_ }) -join '<w:r><w:br/></w:r>' }
                        # A plain box symbol, not a clickable control, so it prints the same everywhere.
                        'check' { (Format-WordTextRun ($(if ($block.Checked) { [char] 0x2612 } else { [char] 0x2610 }))) + '<w:r><w:tab/></w:r>' + (ConvertTo-InlineRun $block.Text) }
                        # An empty paragraph. Its style draws the line, usually as a border.
                        'horizontalLine' { '' }
                        default { ConvertTo-InlineRun $block.Text }
                    }
                    [void] $body.Append((Format-WordParagraph $style $runs -NewPage:$newPage -Indent $indent))
                }
            }
            if ($block.Kind -ne 'break') { $newPage = $false }
            if ($block.Kind -notin 'break', 'landscape') { $sectionContent = $true; $afterSectionBreak = $false }
        }
        Set-BodyMarkerContent -Marker $markers.body -Markup $body.ToString()
        $inAppendix = $false
        $letter = ''
        $appendixFooters = @{}
        $ownAppendixSections = $familyAppendices -and $config.appendices.section
        for ($k = 0; $k -le $sectionBreaks.Count; $k++) {
            $final = $k -eq $sectionBreaks.Count
            if ($chapterStarts.Contains($k)) { $inAppendix = $true; $letter = $chapterLetters[$k] }
            if ($inAppendix -and $ownAppendixSections) {
                # A posted template's appendix section: pages restart at 1, with the letter in the footer.
                $fragment = $doc.CreateDocumentFragment()
                $fragment.InnerXml = $config.appendices.section
                $section = $fragment.FirstChild
                if (-not $chapterStarts.Contains($k)) { ConvertTo-FollowingSection $section $ns }
                if (-not $appendixFooters.ContainsKey($letter)) {
                    $appendixFooters[$letter] = Copy-AppendixFooter -Zip $zip -Section $section -Ns $ns -Relations $rels -ContentTypes $contentTypes -Letter $letter -Tag $config.appendices.letterTag
                }
                foreach ($reference in $section.SelectNodes('w:footerReference', $ns)) {
                    if ($appendixFooters[$letter].ContainsKey($reference.GetAttribute('type', $wordNs))) {
                        [void] $reference.SetAttribute('id', $officeRelationNs, $appendixFooters[$letter][$reference.GetAttribute('type', $wordNs)])
                    }
                }
                if ($final) { [void] $bodySection.ParentNode.ReplaceChild($section, $bodySection) }
            } else {
                $section = if ($final) { $bodySection } else { $bodySection.CloneNode($true) }
                if ($k -gt 0) { ConvertTo-FollowingSection $section $ns }
                if ($inAppendix) { Format-AppendixPage -Section $section -Ns $ns -Restart ($chapterStarts.Contains($k)) }
            }
            $isLandscape = if ($final) { $landscapeLast } else { $sectionBreaks[$k] }
            if ($isLandscape) { ConvertTo-LandscapeSection $section $ns }
            if (!$final) {
                $placeholder = $doc.SelectSingleNode("//w:sectPr[@w:rsidR='MarkdownSection$k']", $ns)
                [void] $placeholder.ParentNode.ReplaceChild($section, $placeholder)
            }
        }
        $toc = Format-WordIndex -Instruction (Get-TocInstruction $config $styleNames) -Entries ($allIndexes.contents.ToArray()) -FallbackStyle $config.styles.tocEntries[0]
        $tablesInstruction = 'TOC \h \z \c "{0}"' -f $config.captions.table.label
        $figuresInstruction = 'TOC \h \z \c "{0}"' -f $config.captions.figure.label
        if ($config.PSObject.Properties['indexes']) {
            if ($config.indexes.tables) { $tablesInstruction = $config.indexes.tables }
            if ($config.indexes.figures) { $figuresInstruction = $config.indexes.figures }
        }
        $listTables = Format-WordIndex -Instruction $tablesInstruction -Entries ($allIndexes.tables.ToArray()) -FallbackStyle $config.styles.exhibitEntries
        $listFigures = Format-WordIndex -Instruction $figuresInstruction -Entries ($allIndexes.figures.ToArray()) -FallbackStyle $config.styles.exhibitEntries
        Set-BodyMarkerContent -Marker $markers.contents -Markup ($toc -join '')
        Set-BodyMarkerContent -Marker $markers.tables -Markup ($listTables -join '')
        Set-BodyMarkerContent -Marker $markers.figures -Markup ($listFigures -join '')
        $pngTypes = @($contentTypes.DocumentElement.SelectNodes('*[@Extension="png"]'))
        if ($allIndexes.figures.Count -gt 0 -and $pngTypes.Count -eq 0) {
            $type = $contentTypes.CreateElement('Default', $contentTypeNs)
            $type.SetAttribute('Extension', 'png')
            $type.SetAttribute('ContentType', 'image/png')
            [void] $contentTypes.DocumentElement.PrependChild($type)
        }
        # The document's title property, when the template has document properties.
        if ($zip.GetEntry('docProps/core.xml')) {
            $core = Read-Part $zip 'docProps/core.xml'
            $coreNs = [Xml.XmlNamespaceManager]::new($core.NameTable)
            $coreNs.AddNamespace('dc', 'http://purl.org/dc/elements/1.1/')
            $title = $core.SelectSingleNode('//dc:title', $coreNs)
            if ($title) { $title.InnerText = $values.title }
            Write-Part -Zip $zip -Name 'docProps/core.xml' -Part $core
        }
        if ($numbering) { Write-Part -Zip $zip -Name 'word/numbering.xml' -Part $numbering }
        Write-Part -Zip $zip -Name 'word/document.xml' -Part $doc
        Write-Part -Zip $zip -Name 'word/_rels/document.xml.rels' -Part $rels
        Write-Part -Zip $zip -Name '[Content_Types].xml' -Part $contentTypes
    } finally { $zip.Dispose() }
    [IO.File]::Move($temp, $destination, $Force.IsPresent)
} finally {
    if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
}

Write-Information "Created $destination" -InformationAction Continue
if ($supplement) { Write-Information (Format-SupplementSummary $supplement.Summary) -InformationAction Continue }

if ($Finish) {
    $finishResult = $null
    try {
        . (Join-Path $PSScriptRoot Finish-WordDocument.ps1)
        $finishResult = Invoke-WordFinish -Path $destination
        if ($finishResult.status -eq 'updated') { Write-Information 'Updated Word fields.' -InformationAction Continue }
        else { Write-Warning ($finishResult.issues -join ' ') }
    } catch { Write-Warning $_.Exception.Message }
    if (!$finishResult -or $finishResult.status -ne 'updated') {
        Write-Warning $manualSteps
    }
}
