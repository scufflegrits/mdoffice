#Requires -Version 7.0

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)] [string] $Template,
    [string] $Output,
    [string] $Overrides,
    [switch] $Force
)

Set-StrictMode -Version Latest
. "$PSScriptRoot/TemplateConfig.ps1"
$ErrorActionPreference = 'Stop'
$wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

function Read-TemplatePart($Package, [string] $Name) {
    $entry = $Package.GetEntry($Name)
    if (-not $entry) { throw "The template does not contain '$Name'." }
    $stream = $entry.Open()
    try {
        $part = [xml]::new()
        $readerSettings = [Xml.XmlReaderSettings]::new()
        $readerSettings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
        $reader = [Xml.XmlReader]::Create($stream, $readerSettings)
        try { $part.Load($reader) } finally { $reader.Dispose() }
        return ,$part
    } finally { $stream.Dispose() }
}

function Get-TemplateNamespace([xml] $Part) {
    $namespace = [Xml.XmlNamespaceManager]::new($Part.NameTable)
    $namespace.AddNamespace('w', $wordNamespace)
    return ,$namespace
}

function Merge-ConfigOverride(
    [Collections.IDictionary] $Target,
    [Collections.IDictionary] $Source,
    [string] $Prefix = ''
) {
    foreach ($key in $Source.Keys) {
        $field = "$Prefix$key"
        if ($key -ceq 'template' -or $Target.Keys -cnotcontains $key) {
            throw "Unknown or generated override '$field'."
        }
        if ($Target[$key] -is [Collections.IDictionary]) {
            if ($Source[$key] -isnot [Collections.IDictionary]) { throw "Override '$field' must be a JSON object." }
            Merge-ConfigOverride -Target $Target[$key] -Source $Source[$key] -Prefix "$field."
        } else {
            $Target[$key] = $Source[$key]
        }
    }
}

function Find-TableStyle($StyleById, [Xml.XmlElement] $BodyMarker, [Xml.XmlNamespaceManager] $Namespace) {
    $candidates = @(
        $BodyMarker.SelectNodes('following-sibling::w:tbl/w:tblPr/w:tblStyle', $Namespace) |
            ForEach-Object { $_.GetAttribute('val', $wordNamespace) } |
            Sort-Object -Unique -CaseSensitive
    )
    if ($candidates.Count -eq 0) {
        $candidates = @(
            $StyleById.Values | Where-Object {
                $_.GetAttribute('type', $wordNamespace) -ceq 'table' -and
                    $_.GetAttribute('customStyle', $wordNamespace) -in '1', 'true', 'on'
            } | ForEach-Object { $_.GetAttribute('styleId', $wordNamespace) } | Sort-Object
        )
    }
    switch ($candidates.Count) {
        0 { return 'TableGrid' }
        1 { return $candidates[0] }
        default {
            throw "Multiple table styles are plausible: $($candidates -join ', '). Choose one with styles.table in -Overrides."
        }
    }
}

function Confirm-TemplateStyle($StyleById, $Id, [string] $Type, [string] $Role) {
    if ($Id -isnot [string] -or -not $StyleById.ContainsKey($Id)) {
        $available = @(
            $StyleById.Values | Where-Object { $_.GetAttribute('type', $wordNamespace) -ceq $Type } |
                ForEach-Object { $_.GetAttribute('styleId', $wordNamespace) } | Sort-Object
        )
        throw "Style '$Id' for styles.$Role is missing. Choose a $Type style ID with -Overrides. Available: $($available -join ', ')."
    }
    if ($StyleById[$Id].GetAttribute('type', $wordNamespace) -cne $Type) {
        throw "Style '$Id' for styles.$Role must be a $Type style."
    }
}

function Get-BodyWidth([Xml.XmlElement] $Marker, [Xml.XmlNamespaceManager] $Namespace) {
    $section = $Marker.SelectSingleNode(
        'following-sibling::w:p[w:pPr/w:sectPr][1]/w:pPr/w:sectPr | following-sibling::w:sectPr[1]', $Namespace
    )
    if ($section) {
        $size = $section.SelectSingleNode('w:pgSz', $Namespace)
        $margins = $section.SelectSingleNode('w:pgMar', $Namespace)
        if ($size -and $margins) {
            $width = $size.GetAttribute('w', $wordNamespace)
            $left = $margins.GetAttribute('left', $wordNamespace)
            $right = $margins.GetAttribute('right', $wordNamespace)
            if ($width -match '^\d+$' -and $left -match '^\d+$' -and $right -match '^\d+$') {
                return [math]::Round(([double] $width - [double] $left - [double] $right) / 1440, 3)
            }
        }
    }
    throw 'The body section needs explicit page width and margins or a pageWidthInches value in -Overrides.'
}

$templatePath = (Resolve-Path -LiteralPath $Template).ProviderPath
if ([IO.Path]::GetExtension($templatePath) -ine '.docx') { throw 'Provide a .docx file for -Template.' }
if (-not $Output) {
    $baseName = [IO.Path]::GetFileNameWithoutExtension($templatePath) -replace '\s+', '-'
    $Output = Join-Path ([IO.Path]::GetDirectoryName($templatePath)) "$baseName.config.json"
}
$outputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
if ([IO.Path]::GetExtension($outputPath) -ine '.json') { throw 'Provide a .json path for -Output.' }
if ((Test-Path -LiteralPath $outputPath) -and -not $Force) { throw "Output exists. Use -Force to replace '$outputPath'." }
$outputDir = [IO.Path]::GetDirectoryName($outputPath)

$config = [ordered] @{
    template = [IO.Path]::GetRelativePath($outputDir, $templatePath)
    metadataTags = [ordered] @{ title = 'DocTitle'; release = 'Release'; marking = 'Marking' }
    bookmarks = [ordered] @{ contents = 'ContentsStart'; tables = 'TablesStart'; figures = 'FiguresStart'; body = 'BodyStart' }
    styles = [ordered] @{
        body = $null
        headings = @('Heading1', 'Heading2', 'Heading3')
        bullet = 'ListBullet'
        table = $null
        cell = $null
        image = $null
        tableCaption = $null
        figureCaption = $null
        tocEntries = @('TOC1', 'TOC2', 'TOC3')
        exhibitEntries = 'TableofFigures'
    }
    tocDepth = 5
    repeatTableHeader = $true
    captions = [ordered] @{
        table = [ordered] @{ label = 'Table'; position = 'above' }
        figure = [ordered] @{ label = 'Figure'; position = 'below' }
    }
    pageWidthInches = $null
    maxImageWidthInches = $null
    maxImageHeightInches = $null
}
foreach ($field in $optionalMetadataTags.Keys) {
    $config.metadataTags[$field] = $optionalMetadataTags[$field]
}
if ($Overrides) {
    $overridePath = (Resolve-Path -LiteralPath $Overrides).ProviderPath
    if ($outputPath -ieq $overridePath) { throw 'The output must differ from the overrides file.' }
    $overrideData = Get-Content -Raw -LiteralPath $overridePath | ConvertFrom-Json -AsHashtable
    if ($overrideData -isnot [Collections.IDictionary]) { throw '-Overrides must contain a JSON object.' }
    Merge-ConfigOverride -Target $config -Source $overrideData
}

$package = [IO.Compression.ZipFile]::OpenRead($templatePath)
try {
    foreach ($partName in '[Content_Types].xml', 'word/_rels/document.xml.rels', 'docProps/core.xml') {
        if (-not $package.GetEntry($partName)) { throw "The converter requires the template part '$partName'." }
    }
    $document = Read-TemplatePart -Package $package -Name 'word/document.xml'
    $styleDocument = Read-TemplatePart -Package $package -Name 'word/styles.xml'
    $controls = @(
        foreach ($partName in @('word/document.xml') + @($package.Entries.FullName -match '^word/(header|footer)\d+\.xml$')) {
            $part = if ($partName -eq 'word/document.xml') { $document } else { Read-TemplatePart -Package $package -Name $partName }
            $partNamespace = Get-TemplateNamespace $part
            foreach ($control in $part.SelectNodes('//w:sdt[w:sdtPr/w:tag]', $partNamespace)) {
                [pscustomobject] @{
                    Tag = $control.SelectSingleNode('w:sdtPr/w:tag', $partNamespace).GetAttribute('val', $wordNamespace)
                    HasText = $null -ne $control.SelectSingleNode('w:sdtContent//w:t', $partNamespace)
                    Part = $partName
                }
            }
        }
    )
} finally { $package.Dispose() }

# Older templates may have none or only some of the optional controls.
foreach ($field in $optionalMetadataTags.Keys) {
    if ($Overrides -and $overrideData.Contains('metadataTags') -and $overrideData.metadataTags.Contains($field)) { continue }
    if (@($controls | Where-Object Tag -ceq $config.metadataTags[$field]).Count -eq 0) {
        $config.metadataTags.Remove($field)
    }
}
foreach ($field in $config.metadataTags.Keys) {
    $tag = $config.metadataTags[$field]
    $matchingControls = @($controls | Where-Object { $_.Tag -ceq $tag })
    if ($tag -isnot [string] -or [string]::IsNullOrWhiteSpace($tag) -or $matchingControls.Count -eq 0) {
        $availableTags = @($controls | ForEach-Object { $_.Tag } | Sort-Object -Unique -CaseSensitive)
        throw "Metadata tag '$tag' for '$field' was not found. Available tags: $($availableTags -join ', ')."
    }
    foreach ($control in $matchingControls) {
        if (-not $control.HasText) {
            throw "Metadata control '$tag' in '$($control.Part)' needs placeholder text."
        }
    }
}
if (@($config.metadataTags.Values | Sort-Object -Unique -CaseSensitive).Count -ne $config.metadataTags.Count) {
    throw 'Each metadata field requires a distinct tag. A tag may occur in multiple places.'
}

$namespace = Get-TemplateNamespace $document
$bodyParagraphs = @($document.SelectNodes('/w:document/w:body/w:p', $namespace))
$markers = @{}
$previousIndex = -1
foreach ($role in 'contents', 'tables', 'figures', 'body') {
    $name = $config.bookmarks[$role]
    $matchesForMarker = @($document.SelectNodes('/w:document/w:body/w:p/w:bookmarkStart', $namespace) |
        Where-Object { $_.GetAttribute('name', $wordNamespace) -ceq $name })
    if ($matchesForMarker.Count -ne 1) {
        throw "Expected exactly one bookmark '$name' in a body paragraph for '$role'. Add it or set bookmarks.$role in -Overrides."
    }
    $bookmark = $matchesForMarker[0]
    $paragraph = $bookmark.ParentNode
    $id = $bookmark.GetAttribute('id', $wordNamespace)
    $ends = @($paragraph.SelectNodes('w:bookmarkEnd', $namespace) |
        Where-Object { $_.GetAttribute('id', $wordNamespace) -ceq $id })
    if ($ends.Count -ne 1 -or $paragraph.SelectSingleNode('w:pPr/w:sectPr | .//w:fldChar | .//w:fldSimple', $namespace)) {
        throw "Bookmark '$name' needs a dedicated placeholder paragraph with no section break or Word field."
    }
    $index = [array]::IndexOf($bodyParagraphs, $paragraph)
    if ($index -le $previousIndex) {
        throw 'Put the bookmark paragraphs in this order: contents, tables, figures, body.'
    }
    $previousIndex = $index
    $markers[$role] = $paragraph
}
if (!$markers.contents.SelectSingleNode('preceding-sibling::w:p/w:pPr/w:sectPr', $namespace)) {
    throw 'The template cover needs its own section. Insert a Next Page section break after the cover, before the Table of Contents heading. A page break alone would count the cover as page i.'
}

$styleNamespace = Get-TemplateNamespace $styleDocument
$styleById = [Collections.Generic.Dictionary[string, Xml.XmlElement]]::new([StringComparer]::Ordinal)
foreach ($styleNode in $styleDocument.SelectNodes('/w:styles/w:style', $styleNamespace)) {
    $styleById.Add($styleNode.GetAttribute('styleId', $wordNamespace), $styleNode)
}
# Extend the defaults only through consecutive styles present in the template.
foreach ($role in 'headings', 'tocEntries') {
    if ($Overrides -and $overrideData.Contains('styles') -and $overrideData.styles.Contains($role)) { continue }
    $prefix = if ($role -eq 'headings') { 'Heading' } else { 'TOC' }
    foreach ($level in 4..$maxHeadingDepth) {
        if (!$styleById.ContainsKey("$prefix$level")) { break }
        $config.styles[$role] += "$prefix$level"
    }
}
$bodyStyle = if ($styleById.ContainsKey('BodyText')) { 'BodyText' } else { 'Normal' }
if ($null -eq $config.styles.body) { $config.styles.body = $bodyStyle }
if ($null -eq $config.styles.cell) {
    $config.styles.cell = if ($styleById.ContainsKey('ExhibitCell')) { 'ExhibitCell' } else { $config.styles.body }
}
if ($null -eq $config.styles.image) {
    $config.styles.image = if ($styleById.ContainsKey('ExhibitImage')) { 'ExhibitImage' } else { $config.styles.body }
}
$preferredCaptions = @{ tableCaption = 'TableCaption'; figureCaption = 'FigureCaption' }
foreach ($role in $preferredCaptions.Keys) {
    $preferred = $preferredCaptions[$role]
    if ($null -eq $config.styles[$role]) {
        $config.styles[$role] = if ($styleById.ContainsKey($preferred)) { $preferred } else { 'Caption' }
    }
}
# Bullet levels, steps, commands, code, notes, checklists and links are added only when the template has the usual styles. Otherwise the converter
# reports that the template has no style for them, and an override can name a stand-in.
$optionalStyles = [ordered] @{
    steps = @('ListNumber', 'ListNumber2', 'ListNumber3')
    listText = @('ListContinue', 'ListContinue2', 'ListContinue3')
    command = 'MacroText'
    code = 'CodeBlock'
    checklist = 'Checklist'
    note = 'Note'
    caution = 'Caution'
    warning = 'Warning'
    link = 'Hyperlink'
}
# Nested bullets need one style for each level. Without them, only the top level can be used.
if ($config.styles.bullet -ceq 'ListBullet' -and $styleById.ContainsKey('ListBullet2') -and $styleById.ContainsKey('ListBullet3')) {
    $config.styles.bullet = @('ListBullet', 'ListBullet2', 'ListBullet3')
}
foreach ($role in $optionalStyles.Keys) {
    if ($config.styles.Contains($role)) { continue }
    $ids = @($optionalStyles[$role])
    if (@($ids | Where-Object { -not $styleById.ContainsKey($_) }).Count -eq 0) { $config.styles[$role] = $optionalStyles[$role] }
}
if ($null -eq $config.styles.table) {
    $config.styles.table = Find-TableStyle -StyleById $styleById -BodyMarker $markers.body -Namespace $namespace
}

# Preserve explicit depths. Limit only the default for older, shorter mappings.
if (!$Overrides -or !$overrideData.Contains('tocDepth')) {
    $config.tocDepth = [Math]::Min($config.tocDepth, [Math]::Min($config.styles.headings.Count, $config.styles.tocEntries.Count))
}
Assert-HeadingConfig $config
foreach ($role in $config.styles.Keys) {
    $type = switch ($role) { 'table' { 'table' } 'link' { 'character' } default { 'paragraph' } }
    if ($role -in 'headings', 'tocEntries', 'steps', 'listText', 'bullet') {
        foreach ($id in $config.styles[$role]) {
            Confirm-TemplateStyle -StyleById $styleById -Id $id -Type $type -Role $role
        }
    } else {
        Confirm-TemplateStyle -StyleById $styleById -Id $config.styles[$role] -Type $type -Role $role
    }
}

foreach ($kind in 'table', 'figure') {
    $caption = $config.captions[$kind]
    if ($caption.label -isnot [string] -or $caption.label -notmatch '^[A-Za-z][A-Za-z0-9_]*$' -or $caption.position -isnot [string] -or
        $caption.position -notin 'above', 'below') {
        throw "Provide a one-word caption label and an above or below position for '$kind'."
    }
}
if ($config.captions.table.label -ieq $config.captions.figure.label) { throw 'Table and figure labels must differ.' }
if ($config.repeatTableHeader -isnot [bool]) { throw 'repeatTableHeader must be true or false.' }
if ($null -eq $config.pageWidthInches) {
    $config.pageWidthInches = Get-BodyWidth -Marker $markers.body -Namespace $namespace
}
# Null limits follow the actual page and margins of each section at conversion time.
foreach ($key in 'pageWidthInches', 'maxImageWidthInches', 'maxImageHeightInches') {
    $value = $config[$key]
    if ($null -eq $value -and $key -ne 'pageWidthInches') { continue }
    if ($value -isnot [ValueType] -or $value -is [bool] -or -not [double]::IsFinite($value) -or $value -le 0) {
        throw "$key must be a positive number."
    }
}

$oldContents = $document.SelectSingleNode('//w:instrText[starts-with(normalize-space(.), "TOC ")] | //w:fldSimple[starts-with(normalize-space(@w:instr), "TOC ")]', $namespace)
if ($oldContents) {
    Write-Warning 'Existing TOC or exhibit-list fields were found. Review them before conversion to avoid duplicate lists.'
}

if ($PSCmdlet.ShouldProcess($outputPath, 'Write Word template configuration')) {
    [void] [IO.Directory]::CreateDirectory($outputDir)
    $temporary = Join-Path $outputDir ('.word-config-' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
        $json = $config | ConvertTo-Json -Depth 8
        [IO.File]::WriteAllText($temporary, $json + [Environment]::NewLine)
        [IO.File]::Move($temporary, $outputPath, $Force.IsPresent)
    } finally {
        if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) }
    }
    Write-Information "Created $outputPath" -InformationAction Continue
}
