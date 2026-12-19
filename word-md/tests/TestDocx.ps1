# Builds small .docx packages for the word-md tests. Each test passes only the XML it cares about.

$script:WordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$script:RelNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
# WORDMD_CONVERTER can point the tests at another copy, for example to show a test fails before a fix.
$script:Converter = if ($env:WORDMD_CONVERTER) { $env:WORDMD_CONVERTER } else { [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../Convert-WordDocumentToMarkdown.ps1')) }
$script:RepoRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))

# A 1x1 PNG, enough for byte comparisons.
$script:PngBytes = [Convert]::FromBase64String('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==')

function New-TestStyle([string] $Id, [string] $Name, [string] $PPr = '', [string] $BasedOn) {
    $based = if ($BasedOn) { "<w:basedOn w:val=""$BasedOn""/>" } else { '' }
    "<w:style w:type=""paragraph"" w:styleId=""$Id""><w:name w:val=""$Name""/>$based<w:pPr>$PPr</w:pPr></w:style>"
}

function Get-DefaultTestStyles {
    $styles = @(
        New-TestStyle 'Normal' 'Normal'
        New-TestStyle 'BodyText' 'Body Text' '' 'Normal'
        New-TestStyle 'Title' 'Title' '' 'Normal'
        New-TestStyle 'CoverMarking' 'Cover Marking'
        New-TestStyle 'CoverRelease' 'Cover Release'
        New-TestStyle 'CoverStatus' 'Cover Status'
        New-TestStyle 'TableCaption' 'Table Caption' '<w:keepNext/>'
        New-TestStyle 'FigureCaption' 'Figure Caption'
        New-TestStyle 'Caption' 'caption'
        New-TestStyle 'TOC1' 'toc 1'
        New-TestStyle 'ListBullet' 'List Bullet'
    )
    foreach ($level in 1..9) {
        $styles += New-TestStyle "Heading$level" "heading $level" "<w:outlineLvl w:val=""$($level - 1)""/>" 'Normal'
    }
    $styles -join ''
}

function Get-TestParagraph([string] $Text, [string] $Style, [string] $PPr = '') {
    $styleXml = if ($Style) { "<w:pStyle w:val=""$Style""/>" } else { '' }
    $escaped = [Security.SecurityElement]::Escape($Text)
    "<w:p><w:pPr>$styleXml$PPr</w:pPr><w:r><w:t xml:space=""preserve"">$escaped</w:t></w:r></w:p>"
}

function Get-TestTable([string[][]] $Rows) {
    $rowXml = foreach ($row in $Rows) {
        $cells = foreach ($cell in $row) { "<w:tc>$(Get-TestParagraph $cell)</w:tc>" }
        "<w:tr>$($cells -join '')</w:tr>"
    }
    "<w:tbl>$($rowXml -join '')</w:tbl>"
}

# An inline picture paragraph that points at relationship $RelId.
function Get-TestImage([string] $RelId, [string] $Alt = 'Picture') {
    $altXml = [Security.SecurityElement]::Escape($Alt)
    '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
    "<wp:docPr id=""1"" name=""Picture"" descr=""$altXml""/>" +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    "<pic:blipFill><a:blip r:embed=""$RelId""/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"
}

<#
Writes a .docx to $Path.
-Body        XML for the children of w:body.
-Styles      XML for w:style elements; defaults to Get-DefaultTestStyles.
-Numbering   XML for the children of w:numbering; omitted when empty.
-Headers     hashtable of header file name to its w:hdr inner XML; each gets relationship id rIdH<name>.
-Media       hashtable of relationship id to @{ Name = 'media/image1.png'; Bytes = [byte[]] }.
-Relationships extra Relationship elements for document.xml.rels.
#>
function New-TestDocx {
    param(
        [Parameter(Mandatory)] [string] $Path,
        [string] $Body = '',
        [string] $Styles,
        [string] $Numbering,
        [hashtable] $Headers = @{},
        [hashtable] $Media = @{},
        [string] $Comments,
        [string] $CommentsExtended,
        [string] $Relationships = ''
    )
    if (!$PSBoundParameters.ContainsKey('Styles')) { $Styles = Get-DefaultTestStyles }
    $parts = [ordered]@{}
    $commentType = if ($Comments) { '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>' } else { '' }
    $parts['[Content_Types].xml'] = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="emf" ContentType="image/x-emf"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' + $commentType + '</Types>'
    $parts['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    $rels = [Text.StringBuilder]::new('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
    [void] $rels.Append('<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
    if ($Comments) {
        [void] $rels.Append('<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>')
        $parts['word/comments.xml'] = "<?xml version=`"1.0`" encoding=`"UTF-8`"?><w:comments xmlns:w=`"$WordNs`" xmlns:w14=`"http://schemas.microsoft.com/office/word/2010/wordml`">$Comments</w:comments>"
    }
    if ($CommentsExtended) {
        # Word keeps replies and resolved status here, keyed by the w14:paraId of each comment's last paragraph.
        [void] $rels.Append('<Relationship Id="rIdCommentsEx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>')
        $parts['word/commentsExtended.xml'] = "<?xml version=`"1.0`" encoding=`"UTF-8`"?><w15:commentsEx xmlns:w15=`"http://schemas.microsoft.com/office/word/2012/wordml`">$CommentsExtended</w15:commentsEx>"
    }
    $sectPr = ''
    foreach ($name in $Headers.Keys) {
        $id = "rIdH$($name -replace '\W','')"
        [void] $rels.Append("<Relationship Id=""$id"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"" Target=""$name""/>")
        $sectPr += "<w:headerReference w:type=""default"" r:id=""$id""/>"
        $parts["word/$name"] = "<?xml version=""1.0"" encoding=""UTF-8""?><w:hdr xmlns:w=""$WordNs"" xmlns:v=""urn:schemas-microsoft-com:vml"" xmlns:o=""urn:schemas-microsoft-com:office:office"">$($Headers[$name])</w:hdr>"
    }
    foreach ($id in $Media.Keys) {
        [void] $rels.Append("<Relationship Id=""$id"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"" Target=""$($Media[$id].Name)""/>")
    }
    [void] $rels.Append($Relationships).Append('</Relationships>')
    $parts['word/_rels/document.xml.rels'] = $rels.ToString()
    $parts['word/document.xml'] = "<?xml version=""1.0"" encoding=""UTF-8""?><w:document xmlns:w=""$WordNs"" xmlns:r=""$RelNs""><w:body>$Body<w:sectPr>$sectPr</w:sectPr></w:body></w:document>"
    $parts['word/styles.xml'] = "<?xml version=""1.0"" encoding=""UTF-8""?><w:styles xmlns:w=""$WordNs"">$Styles</w:styles>"
    if ($Numbering) {
        $parts['word/numbering.xml'] = "<?xml version=""1.0"" encoding=""UTF-8""?><w:numbering xmlns:w=""$WordNs"">$Numbering</w:numbering>"
    }

    $directory = [IO.Path]::GetDirectoryName($Path)
    if ($directory) { [void] [IO.Directory]::CreateDirectory($directory) }
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path }
    $zip = [IO.Compression.ZipFile]::Open($Path, 'Create')
    try {
        foreach ($name in $parts.Keys) {
            $writer = [IO.StreamWriter]::new($zip.CreateEntry($name).Open(), [Text.UTF8Encoding]::new($false))
            try { $writer.Write($parts[$name]) } finally { $writer.Dispose() }
        }
        foreach ($id in $Media.Keys) {
            $stream = $zip.CreateEntry("word/$($Media[$id].Name)").Open()
            try { $stream.Write($Media[$id].Bytes, 0, $Media[$id].Bytes.Length) } finally { $stream.Dispose() }
        }
    } finally { $zip.Dispose() }
    Get-Item -LiteralPath $Path
}

# Replaces text in one part of an existing .docx, in place.
function Update-TestDocxPart([string] $Path, [string] $Part, [hashtable] $Replace) {
    $zip = [IO.Compression.ZipFile]::Open($Path, 'Update')
    try {
        $entry = $zip.GetEntry($Part)
        $reader = [IO.StreamReader]::new($entry.Open())
        try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
        foreach ($key in $Replace.Keys) {
            if (!$text.Contains($key)) { throw "Test setup: '$key' not found in $Part." }
            $text = $text.Replace($key, $Replace[$key])
        }
        $entry.Delete()
        $writer = [IO.StreamWriter]::new($zip.CreateEntry($Part).Open(), [Text.UTF8Encoding]::new($false))
        try { $writer.Write($text) } finally { $writer.Dispose() }
    } finally { $zip.Dispose() }
}

<#
Runs the converter and returns @{ Output; Warnings; Markdown; Path }.
Any arguments after -Docx are passed to the converter.
#>
function Invoke-TestConversion {
    param([Parameter(Mandatory)] [string] $Docx, [string] $OutputPath, [switch] $ExtractImages, [string] $MediaDirectory, [switch] $Force,
        [switch] $Split, [string] $PartsDirectory, [string] $TemplateConfig)
    $arguments = @{ InputPath = $Docx; WarningVariable = 'warnings'; WarningAction = 'SilentlyContinue' }
    if ($Split) { $arguments.Split = $true }
    if ($PartsDirectory) { $arguments.PartsDirectory = $PartsDirectory }
    if ($OutputPath) { $arguments.OutputPath = $OutputPath }
    if ($ExtractImages) { $arguments.ExtractImages = $true }
    if ($MediaDirectory) { $arguments.MediaDirectory = $MediaDirectory }
    if ($Force) { $arguments.Force = $true }
    if ($TemplateConfig) { $arguments.TemplateConfig = $TemplateConfig }
    $warnings = $null
    $output = @(& $script:Converter @arguments)
    $path = if ($OutputPath) { $OutputPath } else { [IO.Path]::ChangeExtension($Docx, '.md') }
    @{
        Output = $output
        Warnings = @($warnings | ForEach-Object { [string] $_.Message })
        Markdown = [IO.File]::ReadAllText($path)
        Path = $path
    }
}

# The frontmatter lines between the --- markers, or an empty array.
function Get-TestFrontmatter([string] $Markdown) {
    $lines = $Markdown -split "`n"
    if ($lines[0] -ne '---') { return @() }
    $end = [Array]::IndexOf($lines, '---', 1)
    @($lines[1..($end - 1)])
}

# The Markdown after the frontmatter.
function Get-TestBody([string] $Markdown) {
    if ($Markdown.StartsWith("---`n")) {
        $end = $Markdown.IndexOf("`n---`n", 3)
        return $Markdown.Substring($end + 5).Trim()
    }
    $Markdown.Trim()
}
