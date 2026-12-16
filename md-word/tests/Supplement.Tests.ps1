# Run from md-word: Invoke-Pester ./tests/Supplement.Tests.ps1

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:MakeDocx = Join-Path $PSScriptRoot '../supplement-sample/New-SupplementDocx.ps1'
    $script:SampleFolder = Join-Path $PSScriptRoot '../supplement-sample'
    $script:TemplateFolder = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report'
    $script:Header = "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n"

    # A copy of the sample template, with a supplement beside it if one is given.
    function script:New-TemplateCopy([string] $Json, [string] $StylesXml, [switch] $Sample) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        Copy-Item (Join-Path $TemplateFolder 'template.json'), (Join-Path $TemplateFolder 'template.docx') $folder
        if ($Sample) {
            Copy-Item (Join-Path $SampleFolder 'supplement.json'), (Join-Path $SampleFolder 'supplement.docx') $folder
        } else {
            if ($Json) { Set-Content -LiteralPath (Join-Path $folder 'supplement.json') -Value $Json }
            if ($StylesXml) { & $MakeDocx -Path (Join-Path $folder 'supplement.docx') -StylesXml $StylesXml | Out-Null }
        }
        Join-Path $folder 'template.json'
    }

    # Runs the converter in its own PowerShell, so the exit code is real.
    function script:Invoke-Converter([string] $Config, [string] $Text, [switch] $Check, [switch] $NoSupplement) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Header + $Text, [Text.UTF8Encoding]::new($false))
        [string[]] $arguments = if ($Check) { '-Check' } else { '-Output', (Join-Path $folder 'doc.docx') }
        if ($NoSupplement) { $arguments += '-NoSupplement' }
        $output = & pwsh -NoProfile -File $Converter -Markdown $markdown -TemplateConfig $Config -NoReviewFile @arguments 2>&1
        # PowerShell wraps long error messages across lines, with colours and a margin. Join them back up.
        $text = ($output | Out-String) -replace '\x1b\[[0-9;]*m' -replace '(?m)^\s*\|\s?' -replace '\s+', ' '
        @{ Code = $LASTEXITCODE; Output = ($output | Out-String).Trim(); Text = $text.Trim(); Docx = (Join-Path $folder 'doc.docx') }
    }

    function script:Read-DocxPart([string] $Docx, [string] $Name) {
        $zip = [IO.Compression.ZipFile]::OpenRead($Docx)
        try {
            $reader = [IO.StreamReader]::new($zip.GetEntry($Name).Open())
            try { $reader.ReadToEnd() } finally { $reader.Dispose() }
        } finally { $zip.Dispose() }
    }

    function script:Format-Style([string] $Id, [string] $Name = $Id, [string] $Type = 'paragraph', [string] $Inner = '') {
        "<w:style w:type=`"$Type`" w:customStyle=`"1`" w:styleId=`"$Id`"><w:name w:val=`"$Name`"/>$Inner</w:style>"
    }

    $script:Plain = New-TemplateCopy
    $script:WithSample = New-TemplateCopy -Sample
}

Describe 'No supplement' {
    It 'checks exactly as before' {
        $run = Invoke-Converter $Plain "Text.`n" -Check
        $run.Code | Should -Be 0
        $run.Output | Should -BeExactly '{"problems":[]}'
    }

    It 'still stops on a horizontal line' {
        $run = Invoke-Converter $Plain "Text.`n`n---`n" -Check
        $run.Code | Should -Be 2
        ($run.Output | ConvertFrom-Json).problems[0].message | Should -Match '^Horizontal lines are not supported'
    }
}

Describe 'The sample supplement' {
    It 'says in the check what it overrides and adds' {
        $run = Invoke-Converter $WithSample "Text.`n" -Check
        $run.Code | Should -Be 0
        $summary = ($run.Output | ConvertFrom-Json).supplement
        $summary.overridesStyles | Should -Be @('Note')
        $summary.addsStyles | Should -Be @('GroupDivider')
        $summary.addsFeatures | Should -Be @('horizontalLine')
        @($summary.overridesFeatures).Count | Should -Be 0
    }

    It 'turns a horizontal line into a paragraph in its style' {
        $run = Invoke-Converter $WithSample "Before.`n`n---`n`nAfter.`n"
        $run.Code | Should -Be 0
        $run.Output | Should -Match 'Used the template supplement, which overrides the styles Note; adds the styles GroupDivider; adds a style for horizontalLine\.'
        Read-DocxPart $run.Docx 'word/document.xml' | Should -Match '<w:p><w:pPr><w:pStyle w:val="GroupDivider" ?/></w:pPr></w:p>'
    }

    It 'still reports dashes straight under text as an underlined heading' {
        $run = Invoke-Converter $WithSample "Text`n---`n" -Check
        ($run.Output | ConvertFrom-Json).problems[0].message | Should -Match '^Underlined headings'
    }

    It 'indents a horizontal line inside a step, and keeps the numbering going' {
        $run = Invoke-Converter $WithSample "1. One.`n`n   ---`n`n2. Two.`n"
        $document = Read-DocxPart $run.Docx 'word/document.xml'
        $document | Should -Match '<w:pStyle w:val="GroupDivider" ?/><w:ind w:left="\d+" ?/>'
        ([regex]::Matches($document, 'w:val="ListNumber"')).Count | Should -Be 2
    }

    It 'replaces the template style it overrides, and adds the new one, once each' {
        $run = Invoke-Converter $WithSample "Note: Look.`n"
        $styles = Read-DocxPart $run.Docx 'word/styles.xml'
        ([regex]::Matches($styles, 'w:styleId="Note"')).Count | Should -Be 1
        ([regex]::Matches($styles, 'w:styleId="GroupDivider"')).Count | Should -Be 1
        $styles | Should -Match 'EAF1FB'
    }

    It 'is left out with -NoSupplement, so the document has the official look' {
        $run = Invoke-Converter $WithSample "Text.`n" -Check -NoSupplement
        $run.Output | Should -BeExactly '{"problems":[]}'
        $run = Invoke-Converter $WithSample "Note: Look.`n" -NoSupplement
        $run.Output | Should -Not -Match 'template supplement'
        $styles = Read-DocxPart $run.Docx 'word/styles.xml'
        $styles | Should -Not -Match 'GroupDivider'
        $styles | Should -Not -Match 'EAF1FB'
    }

    It 'leaves the template file itself unchanged' {
        $before = (Get-FileHash (Join-Path (Split-Path $WithSample) 'template.docx')).Hash
        Invoke-Converter $WithSample "Text.`n" | Out-Null
        (Get-FileHash (Join-Path (Split-Path $WithSample) 'template.docx')).Hash | Should -Be $before
    }
}

Describe 'A supplement that changes a feature' {
    It 'uses its style for that feature, and says so' {
        $config = New-TemplateCopy -Json '{ "copyStyles": ["GroupNote"], "styles": { "note": "GroupNote" } }' -StylesXml (Format-Style 'GroupNote' 'Group Note' -Inner '<w:basedOn w:val="BodyText"/>')
        $check = Invoke-Converter $config "Note: Look.`n" -Check
        ($check.Output | ConvertFrom-Json).supplement.overridesFeatures | Should -Be @('note')
        $run = Invoke-Converter $config "Note: Look.`n"
        $run.Code | Should -Be 0
        Read-DocxPart $run.Docx 'word/document.xml' | Should -Match '<w:pStyle w:val="GroupNote" ?/>'
    }

    It 'can map a feature to a style the template already has' {
        $config = New-TemplateCopy -Json '{ "styles": { "horizontalLine": "BodyText" } }' -StylesXml (Format-Style 'Unused')
        $run = Invoke-Converter $config "A.`n`n***`n"
        $run.Code | Should -Be 0
        @(($run.Output -split "`n") -match 'adds a style for horizontalLine').Count | Should -Be 1
    }

    It 'copies a style its styles are based on, when the template lacks it' {
        $styles = (Format-Style 'GroupBase' 'Group Base') + (Format-Style 'GroupDivider' 'Group Divider' -Inner '<w:basedOn w:val="GroupBase"/>')
        $config = New-TemplateCopy -Json '{ "copyStyles": ["GroupDivider"], "styles": { "horizontalLine": "GroupDivider" } }' -StylesXml $styles
        $summary = ((Invoke-Converter $config "Text.`n" -Check).Output | ConvertFrom-Json).supplement
        $summary.addsStyles | Should -Be @('GroupBase', 'GroupDivider')
    }
}

Describe 'A broken supplement stops at once, as a setup problem' {
    It '<Case>' -ForEach @(
        @{ Case = 'JSON that does not parse'; Json = '{ "styles": '; Styles = ''; Expected = 'not valid JSON' }
        @{ Case = 'an unknown setting'; Json = '{ "colours": {} }'; Styles = ''; Expected = "unknown setting 'colours'" }
        @{ Case = 'a missing Word file'; Json = '{ "copyStyles": ["A"] }'; Styles = ''; Expected = 'names supplement.docx, but there is no such file' }
        @{ Case = 'a copied style the Word file lacks'; Json = '{ "copyStyles": ["Missing"] }'; Styles = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Other"><w:name w:val="Other"/></w:style>'; Expected = "copies a style 'Missing', but supplement.docx has no style" }
        @{ Case = 'a list style'; Json = '{ "copyStyles": ["GroupList"] }'; Styles = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="GroupList"><w:name w:val="Group List"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>'; Expected = 'a list style with numbering' }
        @{ Case = 'a table style'; Json = '{ "copyStyles": ["GroupTable"] }'; Styles = '<w:style w:type="table" w:customStyle="1" w:styleId="GroupTable"><w:name w:val="Group Table"/></w:style>'; Expected = 'a table style. Only paragraph and character styles' }
        @{ Case = 'a template style name under another ID'; Json = '{ "copyStyles": ["MyNote"] }'; Styles = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="MyNote"><w:name w:val="Note"/></w:style>'; Expected = "named 'Note', like the template's style 'Note'" }
        @{ Case = 'a style based on one nobody has'; Json = '{ "copyStyles": ["GroupDivider"] }'; Styles = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="GroupDivider"><w:name w:val="Group Divider"/><w:basedOn w:val="Nowhere"/></w:style>'; Expected = "refers to 'Nowhere' \(basedOn\)" }
        @{ Case = 'an unknown feature'; Json = '{ "styles": { "horizontalline": "BodyText" } }'; Styles = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="X"><w:name w:val="X"/></w:style>'; Expected = "maps 'horizontalline', which the converter does not format" }
        @{ Case = 'a feature mapped to a style nobody has'; Json = '{ "styles": { "horizontalLine": "GroupDivider" } }'; Styles = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="X"><w:name w:val="X"/></w:style>'; Expected = "Add 'GroupDivider' to copyStyles" }
    ) {
        $config = New-TemplateCopy -Json $Json -StylesXml $Styles
        $run = Invoke-Converter $config "Text.`n" -Check
        $run.Code | Should -Be 1
        $run.Text | Should -Match $Expected
    }
}
