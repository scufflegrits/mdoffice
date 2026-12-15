BeforeAll {
    . (Join-Path $PSScriptRoot 'TestDocx.ps1')

    # The list md-word's Add-AppendixList creates (abstractNum 9, used as numId 10), an ordinary
    # capital-letter list (numId 11), and an appendix list whose first level is overridden (numId 12).
    $appendixLevels = (0..6 | ForEach-Object {
        $format = if ($_ -eq 0) { 'upperLetter' } else { 'decimal' }
        $text = if ($_ -eq 0) { 'Appendix %1' } else { (1..($_ + 1) | ForEach-Object { "%$_" }) -join '.' }
        "<w:lvl w:ilvl=""$_""><w:start w:val=""1""/><w:numFmt w:val=""$format""/><w:lvlText w:val=""$text""/></w:lvl>"
    }) -join ''
    $script:Numbering = "<w:abstractNum w:abstractNumId=""9""><w:multiLevelType w:val=""multilevel""/>$appendixLevels</w:abstractNum>" +
        '<w:abstractNum w:abstractNumId="3"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperLetter"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
        '<w:num w:numId="10"><w:abstractNumId w:val="9"/></w:num>' +
        '<w:num w:numId="11"><w:abstractNumId w:val="3"/></w:num>' +
        '<w:num w:numId="12"><w:abstractNumId w:val="9"/><w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:numFmt w:val="upperLetter"/><w:lvlText w:val="Annex %1"/></w:lvl></w:lvlOverride></w:num>'

    function Get-NumPr([int] $NumId, [int] $Level = 0) { "<w:numPr><w:ilvl w:val=""$Level""/><w:numId w:val=""$NumId""/></w:numPr>" }

    function Convert-TestBody([string] $Body, [string] $Styles) {
        $arguments = @{ Path = (Join-Path $TestDrive "appendix-$([guid]::NewGuid()).docx"); Body = $Body; Numbering = $Numbering }
        if ($Styles) { $arguments.Styles = (Get-DefaultTestStyles) + $Styles }
        $result = Invoke-TestConversion -Docx (New-TestDocx @arguments)
        $result.Warnings = @($result.Warnings | Where-Object { $_ -notlike "The cover's *" })
        $result
    }
}

Describe 'Appendix headings' {
    It 'writes numbered appendix titles as # Appendix: and keeps their children' {
        $body = (Get-TestParagraph 'Overview' 'Heading1') +
            (Get-TestParagraph 'North' 'Heading1' (Get-NumPr 10 0)) + (Get-TestParagraph 'Daytime coverage' 'Heading2' (Get-NumPr 10 1)) +
            (Get-TestParagraph 'Escalation contact' 'Heading3' (Get-NumPr 10 2)) +
            (Get-TestParagraph 'South' 'Heading1' (Get-NumPr 10 0)) + (Get-TestParagraph 'Overnight coverage' 'Heading2' (Get-NumPr 10 1))
        $expected = (@('# Overview', '# Appendix: North', '## Daytime coverage', '### Escalation contact', '# Appendix: South', '## Overnight coverage') -join "`n`n") + "`n"
        $result = Convert-TestBody $body
        $result.Markdown | Should -Be $expected
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'finds appendix numbering through the paragraph style' {
        $styles = New-TestStyle 'AppendixHeading' 'Appendix Heading' "<w:outlineLvl w:val=""0""/>$(Get-NumPr 10 0)"
        $result = Convert-TestBody ((Get-TestParagraph 'Body' 'Heading1') + (Get-TestParagraph 'Codes' 'AppendixHeading')) $styles
        $result.Markdown | Should -Be "# Body`n`n# Appendix: Codes`n"
    }

    It 'does not duplicate a typed appendix label' {
        $body = (Get-TestParagraph 'Body' 'Heading1') + (Get-TestParagraph 'Appendix B: Port list' 'Heading1' (Get-NumPr 10 0)) + (Get-TestParagraph 'Appendix: Codes' 'Heading1')
        $result = Convert-TestBody $body
        $result.Markdown | Should -Be "# Body`n`n# Appendix B: Port list`n`n# Appendix: Codes`n"
    }

    It 'leaves headings alone when <Case>' -ForEach @(
        @{ Case = 'the list is an ordinary capital-letter list'; NumId = 11 }
        @{ Case = 'the paragraph switches numbering off'; NumId = 0 }
        @{ Case = 'the level is overridden with other text'; NumId = 12 }
    ) {
        $result = Convert-TestBody (Get-TestParagraph 'Regions' 'Heading1' (Get-NumPr $NumId 0))
        $result.Markdown | Should -Be "# Regions`n"
    }

    It 'switches off numbering inherited from the style' {
        $styles = New-TestStyle 'AppendixHeading' 'Appendix Heading' "<w:outlineLvl w:val=""0""/>$(Get-NumPr 10 0)"
        $result = Convert-TestBody (Get-TestParagraph 'Plain' 'AppendixHeading' (Get-NumPr 0 0)) $styles
        $result.Markdown | Should -Be "# Plain`n"
    }
}

Describe 'Heading order' {
    It 'warns about a skipped parent inside an appendix and does not add one' {
        $body = (Get-TestParagraph 'Body' 'Heading1') + (Get-TestParagraph 'North' 'Heading1' (Get-NumPr 10 0)) + (Get-TestParagraph 'Too deep' 'Heading3' (Get-NumPr 10 2))
        $result = Convert-TestBody $body
        $result.Markdown | Should -Be "# Body`n`n# Appendix: North`n`n### Too deep`n"
        $result.Warnings | Should -Be @("word/document.xml paragraph 3: heading 'Too deep' is level 3 but has no level 2 heading before it. md-word needs each parent before its children: add the missing heading or change this level.")
    }

    It 'warns when the first heading is not level 1' {
        $result = Convert-TestBody (Get-TestParagraph 'Start' 'Heading2')
        $result.Warnings | Should -Be @("word/document.xml paragraph 1: heading 'Start' is level 2 but comes before any level 1 heading. md-word needs each parent before its children: add the missing heading or change this level.")
    }

    It 'warns about a body heading after an appendix' {
        $body = (Get-TestParagraph 'Body' 'Heading1') + (Get-TestParagraph 'North' 'Heading1' (Get-NumPr 10 0)) + (Get-TestParagraph 'Afterword' 'Heading1')
        $result = Convert-TestBody $body
        $result.Markdown | Should -Be "# Body`n`n# Appendix: North`n`n# Afterword`n"
        $result.Warnings | Should -Be @("word/document.xml paragraph 3: heading 'Afterword' follows an appendix. md-word needs appendices at the end: move it before the first appendix or make it an appendix.")
    }
}
