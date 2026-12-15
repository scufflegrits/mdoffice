BeforeAll {
    . (Join-Path $PSScriptRoot 'TestDocx.ps1')

    function Convert-TestBody([string] $Body, [string] $Styles) {
        $arguments = @{ Path = (Join-Path $TestDrive "headings-$([guid]::NewGuid()).docx"); Body = $Body }
        if ($Styles) { $arguments.Styles = (Get-DefaultTestStyles) + $Styles }
        $result = Invoke-TestConversion -Docx (New-TestDocx @arguments)
        # These documents have no cover; only heading warnings matter here.
        $result.Warnings = @($result.Warnings | Where-Object { $_ -notlike "The cover's *" })
        $result
    }
}

Describe 'Heading limit' {
    It "matches md-word's maximum heading depth" {
        $path = Join-Path $RepoRoot 'md-word/TemplateConfig.ps1'
        $ast = [Management.Automation.Language.Parser]::ParseFile($path, [ref] $null, [ref] $null)
        $assignment = $ast.Find({
            param($node)
            $node -is [Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '$maxHeadingDepth'
        }, $true)
        $assignment | Should -Not -BeNullOrEmpty
        $mdWord = [int] $assignment.Right.Extent.Text

        $converter = [Management.Automation.Language.Parser]::ParseFile($Converter, [ref] $null, [ref] $null)
        $local = $converter.Find({
            param($node)
            $node -is [Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '$maxHeadingLevel'
        }, $true)
        $local | Should -Not -BeNullOrEmpty
        [int] $local.Right.Extent.Text | Should -Be $mdWord
    }
}

Describe 'Heading levels' {
    It 'writes Heading 1 to Heading 7 as # to #######' {
        $body = (1..7 | ForEach-Object { Get-TestParagraph "Level $_" "Heading$_" }) -join ''
        $expected = ((1..7 | ForEach-Object { ('#' * $_) + " Level $_" }) -join "`n`n") + "`n"
        $result = Convert-TestBody $body
        $result.Markdown | Should -Be $expected
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'writes a deeper heading style as level 7 and warns' {
        $result = Convert-TestBody ((Get-TestParagraph 'Top' 'Heading1') + (Get-TestParagraph 'Too deep' 'Heading8'))
        $result.Markdown | Should -Be "# Top`n`n####### Too deep`n"
        $result.Warnings | Where-Object { $_ -like '*deeper*' } | Should -Be @("word/document.xml paragraph 2: heading level 8 is deeper than md-word's 7 levels and was written as level 7. Move 'Too deep' under a shallower parent if the hierarchy matters.")
    }

    It 'uses a direct outline level of <Outline>' -ForEach @(
        @{ Outline = 0; Expected = '# Outlined' }
        @{ Outline = 6; Expected = '####### Outlined' }
    ) {
        $result = Convert-TestBody (Get-TestParagraph 'Outlined' 'BodyText' "<w:outlineLvl w:val=""$Outline""/>")
        $result.Markdown | Should -Be "$Expected`n"
    }

    It 'clamps outline level 7 to heading level 7 and warns' {
        $result = Convert-TestBody (Get-TestParagraph 'Outlined' 'BodyText' '<w:outlineLvl w:val="7"/>')
        $result.Markdown | Should -Be "####### Outlined`n"
        $result.Warnings | Where-Object { $_ -like '*deeper*' } | Should -HaveCount 1
    }

    It 'follows custom styles through their based-on chain' {
        $styles = (New-TestStyle 'Chapter' 'Chapter' '' 'Heading2') + (New-TestStyle 'SubChapter' 'Sub Chapter' '' 'Chapter')
        $result = Convert-TestBody ((Get-TestParagraph 'Part' 'Chapter') + (Get-TestParagraph 'Piece' 'SubChapter')) $styles
        $result.Markdown | Should -Be "## Part`n`n## Piece`n"
    }

    It 'treats outline level 9 as body text, even on a heading style' {
        $result = Convert-TestBody (Get-TestParagraph 'Not a heading' 'Heading2' '<w:outlineLvl w:val="9"/>')
        $result.Markdown | Should -Be "Not a heading`n"
    }

    It 'keeps ordinary paragraphs as body text, including styles that loop' {
        $styles = (New-TestStyle 'LoopA' 'Loop A' '' 'LoopB') + (New-TestStyle 'LoopB' 'Loop B' '' 'LoopA') + (New-TestStyle 'Orphan' 'Orphan' '' 'Missing')
        $body = (Get-TestParagraph 'Plain' 'BodyText') + (Get-TestParagraph 'Looped' 'LoopA') + (Get-TestParagraph 'Lost' 'Orphan') + (Get-TestParagraph 'No style')
        $result = Convert-TestBody $body $styles
        $result.Markdown | Should -Be "Plain`n`nLooped`n`nLost`n`nNo style`n"
    }

    It 'keeps typed section numbers in the heading text' {
        $result = Convert-TestBody ((Get-TestParagraph '3 Install' 'Heading1') + (Get-TestParagraph '3.2 Configure the service' 'Heading2'))
        $result.Markdown | Should -Be "# 3 Install`n`n## 3.2 Configure the service`n"
    }
}
