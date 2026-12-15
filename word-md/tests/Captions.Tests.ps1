BeforeAll {
    . (Join-Path $PSScriptRoot 'TestDocx.ps1')

    function Convert-TestBody([string] $Body, [switch] $WithImage) {
        $arguments = @{ Path = (Join-Path $TestDrive "captions-$([guid]::NewGuid()).docx"); Body = $Body }
        if ($WithImage) { $arguments.Media = @{ rIdImg = @{ Name = 'media/image1.png'; Bytes = $PngBytes } } }
        $result = Invoke-TestConversion -Docx (New-TestDocx @arguments) -ExtractImages
        $result.Warnings = @($result.Warnings | Where-Object { $_ -notlike "The cover's *" })
        $result
    }

    $script:TableA = Get-TestTable @(, @('Queue', 'Owner'))
    $script:TableB = Get-TestTable @(, @('Day', 'Analyst'))
    $script:TableMarkdownA = "| Queue | Owner |`n| --- | --- |"
    $script:TableMarkdownB = "| Day | Analyst |`n| --- | --- |"
}

Describe 'Caption labels' {
    It 'strips the label from "<Text>"' -ForEach @(
        @{ Text = 'Table 1. Port list'; Title = 'Port list' }
        @{ Text = 'Table 1.2: Port list'; Title = 'Port list' }
        @{ Text = 'Table 1-1. Port list'; Title = 'Port list' }
        @{ Text = 'Table B-1: Port list'; Title = 'Port list' }
        @{ Text = 'Table AA-2. Port list'; Title = 'Port list' }
        @{ Text = 'Table 3 Port list'; Title = 'Port list' }
        @{ Text = 'Table 3 – Port list'; Title = 'Port list' }
        @{ Text = 'Table 3. 2026 results: final'; Title = '2026 results: final' }
        @{ Text = 'Table 10Gb links'; Title = 'Table 10Gb links' }
        @{ Text = 'Port list'; Title = 'Port list' }
    ) {
        $result = Convert-TestBody ((Get-TestParagraph $Text 'TableCaption') + $TableA)
        $result.Markdown | Should -Be "$TableMarkdownA`nTable: $Title`n"
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'reads labels built from STYLEREF and SEQ fields' {
        $caption = '<w:p><w:pPr><w:pStyle w:val="TableCaption"/></w:pPr><w:r><w:t xml:space="preserve">Table </w:t></w:r>' +
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> STYLEREF 1 \s </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>B</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' +
            '<w:r><w:t>-</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> SEQ Table \* ARABIC \s 1 </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' +
            '<w:r><w:t xml:space="preserve">. South owners</w:t></w:r></w:p>'
        $result = Convert-TestBody ($caption + $TableA)
        $result.Markdown | Should -Be "$TableMarkdownA`nTable: South owners`n"
    }

    It 'escapes Markdown punctuation in the title' {
        $result = Convert-TestBody ((Get-TestParagraph 'Table 1. Use *nix [beta]' 'TableCaption') + $TableA)
        $result.Markdown | Should -Be "$TableMarkdownA`nTable: Use \*nix \[beta\]`n"
    }

    It 'recognises Word''s built-in Caption style by its label' {
        $result = Convert-TestBody ($TableA + (Get-TestParagraph 'Table 2: Owners' 'Caption'))
        $result.Markdown | Should -Be "$TableMarkdownA`nTable: Owners`n"
    }
}

Describe 'Caption placement' {
    It 'moves a caption above its table to the line below' {
        $result = Convert-TestBody ((Get-TestParagraph 'Table 1. First' 'TableCaption') + $TableA + (Get-TestParagraph 'Table 2. Second' 'TableCaption') + $TableB)
        $result.Markdown | Should -Be "$TableMarkdownA`nTable: First`n`n$TableMarkdownB`nTable: Second`n"
    }

    It 'keeps captions below their tables, including adjacent tables' {
        $body = $TableA + (Get-TestParagraph 'Table 1. First' 'Caption') + $TableB + (Get-TestParagraph 'Table 2. Second' 'Caption')
        $result = Convert-TestBody $body
        $result.Markdown | Should -Be "$TableMarkdownA`nTable: First`n`n$TableMarkdownB`nTable: Second`n"
    }

    It 'does not give a captioned table a second caption' {
        $body = (Get-TestParagraph 'Table 1. First' 'TableCaption') + $TableA + (Get-TestParagraph 'Table 9. Stray' 'Caption') + (Get-TestParagraph 'After' 'BodyText')
        $result = Convert-TestBody $body
        $result.Markdown | Should -Be "$TableMarkdownA`nTable: First`n`nTable 9. Stray`n`nAfter`n"
        $result.Warnings | Should -Be @("word/document.xml paragraph 4: caption 'Table 9. Stray' has no table beside it, so it was kept as ordinary text. In Markdown, put a 'Table: Title' line directly below the table.")
    }

    It 'keeps an orphan caption as text instead of attaching it to an unrelated exhibit' {
        $body = (Get-TestParagraph 'Table 1. Lonely' 'TableCaption') + (Get-TestParagraph 'Some text' 'BodyText') + $TableA
        $result = Convert-TestBody $body
        $result.Markdown | Should -Be "Table 1. Lonely`n`nSome text`n`n$TableMarkdownA`n"
        $result.Warnings | Should -HaveCount 1
    }

    It 'keeps a caption with no title as text' {
        $result = Convert-TestBody ((Get-TestParagraph 'Table 4' 'TableCaption') + $TableA)
        $result.Markdown | Should -Be "Table 4`n`n$TableMarkdownA`n"
        $result.Warnings | Should -Be @("word/document.xml paragraph 1: caption 'Table 4' has no title after its label, so it was kept as ordinary text. In Markdown, put a 'Table: Title' line directly below the table.")
    }

    It 'writes a figure caption directly below its picture' {
        $body = (Get-TestImage 'rIdImg' 'Intake') + (Get-TestParagraph 'Figure A-1. Intake route' 'FigureCaption')
        $result = Convert-TestBody $body -WithImage
        $result.Markdown | Should -Match '^!\[Intake\]\([^)]+\.png\)\nFigure: Intake route\n$'
    }

    It 'keeps a figure caption with no picture beside it as text' {
        $result = Convert-TestBody ((Get-TestParagraph 'Words' 'BodyText') + (Get-TestParagraph 'Figure 2. Missing' 'FigureCaption'))
        $result.Markdown | Should -Be "Words`n`nFigure 2. Missing`n"
        $result.Warnings | Should -HaveCount 1
    }
}
