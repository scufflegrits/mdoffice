BeforeAll {
    . (Join-Path $PSScriptRoot 'TestDocx.ps1')

    # md-word's draft watermark, as Format-WatermarkRun writes it.
    $script:Watermark = '<w:p><w:r><w:pict><v:shape id="DraftWatermark1" type="#_x0000_t136"><v:textpath string="DRAFT"/></v:shape></w:pict></w:r></w:p>'

    function New-CoverDocx([string] $Name, [string] $Cover, [hashtable] $Headers = @{}) {
        New-TestDocx -Path (Join-Path $TestDrive "$Name-$([guid]::NewGuid()).docx") -Body ($Cover + (Get-TestParagraph 'Overview' 'Heading1')) -Headers $Headers
    }
}

Describe 'Bundled template covers' {
    It 'reads the <Template> cover without leaking labels or placeholders' -ForEach @(
        @{ Template = 'Operations-Report' }
        @{ Template = 'Procedure-Guide' }
        @{ Template = 'Technical-Memo' }
    ) {
        $docx = Join-Path $TestDrive "$Template.docx"
        Copy-Item -LiteralPath (Join-Path $RepoRoot "md-portal/templates/$($Template.ToLowerInvariant())/template.docx") -Destination $docx
        $result = Invoke-TestConversion -Docx $docx

        Get-TestFrontmatter $result.Markdown | Should -BeNullOrEmpty
        foreach ($field in 'title', 'release', 'marking') {
            $result.Warnings | Should -Contain "The Word cover's '$field' still shows its placeholder. The converter could not write this field to the Markdown output; add '${field}: ...' to the output's YAML frontmatter before converting with md-word."
        }
        $result.Warnings | Where-Object { $_ -match 'document_number|prepared_by|approved_by' } | Should -BeNullOrEmpty
        $body = Get-TestBody $result.Markdown
        $body | Should -Not -Match 'Document number|Prepared by|Approved by|Release|\[Marking\]|Document title'
    }

    It 'reads populated tagged fields from the <Template> cover' -ForEach @(
        @{ Template = 'Operations-Report' }
        @{ Template = 'Procedure-Guide' }
        @{ Template = 'Technical-Memo' }
    ) {
        $docx = Join-Path $TestDrive "$Template-filled.docx"
        Copy-Item -LiteralPath (Join-Path $RepoRoot "md-portal/templates/$($Template.ToLowerInvariant())/template.docx") -Destination $docx
        Update-TestDocxPart $docx 'word/document.xml' @{
            '[Document title]' = 'Lee&apos;s guide: A &amp; B — Ünïcode'
            '[release]' = '1.0'
            '[Marking]' = 'Internal'
            '[Document number]' = '000123'
            '[Prepared by]' = 'Morgan Lee'
            '[Approved by]' = 'Robin Chen'
        }
        $result = Invoke-TestConversion -Docx $docx

        Get-TestFrontmatter $result.Markdown | Should -Be @(
            "title: 'Lee''s guide: A & B — Ünïcode'"
            "release: '1.0'"
            "marking: 'Internal'"
            "document_number: '000123'"
            "prepared_by: 'Morgan Lee'"
            "approved_by: 'Robin Chen'"
        )
        $result.Warnings | Should -BeNullOrEmpty
        Get-TestBody $result.Markdown | Should -Not -Match 'Robin|Morgan|000123|Release'
    }
}

Describe 'Cover styles without content controls' {
    It 'uses the row label so an optional row never becomes the release' {
        $cover = (Get-TestParagraph 'Guide' 'Title') + (Get-TestParagraph 'Internal' 'CoverMarking') +
            (Get-TestParagraph 'Release 2.10' 'CoverRelease') + (Get-TestParagraph 'Prepared by  Morgan Lee' 'CoverRelease') +
            (Get-TestParagraph 'Approved by  Robin Chen' 'CoverRelease')
        $result = Invoke-TestConversion -Docx (New-CoverDocx 'legacy' $cover)

        Get-TestFrontmatter $result.Markdown | Should -Be @(
            "title: 'Guide'", "release: '2.10'", "marking: 'Internal'", "prepared_by: 'Morgan Lee'", "approved_by: 'Robin Chen'"
        )
        Get-TestBody $result.Markdown | Should -Be '# Overview'
    }

    It 'keeps the first of two different values and warns' {
        $cover = (Get-TestParagraph 'First' 'Title') + (Get-TestParagraph 'Second' 'Title') +
            (Get-TestParagraph '1.0' 'CoverRelease') + (Get-TestParagraph 'Internal' 'CoverMarking')
        $result = Invoke-TestConversion -Docx (New-CoverDocx 'conflict' $cover)

        Get-TestFrontmatter $result.Markdown | Should -Contain "title: 'First'"
        $result.Warnings | Should -HaveCount 1
        $result.Warnings[0] | Should -BeLike "word/document.xml paragraph 2: the cover gives 'title' twice. Kept 'First' from word/document.xml paragraph 1 and ignored 'Second'.*"
    }

    It 'warns about each missing required field and invents none' {
        $blankCover = (Get-TestParagraph '' 'Title') + (Get-TestParagraph '' 'CoverRelease') + (Get-TestParagraph '' 'CoverMarking')
        $result = Invoke-TestConversion -Docx (New-CoverDocx 'empty' $blankCover)
        $result.Markdown | Should -Be "# Overview`n"
        $result.Warnings | Should -Be @(
            "The Word cover's 'title' was not found. The converter could not write this field to the Markdown output; add 'title: ...' to the output's YAML frontmatter before converting with md-word."
            "The Word cover's 'release' was not found. The converter could not write this field to the Markdown output; add 'release: ...' to the output's YAML frontmatter before converting with md-word."
            "The Word cover's 'marking' was not found. The converter could not write this field to the Markdown output; add 'marking: ...' to the output's YAML frontmatter before converting with md-word."
        )
    }
}

Describe 'Draft status' {
    BeforeAll {
        $script:Required = (Get-TestParagraph 'Guide' 'Title') + (Get-TestParagraph '1.0' 'CoverRelease') + (Get-TestParagraph 'Internal' 'CoverMarking')
    }

    It 'turns a cover status of <Status> into status: draft' -ForEach @(@{ Status = 'Draft' }, @{ Status = ' DRAFT ' }) {
        $result = Invoke-TestConversion -Docx (New-CoverDocx 'status' ($Required + (Get-TestParagraph $Status 'CoverStatus')))
        Get-TestFrontmatter $result.Markdown | Should -Contain "status: 'draft'"
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'leaves out any other status and warns' {
        $result = Invoke-TestConversion -Docx (New-CoverDocx 'final' ($Required + (Get-TestParagraph 'Final' 'CoverStatus')))
        $result.Markdown | Should -Not -Match 'status'
        $result.Warnings | Should -Be @("word/document.xml paragraph 4: cover status 'Final' was left out. md-word only accepts 'status: draft'; leave it out for a finished document.")
    }

    It "reads md-word's watermark from a header" {
        $result = Invoke-TestConversion -Docx (New-CoverDocx 'watermark' $Required @{ 'header1.xml' = $Watermark })
        Get-TestFrontmatter $result.Markdown | Should -Contain "status: 'draft'"
        Get-TestBody $result.Markdown | Should -Be '# Overview'
    }

    It 'keeps draft when the watermark and cover disagree, and warns' {
        $result = Invoke-TestConversion -Docx (New-CoverDocx 'disagree' ($Required + (Get-TestParagraph 'Final' 'CoverStatus')) @{ 'header1.xml' = $Watermark })
        Get-TestFrontmatter $result.Markdown | Should -Contain "status: 'draft'"
        $result.Warnings | Should -Contain "The headers carry md-word's DRAFT watermark but the cover status is 'Final'. Kept 'status: draft'; remove it if the document is final."
    }

    It 'ignores the word draft in the body or in ordinary header text' {
        $docx = New-TestDocx -Path (Join-Path $TestDrive 'mention.docx') -Body ($Required + (Get-TestParagraph 'This is a DRAFT plan.' 'BodyText')) -Headers @{ 'header1.xml' = (Get-TestParagraph 'DRAFT') }
        $result = Invoke-TestConversion -Docx $docx
        $result.Markdown | Should -Not -Match 'status'
    }
}
