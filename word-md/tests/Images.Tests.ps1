BeforeAll {
    . (Join-Path $PSScriptRoot 'TestDocx.ps1')

    $script:EmfBytes = [byte[]] (1..64)

    function New-ImageDocx([string] $Body, [hashtable] $Media = @{}, [string] $Relationships = '') {
        $folder = Join-Path $TestDrive "images $([guid]::NewGuid())"
        New-TestDocx -Path (Join-Path $folder 'report.docx') -Body $Body -Media $Media -Relationships $Relationships
    }

    function Get-ImageWarnings($Result) { @($Result.Warnings | Where-Object { $_ -notlike "The cover's *" }) }
}

Describe 'PNG extraction' {
    It 'links each PNG relative to the Markdown file and saves its exact bytes' {
        $docx = New-ImageDocx ((Get-TestImage 'rIdA' 'First view') + (Get-TestParagraph 'Figure 1. Route' 'FigureCaption') + (Get-TestImage 'rIdA' 'Same view')) @{
            rIdA = @{ Name = 'media/image1.png'; Bytes = $PngBytes }
        }
        $result = Invoke-TestConversion -Docx $docx -ExtractImages
        Get-TestBody $result.Markdown | Should -Be "![First view](report_media/image-001.png)`nFigure: Route`n`n![Same view](report_media/image-001.png)"
        $saved = Join-Path $docx.DirectoryName 'report_media/image-001.png'
        [IO.File]::ReadAllBytes($saved) | Should -Be $PngBytes
        @(Get-ChildItem -LiteralPath (Join-Path $docx.DirectoryName 'report_media')).Count | Should -Be 1
        Get-ImageWarnings $result | Should -BeNullOrEmpty
    }

    It 'escapes a custom media folder in the link' {
        $docx = New-ImageDocx (Get-TestImage 'rIdA' 'View') @{ rIdA = @{ Name = 'media/image1.png'; Bytes = $PngBytes } }
        $media = Join-Path $docx.DirectoryName 'my pictures'
        $result = Invoke-TestConversion -Docx $docx -ExtractImages -MediaDirectory $media
        Get-TestBody $result.Markdown | Should -Be '![View](my%20pictures/image-001.png)'
        [IO.File]::ReadAllBytes((Join-Path $media 'image-001.png')) | Should -Be $PngBytes
    }
}

Describe 'Other image formats' {
    It 'saves a non-PNG image, keeps its description and caption as text, and warns' {
        $docx = New-ImageDocx ((Get-TestImage 'rIdE' 'Wiring diagram') + (Get-TestParagraph 'Figure 2. Wiring' 'FigureCaption')) @{
            rIdE = @{ Name = 'media/image2.emf'; Bytes = $EmfBytes }
        }
        $result = Invoke-TestConversion -Docx $docx -ExtractImages
        Get-TestBody $result.Markdown | Should -Be "\[Wiring diagram\]`n`nFigure 2. Wiring"
        [IO.File]::ReadAllBytes((Join-Path $docx.DirectoryName 'report_media/image-001.emf')) | Should -Be $EmfBytes
        Get-ImageWarnings $result | Should -Be @(
            "word/document.xml paragraph 1: image 'Wiring diagram' is EMF, which md-word cannot embed. It was saved as report_media/image-001.emf but not linked; convert it to PNG and add ![Wiring diagram](<path>.png)."
            "word/document.xml paragraph 2: caption 'Figure 2. Wiring' belongs to a picture that is not linked in the Markdown, so it was kept as ordinary text. In Markdown, put a 'Figure: Title' line directly below the figure."
        )
    }
}

Describe 'Images that cannot be extracted' {
    It 'warns when <Case>' -ForEach @(
        @{ Case = 'the relationship is missing'; Rel = ''; Reason = 'its relationship is missing' }
        @{ Case = 'the image is external'; Rel = '<Relationship Id="rIdX" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://example.invalid/a.png" TargetMode="External"/>'; Reason = 'it links to an external file, which is not downloaded' }
        @{ Case = 'the file is missing'; Rel = '<Relationship Id="rIdX" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/gone.png"/>'; Reason = 'its file is missing from the document' }
    ) {
        $docx = New-ImageDocx ((Get-TestImage 'rIdX' 'Lost view') + (Get-TestParagraph 'Figure 3. Lost' 'FigureCaption')) -Relationships $Rel
        $result = Invoke-TestConversion -Docx $docx -ExtractImages
        Get-TestBody $result.Markdown | Should -Be "\[Lost view\]`n`nFigure 3. Lost"
        (Get-ImageWarnings $result)[0] | Should -Be "word/document.xml paragraph 1: image 'Lost view' was not extracted because $Reason. Its description was kept as text; add the picture as a PNG if it is needed."
        Test-Path -LiteralPath (Join-Path $docx.DirectoryName 'report_media') | Should -BeFalse
    }
}

Describe 'Without -ExtractImages' {
    It 'keeps only descriptions, writes no files and never leaves a bare Figure line' {
        $docx = New-ImageDocx ((Get-TestImage 'rIdA' 'View') + (Get-TestParagraph 'Figure 1. Route' 'FigureCaption')) @{ rIdA = @{ Name = 'media/image1.png'; Bytes = $PngBytes } }
        $result = Invoke-TestConversion -Docx $docx
        Get-TestBody $result.Markdown | Should -Be "\[View\]`n`nFigure 1. Route"
        $result.Markdown | Should -Not -Match '(?m)^Figure:'
        Test-Path -LiteralPath (Join-Path $docx.DirectoryName 'report_media') | Should -BeFalse
        Get-ImageWarnings $result | Should -HaveCount 1
    }
}
