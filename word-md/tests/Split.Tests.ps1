<#
Run from the repository root: Invoke-Pester ./word-md/tests
-Split writes md-word's split form: a main file with the frontmatter and lists of parts, and one part per
top-level heading in a folder beside it.
#>
BeforeAll {
    . (Join-Path $PSScriptRoot 'TestDocx.ps1')
    $script:Styles = (Get-DefaultTestStyles) + (New-TestStyle 'CodeBlock' 'Code Block')

    function script:H1([string] $Text) { Get-TestParagraph $Text 'Heading1' }
    function script:P([string] $Text) { Get-TestParagraph $Text }

    # Converts a body with -Split and returns the result, with Main (the main file's text), Parts (file name to
    # text, in list order) and Folder (the parts folder).
    function script:Convert-Split([string] $Body, [hashtable] $Media = @{}, [string] $Comments, [switch] $ExtractImages) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $arguments = @{ Path = (Join-Path $folder 'doc.docx'); Body = $Body; Styles = $Styles; Media = $Media }
        if ($Comments) { $arguments.Comments = $Comments }
        $docx = New-TestDocx @arguments
        $result = Invoke-TestConversion -Docx $docx -Split -ExtractImages:$ExtractImages
        $result.Warnings = @($result.Warnings | Where-Object { $_ -notlike "The cover's *" })
        $result.Folder = Join-Path $folder 'doc_parts'
        $result.Parts = [ordered] @{}
        foreach ($line in $result.Markdown -split "`n") {
            if ($line -match "^  - '(?<path>.+)'$") {
                $result.Parts[$Matches['path']] = [IO.File]::ReadAllText((Join-Path $folder $Matches['path']))
            }
        }
        $result
    }
}

Describe 'Splitting a converted document' {
    It 'writes the lists in the main file and one part per top-level heading' {
        $body = (P 'Read this first.') + (H1 'Intake') + (P 'Log the request.') + (Get-TestParagraph 'Who logs it' 'Heading2') +
            (H1 '2 Recovery') + (P 'Restart the queue.') + (H1 'Appendix: Reason codes') + (P 'R1 means missing owner.') + (H1 'Appendix B: Contacts')
        $result = Convert-Split $body
        $result.Warnings | Should -BeNullOrEmpty
        $result.Markdown | Should -Be ((@('---', 'sections:', "  - 'doc_parts/01-intake.md'", "  - 'doc_parts/02-recovery.md'",
            'appendices:', "  - 'doc_parts/appendix-01-reason-codes.md'", "  - 'doc_parts/appendix-02-contacts.md'", '---') -join "`n") + "`n")
        @($result.Parts.Values) | Should -Be @(
            "Read this first.`n`n# Intake`n`nLog the request.`n`n## Who logs it`n",
            "# 2 Recovery`n`nRestart the queue.`n",
            "# Reason codes`n`nR1 means missing owner.`n",
            "# Contacts`n")
    }

    It 'keeps the frontmatter in the main file only' {
        $docx = New-TestDocx -Path (Join-Path $TestDrive 'cover.docx') -Styles $Styles -Body ((Get-TestParagraph 'Shift handover' 'Title') + (H1 'Intake') + (P 'Text.'))
        $result = Invoke-TestConversion -Docx $docx -Split
        $result.Markdown | Should -Match "(?s)\A---`ntitle: 'Shift handover'`n.*sections:`n  - 'cover_parts/01-intake.md'`n---`n\z"
        [IO.File]::ReadAllText((Join-Path $TestDrive 'cover_parts/01-intake.md')) | Should -Be "# Intake`n`nText.`n"
    }

    It 'gives opening text its own part when the document starts with an appendix' {
        $result = Convert-Split ((P 'Opening words.') + (H1 'Appendix: Codes') + (P 'R1.'))
        @($result.Parts.Keys) | Should -Be @('doc_parts/01-opening.md', 'doc_parts/appendix-01-codes.md')
        $result.Parts['doc_parts/01-opening.md'] | Should -Be "Opening words.`n"
    }

    It 'does not split inside a code block or a landscape section' {
        $landscape = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr></w:pPr></w:p>'
        $portrait = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr></w:p>'
        $body = (H1 'Intake') + (Get-TestParagraph '# not a heading' 'CodeBlock') + $portrait + (H1 'Wide tables') + (P 'Wide.') + $landscape + (H1 'Recovery') + (P 'Done.')
        $result = Convert-Split $body
        @($result.Parts.Keys) | Should -Be @('doc_parts/01-intake.md', 'doc_parts/02-recovery.md')
        $result.Parts['doc_parts/01-intake.md'] | Should -Match '(?s)# not a heading.*<!-- landscape-begin -->.*# Wide tables.*<!-- landscape-end -->'
    }

    It 'links pictures from the parts folder' {
        $media = @{ rIdA = @{ Name = 'media/image1.png'; Bytes = $PngBytes } }
        $result = Convert-Split ((H1 'Intake') + (Get-TestImage 'rIdA' 'Queue view')) -Media $media -ExtractImages
        $result.Parts['doc_parts/01-intake.md'] | Should -Match ([regex]::Escape('![Queue view](../doc_media/image-001.png)'))
        Test-Path (Join-Path (Split-Path $result.Folder) 'doc_media/image-001.png') | Should -BeTrue
    }

    It 'names the part that holds each comment in its anchor' {
        $body = (H1 'Intake') + (P 'Log the request.') + (H1 'Recovery') +
            '<w:p><w:r><w:t xml:space="preserve">Then </w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:t>restart the queue</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/><w:t>.</w:t></w:r></w:p>' +
            '<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Check</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>' +
            (H1 'Closing') + (P 'Check')
        $comments = '<w:comment w:id="0" w:author="Sam Ortiz" w:initials="S" w:date="2026-12-16T10:00:00Z"><w:p><w:r><w:t>Which queue?</w:t></w:r></w:p></w:comment>' +
            '<w:comment w:id="1" w:author="Sam Ortiz" w:initials="S" w:date="2026-12-16T10:01:00Z"><w:p><w:r><w:t>Check what?</w:t></w:r></w:p></w:comment>'
        $result = Convert-Split $body -Comments $comments
        Import-Module powershell-yaml
        $review = Get-Content -Raw ([IO.Path]::ChangeExtension($result.Path, '.review.yaml')) | ConvertFrom-Yaml
        $review.comments[0].anchor.file | Should -Be 'doc_parts/02-recovery.md'
        $review.comments[0].Contains('unmappedReason') | Should -BeFalse
        # "Check" ends the Recovery part and is the whole Closing part, and its context names neither alone.
        $review.comments[1].anchor.file | Should -Be 'doc.md'
        $review.comments[1].unmappedReason | Should -Match 'one part of the split document'
        $result.Warnings | Should -Be @('Word comment 1 could not be placed in one part of the split document; it was saved with context for manual repair.')
    }

    It 'saves a document without a top-level heading as one file, with a warning' {
        $result = Convert-Split ((P 'Only text.') + (P 'More text.'))
        $result.Markdown | Should -Be "Only text.`n`nMore text.`n"
        $result.Warnings | Should -Be @('The document has no top-level heading to split at, so it was saved as one file.')
        Test-Path $result.Folder | Should -BeFalse
    }

    It 'refuses to replace an existing part without -Force, and writes nothing' {
        $folder = Join-Path $TestDrive 'existing'
        New-Item -ItemType Directory (Join-Path $folder 'doc_parts') -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $folder 'doc_parts/01-intake.md') -Value 'kept'
        $docx = New-TestDocx -Path (Join-Path $folder 'doc.docx') -Styles $Styles -Body ((H1 'Intake') + (H1 'Recovery'))
        { & $Converter $docx -Split -WarningAction SilentlyContinue } | Should -Throw '*Already exists*01-intake.md*'
        Test-Path (Join-Path $folder 'doc.md') | Should -BeFalse
        Test-Path (Join-Path $folder 'doc_parts/02-recovery.md') | Should -BeFalse
        & $Converter $docx -Split -Force -WarningAction SilentlyContinue | Out-Null
        Get-Content -Raw (Join-Path $folder 'doc_parts/01-intake.md') | Should -Be "# Intake`n"
    }

    It 'takes another parts folder inside the Markdown folder, and refuses one outside it' {
        $folder = Join-Path $TestDrive 'custom'
        New-Item -ItemType Directory $folder | Out-Null
        $docx = New-TestDocx -Path (Join-Path $folder 'doc.docx') -Styles $Styles -Body ((H1 'Intake') + (P 'Text.'))
        $result = Invoke-TestConversion -Docx $docx -Split -PartsDirectory (Join-Path $folder 'chapters')
        $result.Markdown | Should -Match "  - 'chapters/01-intake.md'"
        { & $Converter $docx -Split -Force -PartsDirectory (Join-Path $TestDrive 'elsewhere') } | Should -Throw '*inside the folder of the Markdown file*'
        { & $Converter $docx -Force -PartsDirectory (Join-Path $folder 'chapters') } | Should -Throw '*-PartsDirectory needs -Split*'
    }

    It 'writes parts md-word reads as one document' {
        $result = Convert-Split ((H1 'Intake') + (P 'See the recovery steps.') + (H1 'Recovery') + (P 'Restart.') + (H1 'Appendix: Codes') + (P 'R1.'))
        $main = $result.Markdown.Replace("---`nsections:", "---`ntitle: Split`nrelease: 1.0`nmarking: Example`nsections:")
        [IO.File]::WriteAllText($result.Path, $main)
        $mdWord = Join-Path $PSScriptRoot '../../md-word/Convert-MarkdownToWord.ps1'
        $config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
        $check = (& pwsh -NoProfile -File $mdWord $result.Path $config -Check) -join "`n" | ConvertFrom-Json
        $check.problems | Should -BeNullOrEmpty
    }
}
