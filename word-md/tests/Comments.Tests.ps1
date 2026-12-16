BeforeAll {
    . (Join-Path $PSScriptRoot 'TestDocx.ps1')
}

Describe 'Word review comments' {
    It 'writes comment text and a contextual anchor to the review sidecar, not the Markdown' {
        $body = '<w:p><w:r><w:t>Read </w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:rPr><w:b/></w:rPr><w:t>this section</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/><w:t xml:space="preserve"> carefully.</w:t></w:r></w:p>'
        $comments = '<w:comment w:id="0" w:author="Morgan Lee" w:initials="ML" w:date="2026-12-16T15:30:00Z"><w:p><w:r><w:t>Move this after the intake section; preserve 000123 &amp; “café”.</w:t></w:r></w:p></w:comment>'
        $docx = New-TestDocx -Path (Join-Path $TestDrive 'comments.docx') -Body $body -Comments $comments
        $result = Invoke-TestConversion -Docx $docx

        $result.Markdown | Should -Match 'Read \*\*this section\*\* carefully\.'
        $result.Markdown | Should -Not -Match 'Move this after'
        $sidecar = [IO.Path]::ChangeExtension($result.Path, '.review.yaml')
        Test-Path -LiteralPath $sidecar | Should -BeTrue
        Import-Module powershell-yaml
        $review = Get-Content -LiteralPath $sidecar -Raw | ConvertFrom-Yaml
        $review.version | Should -Be 1
        $review.exclusions.Count | Should -Be 0
        $review.comments.Count | Should -Be 1
        $review.comments[0].author | Should -Be 'Morgan Lee'
        $review.comments[0].initials | Should -Be 'ML'
        $review.comments[0].text | Should -Be 'Move this after the intake section; preserve 000123 & “café”.'
        $review.comments[0].anchor.file | Should -Be 'comments.md'
        $review.comments[0].anchor.quote | Should -Be 'this section'
        $review.comments[0].anchor.prefix | Should -Be 'Read '
        $review.comments[0].anchor.suffix | Should -Be " carefully.`n"
        $review.comments[0].unmappedReason | Should -BeNullOrEmpty

        $mdWord = Join-Path $script:RepoRoot 'md-word/Convert-MarkdownToWord.ps1'
        $config = Join-Path $script:RepoRoot 'md-portal/templates/operations-report/template.json'
        $markdown = "---`ntitle: Comments`nrelease: 1.0`nmarking: Internal`n---`n`n" + $result.Markdown
        [IO.File]::WriteAllText($result.Path, $markdown, [Text.UTF8Encoding]::new($false))
        $check = & pwsh -NoProfile -File $mdWord -Markdown $result.Path -TemplateConfig $config -ReviewFile $sidecar -Check | ConvertFrom-Json
        $LASTEXITCODE | Should -Be 0
        $check.problems.Count | Should -Be 0
    }

    It 'keeps a Word comment that has no complete range and explains why it is unmapped' {
        $body = '<w:p><w:r><w:t>Some text.</w:t><w:commentReference w:id="1"/></w:r></w:p>'
        $comments = '<w:comment w:id="1" w:author="Reviewer"><w:p><w:r><w:t>Unanchored note.</w:t></w:r></w:p></w:comment>'
        $docx = New-TestDocx -Path (Join-Path $TestDrive 'unmapped.docx') -Body $body -Comments $comments
        $result = Invoke-TestConversion -Docx $docx
        $sidecar = [IO.Path]::ChangeExtension($result.Path, '.review.yaml')
        $review = Get-Content -LiteralPath $sidecar -Raw | ConvertFrom-Yaml
        $review.comments.Count | Should -Be 1
        $review.comments[0].anchor | Should -BeNullOrEmpty
        $review.comments[0].unmappedReason | Should -Match 'no complete text range'
        $result.Warnings | Should -Contain 'Word comment 1 has no complete text range in the document body; it was saved without an anchor.'
    }

    It 'preserves a comment range that crosses paragraph boundaries' {
        $body = '<w:p><w:commentRangeStart w:id="2"/><w:r><w:t>first paragraph</w:t></w:r></w:p><w:p><w:r><w:t>Second paragraph</w:t></w:r><w:commentRangeEnd w:id="2"/></w:p>'
        $comments = '<w:comment w:id="2" w:author="Reviewer"><w:p><w:r><w:t>Keep these together.</w:t></w:r></w:p></w:comment>'
        $docx = New-TestDocx -Path (Join-Path $TestDrive 'cross-paragraph.docx') -Body $body -Comments $comments
        $result = Invoke-TestConversion -Docx $docx
        $sidecar = [IO.Path]::ChangeExtension($result.Path, '.review.yaml')
        $review = Get-Content -LiteralPath $sidecar -Raw | ConvertFrom-Yaml
        $review.comments[0].anchor.quote | Should -Be "first paragraph`nSecond paragraph"
    }

    It 'retains a range that was omitted from Markdown as unmapped' {
        $body = '<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:commentRangeStart w:id="4"/><w:r><w:t>Contents only</w:t></w:r><w:commentRangeEnd w:id="4"/></w:p>'
        $comments = '<w:comment w:id="4" w:author="Reviewer"><w:p><w:r><w:t>Update the heading.</w:t></w:r></w:p></w:comment>'
        $docx = New-TestDocx -Path (Join-Path $TestDrive 'omitted.docx') -Body $body -Comments $comments
        $result = Invoke-TestConversion -Docx $docx
        $result.Markdown | Should -Not -Match 'Contents only'
        $sidecar = [IO.Path]::ChangeExtension($result.Path, '.review.yaml')
        $review = Get-Content -LiteralPath $sidecar -Raw | ConvertFrom-Yaml
        $review.comments[0].anchor.quote | Should -Be 'Contents only'
        $review.comments[0].unmappedReason | Should -Match 'not found in the generated Markdown'
        $result.Warnings | Should -Contain 'Word comment 4 selected text was not found in the generated Markdown; it was saved with context for manual repair.'
    }

    It 'marks repeated quotes as ambiguous when the context cannot distinguish them' {
        $prefix = 'The review passage has enough nearby words to make the context repeat '
        $suffix = ' and the surrounding sentence continues with identical wording.'
        $one = "<w:p><w:r><w:t>$prefix</w:t></w:r><w:commentRangeStart w:id=`"5`"/><w:r><w:t>TARGET</w:t></w:r><w:commentRangeEnd w:id=`"5`"/><w:r><w:t>$suffix</w:t></w:r></w:p>"
        $two = "<w:p><w:r><w:t>$prefix</w:t></w:r><w:r><w:t>TARGET</w:t></w:r><w:r><w:t>$suffix</w:t></w:r></w:p>"
        $comments = '<w:comment w:id="5" w:author="Reviewer"><w:p><w:r><w:t>Check this wording.</w:t></w:r></w:p></w:comment>'
        $docx = New-TestDocx -Path (Join-Path $TestDrive 'ambiguous.docx') -Body ($one + $two) -Comments $comments
        $result = Invoke-TestConversion -Docx $docx
        $sidecar = [IO.Path]::ChangeExtension($result.Path, '.review.yaml')
        $review = Get-Content -LiteralPath $sidecar -Raw | ConvertFrom-Yaml
        $review.comments[0].unmappedReason | Should -Match 'appears more than once'
        $result.Warnings | Should -Contain 'Word comment 5 selected text is ambiguous in the generated Markdown; it was saved with context for manual repair.'
    }

    It 'maps a comment range inside a table cell' {
        $body = '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell </w:t></w:r><w:commentRangeStart w:id="6"/><w:r><w:t>selection</w:t></w:r><w:commentRangeEnd w:id="6"/><w:r><w:t> ends</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
        $comments = '<w:comment w:id="6" w:author="Reviewer"><w:p><w:r><w:t>Clarify this cell.</w:t></w:r></w:p></w:comment>'
        $docx = New-TestDocx -Path (Join-Path $TestDrive 'table-comment.docx') -Body $body -Comments $comments
        $result = Invoke-TestConversion -Docx $docx
        $sidecar = [IO.Path]::ChangeExtension($result.Path, '.review.yaml')
        $review = Get-Content -LiteralPath $sidecar -Raw | ConvertFrom-Yaml
        $review.comments[0].anchor.quote | Should -Be 'selection'
        $review.comments[0].unmappedReason | Should -BeNullOrEmpty
    }
}
