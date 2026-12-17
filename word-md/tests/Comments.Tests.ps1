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

    Context 'replies and resolved comments' {
        BeforeAll {
            # Two threads on two passages. Comment 0 has replies 1 and 2 (2 answers 1, so it joins the same thread);
            # comment 3 is resolved. Replies carry ranges as Word writes them, and one has none.
            $script:ThreadBody = '<w:p><w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/><w:r><w:t>Install the agent</w:t></w:r><w:commentRangeEnd w:id="0"/><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:commentReference w:id="1"/></w:r><w:r><w:commentReference w:id="2"/></w:r><w:r><w:t xml:space="preserve"> on every server.</w:t></w:r></w:p>' +
                '<w:p><w:r><w:t xml:space="preserve">Then </w:t></w:r><w:commentRangeStart w:id="3"/><w:r><w:t>restart it</w:t></w:r><w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/><w:t>.</w:t></w:r></w:p>'
            function script:Get-Comment([string] $Id, [string] $Author, [string] $Text, [string] $Para) {
                "<w:comment w:id=""$Id"" w:author=""$Author"" w:initials=""$($Author.Substring(0, 1))"" w:date=""2026-12-16T1$($Id):00:00Z""><w:p w14:paraId=""$Para""><w:r><w:t>$Text</w:t></w:r></w:p></w:comment>"
            }
            $script:ThreadComments = (Get-Comment 0 'Morgan Lee' 'Which agent version?' '0000000A') + (Get-Comment 1 'Sam Ortiz' 'Version 4.2.' '0000000B') +
                (Get-Comment 2 'Morgan Lee' 'Thanks, adding it.' '0000000C') + (Get-Comment 3 'Sam Ortiz' 'Say how.' '0000000D')
            $script:ThreadExtended = '<w15:commentEx w15:paraId="0000000A" w15:done="0"/><w15:commentEx w15:paraId="0000000B" w15:paraIdParent="0000000A" w15:done="0"/>' +
                '<w15:commentEx w15:paraId="0000000C" w15:paraIdParent="0000000B" w15:done="0"/><w15:commentEx w15:paraId="0000000D" w15:done="1"/>'
            function script:Read-Sidecar($Result) {
                Import-Module powershell-yaml
                Get-Content -LiteralPath ([IO.Path]::ChangeExtension($Result.Path, '.review.yaml')) -Raw | ConvertFrom-Yaml
            }
        }

        It 'nests replies under the comment they answer and marks resolved comments' {
            $docx = New-TestDocx -Path (Join-Path $TestDrive 'threads.docx') -Body $ThreadBody -Comments $ThreadComments -CommentsExtended $ThreadExtended
            $result = Invoke-TestConversion -Docx $docx
            $result.Warnings | Should -BeNullOrEmpty
            $review = Read-Sidecar $result
            $review.comments.Count | Should -Be 2
            $first, $second = $review.comments
            $first.id | Should -Be '0'
            $first.anchor.quote | Should -Be 'Install the agent'
            $first.Contains('resolved') | Should -BeFalse
            @($first.replies | ForEach-Object { "$($_.id) $($_.author): $($_.text)" }) | Should -Be @('1 Sam Ortiz: Version 4.2.', '2 Morgan Lee: Thanks, adding it.')
            $first.replies[0].Contains('anchor') | Should -BeFalse
            $second.id | Should -Be '3'
            $second.resolved | Should -BeTrue
            $second.anchor.quote | Should -Be 'restart it'
            $second.Contains('replies') | Should -BeFalse
            $result.Markdown | Should -Not -Match 'Version 4\.2|Thanks|Say how'
        }

        It 'gives a reply without a range of its own no warning' {
            $body = $ThreadBody.Replace('<w:commentRangeStart w:id="1"/>', '').Replace('<w:commentRangeEnd w:id="1"/>', '')
            $docx = New-TestDocx -Path (Join-Path $TestDrive 'reply-no-range.docx') -Body $body -Comments $ThreadComments -CommentsExtended $ThreadExtended
            $result = Invoke-TestConversion -Docx $docx
            $result.Warnings | Should -BeNullOrEmpty
            (Read-Sidecar $result).comments[0].replies.Count | Should -Be 2
        }

        It 'keeps a reply whose parent is missing as a comment of its own, with a warning' {
            $extended = $ThreadExtended.Replace('w15:paraId="0000000B" w15:paraIdParent="0000000A"', 'w15:paraId="0000000B" w15:paraIdParent="0000FFFF"')
            $docx = New-TestDocx -Path (Join-Path $TestDrive 'orphan.docx') -Body $ThreadBody -Comments $ThreadComments -CommentsExtended $extended
            $result = Invoke-TestConversion -Docx $docx
            @($result.Warnings) | Should -HaveCount 1
            $result.Warnings[0] | Should -Match 'Word comment 1 is a reply to a comment that comes after it or is missing'
            $review = Read-Sidecar $result
            @($review.comments.id) | Should -Be @('0', '1', '3')
            $review.comments[1].anchor.quote | Should -Be 'Install the agent'
            @($review.comments[1].replies.id) | Should -Be @('2')
        }

        It 'treats every comment as its own thread when Word stored no reply information' {
            $docx = New-TestDocx -Path (Join-Path $TestDrive 'flat.docx') -Body $ThreadBody -Comments $ThreadComments
            $result = Invoke-TestConversion -Docx $docx
            $review = Read-Sidecar $result
            @($review.comments.id) | Should -Be @('0', '1', '2', '3')
            @($review.comments | Where-Object { $_.Contains('resolved') -or $_.Contains('replies') }) | Should -BeNullOrEmpty
            $result.Warnings | Should -Match 'Word comment 2 has no complete text range'
        }

        It 'writes a sidecar md-word still accepts' {
            $docx = New-TestDocx -Path (Join-Path $TestDrive 'accepted.docx') -Body $ThreadBody -Comments $ThreadComments -CommentsExtended $ThreadExtended
            $result = Invoke-TestConversion -Docx $docx
            $markdown = "---`ntitle: Threads`nrelease: 1.0`nmarking: Example`n---`n`n" + ($result.Markdown -replace '(?s)^---.*?---\s*', '')
            [IO.File]::WriteAllText($result.Path, $markdown)
            $mdWord = Join-Path $PSScriptRoot '../../md-word/Convert-MarkdownToWord.ps1'
            $config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
            $check = (& pwsh -NoProfile -File $mdWord $result.Path $config -Check) -join "`n" | ConvertFrom-Json
            $check.problems | Should -BeNullOrEmpty
            $check.review.file | Should -Match '\.review\.yaml$'
        }
    }
}

