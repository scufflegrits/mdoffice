BeforeAll {
    . (Join-Path $PSScriptRoot 'TestDocx.ps1')

    # Loads the named functions from a script into a module of their own, so word-md and md-word functions with
    # the same name can be compared side by side. Extra is script text defined first, such as stubs.
    function Import-ScriptFunctions([string] $Path, [string[]] $Names, [string] $Extra = '') {
        $ast = [Management.Automation.Language.Parser]::ParseFile($Path, [ref] $null, [ref] $null)
        $definitions = $ast.FindAll({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -in $Names }, $true)
        if (@($definitions).Count -ne $Names.Count) { throw "Test setup: not every function in '$($Names -join ', ')' was found in $Path." }
        $text = $Extra + "`n" + (($definitions | ForEach-Object { $_.Extent.Text }) -join "`n")
        New-Module -ScriptBlock ([scriptblock]::Create($text)) -AsCustomObject:$false
    }

    $names = 'ConvertTo-ReferenceName', 'Split-HeadingNumber'
    $script:WordMdNames = Import-ScriptFunctions $script:Converter $names
    # md-word removes Markdown formatting first. These inputs have none, so a pass-through stands in for it.
    $script:MdWordNames = Import-ScriptFunctions (Join-Path $script:RepoRoot 'md-word/Convert-MarkdownToWord.ps1') $names 'function Get-InlinePlainText([string] $Text) { $Text }'

    function Convert-References([string] $Body, [string] $Styles, [string] $Numbering, [string] $Comments, [hashtable] $Media = @{}, [switch] $ExtractImages) {
        $arguments = @{ Path = (Join-Path $TestDrive "references-$([guid]::NewGuid()).docx"); Body = $Body; Media = $Media }
        if ($Styles) { $arguments.Styles = $Styles }
        if ($Numbering) { $arguments.Numbering = $Numbering }
        if ($Comments) { $arguments.Comments = $Comments }
        Invoke-TestConversion -Docx (New-TestDocx @arguments) -ExtractImages:$ExtractImages
    }
}

Describe 'Reference names' {
    It 'names "<Text>" at level <Level> as md-word does' -ForEach @(
        @{ Text = 'Required ports'; Level = 2 }
        @{ Text = '3.2 Install the server'; Level = 2 }
        @{ Text = '3.2. Install the server'; Level = 2 }
        @{ Text = '2026 results'; Level = 2 }
        @{ Text = '2026 results'; Level = 1 }
        @{ Text = '3 ways to install'; Level = 1 }
        @{ Text = 'A.1 Port list'; Level = 2 }
        @{ Text = 'A.2.1 Retry codes'; Level = 3 }
        @{ Text = 'A.1 Port list'; Level = 1 }
        @{ Text = 'Appendix: Port List'; Level = 1 }
        @{ Text = 'Appendix B: Error Codes'; Level = 1 }
        @{ Text = 'Appendix: Port List'; Level = 2 }
        @{ Text = 'Café: étape (2)!'; Level = 2 }
        @{ Text = 'Über   die — Größe'; Level = 3 }
        @{ Text = 'Ports & protocols / TLS 1.3'; Level = 2 }
        @{ Text = '-- Leading and trailing --'; Level = 2 }
        @{ Text = 'Ελληνικά ονόματα'; Level = 2 }
        @{ Text = '١٢٣ digits'; Level = 2 }
        @{ Text = '!!!'; Level = 2 }
        @{ Text = '1.2.3.4.5.6.7 Deep'; Level = 7 }
    ) {
        $mine = & $WordMdNames { param($t, $l) $p = Split-HeadingNumber $t $l; @{ Parts = $p; Name = ConvertTo-ReferenceName $p.Rest } } $Text $Level
        $theirs = & $MdWordNames { param($t, $l) $p = Split-HeadingNumber $t $l; @{ Parts = $p; Name = ConvertTo-ReferenceName $p.Rest } } $Text $Level
        $mine.Name | Should -BeExactly $theirs.Name
        foreach ($key in 'Kind', 'Prefix', 'Separator', 'Rest') { $mine.Parts[$key] | Should -BeExactly $theirs.Parts[$key] }
    }

    It 'keeps the year in "2026 results" and drops a matching typed number' {
        & $WordMdNames { ConvertTo-ReferenceName (Split-HeadingNumber '2026 results' 2).Rest } | Should -Be '2026-results'
        & $WordMdNames { ConvertTo-ReferenceName (Split-HeadingNumber '3.2 Install the server' 2).Rest } | Should -Be 'install-the-server'
        & $WordMdNames { ConvertTo-ReferenceName (Split-HeadingNumber 'Appendix A: Port List' 1).Rest } | Should -Be 'port-list'
    }
}

Describe 'Cross-reference fields' {
    BeforeAll {
        function script:Get-Run([string] $Text, [string] $RPr = '') {
            "<w:r>$(if ($RPr) { "<w:rPr>$RPr</w:rPr>" })<w:t xml:space=""preserve"">$([Security.SecurityElement]::Escape($Text))</w:t></w:r>"
        }
        # A paragraph whose content is bookmarked, as md-word bookmarks a heading.
        function script:Get-Bookmarked([string] $Text, [string] $Style, [string] $Bookmark, [int] $Id = 1) {
            "<w:p><w:pPr><w:pStyle w:val=""$Style""/></w:pPr><w:bookmarkStart w:id=""$Id"" w:name=""$Bookmark""/>$(Get-Run $Text)<w:bookmarkEnd w:id=""$Id""/></w:p>"
        }
        # md-word's caption: the reference bookmark covers only the label and number.
        function script:Get-BookmarkedCaption([string] $Label, [string] $Title, [string] $Style, [string] $Bookmark, [int] $Id = 1) {
            "<w:p><w:pPr><w:pStyle w:val=""$Style""/></w:pPr><w:bookmarkStart w:id=""$Id"" w:name=""$Bookmark""/>$(Get-Run $Label)<w:bookmarkEnd w:id=""$Id""/>$(Get-Run ". $Title")</w:p>"
        }
        function script:Get-ComplexField([string] $Instruction, [string] $Shown) {
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
            "<w:r><w:instrText xml:space=""preserve""> $([Security.SecurityElement]::Escape($Instruction)) </w:instrText></w:r>" +
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + (Get-Run $Shown) + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        }
        function script:Get-SimpleField([string] $Instruction, [string] $Shown) {
            "<w:fldSimple w:instr="" $([Security.SecurityElement]::Escape($Instruction)) "">$(Get-Run $Shown)</w:fldSimple>"
        }
        function script:Get-Para([string] $Inner) { "<w:p>$Inner</w:p>" }
    }

    It 'writes a complex REF field to a heading as [@name]' {
        $body = (Get-Bookmarked 'Install the server' 'Heading1' '_Ref1') + (Get-Para ((Get-Run 'See ') + (Get-ComplexField 'REF _Ref1 \h' 'Install the server') + (Get-Run '.')))
        $result = Convert-References $body
        Get-TestBody $result.Markdown | Should -Be "# Install the server`n`nSee [@install-the-server]."
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'writes a simple REF field to a table caption as [@name]' {
        $body = (Get-BookmarkedCaption 'Table 1' 'Required ports' 'TableCaption' '_Ref7') + (Get-TestTable @(, @('Port', 'Use'))) +
            (Get-Para ((Get-Run 'Open the ports in ') + (Get-SimpleField 'REF _Ref7 \h' 'Table 1') + (Get-Run '.')))
        $result = Convert-References $body
        Get-TestBody $result.Markdown | Should -Be "| Port | Use |`n| --- | --- |`nTable: Required ports`n`nOpen the ports in [@required-ports]."
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'reads quoted bookmark names, switches and instructions split across runs' {
        $field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF </w:instrText></w:r>' +
            '<w:r><w:instrText xml:space="preserve">"_Ref2" \w </w:instrText></w:r><w:r><w:instrText>\h \* MERGEFORMAT</w:instrText></w:r>' +
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + (Get-Run 'Port ') + (Get-Run 'list' '<w:b/>') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        $body = (Get-Bookmarked 'Port list' 'Heading2' '_Ref2') + (Get-Para ((Get-Run 'Read ') + $field))
        $result = Convert-References ((Get-TestParagraph 'Top' 'Heading1') + $body)
        (Get-TestBody $result.Markdown) -split "`n" | Select-Object -Last 1 | Should -Be 'Read [@port-list]'
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'resolves forward and backward references and several bookmarks on one target' {
        $heading = "<w:p><w:pPr><w:pStyle w:val=""Heading1""/></w:pPr><w:bookmarkStart w:id=""1"" w:name=""Entry9""/><w:bookmarkStart w:id=""2"" w:name=""_Ref3""/>$(Get-Run 'Routes')<w:bookmarkEnd w:id=""2""/><w:bookmarkEnd w:id=""1""/></w:p>"
        $before = Get-Para ((Get-Run 'Ahead: ') + (Get-ComplexField 'REF _Ref3 \h' 'Routes'))
        $after = Get-Para ((Get-Run 'Behind: ') + (Get-ComplexField 'REF Entry9 \h' 'Routes'))
        $result = Convert-References ($before + $heading + $after)
        Get-TestBody $result.Markdown | Should -Be "Ahead: [@routes]`n`n# Routes`n`nBehind: [@routes]"
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'resolves a reference in a table cell' {
        $cell = "<w:tbl><w:tr><w:tc>$(Get-Para ((Get-Run 'See ') + (Get-ComplexField 'REF _Ref1 \h' 'Routes')))</w:tc><w:tc>$(Get-TestParagraph 'Other')</w:tc></w:tr></w:tbl>"
        $result = Convert-References ((Get-Bookmarked 'Routes' 'Heading1' '_Ref1') + $cell)
        Get-TestBody $result.Markdown | Should -Be "# Routes`n`n| See [@routes] | Other |`n| --- | --- |"
    }

    It 'resolves the outer REF of a nested field once and drops its shown text' {
        $inner = Get-ComplexField 'SEQ Table \* ARABIC' '1'
        $outer = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF _Ref1 \h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
            (Get-Run 'Table ') + $inner + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        $body = (Get-BookmarkedCaption 'Table 1' 'Owners' 'TableCaption' '_Ref1') + (Get-TestTable @(, @('A', 'B'))) + (Get-Para ((Get-Run 'See ') + $outer + (Get-Run '.')))
        $result = Convert-References $body
        (Get-TestBody $result.Markdown) -split "`n" | Select-Object -Last 1 | Should -Be 'See [@owners].'
    }

    It 'keeps PAGEREF, SEQ and STYLEREF results as text' {
        $body = (Get-Bookmarked 'Routes' 'Heading1' '_Ref1') + (Get-Para ((Get-Run 'Page ') + (Get-ComplexField 'PAGEREF _Ref1 \h' '4') + (Get-Run ', ') + (Get-SimpleField 'STYLEREF 1 \s' 'A') + (Get-Run ' ') + (Get-ComplexField 'SEQ Figure' '2')))
        $result = Convert-References $body
        (Get-TestBody $result.Markdown) -split "`n" | Select-Object -Last 1 | Should -Be 'Page 4, A 2'
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'keeps the text of a reference to a missing bookmark, with a warning' {
        $result = Convert-References (Get-Para ((Get-Run 'See ') + (Get-ComplexField 'REF _Ref404 \h' 'Table 9')))
        Get-TestBody $result.Markdown | Should -Be 'See Table 9'
        $result.Warnings | Should -HaveCount 1
        $result.Warnings[0] | Should -Match "paragraph 1: the cross-reference 'Table 9' points to bookmark '_Ref404', which is not in the document\. .*\[@name\]"
    }

    It 'keeps the text of a reference to ordinary text, with a warning' {
        $body = (Get-Bookmarked 'Just a paragraph' 'BodyText' 'Mark1') + (Get-Para ((Get-Run 'See ') + (Get-ComplexField 'REF Mark1 \h' 'Just a paragraph')))
        $result = Convert-References $body
        (Get-TestBody $result.Markdown) -split "`n" | Select-Object -Last 1 | Should -Be 'See Just a paragraph'
        $result.Warnings | Should -Match "not on a heading or caption md-word can refer to"
    }

    It 'keeps the text of a reference whose name two headings share, with a warning' {
        $body = (Get-Bookmarked 'Summary' 'Heading1' '_Ref1' 1) + (Get-Bookmarked 'Summary' 'Heading1' '_Ref2' 2) + (Get-Para ((Get-Run 'See ') + (Get-ComplexField 'REF _Ref2 \h' 'Summary')))
        $result = Convert-References $body
        (Get-TestBody $result.Markdown) -split "`n" | Select-Object -Last 1 | Should -Be 'See Summary'
        $result.Warnings | Should -Match "more than one heading or caption is named 'summary'\. Reword one of them"
    }

    It 'allows two targets to share a name when nothing refers to it' {
        $body = (Get-Bookmarked 'Summary' 'Heading1' '_Ref1' 1) + (Get-Bookmarked 'Summary' 'Heading1' '_Ref2' 2) + (Get-Bookmarked 'Routes' 'Heading1' '_Ref3' 3) + (Get-Para (Get-ComplexField 'REF _Ref3 \h' 'Routes'))
        $result = Convert-References $body
        (Get-TestBody $result.Markdown) -split "`n" | Select-Object -Last 1 | Should -Be '[@routes]'
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'keeps literal [@name] text literal next to a real reference' {
        $body = (Get-Bookmarked 'Routes' 'Heading1' '_Ref1') + (Get-Para ((Get-Run 'Type [@routes] to get ') + (Get-ComplexField 'REF _Ref1 \h' 'Routes')))
        $result = Convert-References $body
        (Get-TestBody $result.Markdown) -split "`n" | Select-Object -Last 1 | Should -Be 'Type \[@routes\] to get [@routes]'
    }
}
