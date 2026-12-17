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

Describe 'Section prefix' {
    BeforeAll {
        function script:Get-Run([string] $Text) { "<w:r><w:t xml:space=""preserve"">$([Security.SecurityElement]::Escape($Text))</w:t></w:r>" }
        function script:Get-Bookmarked([string] $Text, [string] $Style, [string] $Bookmark, [int] $Id = 1, [string] $PPr = '') {
            "<w:p><w:pPr><w:pStyle w:val=""$Style""/>$PPr</w:pPr><w:bookmarkStart w:id=""$Id"" w:name=""$Bookmark""/>$(Get-Run $Text)<w:bookmarkEnd w:id=""$Id""/></w:p>"
        }
        function script:Get-Ref([string] $Bookmark, [string] $Shown) {
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' + "<w:r><w:instrText xml:space=""preserve""> REF $Bookmark \h </w:instrText></w:r>" +
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + (Get-Run $Shown) + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        }
        function script:Get-LastLine([string] $Markdown) { (Get-TestBody $Markdown) -split "`n" | Select-Object -Last 1 }
    }

    It 'takes out "Section " before a heading with a typed number, in its own run or with other text' {
        $body = (Get-TestParagraph '3 Setup' 'Heading1') + (Get-Bookmarked '3.2 Installation' 'Heading2' '_Ref1') +
            "<w:p>$(Get-Run 'See ')$(Get-Run 'Section ')$(Get-Ref '_Ref1' '3.2')$(Get-Run '.')</w:p>" +
            "<w:p>$(Get-Run 'Also see Section ')$(Get-Ref '_Ref1' '3.2')$(Get-Run ' first.')</w:p>"
        $result = Convert-References $body
        (Get-TestBody $result.Markdown) -split "`n" | Select-Object -Last 3 | Should -Be @('See [@installation].', '', 'Also see [@installation] first.')
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'takes out "Section " before a heading the template numbers' {
        $numbering = '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl></w:abstractNum><w:num w:numId="5"><w:abstractNumId w:val="1"/></w:num>'
        $body = (Get-Bookmarked 'Installation' 'Heading1' '_Ref1' 1 '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr>') + "<w:p>$(Get-Run 'See Section ')$(Get-Ref '_Ref1' '1')</w:p>"
        Get-LastLine (Convert-References $body -Numbering $numbering).Markdown | Should -Be 'See [@installation]'
    }

    It 'takes out "Section " before an appendix subsection but keeps it before an unnumbered heading' {
        $body = (Get-Bookmarked 'Approval record' 'Heading1' '_Ref1' 1) + (Get-TestParagraph 'Appendix: Codes' 'Heading1') + (Get-Bookmarked 'Retries' 'Heading2' '_Ref2' 2) +
            "<w:p>$(Get-Run 'See Section ')$(Get-Ref '_Ref2' 'A.1')$(Get-Run ' and Section ')$(Get-Ref '_Ref1' 'Approval record')</w:p>"
        Get-LastLine (Convert-References $body).Markdown | Should -Be 'See [@retries] and Section [@approval-record]'
    }

    It 'keeps "Section" that is part of a word or not directly before the reference' {
        $body = (Get-TestParagraph '3 Setup' 'Heading1') + (Get-Bookmarked '3.2 Installation' 'Heading2' '_Ref1') + "<w:p>$(Get-Run 'Subsection ')$(Get-Ref '_Ref1' '3.2')$(Get-Run ' and Section, ')$(Get-Ref '_Ref1' '3.2')</w:p>"
        Get-LastLine (Convert-References $body).Markdown | Should -Be 'Subsection [@installation] and Section, [@installation]'
    }

    It 'round-trips through md-word with exactly one "Section " before the reference' -Skip:(!(Get-Module -ListAvailable powershell-yaml)) {
        $mdWord = Join-Path $script:RepoRoot 'md-word/Convert-MarkdownToWord.ps1'
        $config = Join-Path $script:RepoRoot 'md-portal/templates/operations-report/template.json'
        $folder = Join-Path $TestDrive 'section-round-trip'
        [void] [IO.Directory]::CreateDirectory($folder)
        $source = Join-Path $folder 'source.md'
        [IO.File]::WriteAllText($source, "---`ntitle: Prefix`nrelease: 1.0`nmarking: Internal`n---`n`n# 3 Setup`n`n## 3.2 Installation`n`nSee [@installation].`n")
        & pwsh -NoProfile -File $mdWord $source $config -NoReviewFile -Output (Join-Path $folder 'a.docx') | Out-Null
        $LASTEXITCODE | Should -Be 0
        $recovered = Invoke-TestConversion -Docx (Join-Path $folder 'a.docx') -OutputPath (Join-Path $folder 'recovered.md')
        $recovered.Markdown | Should -Match '(?m)^See \[@installation\]\.$'
        & pwsh -NoProfile -File $mdWord $recovered.Path $config -NoReviewFile -Output (Join-Path $folder 'b.docx') | Out-Null
        $LASTEXITCODE | Should -Be 0
        $again = Invoke-TestConversion -Docx (Join-Path $folder 'b.docx') -OutputPath (Join-Path $folder 'again.md')
        $again.Markdown | Should -Match '(?m)^See \[@installation\]\.$'
        $zip = [IO.Compression.ZipFile]::OpenRead((Join-Path $folder 'b.docx'))
        try { $xml = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open()).ReadToEnd() } finally { $zip.Dispose() }
        [regex]::Matches($xml, '>Section <').Count | Should -Be 1
    }
}

Describe 'Internal links' {
    BeforeAll {
        function script:Get-Run([string] $Text) { "<w:r><w:t xml:space=""preserve"">$([Security.SecurityElement]::Escape($Text))</w:t></w:r>" }
        function script:Get-Bookmarked([string] $Text, [string] $Style, [string] $Bookmark, [int] $Id = 1) {
            "<w:p><w:pPr><w:pStyle w:val=""$Style""/></w:pPr><w:bookmarkStart w:id=""$Id"" w:name=""$Bookmark""/>$(Get-Run $Text)<w:bookmarkEnd w:id=""$Id""/></w:p>"
        }
        function script:Get-Link([string] $Anchor, [string] $Text) { "<w:hyperlink w:anchor=""$Anchor"">$(Get-Run $Text)</w:hyperlink>" }
        function script:Get-LastLine([string] $Markdown) { (Get-TestBody $Markdown) -split "`n" | Select-Object -Last 1 }
        $script:Caption = "<w:p><w:pPr><w:pStyle w:val=""TableCaption""/></w:pPr><w:bookmarkStart w:id=""5"" w:name=""PortsTable""/>$(Get-Run 'Table 1')<w:bookmarkEnd w:id=""5""/>$(Get-Run '. Required ports')</w:p>" + (Get-TestTable @(, @('Port', 'Use')))
    }

    It 'writes a link to a heading that shows its text as [@name]' {
        $result = Convert-References ((Get-Bookmarked 'Routes' 'Heading1' 'routes') + "<w:p>$(Get-Run 'See ')$(Get-Link 'routes' 'Routes').</w:p>")
        Get-LastLine $result.Markdown | Should -Be 'See [@routes]'
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'writes a link showing a caption label, or a typed section number, as [@name]' {
        $body = (Get-TestParagraph '3 Setup' 'Heading1') + (Get-Bookmarked '3.2 Installation' 'Heading2' 'install' 2) + $Caption +
            "<w:p>$(Get-Run 'Use ')$(Get-Link 'PortsTable' 'Table 1')$(Get-Run ' and ')$(Get-Link 'install' 'Section 3.2')</w:p>"
        $result = Convert-References $body
        Get-LastLine $result.Markdown | Should -Be 'Use [@required-ports] and [@installation]'
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'keeps other link wording as text without a fragment link, with a warning' {
        $result = Convert-References ((Get-Bookmarked 'Routes' 'Heading1' 'routes') + "<w:p>$(Get-Link 'routes' 'the routing rules')</w:p>")
        Get-LastLine $result.Markdown | Should -Be 'the routing rules'
        $result.Markdown | Should -Not -Match '\]\(#'
        $result.Warnings | Should -HaveCount 1
        $result.Warnings[0] | Should -Match "the link 'the routing rules' goes to heading 'Routes', but \[@routes\] would show md-word's wording.*replace them with \[@routes\]"
    }

    It 'keeps a link to a contents bookmark as text, with a warning' {
        $result = Convert-References ((Get-Bookmarked 'Routes' 'Heading1' '_Toc123') + "<w:p>$(Get-Link '_Toc123' 'Routes')</w:p>")
        Get-LastLine $result.Markdown | Should -Be 'Routes'
        $result.Warnings | Should -Match "contents bookmark Word made \('_Toc123'\)"
    }

    It 'keeps web and email links' {
        $rels = '<Relationship Id="rIdWeb" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/a" TargetMode="External"/>' +
            '<Relationship Id="rIdMail" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="mailto:help@example.com" TargetMode="External"/>'
        $body = "<w:p><w:hyperlink r:id=""rIdWeb"">$(Get-Run 'site')</w:hyperlink>$(Get-Run ' or ')<w:hyperlink r:id=""rIdMail"">$(Get-Run 'mail')</w:hyperlink></w:p>"
        $docx = New-TestDocx -Path (Join-Path $TestDrive 'links.docx') -Body $body -Relationships $rels
        $result = Invoke-TestConversion -Docx $docx
        Get-TestBody $result.Markdown | Should -Be '[site](<https://example.com/a>) or [mail](<mailto:help@example.com>)'
    }
}

Describe 'References kept as text' {
    BeforeAll {
        function script:Get-Run([string] $Text) { "<w:r><w:t xml:space=""preserve"">$([Security.SecurityElement]::Escape($Text))</w:t></w:r>" }
        function script:Get-Bookmarked([string] $Text, [string] $Style, [string] $Bookmark, [int] $Id = 1) {
            "<w:p><w:pPr><w:pStyle w:val=""$Style""/></w:pPr><w:bookmarkStart w:id=""$Id"" w:name=""$Bookmark""/>$(Get-Run $Text)<w:bookmarkEnd w:id=""$Id""/></w:p>"
        }
        function script:Get-Ref([string] $Bookmark, [string] $Shown, [string] $Switches = '\h') {
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' + "<w:r><w:instrText xml:space=""preserve""> REF $Bookmark $Switches </w:instrText></w:r>" +
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + (Get-Run $Shown) + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        }
        function script:Get-LastLine([string] $Markdown) { (Get-TestBody $Markdown) -split "`n" | Select-Object -Last 1 }
    }

    It 'keeps a reference in a heading as text, with a warning' {
        $body = (Get-Bookmarked 'Routes' 'Heading1' '_Ref1') + "<w:p><w:pPr><w:pStyle w:val=""Heading1""/></w:pPr>$(Get-Run 'More on ')$(Get-Ref '_Ref1' 'Routes')</w:p>"
        $result = Convert-References $body
        Get-LastLine $result.Markdown | Should -Be '# More on Routes'
        $result.Warnings | Should -HaveCount 1
        $result.Warnings[0] | Should -Match "paragraph 2: the cross-reference 'Routes' is in a heading, where md-word does not allow references"
    }

    It 'keeps a reference in a caption as text, with a warning' {
        $caption = "<w:p><w:pPr><w:pStyle w:val=""TableCaption""/></w:pPr>$(Get-Run 'Table 1. Owners for ')$(Get-Ref '_Ref1' 'Routes')</w:p>"
        $result = Convert-References ((Get-Bookmarked 'Routes' 'Heading1' '_Ref1') + $caption + (Get-TestTable @(, @('A', 'B'))))
        Get-LastLine $result.Markdown | Should -Be 'Table: Owners for Routes'
        $result.Warnings | Should -Match 'is in a caption, where md-word does not allow references'
    }

    It 'never refers to a figure whose picture could not be kept' {
        $caption = "<w:p><w:pPr><w:pStyle w:val=""FigureCaption""/></w:pPr><w:bookmarkStart w:id=""3"" w:name=""_Ref3""/>$(Get-Run 'Figure 1')<w:bookmarkEnd w:id=""3""/>$(Get-Run '. Network map')</w:p>"
        $body = (Get-TestImage 'rIdMissing' 'Map') + $caption + "<w:p>$(Get-Run 'See ')$(Get-Ref '_Ref3' 'Figure 1')</w:p>"
        $result = Convert-References $body -ExtractImages
        Get-LastLine $result.Markdown | Should -Be 'See Figure 1'
        $result.Markdown | Should -Not -Match '\[@'
        ($result.Warnings -join "`n") | Should -Match "the cross-reference 'Figure 1' points to figure caption 'Figure 1\. Network map', which was kept as ordinary text, so there is no figure to refer to"
    }

    It 'keeps a reference to a heading with no letters or digits as text' {
        $result = Convert-References ((Get-Bookmarked '???' 'Heading1' '_Ref1') + "<w:p>$(Get-Ref '_Ref1' '???')</w:p>")
        Get-LastLine $result.Markdown | Should -Be '???'
        $result.Warnings | Should -Match 'has no letters or digits to name it by'
    }

    It 'keeps a REF with the <Switch> switch as text' -ForEach @(@{ Switch = '\p' }, @{ Switch = '\f' }, @{ Switch = '\d' }) {
        $result = Convert-References ((Get-Bookmarked 'Routes' 'Heading1' '_Ref1') + "<w:p>$(Get-Ref '_Ref1' 'below' "\h $Switch")</w:p>")
        Get-LastLine $result.Markdown | Should -Be 'below'
        $result.Warnings | Should -Match "uses the REF switch $([regex]::Escape($Switch)), which md-word cannot reproduce"
    }

    It 'keeps the text of a REF field the paragraph ends inside, or one with no shown text' {
        $open = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF _Ref1 \h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + (Get-Run 'Routes')
        $noResult = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF _Ref1 \h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
        $result = Convert-References ((Get-Bookmarked 'Routes' 'Heading1' '_Ref1') + "<w:p>$(Get-Run 'A ')$open</w:p><w:p>$(Get-Run 'B ')$noResult$(Get-Run 'end')</w:p>")
        (Get-TestBody $result.Markdown) -split "`n" | Select-Object -Last 3 | Should -Be @('A Routes', '', 'B end')
        $result.Warnings | Should -HaveCount 2
        $result.Warnings[0] | Should -Match 'is not closed within its paragraph'
        $result.Warnings[1] | Should -Match 'has no shown text'
    }
}

Describe 'Comments next to references' {
    BeforeAll {
        function script:Get-Run([string] $Text) { "<w:r><w:t xml:space=""preserve"">$([Security.SecurityElement]::Escape($Text))</w:t></w:r>" }
        function script:Get-Ref([string] $Bookmark, [string] $Shown) {
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' + "<w:r><w:instrText xml:space=""preserve""> REF $Bookmark \h </w:instrText></w:r>" +
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + (Get-Run $Shown) + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        }
        $script:Target = '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>' + (Get-Run '3 Setup') + '</w:p>' +
            '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:bookmarkStart w:id="9" w:name="_Ref1"/>' + (Get-Run '3.2 Installation') + '<w:bookmarkEnd w:id="9"/></w:p>'
        $script:Comment = '<w:comment w:id="0" w:author="Reviewer" w:initials="R" w:date="2026-12-16T10:00:00Z"><w:p><w:r><w:t>Check this.</w:t></w:r></w:p></w:comment>'
        function script:Get-Review($Result) {
            Import-Module powershell-yaml
            Get-Content -LiteralPath ([IO.Path]::ChangeExtension($Result.Path, '.review.yaml')) -Raw | ConvertFrom-Yaml
        }
    }

    It 'maps a comment whose selected text includes a reference' -Skip:(!(Get-Module -ListAvailable powershell-yaml)) {
        $body = $Target + "<w:p>$(Get-Run 'Before you start, ')<w:commentRangeStart w:id=""0""/>$(Get-Run 'read Section ')$(Get-Ref '_Ref1' '3.2')<w:commentRangeEnd w:id=""0""/>$(Get-Run ' twice.')</w:p>"
        $result = Convert-References $body -Comments $Comment
        $result.Markdown | Should -Match '(?m)^Before you start, read \[@installation\] twice\.$'
        $review = Get-Review $result
        $review.comments[0].anchor.quote | Should -Be 'read Section 3.2'
        $review.comments[0].unmappedReason | Should -BeNullOrEmpty
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'maps a comment whose context includes a reference' -Skip:(!(Get-Module -ListAvailable powershell-yaml)) {
        $body = $Target + "<w:p>$(Get-Run 'See ')$(Get-Ref '_Ref1' 'Installation')$(Get-Run ' and ')<w:commentRangeStart w:id=""0""/>$(Get-Run 'then restart')<w:commentRangeEnd w:id=""0""/>$(Get-Run '. Then restart again.')</w:p>"
        $result = Convert-References $body -Comments $Comment
        $result.Markdown | Should -Match '(?m)^See \[@installation\] and then restart\. Then restart again\.$'
        $review = Get-Review $result
        $review.comments[0].anchor.prefix | Should -Match 'See Installation and $'
        $review.comments[0].unmappedReason | Should -BeNullOrEmpty
    }
}

Describe 'Reference names through md-word' -Skip:(!(Get-Module -ListAvailable powershell-yaml)) {
    BeforeAll {
        $script:MdWord = Join-Path $script:RepoRoot 'md-word/Convert-MarkdownToWord.ps1'
        $script:Config = Join-Path $script:RepoRoot 'md-portal/templates/operations-report/template.json'
    }

    # md-word runs in its own process so its exit codes do not end Pester.
    It 'recovers every reference in testdocs/<Example>.md with the same name' -ForEach @(
        @{ Example = 'operations' }, @{ Example = 'appendices' }, @{ Example = 'headings' }, @{ Example = 'technical-report' }
    ) {
        $source = Join-Path $script:RepoRoot "testdocs/$Example.md"
        $docx = Join-Path $TestDrive "$Example.docx"
        & pwsh -NoProfile -File $MdWord $source $Config -NoReviewFile -Output $docx | Out-Null
        $LASTEXITCODE | Should -Be 0
        $result = Invoke-TestConversion -Docx $docx -ExtractImages
        $expected = @([regex]::Matches([IO.File]::ReadAllText($source), '\[@[^\]]+\]') | ForEach-Object Value)
        $expected.Count | Should -BeGreaterThan 0
        @([regex]::Matches($result.Markdown, '\[@[^\]]+\]') | ForEach-Object Value) | Should -Be $expected
        $result.Markdown | Should -Not -Match 'Section \[@'
        @($result.Warnings | Where-Object { $_ -match 'reference|link' }) | Should -BeNullOrEmpty
        $check = (& pwsh -NoProfile -File $MdWord $result.Path $Config -NoReviewFile -Check) -join "`n" | ConvertFrom-Json
        $LASTEXITCODE | Should -Be 0
        $check.problems.Count | Should -Be 0
    }
}
