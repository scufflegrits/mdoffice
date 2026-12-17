BeforeDiscovery {
    $script:HasYaml = [bool](Get-Module -ListAvailable powershell-yaml)
}

BeforeAll {
    . (Join-Path $PSScriptRoot 'TestDocx.ps1')
    $script:MdWord = Join-Path $script:RepoRoot 'md-word/Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $script:RepoRoot 'md-portal/templates/operations-report/template.json'

    function Get-Run([string] $Text, [string] $RPr = '') {
        "<w:r>$(if ($RPr) { "<w:rPr>$RPr</w:rPr>" })<w:t xml:space=""preserve"">$([Security.SecurityElement]::Escape($Text))</w:t></w:r>"
    }
    $script:Break = '<w:r><w:br/></w:r>'
    function Get-Para([string] $Inner, [string] $Style, [string] $PPr = '') {
        $styleXml = if ($Style) { "<w:pStyle w:val=""$Style""/>" } else { '' }
        "<w:p><w:pPr>$styleXml$PPr</w:pPr>$Inner</w:p>"
    }
    # Styles named as in md-word's bundled templates, on top of the test defaults.
    function Get-FormattingStyles {
        (Get-DefaultTestStyles) + (@(
            New-TestStyle 'Quote' 'Quote'
            New-TestStyle 'MacroText' 'macro'
            New-TestStyle 'CodeBlock' 'Code Block'
            New-TestStyle 'Checklist' 'Checklist' '<w:ind w:left="360" w:hanging="360"/>'
            New-TestStyle 'Note' 'Note' '<w:ind w:left="360"/>'
            New-TestStyle 'ListNumber' 'List Number'
            New-TestStyle 'ListNumber2' 'List Number 2'
            New-TestStyle 'ListNumber3' 'List Number 3'
            New-TestStyle 'ListBullet2' 'List Bullet 2'
            New-TestStyle 'ListBullet3' 'List Bullet 3'
            New-TestStyle 'ListContinue' 'List Continue' '<w:ind w:left="360"/>'
            New-TestStyle 'ListContinue2' 'List Continue 2' '<w:ind w:left="720"/>'
            New-TestStyle 'ListContinue3' 'List Continue 3' '<w:ind w:left="1080"/>'
        ) -join '')
    }
    function Convert-Formatting([string] $Body, [string] $Numbering) {
        $arguments = @{ Path = (Join-Path $TestDrive "formatting-$([guid]::NewGuid()).docx"); Body = $Body; Styles = (Get-FormattingStyles) }
        if ($Numbering) { $arguments.Numbering = $Numbering }
        Invoke-TestConversion -Docx (New-TestDocx @arguments)
    }

    # Converts Markdown to Word with md-word and back with word-md, returning the recovered body and md-word's
    # check of it. md-word runs in its own process so its exit codes do not end Pester.
    function Invoke-MdWordRoundTrip([string] $Body) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 12))
        [void] [IO.Directory]::CreateDirectory($folder)
        $source = Join-Path $folder 'source.md'
        [IO.File]::WriteAllText($source, "---`ntitle: Formatting`nrelease: 1.0`nmarking: Internal`n---`n`n$Body`n")
        & pwsh -NoProfile -File $script:MdWord $source $script:Config -NoReviewFile -Output (Join-Path $folder 'a.docx') | Out-Null
        if ($LASTEXITCODE) { throw "md-word could not convert the test Markdown (exit $LASTEXITCODE)." }
        $result = Invoke-TestConversion -Docx (Join-Path $folder 'a.docx') -OutputPath (Join-Path $folder 'recovered.md')
        $check = (& pwsh -NoProfile -File $script:MdWord $result.Path $script:Config -NoReviewFile -Check) -join "`n" | ConvertFrom-Json
        @{ Body = Get-TestBody $result.Markdown; Problems = @($check.problems); Warnings = $result.Warnings }
    }
}

Describe 'Line breaks' {
    It 'writes a break in a paragraph as a backslash at the end of the line' {
        $result = Convert-Formatting (Get-Para ((Get-Run 'first') + $Break + (Get-Run 'second') + $Break + (Get-Run 'third')))
        Get-TestBody $result.Markdown | Should -Be "first\`nsecond\`nthird"
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'indents the line after a break in a list item and continues a quote' {
        $numbering = '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="3"><w:abstractNumId w:val="1"/></w:num>'
        $body = (Get-Para ((Get-Run 'step') + $Break + (Get-Run 'more')) 'ListNumber' '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>') +
            (Get-Para ((Get-Run 'said') + $Break + (Get-Run 'this')) 'Quote')
        Get-TestBody (Convert-Formatting $body $numbering).Markdown | Should -Be "1. step\`n   more`n`n> said\`n> this"
    }

    It 'escapes a line after a break that would start a list, quote or heading' {
        $body = Get-Para ((Get-Run '1. not a step') + $Break + (Get-Run '- not a bullet') + $Break + (Get-Run '# not a heading'))
        Get-TestBody (Convert-Formatting $body).Markdown | Should -Be "1\. not a step\`n\- not a bullet\`n\# not a heading"
    }

    It 'writes a space for <Case>, with a warning' -ForEach @(
        @{ Case = 'a break in a heading'; What = 'heading'; Body = '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Two</w:t></w:r><w:r><w:br/></w:r><w:r><w:t>lines</w:t></w:r></w:p>'; Expected = '# Two lines' }
        @{ Case = 'a break in a table cell'; What = 'table cell'; Body = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Two</w:t></w:r><w:r><w:br/></w:r><w:r><w:t>lines</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"; Expected = "| Two lines |`n| --- |" }
        @{ Case = 'two paragraphs in a table cell'; What = 'table cell'; Body = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Two</w:t></w:r></w:p><w:p><w:r><w:t>paragraphs</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"; Expected = "| Two paragraphs |`n| --- |" }
    ) {
        $result = Convert-Formatting $Body
        Get-TestBody $result.Markdown | Should -Be $Expected
        $result.Warnings | Should -HaveCount 1
        $result.Warnings[0] | Should -Match "the $What '.+' has a line break, which md-word cannot hold there\. It was written as a space"
    }

    It 'writes a space for a break in a caption, with a warning' {
        $body = (Get-Para ((Get-Run 'Table 1. Port') + $Break + (Get-Run 'list')) 'TableCaption') + (Get-TestTable @(, @('A', 'B')))
        $result = Convert-Formatting $body
        Get-TestBody $result.Markdown | Should -Be "| A | B |`n| --- | --- |`nTable: Port list"
        $result.Warnings | Should -Match "the caption 'Table 1\. Port / list' has a line break"
    }

    It 'round-trips line breaks through md-word' -Skip:(!$HasYaml) {
        $trip = Invoke-MdWordRoundTrip "First line,\`nsecond line.`n`n1. A step,\`n   broken.`n2. Next."
        $trip.Problems | Should -BeNullOrEmpty
        $trip.Body | Should -Be "First line,\`nsecond line.`n`n1. A step,\`n   broken.`n2. Next."
    }
}

Describe 'Code blocks' {
    It 'writes md-word''s code paragraph as a fenced block, exactly as stored' {
        $body = Get-Para ((Get-Run '{ "stars": "**not bold**" }') + $Break + (Get-Run '  # indented <tag> [x]') + $Break + $Break + (Get-Run 'last')) 'CodeBlock'
        $result = Convert-Formatting $body
        Get-TestBody $result.Markdown | Should -Be ((('```', '{ "stars": "**not bold**" }', '  # indented <tag> [x]', '', 'last', '```')) -join "`n")
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'uses a fence longer than any run of backticks in the code' {
        Get-TestBody (Convert-Formatting (Get-Para (Get-Run 'a ```` b') 'CodeBlock')).Markdown | Should -Be (('`````', 'a ```` b', '`````') -join "`n")
    }

    It 'joins consecutive code paragraphs, empty ones included, into one block' {
        $body = (Get-Para (Get-Run 'one') 'CodeBlock') + (Get-Para '' 'CodeBlock') + (Get-Para (Get-Run 'three') 'CodeBlock') + (Get-Para (Get-Run 'After.'))
        Get-TestBody (Convert-Formatting $body).Markdown | Should -Be (('```', 'one', '', 'three', '```', '', 'After.') -join "`n")
    }

    It 'round-trips fenced and indented code through md-word' -Skip:(!$HasYaml) {
        $trip = Invoke-MdWordRoundTrip (('~~~text', '<!-- pagebreak -->', 'Table: not a caption', '~~~', '', '    indented', '      more') -join "`n")
        $trip.Problems | Should -BeNullOrEmpty
        $trip.Body | Should -Be (('```', '<!-- pagebreak -->', 'Table: not a caption', '```', '', '```', 'indented', '  more', '```') -join "`n")
    }
}

Describe 'Commands' {
    It 'writes consecutive macro paragraphs as one block of > lines, exactly as stored' {
        $body = (Get-Para (Get-Run 'ls -l ./*_old/ **/temp `date` # [not](a link)') 'MacroText') + (Get-Para '' 'MacroText') +
            (Get-Para (Get-Run '    four spaces in') 'MacroText') + (Get-Para (Get-Run 'After.'))
        $result = Convert-Formatting $body
        Get-TestBody $result.Markdown | Should -Be (('> ls -l ./*_old/ **/temp `date` # [not](a link)', '>', '>     four spaces in', '', 'After.') -join "`n")
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'round-trips commands through md-word' -Skip:(!$HasYaml) {
        $commands = ('> echo "first line"', '> echo ''second'' | sort > "my file.txt"', '>', '> ls -l ./*_old/ `date` # [not](a link)', '>     four spaces') -join "`n"
        $trip = Invoke-MdWordRoundTrip ("Run:`n`n" + $commands)
        $trip.Problems | Should -BeNullOrEmpty
        $trip.Body | Should -Be ("Run:`n`n" + $commands)
    }
}

Describe 'Inline code and strikethrough' {
    It 'writes a run in a code font as inline code, joining runs Word split' {
        $consolas = '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>'
        $body = Get-Para ((Get-Run 'Set ') + (Get-Run 'port' $consolas) + (Get-Run '=443' $consolas) + (Get-Run ', not ') + (Get-Run '**x**' '<w:rFonts w:ascii="Courier New"/>') + (Get-Run '.'))
        $result = Convert-Formatting $body
        Get-TestBody $result.Markdown | Should -Be 'Set `port=443`, not `**x**`.'
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'fences inline code containing backticks with a longer run' {
        $body = Get-Para ((Get-Run 'Use ') + (Get-Run 'a ` b' '<w:rFonts w:ascii="Consolas"/>') + (Get-Run ' or ') + (Get-Run '`x`' '<w:rFonts w:ascii="Consolas"/>'))
        Get-TestBody (Convert-Formatting $body).Markdown | Should -Be 'Use ``a ` b`` or `` `x` ``'
    }

    It 'leaves text in an ordinary font alone' {
        Get-TestBody (Convert-Formatting (Get-Para (Get-Run 'plain' '<w:rFonts w:ascii="Calibri"/>'))).Markdown | Should -Be 'plain'
    }

    It 'writes struck-out text with tildes, with bold and italic around it' {
        $body = Get-Para ((Get-Run 'old' '<w:strike/>') + (Get-Run ' and ') + (Get-Run 'gone' '<w:b/><w:dstrike/>') + (Get-Run ' but ') + (Get-Run 'kept' '<w:strike w:val="0"/>'))
        Get-TestBody (Convert-Formatting $body).Markdown | Should -Be '~~old~~ and **~~gone~~** but kept'
    }

    It 'round-trips inline code and strikethrough through md-word' -Skip:(!$HasYaml) {
        $text = 'Plain `code`, code with stars `**not bold**`, a backtick ``a ` b`` and ~~old~~ text.'
        $trip = Invoke-MdWordRoundTrip $text
        $trip.Problems | Should -BeNullOrEmpty
        $trip.Body | Should -Be $text
    }
}

Describe 'Lists' {
    BeforeAll {
        # Two numbering definitions as md-word writes them: a decimal list and a bullet list, each with a number
        # per list and the start in a startOverride.
        $script:ListNumbering = '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/></w:lvl></w:abstractNum>' +
            '<w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="-"/></w:lvl><w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/></w:lvl></w:abstractNum>' +
            '<w:num w:numId="5"><w:abstractNumId w:val="1"/></w:num>' +
            '<w:num w:numId="6"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/></w:lvlOverride></w:num>' +
            '<w:num w:numId="7"><w:abstractNumId w:val="2"/></w:num>' +
            '<w:num w:numId="8"><w:abstractNumId w:val="1"/></w:num>'
        function script:Get-ListPara([string] $Text, [string] $Style, [int] $NumId, [int] $Level = 0) {
            Get-Para (Get-Run $Text) $Style "<w:numPr><w:ilvl w:val=""$Level""/><w:numId w:val=""$NumId""/></w:numPr>"
        }
    }

    It 'nests items by md-word''s numbered list styles and counts each list on' {
        $body = (Get-ListPara 'Step' 'ListNumber' 5) + (Get-ListPara 'Bullet' 'ListBullet2' 7) + (Get-ListPara 'Inner' 'ListNumber3' 8) +
            (Get-ListPara 'Inner two' 'ListNumber3' 8) + (Get-ListPara 'Second bullet' 'ListBullet2' 7) + (Get-ListPara 'Step two' 'ListNumber' 5)
        $result = Convert-Formatting $body $ListNumbering
        Get-TestBody $result.Markdown | Should -Be (('1. Step', '   - Bullet', '     1. Inner', '     2. Inner two', '   - Second bullet', '2. Step two') -join "`n")
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'nests items by list level in documents that use levels' {
        $body = (Get-ListPara 'Top' '' 5) + (Get-ListPara 'Under' '' 5 1) + (Get-ListPara 'Top two' '' 5)
        Get-TestBody (Convert-Formatting $body $ListNumbering).Markdown | Should -Be (('1. Top', '   1. Under', '2. Top two') -join "`n")
    }

    It 'starts a list at its start number' {
        $body = (Get-Para (Get-Run 'Starts at four:')) + (Get-ListPara 'Fourth' 'ListNumber' 6) + (Get-ListPara 'Fifth' 'ListNumber' 6)
        Get-TestBody (Convert-Formatting $body $ListNumbering).Markdown | Should -Be (('Starts at four:', '', '4. Fourth', '5. Fifth') -join "`n")
    }

    It 'warns when a numbered list directly follows another, which md-word would number as one' {
        $result = Convert-Formatting ((Get-ListPara 'One' 'ListNumber' 5) + (Get-ListPara 'Again' 'ListNumber' 8)) $ListNumbering
        Get-TestBody $result.Markdown | Should -Be (('1. One', '1. Again') -join "`n")
        $result.Warnings | Should -Match "the numbered list starting 'Again' directly follows another one"
    }

    It 'indents list text, notes and commands under the item they belong to' {
        $body = (Get-ListPara 'Stop it.' 'ListNumber' 5) + (Get-Para (Get-Run 'More about step 1.') 'ListContinue') +
            (Get-Para (Get-Run 'systemctl stop x') 'MacroText' '<w:ind w:left="360"/>') +
            (Get-Para (Get-Run 'Note: Careful.') 'Note' '<w:ind w:left="720"/>') +
            (Get-ListPara 'Bullet' 'ListBullet2' 7) + (Get-Para (Get-Run 'cmd2') 'MacroText' '<w:ind w:left="720"/>') +
            (Get-ListPara 'Next.' 'ListNumber' 5) + (Get-Para (Get-Run 'Not indented.'))
        Get-TestBody (Convert-Formatting $body $ListNumbering).Markdown | Should -Be ((
            '1. Stop it.', '', '   More about step 1.', '', '   > systemctl stop x', '', '   Note: Careful.', '',
            '   - Bullet', '', '     > cmd2', '', '2. Next.', '', 'Not indented.') -join "`n")
    }

    It 'keeps a table inside a list when the same list carries on after it' {
        $body = (Get-ListPara 'With a table.' 'ListNumber' 5) + (Get-TestTable @(, @('A', 'B'))) + (Get-ListPara 'Still the list.' 'ListNumber' 5) +
            (Get-TestTable @(, @('C', 'D')))
        Get-TestBody (Convert-Formatting $body $ListNumbering).Markdown | Should -Be ((
            '1. With a table.', '', '   | A | B |', '   | --- | --- |', '', '2. Still the list.', '', '| C | D |', '| --- | --- |') -join "`n")
    }

    It 'round-trips nested lists, start numbers and indented content through md-word' -Skip:(!$HasYaml) {
        $source = (
            '1. A step with bullets.', '   - First bullet', '   - Second bullet', '     1. Inside a bullet', '     2. Another one',
            '2. A step with more.', '', '   This paragraph belongs to step 2.', '', '   > systemctl stop x', '', '   Note: Careful.', '',
            '3. A step with a table.', '', '   | Item | Count |', '   | --- | --- |', '   | Cables | 4 |', '   Table: Inside a step', '',
            '4. Still step 4.', '', 'Text ends the list.', '', '4. Fourth', '5. Fifth') -join "`n"
        $trip = Invoke-MdWordRoundTrip $source
        $trip.Problems | Should -BeNullOrEmpty
        $trip.Body | Should -Be $source
    }
}

Describe 'Checklists' {
    It 'writes checklist paragraphs as task items, one after another' {
        $body = (Get-Para (Get-Run "$([char]0x2610)`tEmpty") 'Checklist') + (Get-Para ((Get-Run "$([char]0x2612)`tDone with ") + (Get-Run 'bold' '<w:b/>')) 'Checklist') +
            (Get-Para (Get-Run 'After.'))
        $result = Convert-Formatting $body
        Get-TestBody $result.Markdown | Should -Be (('- [ ] Empty', '- [x] Done with **bold**', '', 'After.') -join "`n")
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'indents a checklist md-word placed under a list item' {
        $numbering = '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="3"><w:abstractNumId w:val="1"/></w:num>'
        $body = (Get-Para (Get-Run 'Check these.') 'ListNumber' '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>') +
            (Get-Para (Get-Run "$([char]0x2610)`tCables") 'Checklist' '<w:ind w:left="720"/>')
        Get-TestBody (Convert-Formatting $body $numbering).Markdown | Should -Be (('1. Check these.', '', '   - [ ] Cables') -join "`n")
    }

    It 'round-trips checklists through md-word' -Skip:(!$HasYaml) {
        $trip = Invoke-MdWordRoundTrip (('- [ ] Empty', '- [x] Small x', '- [X] Capital X', '', '1. A step.', '', '   - [ ] done') -join "`n")
        $trip.Problems | Should -BeNullOrEmpty
        $trip.Body | Should -Be (('- [ ] Empty', '- [x] Small x', '- [x] Capital X', '', '1. A step.', '', '   - [ ] done') -join "`n")
    }
}

Describe 'Table alignment and header' {
    BeforeAll {
        function script:Get-Cell([string] $Text, [string] $Align, [string] $RPr = '') {
            $jc = if ($Align) { "<w:jc w:val=""$Align""/>" } else { '' }
            "<w:tc><w:p><w:pPr>$jc</w:pPr>$(Get-Run $Text $RPr)</w:p></w:tc>"
        }
    }

    It 'aligns a column whose cells are all aligned the same way, and writes a bold header plain' {
        $body = '<w:tbl>' +
            '<w:tr>' + (Get-Cell 'L' 'left' '<w:b/>') + (Get-Cell 'C' 'center' '<w:b/>') + (Get-Cell 'R' 'right' '<w:b/>') + (Get-Cell 'E' 'end' '<w:b/>') + (Get-Cell 'N' '' '<w:b/>') + (Get-Cell 'M' 'left' '<w:b/>') + '</w:tr>' +
            '<w:tr>' + (Get-Cell 'a' 'left') + (Get-Cell 'b' 'center') + (Get-Cell 'c' 'right') + (Get-Cell 'd' 'end') + (Get-Cell 'e' '' '<w:b/>') + (Get-Cell 'f' 'right') + '</w:tr>' +
            '</w:tbl>'
        Get-TestBody (Convert-Formatting $body).Markdown | Should -Be ((
            '| L | C | R | E | N | M |', '| :--- | :---: | ---: | ---: | --- | --- |', '| a | b | c | d | **e** | f |') -join "`n")
    }

    It 'keeps bold in a header that is only partly bold' {
        $body = '<w:tbl><w:tr>' + (Get-Cell 'Bold' '' '<w:b/>') + (Get-Cell 'Plain') + '</w:tr><w:tr>' + (Get-Cell 'a') + (Get-Cell 'b') + '</w:tr></w:tbl>'
        Get-TestBody (Convert-Formatting $body).Markdown | Should -Be (('| **Bold** | Plain |', '| --- | --- |', '| a | b |') -join "`n")
    }

    It 'round-trips alignment and header text through md-word' -Skip:(!$HasYaml) {
        $table = ('| Left | Centre | Right | None |', '| :--- | :---: | ---: | --- |', '| a | b | c | **d** |', 'Table: Aligned columns') -join "`n"
        $trip = Invoke-MdWordRoundTrip $table
        $trip.Problems | Should -BeNullOrEmpty
        $trip.Body | Should -Be $table
    }
}

Describe 'Landscape sections' {
    BeforeAll {
        $script:Portrait = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr></w:p>'
        $script:Landscape = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr></w:pPr></w:p>'
    }

    It 'fences a landscape section with md-word''s markers' {
        $body = (Get-Para (Get-Run 'Before.')) + $Portrait + (Get-TestTable @(, @('A', 'B'))) + (Get-Para (Get-Run 'Wide.')) + $Landscape + (Get-Para (Get-Run 'After.'))
        $result = Convert-Formatting $body
        Get-TestBody $result.Markdown | Should -Be ((
            'Before.', '', '<!-- landscape-begin -->', '', '| A | B |', '| --- | --- |', '', 'Wide.', '', '<!-- landscape-end -->', '', 'After.') -join "`n")
        $result.Warnings | Should -BeNullOrEmpty
    }

    It 'takes a section that is wider than it is tall as landscape' {
        $body = (Get-Para (Get-Run 'Wide.')) + '<w:p><w:pPr><w:sectPr><w:pgSz w:w="16838" w:h="11906"/></w:sectPr></w:pPr></w:p>' + (Get-Para (Get-Run 'After.'))
        Get-TestBody (Convert-Formatting $body).Markdown | Should -Be (('<!-- landscape-begin -->', '', 'Wide.', '', '<!-- landscape-end -->', '', 'After.') -join "`n")
    }

    It 'closes a landscape section that runs to the end of the document' {
        $docx = New-TestDocx -Path (Join-Path $TestDrive 'end.docx') -Styles (Get-FormattingStyles) -Body ((Get-Para (Get-Run 'Tall.')) + $Portrait + (Get-Para (Get-Run 'Wide.')) + '<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>')
        Get-TestBody (Invoke-TestConversion -Docx $docx).Markdown | Should -Be (('Tall.', '', '<!-- landscape-begin -->', '', 'Wide.', '', '<!-- landscape-end -->') -join "`n")
    }

    It 'round-trips a landscape section through md-word' -Skip:(!$HasYaml) {
        $source = ('Portrait text.', '', '<!-- landscape-begin -->', '', '| Region | Site |', '| --- | --- |', '| North | Hall 7 |', 'Table: Landscape table', '', '<!-- landscape-end -->', '', 'Portrait again.') -join "`n"
        $trip = Invoke-MdWordRoundTrip $source
        $trip.Problems | Should -BeNullOrEmpty
        $trip.Body | Should -Be $source
    }
}
