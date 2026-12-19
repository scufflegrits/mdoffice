# Run from md-word: Invoke-Pester ./tests

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    $script:Header = "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n`n"
    $script:WordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    function script:New-Document([string] $Text) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        Copy-Item -Recurse (Join-Path $PSScriptRoot '../../testdocs/assets') $folder
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Header + $Text, [Text.UTF8Encoding]::new($false))
        $markdown
    }

    # Converts the text and returns the Word document's XML with a namespace manager.
    function script:ConvertTo-WordXml([string] $Text, [string] $ConfigPath = $Config) {
        $markdown = New-Document $Text
        $output = [IO.Path]::ChangeExtension($markdown, '.docx')
        & $Converter -Markdown $markdown -TemplateConfig $ConfigPath -NoReviewFile -Output $output -InformationAction SilentlyContinue
        $zip = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            try { $document = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
            $reader = [IO.StreamReader]::new($zip.GetEntry('word/numbering.xml').Open())
            try { $numbering = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
        } finally { $zip.Dispose() }
        $ns = [Xml.XmlNamespaceManager]::new($document.NameTable)
        $ns.AddNamespace('w', $WordNs)
        @{ Document = $document; Ns = $ns; Numbering = $numbering }
    }

    # Shows a paragraph as text, with each field written as {instruction|result}.
    function script:Get-FieldText($Paragraph) {
        $text = ''
        foreach ($node in $Paragraph.SelectNodes('.//w:fldChar | .//w:instrText | .//w:t', $Word.Ns)) {
            switch ($node.LocalName) {
                'fldChar' {
                    switch ($node.GetAttribute('fldCharType', $WordNs)) { 'begin' { $text += '{' } 'separate' { $text += '|' } 'end' { $text += '}' } }
                }
                'instrText' { $text += $node.InnerText.Trim() }
                't' { $text += $node.InnerText }
            }
        }
        $text
    }

    function script:Find-Paragraph([string] $Contains) {
        @($Word.Document.SelectNodes('//w:body/w:p', $Word.Ns) | Where-Object { $_.InnerText -like "*$Contains*" })
    }

    # Returns the text each _Ref bookmark covers.
    function script:Get-BookmarkText {
        $result = [ordered] @{}
        foreach ($start in $Word.Document.SelectNodes('//w:bookmarkStart[starts-with(@w:name, "_Ref")]', $Word.Ns)) {
            $id = $start.GetAttribute('id', $WordNs)
            $text = ''
            $node = $start.NextSibling
            while ($node -and -not ($node.LocalName -eq 'bookmarkEnd' -and $node.GetAttribute('id', $WordNs) -eq $id)) {
                foreach ($t in $node.SelectNodes('descendant-or-self::w:t', $Word.Ns)) { $text += $t.InnerText }
                $node = $node.NextSibling
            }
            $result[$start.GetAttribute('name', $WordNs)] = $text
        }
        $result
    }

    function script:Get-CheckProblem([string] $Text) {
        @((& pwsh -NoProfile -File $Converter -Markdown (New-Document $Text) -TemplateConfig $Config -NoReviewFile -Check | ConvertFrom-Json).problems)
    }

    # A copy of the sample template whose heading styles are numbered through seven levels, as a real template's may be.
    function script:New-NumberedTemplate([int] $Depth = 7) {
        $folder = Join-Path $TestDrive 'numbered'
        New-Item -ItemType Directory -Force $folder | Out-Null
        $data = Get-Content -Raw $Config | ConvertFrom-Json
        $source = Join-Path (Split-Path $Config) $data.template
        $template = Join-Path $folder 'template.docx'
        Copy-Item $source $template
        $zip = [IO.Compression.ZipFile]::Open($template, 'Update')
        try {
            foreach ($part in 'word/styles.xml', 'word/numbering.xml') {
                $entry = $zip.GetEntry($part)
                $reader = [IO.StreamReader]::new($entry.Open())
                try { $xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
                if ($part -eq 'word/styles.xml') {
                    for ($level = 1; $level -le $Depth; $level++) {
                        $xml = $xml -replace "(<w:style [^>]*w:styleId=`"Heading$level`"[^>]*>(?:(?!</w:style>).)*?<w:pPr>)", "`$1<w:numPr><w:ilvl w:val=`"$($level - 1)`"/><w:numId w:val=`"90`"/></w:numPr>"
                    }
                } else {
                    $levels = for ($level = 0; $level -lt $Depth; $level++) {
                        $text = (1..($level + 1) | ForEach-Object { "%$_" }) -join '.'
                        "<w:lvl w:ilvl=`"$level`"><w:start w:val=`"1`"/><w:numFmt w:val=`"decimal`"/><w:pStyle w:val=`"Heading$($level + 1)`"/><w:lvlText w:val=`"$text`"/><w:lvlJc w:val=`"left`"/></w:lvl>"
                    }
                    $abstract = "<w:abstractNum w:abstractNumId=`"90`"><w:multiLevelType w:val=`"multilevel`"/>$($levels -join '')</w:abstractNum>"
                    $xml = $xml -replace '(<w:numbering[^>]*>)', "`$1$abstract"
                    $xml = $xml -replace '</w:numbering>', '<w:num w:numId="90"><w:abstractNumId w:val="90"/></w:num></w:numbering>'
                }
                $entry.Delete()
                $writer = [IO.StreamWriter]::new($zip.CreateEntry($part).Open())
                try { $writer.Write($xml) } finally { $writer.Dispose() }
            }
        } finally { $zip.Dispose() }
        $data.template = $template
        $path = Join-Path $folder 'template.json'
        $data | ConvertTo-Json -Depth 5 | Set-Content $path
        $path
    }
}

Describe 'References to tables and figures' {
    BeforeAll {
        $script:Word = ConvertTo-WordXml (@'
# Overview

See [@required-ports] and [@the-route], and [@Required-Ports] again. Not `[@in-code]`.

| Port | See |
| --- | --- |
| 443 | [@the-route] |
Table: Required ports

![Route](assets/request-handoff.png)
Figure: The route
'@)
    }

    It 'shows Table 1 and Figure 1 as live fields, even before the table appears' {
        Get-FieldText @(Find-Paragraph 'See')[0] | Should -Match '^See \{REF _Ref\d+ \\h\|Table 1\} and \{REF _Ref\d+ \\h\|Figure 1\}, and \{REF _Ref\d+ \\h\|Table 1\} again\. Not \[@in-code\]\.$'
    }

    It 'works inside a table cell' {
        $cell = @($Word.Document.SelectNodes('//w:tbl//w:p', $Word.Ns) | Where-Object { $_.InnerText -match 'REF' })
        Get-FieldText $cell[0] | Should -Match '^\{REF _Ref\d+ \\h\|Figure 1\}$'
    }

    It 'bookmarks only the label and number of the caption' {
        @((Get-BookmarkText).Values | Sort-Object) | Should -Be @('Figure 1', 'Table 1')
    }
}

Describe 'References to headings in a template without numbered headings' {
    BeforeAll {
        $script:Word = ConvertTo-WordXml (@'
# 1 Introduction

Read [@install-the-server], [@configure-the-service], [@port-list] and [@2026-results].

# 2 Install the server

## 2.1 Configure the service

## 2026 results

# Appendix A: Port List
'@)
    }

    It 'shows the typed section number, or the appendix label, as a live field' {
        Get-FieldText @(Find-Paragraph 'Read')[0] | Should -Match '^Read Section \{REF _Ref\d+ \\h\|2\}, Section \{REF _Ref\d+ \\h\|2\.1\}, \{REF _Ref\d+ \\w \\h\|Appendix A\} and \{REF _Ref\d+ \\h\|2026 results\}\.$'
    }

    It 'bookmarks typed body numbers and the automatically numbered appendix paragraph' {
        @(Find-Paragraph 'Install the server')[-1].InnerText | Should -Be '2 Install the server'
        @((Get-BookmarkText).Values) | Should -Be @('2', '2.1', '2026 results', 'Port List')
    }
}

Describe 'References to headings in a template with numbered headings' {
    BeforeAll {
        $script:Word = ConvertTo-WordXml "# 1 Introduction`n`nRead [@configure-the-service].`n`n# 2 Install`n`n## 2.1 Configure the service`n" (New-NumberedTemplate)
    }

    It 'uses Word''s paragraph number' {
        Get-FieldText @(Find-Paragraph 'Read')[0] | Should -Match '^Read Section \{REF _Ref\d+ \\r \\h\|2\.1\}\.$'
    }

    It 'leaves the typed number out of the heading and the contents, because Word supplies it' {
        @(Find-Paragraph 'Configure the service' | ForEach-Object { $_.InnerText.Trim() }) | Should -Contain 'Configure the service'
        ($Word.Document.OuterXml) | Should -Not -Match '>2\.1 Configure'
    }
}

Describe 'Names' {
    It 'may be shared by two items when nothing refers to them' {
        @(Get-CheckProblem "# Same`n`n# Same`n").Count | Should -Be 0
    }

    It 'stops on <Case>' -ForEach @(
        @{ Case = 'a name nothing has, suggesting a close one'; Text = "# Required ports`n`nSee [@required-port].`n"; Line = 9; Expected = "No table, figure or heading is named 'required-port'. Did you mean 'required-ports'?" }
        @{ Case = 'a name nothing has, with nothing close'; Text = "# Ports`n`nSee [@nothing-like-it].`n"; Line = 9; Expected = "No table, figure or heading is named 'nothing-like-it'." }
        @{ Case = 'a name two items have'; Text = "See [@same].`n`n# Same`n`n## Same`n"; Line = 7; Expected = "More than one item is named 'same', on line 9 and line 11. Reword one of them" }
        @{ Case = 'a reference in a heading'; Text = "# See [@other]`n`n# Other`n"; Line = 7; Expected = 'A heading cannot refer to anything.' }
        @{ Case = 'a reference in a caption'; Text = "| A |`n| --- |`n| 1 |`nTable: Like [@other]`n`n# Other`n"; Line = 10; Expected = 'A caption cannot refer to anything.' }
    ) {
        $problems = Get-CheckProblem $Text
        $problems.Count | Should -Be 1
        $problems[0].line | Should -Be $Line
        $problems[0].message | Should -BeLike "$Expected*"
    }

    It 'ignores typed section numbers, punctuation and formatting' {
        @(Get-CheckProblem "See [@configure-the-service], [@whats-new], [@a-b-c] and [@a-1].`n`n# 1 Start`n`n## 1.2 Configure *the* service`n`n## What's new?`n`n## A **b** -- c`n`n## A.1`n").Count | Should -Be 1
    }
}

Describe 'Appendix numbering in a numbered template' {
    BeforeAll {
        $script:Word = ConvertTo-WordXml (@'
# One
# Two
# Three
# Four

Read [@ports], [@clients], [@ports-by-site], [@routing], [@codes] and [@errors].

| Port |
| --- |
| 1 |
Table: Body table

# Appendix: Ports

## B.3 Clients

| Port |
| --- |
| 2 |
Table: Ports by site

![Route](assets/request-handoff.png)
Figure: Routing

# Appendix B: Codes

| Code |
| --- |
| 3 |
Table: Errors
'@) (New-NumberedTemplate)
    }

    It 'uses a separate appendix sequence instead of Section 5' {
        $read = Get-FieldText @(Find-Paragraph 'Read')[0]
        $read | Should -Match '\|Appendix A\}'
        $read | Should -Match 'Section \{REF [^|]+\|A\.1\}'
        $read | Should -Match '\|Appendix B\}'
        $read | Should -Not -Match '\|5\}'
    }
    It 'links the appendix headings to one multilevel Word list independent of the body' {
        $names = $Word.Ns
        $paragraphs = $Word.Document.SelectNodes('//w:body/w:p[w:pPr/w:numPr]', $names)
        $levels = @($paragraphs | ForEach-Object { $_.SelectSingleNode('w:pPr/w:numPr/w:ilvl', $names).GetAttribute('val',$WordNs) })
        $levels | Should -Be @('0','1','0')
        $ids = @($paragraphs | ForEach-Object { $_.SelectSingleNode('w:pPr/w:numPr/w:numId', $names).GetAttribute('val',$WordNs) } | Select-Object -Unique)
        $ids.Count | Should -Be 1
        $ids[0] | Should -Not -Be '90'
        $abstract = $Word.Numbering.SelectSingleNode("//w:num[@w:numId='$($ids[0])']/w:abstractNumId", $names).GetAttribute('val',$WordNs)
        $definition = $Word.Numbering.SelectSingleNode("//w:abstractNum[@w:abstractNumId='$abstract']", $names)
        $definition.SelectSingleNode('w:lvl/w:numFmt', $names).GetAttribute('val',$WordNs) | Should -Be upperLetter
        @($definition.SelectNodes('w:lvl/w:lvlText', $names) | ForEach-Object { $_.GetAttribute('val',$WordNs) }) |
            Should -Be @('Appendix %1','%1.%2','%1.%2.%3','%1.%2.%3.%4','%1.%2.%3.%4.%5','%1.%2.%3.%4.%5.%6','%1.%2.%3.%4.%5.%6.%7')
    }

    It 'restarts captions and puts appendix numbers in both lists and references' {
        $read = Get-FieldText @(Find-Paragraph 'Read')[0]
        foreach ($label in 'Table A-1','Figure A-1','Table B-1') {
            $read | Should -Match ([regex]::Escape("|$label}"))
            @(Find-Paragraph "$label. *").Count | Should -BeGreaterThan 0
        }
        (Get-FieldText @(Find-Paragraph 'Ports by site')[-1]) | Should -Match 'SEQ Table .+\\s 1'
    }
}

Describe 'Appendix checks' {
    It 'warns when typed letters and subsection numbers are stale' {
        $path = New-Document "# Appendix C: Ports`n`n## C.4 Clients`n`n### C.4.2 Details"
        $report = & $Converter -Markdown $path -TemplateConfig $Config -NoReviewFile -Check | ConvertFrom-Json
        $report.problems.Count | Should -Be 0
        $report.warnings.Count | Should -Be 3
        $report.warnings[0] | Should -Match 'Appendix A'
        $report.warnings[2] | Should -Match 'A\.1\.1'
    }
    It 'rejects missing titles, skipped levels and body headings after an appendix' {
        $problems = @(Get-CheckProblem "# Appendix:`n`n# Appendix: Ports`n`n### Details`n`n# Body")
        $problems.Count | Should -Be 3
        $problems.line | Should -Be @(7,11,13)
    }
}

Describe 'Seven heading levels' {
    BeforeAll {
        $script:DeepBody = @'
# 1 Overview
## 1.1 Services
### 1.1.1 Clients
#### 1.1.1.1 Accounts
##### 1.1.1.1.1 Local
###### 1.1.1.1.1.1 Permissions
####### 1.1.1.1.1.1.1 Details

Read [@details].
'@
        $script:Generator = Join-Path $PSScriptRoot '../New-WordTemplateConfig.ps1'
    }

    It 'generates seven styles and a working full contents list for <Name>' -ForEach @(
        @{ Name = 'operations-report' }
        @{ Name = 'procedure-guide' }
        @{ Name = 'technical-memo' }
    ) {
        $template = Join-Path $PSScriptRoot "../../md-portal/templates/$Name/template.docx"
        $path = Join-Path $TestDrive "$Name.json"
        & $Generator -Template $template -Output $path
        $data = Get-Content -Raw $path | ConvertFrom-Json
        $data.styles.headings.Count | Should -Be 7
        $data.styles.tocEntries.Count | Should -Be 7
        $data.tocDepth | Should -Be 5
        $bundled = Join-Path (Split-Path $template) 'template.json'
        $Word = ConvertTo-WordXml $DeepBody $bundled
        $Word.Document.DocumentElement.InnerText | Should -Match 'TOC \\o "1-5"'
        $Word.Document.SelectNodes("//w:pStyle[@w:val='TOC5']", $Word.Ns).Count | Should -Be 1
        $Word.Document.SelectNodes("//w:pStyle[@w:val='TOC6' or @w:val='TOC7']", $Word.Ns).Count | Should -Be 0
        $data.tocDepth = 7
        $data | ConvertTo-Json -Depth 6 | Set-Content $path
        $Word = ConvertTo-WordXml $DeepBody $path
        $Word.Document.DocumentElement.InnerText | Should -Match 'TOC \\o "1-7"'
        foreach ($level in 1..7) {
            foreach ($style in "Heading$level", "TOC$level") {
                $Word.Document.SelectNodes("//w:pStyle[@w:val='$style']", $Word.Ns).Count | Should -Be 1
            }
        }
        Get-FieldText @(Find-Paragraph 'Read')[0] | Should -Match '\|1\.1\.1\.1\.1\.1\.1\}'
    }

    It 'keeps deep references and removes duplicate numbers in an automatically numbered body' {
        $Word = ConvertTo-WordXml $DeepBody (New-NumberedTemplate)
        $Word.Document.SelectSingleNode("//w:p[w:pPr/w:pStyle[@w:val='Heading7']]", $Word.Ns).InnerText | Should -Be 'Details'
        Get-FieldText @(Find-Paragraph 'Read')[0] | Should -Match '\|1\.1\.1\.1\.1\.1\.1\}'
    }

    It 'preserves a typed number below the automatic numbering levels' {
        $Word = ConvertTo-WordXml $DeepBody (New-NumberedTemplate -Depth 3)
        $Word.Document.SelectSingleNode("//w:p[w:pPr/w:pStyle[@w:val='Heading7']]", $Word.Ns).InnerText | Should -Be '1.1.1.1.1.1.1 Details'
    }

    It 'preserves an explicit six-level TOC and rejects a depth beyond the mapped styles' {
        $template = Join-Path (Split-Path $Config) 'template.docx'
        $path = Join-Path $TestDrive 'explicit.json'
        $overrides = Join-Path $TestDrive 'explicit-overrides.json'
        '{"tocDepth":6}' | Set-Content $overrides
        & $Generator -Template $template -Overrides $overrides -Output $path
        $Word = ConvertTo-WordXml $DeepBody $path
        $Word.Document.DocumentElement.InnerText | Should -Match 'TOC \\o "1-6"'
        '{"tocDepth":5,"styles":{"tocEntries":["TOC1","TOC2","TOC3"]}}' | Set-Content $overrides
        { & $Generator -Template $template -Overrides $overrides -Output $path -Force } | Should -Throw '*tocDepth*'
    }

    It 'keeps the contents at three levels and honors legacy heading limits' {
        $template = Join-Path (Split-Path $Config) 'template.docx'
        $path = Join-Path $TestDrive 'short.json'
        $overrides = Join-Path $TestDrive 'overrides.json'
        '{"styles":{"tocEntries":["TOC1","TOC2","TOC3"]}}' | Set-Content $overrides
        & $Generator -Template $template -Overrides $overrides -Output $path
        $Word = ConvertTo-WordXml $DeepBody $path
        $Word.Document.DocumentElement.InnerText | Should -Match 'TOC \\o "1-3"'
        $Word.Document.SelectNodes("//w:pStyle[@w:val='TOC4']", $Word.Ns).Count | Should -Be 0
        $data = Get-Content -Raw $path | ConvertFrom-Json
        $data.styles.tocEntries.Count | Should -Be 3
        $data.styles.headings = $data.styles.headings[0..2]
        $data | ConvertTo-Json -Depth 6 | Set-Content $path
        $null = ConvertTo-WordXml "# One`n## Two`n### Three" $path
        $source = New-Document $DeepBody
        $output = Join-Path $TestDrive 'invalid.docx'
        { & $Converter -Markdown $source -TemplateConfig $path -NoReviewFile -Output $output } | Should -Throw '*line 10*supports only 3 heading levels*'
        Test-Path $output | Should -BeFalse
    }

    It 'resets child numbers and follows both appendix targets after reordering' {
        $routes = "# Appendix: Routes`n## R2`n### R3`n#### R4`n##### R5`n###### R6`n####### First`n####### Second`n###### Next`n####### Reset"
        $codes = "# Appendix: Codes`n## C2`n### C3`n#### C4`n##### C5`n###### C6`n####### Lookup"
        foreach ($letter in 'A','B') {
            $other = if ($letter -eq 'A') { 'B' } else { 'A' }
            $parts = if ($letter -eq 'A') { "$routes`n$codes" } else { "$codes`n$routes" }
            $Word = ConvertTo-WordXml "Read [@second], [@reset] and [@lookup].`n`n$parts"
            $fields = Get-FieldText @(Find-Paragraph 'Read')[0]
            $fields | Should -BeLike "*|$letter.1.1.1.1.1.2}*|$letter.1.1.1.1.2.1}*|$other.1.1.1.1.1.1}*"
            $Word.Document.SelectNodes("//w:pPr/w:numPr/w:ilvl[@w:val='6']", $Word.Ns).Count | Should -Be 4
        }
    }
}
