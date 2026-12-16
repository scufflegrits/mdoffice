# Run from md-word: Invoke-Pester ./tests

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    $script:Header = "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n`n# Steps`n`n"
    $script:WordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    # Converts the text and returns each body paragraph after the heading, with its style, numbering, indent and text.
    function script:ConvertTo-StepParagraph([string] $Text, [string] $ConfigPath = $Config) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $markdown = Join-Path $folder 'doc.md'
        $output = Join-Path $folder 'doc.docx'
        [IO.File]::WriteAllText($markdown, $Header + $Text, [Text.UTF8Encoding]::new($false))
        & $Converter -Markdown $markdown -TemplateConfig $ConfigPath -NoReviewFile -Output $output -InformationAction SilentlyContinue
        $zip = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            $read = { param($name) $reader = [IO.StreamReader]::new($zip.GetEntry($name).Open()); try { [xml] $reader.ReadToEnd() } finally { $reader.Dispose() } }
            $document = & $read 'word/document.xml'
            $numbering = & $read 'word/numbering.xml'
        } finally { $zip.Dispose() }
        $ns = [Xml.XmlNamespaceManager]::new($document.NameTable)
        $ns.AddNamespace('w', $WordNs)
        $paragraphs = @($document.SelectNodes('//w:body/w:p', $ns))
        $start = [array]::FindIndex($paragraphs, [Predicate[object]] { param($p) $p.InnerText -eq 'Steps' }) + 1
        $starts = @{}
        foreach ($num in $numbering.SelectNodes('//w:num', $ns)) {
            $override = $num.SelectSingleNode('w:lvlOverride/w:startOverride', $ns)
            if ($override) { $starts[$num.GetAttribute('numId', $WordNs)] = [int] $override.GetAttribute('val', $WordNs) }
        }
        foreach ($p in $paragraphs[$start..($paragraphs.Count - 1)]) {
            $numId = $p.SelectSingleNode('w:pPr/w:numPr/w:numId', $ns)
            $indent = $p.SelectSingleNode('w:pPr/w:ind', $ns)
            [pscustomobject] @{
                Style = $p.SelectSingleNode('w:pPr/w:pStyle', $ns).GetAttribute('val', $WordNs)
                List = if ($numId) { $numId.GetAttribute('val', $WordNs) } else { $null }
                Start = if ($numId) { $starts[$numId.GetAttribute('val', $WordNs)] } else { $null }
                Indent = if ($indent) { [int] $indent.GetAttribute('left', $WordNs) } else { 0 }
                Text = $p.InnerText
                Xml = $p.OuterXml
            }
        }
    }

    function script:Get-CheckProblem([string] $Text, [string] $ConfigPath = $Config) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Header + $Text, [Text.UTF8Encoding]::new($false))
        @((& pwsh -NoProfile -File $Converter -Markdown $markdown -TemplateConfig $ConfigPath -NoReviewFile -Check | ConvertFrom-Json).problems)
    }

    # A copy of the sample config without some styles, in a folder named after the template.
    function script:New-ConfigWithout([string[]] $Keys) {
        $folder = Join-Path $TestDrive 'sample-template'
        New-Item -ItemType Directory -Force $folder | Out-Null
        $data = Get-Content -Raw $Config | ConvertFrom-Json
        $data.template = (Resolve-Path (Join-Path (Split-Path $Config) $data.template)).ProviderPath
        foreach ($key in $Keys) { $data.styles.PSObject.Properties.Remove($key) }
        $path = Join-Path $folder "without-$($Keys -join '-').json"
        $data | ConvertTo-Json -Depth 5 | Set-Content $path
        $path
    }
}

Describe 'Steps' {
    It 'numbers every step in Word, whatever number was typed' {
        $steps = @(ConvertTo-StepParagraph "1. One`n1. Two`n5. Three`n")
        @($steps.Style) | Should -Be @('ListNumber', 'ListNumber', 'ListNumber')
        @($steps.List | Select-Object -Unique).Count | Should -Be 1
        $steps[0].Start | Should -Be 1
        @($steps.Text) | Should -Be @('One', 'Two', 'Three')
    }

    It 'restarts each procedure at 1' {
        $steps = @(ConvertTo-StepParagraph "1. One`n2. Two`n`nText between.`n`n1. Again`n2. And again`n")
        $steps[0].List | Should -Not -Be $steps[3].List
        $steps[3].Start | Should -Be 1
        $steps[2].Style | Should -Be 'BodyText'
    }

    It 'starts at the first number typed, as the VS Code preview does' {
        (ConvertTo-StepParagraph "4. Four`n5. Five`n")[0].Start | Should -Be 4
    }

    It 'keeps one list across blank lines, commands and notes' {
        $steps = @(ConvertTo-StepParagraph "1. One`n`n   > run it`n`n   Note: Careful.`n`n2. Two`n")
        @($steps.Style) | Should -Be @('ListNumber', 'MacroText', 'Note', 'ListNumber')
        $steps[3].List | Should -Be $steps[0].List
    }

    It 'restarts sub-steps under each step' {
        $steps = @(ConvertTo-StepParagraph "1. One`n   1. A`n   2. B`n2. Two`n   1. C`n")
        @($steps.Style) | Should -Be @('ListNumber', 'ListNumber2', 'ListNumber2', 'ListNumber', 'ListNumber2')
        $steps[1].List | Should -Be $steps[2].List
        $steps[4].List | Should -Not -Be $steps[1].List
        $steps[4].Start | Should -Be 1
        $steps[3].List | Should -Be $steps[0].List
    }

    It 'keeps text indented under a step with that step' {
        $steps = @(ConvertTo-StepParagraph "1. One`n`n   More about one`n   on two lines.`n`n2. Two`n")
        $steps[1].Style | Should -Be 'ListContinue'
        $steps[1].Text | Should -Be 'More about one on two lines.'
        $steps[2].List | Should -Be $steps[0].List
    }

    It 'joins a step that runs over several lines' {
        $steps = @(ConvertTo-StepParagraph "1. One that runs`n   over two lines.`n2. Two`n")
        $steps[0].Text | Should -Be 'One that runs over two lines.'
        $steps.Count | Should -Be 2
    }

    It 'ends the list at text that is not indented' {
        $steps = @(ConvertTo-StepParagraph "1. One`n`nNot part of the list.`n`n1. New list`n")
        $steps[1].Style | Should -Be 'BodyText'
        $steps[2].List | Should -Not -Be $steps[0].List
    }

    It 'accepts 1) as well as 1.' {
        @((ConvertTo-StepParagraph "1) One`n2) Two`n").Style) | Should -Be @('ListNumber', 'ListNumber')
    }

    It 'stops on <Case>' -ForEach @(
        @{ Case = 'steps nested too deeply'; Text = "1. A`n   1. B`n      1. C`n         1. D`n"; Line = 12; Expected = 'nested 3 levels deep' }
        @{ Case = 'a step with no text'; Text = "1.`n2. Two`n"; Line = 9; Expected = 'This list item has no text' }
        @{ Case = 'a bullet with no text'; Text = "-`n- Two`n"; Line = 9; Expected = 'This list item has no text' }
        @{ Case = 'bullets nested too deeply'; Text = "- A`n  - B`n    - C`n      - D`n"; Line = 12; Expected = 'Bullets can be nested 3 levels deep' }
    ) {
        $problems = Get-CheckProblem $Text
        $problems.Count | Should -Be 1
        $problems[0].line | Should -Be $Line
        $problems[0].message | Should -Match ([regex]::Escape($Expected))
    }
}

Describe 'Commands' {
    It 'keeps each command exactly as typed, on its own line' {
        $commands = @(ConvertTo-StepParagraph "> systemctl stop example`n> echo `"a  *b*`" | grep _x_ > <out>`n")
        @($commands.Style) | Should -Be @('MacroText', 'MacroText')
        $commands[1].Text | Should -Be 'echo "a  *b*" | grep _x_ > <out>'
        $commands[1].Xml | Should -Not -Match '<w:b|<w:i'
    }

    It 'lines up commands and notes inside a step with the step text' {
        $steps = @(ConvertTo-StepParagraph "> outside`n`n1. One`n`n   > inside`n`n   Warning: Inside.`n")
        $steps[0].Indent | Should -Be 0
        $steps[2].Indent | Should -Be 360
        $steps[3].Indent | Should -Be 720
    }

    It 'keeps a tab in a command as a tab' {
        (ConvertTo-StepParagraph "> a`tb`n")[0].Xml | Should -Match '<w:tab'
    }
}

Describe 'Notes' {
    It 'uses the template style for <Kind>' -ForEach @(
        @{ Kind = 'Note'; Style = 'Note' }
        @{ Kind = 'Caution'; Style = 'Caution' }
        @{ Kind = 'Warning'; Style = 'Warning' }
        @{ Kind = 'NOTE'; Style = 'Note' }
    ) {
        $note = @(ConvertTo-StepParagraph "$($Kind): Read this`nbefore you start.`n")
        $note.Count | Should -Be 1
        $note[0].Style | Should -Be $Style
        $note[0].Text | Should -Be "$($Kind): Read this before you start."
    }

    It 'treats Note without a colon and text as an ordinary paragraph' {
        (ConvertTo-StepParagraph "Notes are kept here.`n")[0].Style | Should -Be 'BodyText'
    }
}

Describe 'A template without a style' {
    It 'says once that the template has no style for warnings, and that it is not a mistake in the document' {
        $problems = Get-CheckProblem "Warning: One.`n`nWarning: Two.`n`nNote: Fine.`n" (New-ConfigWithout 'warning')
        $problems.Count | Should -Be 1
        $problems[0].line | Should -Be 9
        $problems[0].message | Should -Be "The template 'sample-template' has no style for warnings. This is not a mistake in the document. Ask the template owners to add one."
    }

    It 'reports a missing <Key> style' -ForEach @(
        @{ Key = 'steps'; Text = "1. One`n"; Expected = 'numbered steps' }
        @{ Key = 'command'; Text = "> run`n"; Expected = 'commands' }
        @{ Key = 'listText'; Text = "1. One`n`n   More.`n"; Expected = 'text inside lists' }
        @{ Key = 'code'; Text = "~~~`ncode`n~~~`n"; Expected = 'code blocks' }
        @{ Key = 'checklist'; Text = "- [ ] Done`n"; Expected = 'checklists' }
    ) {
        $problems = Get-CheckProblem $Text (New-ConfigWithout $Key)
        $problems.Count | Should -Be 1
        $problems[0].message | Should -Match "has no style for $Expected\."
    }
}

Describe 'Bullets' {
    It 'keeps each level of nesting' {
        $bullets = @(ConvertTo-StepParagraph "- One`n  - Two`n    - Three`n- Back`n")
        @($bullets.Style) | Should -Be @('ListBullet', 'ListBullet2', 'ListBullet3', 'ListBullet')
    }

    It 'joins a line indented under a bullet to it, and keeps a second paragraph with it' {
        $bullets = @(ConvertTo-StepParagraph "- One that`n  continues.`n`n  A second paragraph.`n- Two`n")
        @($bullets.Text) | Should -Be @('One that continues.', 'A second paragraph.', 'Two')
        @($bullets.Style) | Should -Be @('ListBullet', 'ListContinue', 'ListBullet')
    }

    It 'puts bullets inside a step without ending its list' {
        $items = @(ConvertTo-StepParagraph "1. One`n   - A`n   - B`n2. Two`n")
        @($items.Style) | Should -Be @('ListNumber', 'ListBullet2', 'ListBullet2', 'ListNumber')
        $items[3].List | Should -Be $items[0].List
    }

    It 'puts steps inside a bullet, starting at 1' {
        $items = @(ConvertTo-StepParagraph "- Bullet`n  1. A`n  2. B`n")
        @($items.Style) | Should -Be @('ListBullet', 'ListNumber2', 'ListNumber2')
        $items[1].Start | Should -Be 1
    }

    It 'reports nested bullets when the template names only one bullet style' {
        $folder = Join-Path $TestDrive 'one-bullet'
        New-Item -ItemType Directory -Force $folder | Out-Null
        $data = Get-Content -Raw $Config | ConvertFrom-Json
        $data.template = (Resolve-Path (Join-Path (Split-Path $Config) $data.template)).ProviderPath
        $data.styles.bullet = 'ListBullet'
        $path = Join-Path $folder 'template.json'
        $data | ConvertTo-Json -Depth 5 | Set-Content $path
        $problems = Get-CheckProblem "- One`n  - Two`n" $path
        $problems.Count | Should -Be 1
        $problems[0].message | Should -Match 'Bullets can be nested 1 level deep'
    }

    It 'does not mistake <Case> for a bullet' -ForEach @(
        @{ Case = 'bold at the start of a line'; Text = "**Bold** start.`n" }
        @{ Case = 'a minus sign with no space'; Text = "-5 degrees.`n" }
    ) {
        (ConvertTo-StepParagraph $Text)[0].Style | Should -Be 'BodyText'
    }
}

Describe 'Checklists' {
    It 'shows an empty or checked box, not a clickable control' {
        $items = @(ConvertTo-StepParagraph "- [ ] Backup done`n- [x] Service *stopped*`n- [X] Logs kept`n")
        @($items.Style | Select-Object -Unique) | Should -Be 'Checklist'
        @($items.Text) | Should -Be @("$([char] 0x2610)Backup done", "$([char] 0x2612)Service stopped", "$([char] 0x2612)Logs kept")
        $items[1].Xml | Should -Match '<w:i'
        $items[0].Xml | Should -Not -Match 'w14:checkbox|w:sdt'
    }

    It 'lines up a checklist inside a step with the step text' {
        $items = @(ConvertTo-StepParagraph "1. Check:`n   - [ ] First`n2. Next`n")
        $items[1].Indent | Should -Be 720
        $items[2].List | Should -Be $items[0].List
    }
}

Describe 'Code blocks' {
    It 'keeps every line of a <Fence> block exactly, as one paragraph' -ForEach @(
        @{ Fence = '```' }
        @{ Fence = '~~~' }
    ) {
        $code = @(ConvertTo-StepParagraph "$($Fence)ini`n[server]`n  port = 443`n`n<b>x</b> [^1] **y** 1. z`n---`n$Fence`n")
        $code.Count | Should -Be 1
        $code[0].Style | Should -Be 'CodeBlock'
        $code[0].Xml | Should -Match '(<w:br\s*/>.*){4}'
        $code[0].Text | Should -Be '[server]  port = 443<b>x</b> [^1] **y** 1. z---'
        $code[0].Xml | Should -Match '>  port = 443<'
        $code[0].Xml | Should -Not -Match '<w:b\s*/>'
    }

    It 'keeps a code block inside a step, and the step list going after it' {
        $items = @(ConvertTo-StepParagraph "1. One`n`n   ``````text`n   1. not a step`n     two spaces`n   ```````n`n2. Two`n")
        @($items.Style) | Should -Be @('ListNumber', 'CodeBlock', 'ListNumber')
        $items[1].Indent | Should -Be 360
        $items[1].Xml | Should -Match '>  two spaces<'
        $items[2].List | Should -Be $items[0].List
    }

    It 'reads four spaces at the start of a line as code' {
        $code = @(ConvertTo-StepParagraph "Before.`n`n    first`n      second`n`n    third`n`nAfter.`n")
        @($code.Style) | Should -Be @('BodyText', 'CodeBlock', 'BodyText')
        $code[1].Xml | Should -Match '>  second<'
    }

    It 'joins four spaces to the paragraph above, as the VS Code preview does' {
        @(ConvertTo-StepParagraph "Text`n    more text.`n").Text | Should -Be 'Text more text.'
    }

    It 'stops when a code block has no closing line' {
        $problems = Get-CheckProblem "Text.`n`n``````text`ncode`n"
        $problems.Count | Should -Be 1
        $problems[0].line | Should -Be 11
        $problems[0].message | Should -Match 'no closing ``` line'
    }
}
