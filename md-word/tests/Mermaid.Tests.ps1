# Run from md-word: Invoke-Pester ./tests
# Mermaid diagrams are planned, not built. Until they are, a diagram must stop the conversion instead of
# appearing in Word as its source code. See "Mermaid diagrams" in CLAUDE.md.

BeforeAll {
    $script:Converter = Join-Path $PSScriptRoot '../Convert-MarkdownToWord.ps1'
    $script:Config = Join-Path $PSScriptRoot '../../md-portal/templates/operations-report/template.json'
    # The text under test starts on line 9.
    $script:Header = "---`ntitle: A`nrelease: 1.0`nmarking: B`n---`n`n# Start`n`n"
    $script:Stop = 'Mermaid diagrams are not drawn yet*'

    function script:Get-Problem([string] $Text) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid())
        New-Item -ItemType Directory $folder | Out-Null
        $markdown = Join-Path $folder 'doc.md'
        [IO.File]::WriteAllText($markdown, $Header + $Text, [Text.UTF8Encoding]::new($false))
        $json = & $Converter -Markdown $markdown -TemplateConfig $Config -Check
        @(($json | ConvertFrom-Json).problems)
    }
}

Describe 'Mermaid blocks' {
    It 'stops on a <Name> block, at its opening line' -ForEach @(
        @{ Name = 'backtick'; Text = "``````mermaid`nflowchart TD`n  A --> B`n``````" }
        @{ Name = 'tilde'; Text = "~~~mermaid`nflowchart TD`n~~~" }
        @{ Name = 'longer fence'; Text = "````````mermaid`nflowchart TD`n````````" }
        @{ Name = 'spaced info string'; Text = "``````  mermaid  title`nflowchart TD`n``````" }
        @{ Name = 'capitalised'; Text = "``````Mermaid`nflowchart TD`n``````" }
    ) {
        $problems = Get-Problem $Text
        $problems.Count | Should -Be 1
        $problems[0].line | Should -Be 9
        $problems[0].message | Should -BeLike $Stop
    }

    It 'stops on a diagram inside a step' {
        $problems = Get-Problem "1. Step one.`n`n   ``````mermaid`n   flowchart TD`n   ``````"
        $problems.Count | Should -Be 1
        $problems[0].line | Should -Be 11
        $problems[0].message | Should -BeLike $Stop
    }

    It 'reports the caption and references to it only once, as the diagram' {
        $problems = Get-Problem "See [@request-flow].`n`n``````mermaid`nflowchart TD`n```````nFigure: Request flow"
        $problems.Count | Should -Be 1
        $problems[0].line | Should -Be 11
        $problems[0].message | Should -BeLike $Stop
    }

    It 'still reports a reference to a name nothing has' {
        $problems = Get-Problem "See [@other].`n`n``````mermaid`nflowchart TD`n```````nFigure: Request flow"
        $problems.Count | Should -Be 2
        $problems[0].message | Should -Be "No table, figure or heading is named 'other'."
    }

    It 'treats <Name> as code' -ForEach @(
        @{ Name = 'a Mermaid block inside a longer fence'; Text = "````````markdown`n``````mermaid`nflowchart TD`n```````n````````" }
        @{ Name = 'another language'; Text = "``````mermaidx`nflowchart TD`n``````" }
        @{ Name = 'an indented block'; Text = "Text.`n`n    ``````mermaid`n    flowchart TD`n    ``````" }
    ) {
        Get-Problem $Text | Should -BeNullOrEmpty
    }

    It 'leaves the word mermaid in text alone' {
        Get-Problem 'Mermaid draws diagrams from ``` ``mermaid`` ``` blocks.' | Should -BeNullOrEmpty
    }
}
