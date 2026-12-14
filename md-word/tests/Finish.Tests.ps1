BeforeAll {
    . "$PSScriptRoot/../Finish-WordDocument.ps1"
    $converter = "$PSScriptRoot/../Convert-MarkdownToWord.ps1"
    $templates = "$PSScriptRoot/../../md-portal/templates"
    $config = "$templates/operations-report/template.json"
    $source = "$templates/operations-report/template.docx"
    $other = "$templates/technical-memo/template.docx"
}
Describe 'Finishing a saved document' {
    BeforeEach {
        $path = Join-Path $TestDrive 'saved copy.docx'
        Copy-Item $source $path -Force
        $original = (Get-FileHash $path).Hash
    }
    AfterEach {
        Get-ChildItem $TestDrive -Filter 'mdword-finish-*' | Should -BeNullOrEmpty
    }
    It 'returns structured manual instructions without changing the document' {
        $result = & $converter -Finish $path | ConvertFrom-Json
        $result.status | Should -Be manual
        $result.issues.Count | Should -Be 1
        (Get-FileHash $path).Hash | Should -Be $original
    }
    It 'keeps the converted output when Word is unavailable' {
        $output = Join-Path $TestDrive 'new.docx'
        & $converter -Markdown "$PSScriptRoot/../sample.md" -TemplateConfig $config -Output $output -Finish -WarningAction SilentlyContinue -WarningVariable messages
        Assert-WordDocument $output
        ($messages -join ' ') | Should -Match 'F9'
    }
    It 'rejects invalid files and incompatible options' {
        [IO.File]::WriteAllText($path, 'invalid')
        { & $converter -Document $path -Finish } | Should -Throw
        { & $converter -Document $path -Finish -Force } | Should -Throw
        { & $converter -Markdown 'unused' -TemplateConfig $config -Finish -Check } | Should -Throw '*separately*'
    }
    It 'publishes only a verified working copy' {
        $result = Invoke-WordFinish -Path $path -Worker {
            param($copy)
            [IO.File]::Copy($other, $copy, $true)
            @{ status = 'updated'; issues = @() }
        }
        $result.issues | Should -BeNullOrEmpty
        $result.status | Should -Be updated
        (Get-FileHash $path).Hash | Should -Be (Get-FileHash $other).Hash
    }
    It 'preserves the original on <case>' -ForEach @(
        @{ case = 'timeout'; action = { throw 'Timed out' }; expected = 'manual' }
        @{ case = 'broken reference'; action = { @{ status = 'review'; issues = @('Missing bookmark') } }; expected = 'review' }
        @{ case = 'bad output'; action = { [IO.File]::WriteAllText($args[0], 'broken'); @{ status = 'updated'; issues = @() } }; expected = 'manual' }
    ) {
        $result = Invoke-WordFinish -Path $path -Worker $action
        $result.status | Should -Be $expected
        $result.issues.Count | Should -Be 1
        (Get-FileHash $path).Hash | Should -Be $original
    }
    It 'preserves a concurrent edit' {
        $result = Invoke-WordFinish -Path $path -Worker {
            [IO.File]::Copy($other, $path, $true)
            @{ status = 'updated'; issues = @() }
        }
        $result.status | Should -Be manual
        (Get-FileHash $path).Hash | Should -Be (Get-FileHash $other).Hash
    }
}
