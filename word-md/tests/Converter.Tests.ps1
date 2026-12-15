BeforeAll {
    . (Join-Path $PSScriptRoot 'TestDocx.ps1')
}

Describe 'Output contract' {
    BeforeEach {
        $source = New-TestDocx -Path (Join-Path $TestDrive "in $([guid]::NewGuid())/report [1].docx") -Body (Get-TestParagraph 'Hello' 'BodyText')
        $hash = (Get-FileHash -LiteralPath $source).Hash
    }

    It 'writes a sibling .md file and returns only its FileInfo' {
        $result = Invoke-TestConversion -Docx $source
        $result.Output.Count | Should -Be 1
        $result.Output[0] | Should -BeOfType ([IO.FileInfo])
        $result.Output[0].FullName | Should -Be ([IO.Path]::ChangeExtension($source.FullName, '.md'))
        Get-TestBody $result.Markdown | Should -Be 'Hello'
        (Get-FileHash -LiteralPath $source).Hash | Should -Be $hash
    }

    It 'refuses to replace an existing file without -Force' {
        $target = Join-Path $source.DirectoryName 'out.md'
        Set-Content -LiteralPath $target -Value 'keep'
        { & $Converter -InputPath $source -OutputPath $target -WarningAction SilentlyContinue } | Should -Throw '*Use -Force*'
        Get-Content -LiteralPath $target | Should -Be 'keep'
        $result = Invoke-TestConversion -Docx $source -OutputPath $target -Force
        Get-TestBody $result.Markdown | Should -Be 'Hello'
    }

    It 'writes nothing with -WhatIf' {
        $target = Join-Path $TestDrive "whatif-$([guid]::NewGuid())/out.md"
        $output = & $Converter -InputPath $source -OutputPath $target -ExtractImages -WhatIf -WarningAction SilentlyContinue
        $output | Should -BeNullOrEmpty
        Test-Path -LiteralPath ([IO.Path]::GetDirectoryName($target)) | Should -BeFalse
        (Get-FileHash -LiteralPath $source).Hash | Should -Be $hash
    }
}
