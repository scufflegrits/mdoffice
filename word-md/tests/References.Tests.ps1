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
