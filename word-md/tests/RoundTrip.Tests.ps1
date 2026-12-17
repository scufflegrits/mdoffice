<#
Round trips between md-word and word-md: Markdown → DOCX A (md-word) → Markdown M1 (word-md) → md-word -Check
→ DOCX B (md-word) → Markdown M2 (word-md). A supported fixture must check cleanly, keep its frontmatter,
headings, captions and references from the source, give A and B the same structure, pictures and reference
destinations, and reach a fixed point (M1 and M2 identical). Bookmark names are compared by the paragraph they
mark, not by their IDs.

md-word runs in its own PowerShell process, so its exit codes do not end Pester. Every case needs md-word's
powershell-yaml module; mermaid.md also needs a browser. Cases whose dependencies are missing are skipped with
the reason. Run them alone with:  Invoke-Pester ./word-md/tests/RoundTrip.Tests.ps1
#>
BeforeDiscovery {
    $script:HasYaml = [bool](Get-Module -ListAvailable powershell-yaml)
    # md-word finds Edge on Windows. Elsewhere it needs MDWORD_BROWSER, so look for Brave or Chrome.
    $script:Browser = $env:MDWORD_BROWSER
    if (!$Browser -and !$IsWindows) {
        $Browser = @('/Applications/Brave Browser.app/Contents/MacOS/Brave Browser', '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
            '/usr/bin/google-chrome', '/usr/bin/chromium', '/usr/bin/brave-browser') | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    }
    $script:HasBrowser = $IsWindows -or [bool]$Browser
}

BeforeAll {
    . (Join-Path $PSScriptRoot 'TestDocx.ps1')
    $script:MdWord = Join-Path $script:RepoRoot 'md-word/Convert-MarkdownToWord.ps1'
    $script:TestDocs = Join-Path $script:RepoRoot 'testdocs'
    if (!$env:MDWORD_BROWSER -and !$IsWindows) {
        $found = @('/Applications/Brave Browser.app/Contents/MacOS/Brave Browser', '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
            '/usr/bin/google-chrome', '/usr/bin/chromium', '/usr/bin/brave-browser') | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
        if ($found) { $env:MDWORD_BROWSER = $found }
    }

    function Invoke-MdWord([string[]] $Arguments) {
        $output = & pwsh -NoProfile -File $script:MdWord @Arguments 2>&1
        @{ ExitCode = $LASTEXITCODE; Output = ($output | Out-String).Trim() }
    }

    # A bundled template's configuration. With -TocDepth other than 5, a copy with that depth and the template
    # beside it, in the test drive; the copy has no supplement.
    function Get-TemplateConfig([string] $Template, [int] $TocDepth = 5) {
        $base = Join-Path $script:RepoRoot "md-portal/templates/$Template"
        if ($TocDepth -eq 5) { return (Join-Path $base 'template.json') }
        $folder = Join-Path $TestDrive "$Template-toc$TocDepth"
        if (!(Test-Path -LiteralPath $folder)) {
            [void] [IO.Directory]::CreateDirectory($folder)
            Copy-Item (Join-Path $base 'template.docx') $folder
            $config = Get-Content (Join-Path $base 'template.json') -Raw | ConvertFrom-Json
            $config.tocDepth = $TocDepth
            $config | ConvertTo-Json -Depth 10 | Set-Content (Join-Path $folder 'template.json')
        }
        Join-Path $folder 'template.json'
    }

    # operations.md or appendices.md with its appendices in the opposite order, in the test drive with a copy of
    # the testdocs assets, so its picture paths still work and testdocs stays untouched.
    function Get-SwappedAppendices([string] $Example) {
        $folder = Join-Path $TestDrive "swapped-$([guid]::NewGuid().ToString('N').Substring(0, 8))"
        [void] [IO.Directory]::CreateDirectory($folder)
        Copy-Item (Join-Path $script:TestDocs 'assets') $folder -Recurse
        $body, $first, $second = (Get-Content (Join-Path $script:TestDocs "$Example.md") -Raw) -split '(?m)(?=^# Appendix:)'
        if (!$second) { throw "Test setup: $Example.md does not have two appendices." }
        $path = Join-Path $folder "$Example.md"
        [IO.File]::WriteAllText($path, "$body$($second.TrimEnd())`n`n$first")
        $path
    }

    # Runs the whole round trip. Stops with md-word's own message if it cannot make DOCX A.
    # A split document's main file followed by each part it lists, with the part's path, so two can be compared.
    function Get-SplitText([string] $Path) {
        $main = [IO.File]::ReadAllText($Path)
        $parts = [regex]::Matches($main, "(?m)^  - '(.+)'$") | ForEach-Object {
            $part = $_.Groups[1].Value.Replace("''", "'")
            "<<< $part >>>`n" + [IO.File]::ReadAllText((Join-Path (Split-Path $Path) $part))
        }
        (@($main) + @($parts)) -join "`n"
    }

    # Runs the whole round trip. With -Split, word-md writes the split form both times. Stops with md-word's own
    # message if it cannot make DOCX A.
    function Invoke-RoundTrip([string] $Source, [string] $Config, [switch] $Draft, [scriptblock] $EditA, [switch] $Split) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 12))
        $stem = [IO.Path]::GetFileNameWithoutExtension($Source)
        [void] [IO.Directory]::CreateDirectory("$folder/m1")
        [void] [IO.Directory]::CreateDirectory("$folder/m2")
        $trip = @{ Folder = $folder; A = "$folder/a.docx"; B = "$folder/b.docx"; Config = $Config }
        $arguments = @($Source, $Config, '-NoReviewFile', '-Output', $trip.A)
        if ($Draft) { $arguments += '-Draft' }
        $made = Invoke-MdWord $arguments
        if ($made.ExitCode -ne 0 -or !(Test-Path -LiteralPath $trip.A)) { throw "md-word could not make DOCX A from $Source (exit $($made.ExitCode)): $($made.Output)" }
        if ($EditA) { & $EditA $trip.A }
        $first = Invoke-TestConversion -Docx $trip.A -OutputPath "$folder/m1/$stem.md" -ExtractImages -Split:$Split
        $trip.Split = [bool] $Split
        $trip.M1 = if ($Split) { Get-SplitText $first.Path } else { $first.Markdown }
        $trip.M1Path = $first.Path
        $trip.Warnings = $first.Warnings
        $check = Invoke-MdWord @($first.Path, $Config, '-NoReviewFile', '-Check')
        $trip.CheckExit = $check.ExitCode
        $trip.Problems = @(($check.Output -split "`n" | Where-Object { $_.StartsWith('{') } | Select-Object -Last 1 | ConvertFrom-Json).problems)
        if ($check.ExitCode -ne 0) { return $trip }
        $again = Invoke-MdWord @($first.Path, $Config, '-NoReviewFile', '-Output', $trip.B)
        $trip.BExit = $again.ExitCode
        if ($again.ExitCode -ne 0) { $trip.BOutput = $again.Output; return $trip }
        $second = Invoke-TestConversion -Docx $trip.B -OutputPath "$folder/m2/$stem.md" -ExtractImages -Split:$Split
        $trip.M2 = if ($Split) { Get-SplitText $second.Path } else { $second.Markdown }
        $trip.Warnings2 = $second.Warnings
        $trip
    }

    # What a round trip must keep from DOCX A to DOCX B: headings and captions with their style, numbering and
    # text; every REF field with the text it shows and the paragraph its bookmark marks; picture bytes; and the
    # draft watermark.
    function Get-DocxSummary([string] $Path) {
        $zip = [IO.Compression.ZipFile]::OpenRead($Path)
        try {
            function Read-Xml([string] $Name) {
                $entry = $zip.GetEntry($Name)
                if (!$entry) { return $null }
                $reader = [IO.StreamReader]::new($entry.Open())
                try { [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
            }
            $document = Read-Xml 'word/document.xml'
            $ns = [Xml.XmlNamespaceManager]::new($document.NameTable)
            $ns.AddNamespace('w', $script:WordNs)
            $text = { param($p) (@($p.SelectNodes('.//w:t', $ns)) | ForEach-Object InnerText) -join '' }
            $key = {
                param($p)
                $style = $p.SelectSingleNode('w:pPr/w:pStyle/@w:val', $ns).Value
                $numbered = [bool]$p.SelectSingleNode('w:pPr/w:numPr/w:numId[@w:val!="0"]', $ns)
                "$style$(if ($numbered) { ' (numbered)' })|$(& $text $p)"
            }
            $outline = foreach ($p in $document.SelectNodes('/w:document/w:body//w:p[w:pPr/w:pStyle[starts-with(@w:val,"Heading") or contains(@w:val,"Caption")]]', $ns)) { & $key $p }
            $marked = @{}
            foreach ($bookmark in $document.SelectNodes('//w:bookmarkStart', $ns)) {
                $paragraph = $bookmark.SelectSingleNode('ancestor::w:p[1]', $ns)
                if ($paragraph) { $marked[$bookmark.GetAttribute('name', $script:WordNs)] = & $key $paragraph }
            }
            $references = foreach ($instruction in $document.SelectNodes('//w:instrText[contains(., "REF ") and not(contains(., "PAGEREF"))]', $ns)) {
                $bookmark = ($instruction.InnerText.Trim() -split '\s+')[1]
                $shown = ''
                $inResult = $false
                for ($run = $instruction.ParentNode.NextSibling; $run; $run = $run.NextSibling) {
                    $char = $run.SelectSingleNode('w:fldChar/@w:fldCharType', $ns)
                    if ($char.Value -eq 'separate') { $inResult = $true; continue }
                    if ($char.Value -eq 'end') { break }
                    if ($inResult) { $shown += & $text $run }
                }
                "$shown -> $($marked[$bookmark])"
            }
            $media = foreach ($entry in $zip.Entries | Where-Object FullName -like 'word/media/*') {
                $stream = $entry.Open()
                try { [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($stream)) } finally { $stream.Dispose() }
            }
            $draft = [bool]@($zip.Entries | Where-Object FullName -like 'word/header*.xml' | Where-Object {
                $reader = [IO.StreamReader]::new($_.Open())
                try { $reader.ReadToEnd() -match 'DraftWatermark' } finally { $reader.Dispose() }
            }).Count
            @{ Outline = @($outline); References = @($references); Media = @($media | Sort-Object); Draft = $draft }
        } finally { $zip.Dispose() }
    }

    # The lines md-word reads for structure: frontmatter fields in any order, without word-md's quotes, then
    # headings, captions and [@name] references in order. A split document's main file is joined with its parts,
    # and each appendix file's first heading reads as word-md writes it, "# Appendix: Title".
    function Get-Outline([string] $Path, [switch] $Recovered) {
        $lines = @(Get-Content -LiteralPath $Path)
        $end = if ($lines[0] -eq '---') { [Array]::IndexOf($lines, '---', 1) } else { -1 }
        $front = if ($end -gt 0) { $lines[1..($end - 1)] } else { @() }
        $body = if ($end + 1 -lt $lines.Count) { $lines[($end + 1)..($lines.Count - 1)] } else { @() }
        if (!$Recovered -and ($front -match '^(sections|appendices):')) {
            $parts = @{ sections = @(); appendices = @() }
            $list = $null
            foreach ($line in $front) {
                if ($line -match '^(sections|appendices):') { $list = $Matches[1]; continue }
                if ($list -and $line -match '^\s+-\s+(.+)$') { $parts[$list] += ($Matches[1].Trim() -replace "^'(.*)'$", '$1').Replace("''", "'") } else { $list = $null }
            }
            $front = $front | Where-Object { $_ -notmatch '^(sections|appendices):|^\s+-\s' }
            $folder = Split-Path $Path
            $body = foreach ($part in $parts.sections) { Get-Content (Join-Path $folder $part) }
            $body += foreach ($part in $parts.appendices) {
                $first = $true
                foreach ($line in Get-Content (Join-Path $folder $part)) {
                    if ($first -and $line -match '^# (?!Appendix)(.+)$') { $line = "# Appendix: $($Matches[1])"; $first = $false }
                    $line
                }
            }
        }
        $fields = $front | ForEach-Object { $_ -replace "^([a-z_]+): '(.*)'$", '$1: $2' -replace "''", "'" } | Sort-Object
        # Lines inside fenced code or between word-exclude markers are not structure, and a heading's optional
        # closing #s are not part of it.
        $fence = $null
        $excluded = $false
        $body = foreach ($line in $body) {
            if ($fence) { if ($line -match "^\s*$([regex]::Escape($fence))[``~]*\s*$") { $fence = $null }; continue }
            if ($line -match '^\s{0,3}(```+|~~~+)') { $fence = $Matches[1]; continue }
            if ($line -match '^\s*<!--\s*word-exclude-begin\s*-->\s*$') { $excluded = $true; continue }
            if ($line -match '^\s*<!--\s*word-exclude-end\s*-->\s*$') { $excluded = $false; continue }
            if (!$excluded) { $line }
        }
        # md-word captions a picture alone on its line from its alt text when no Figure: line follows, so that
        # caption counts as written. Captions inside a list item are indented.
        $body = @($body)
        $structure = for ($i = 0; $i -lt $body.Count; $i++) {
            $line = $body[$i]
            $next = if ($i + 1 -lt $body.Count) { $body[$i + 1] } else { '' }
            if ($line -match '^\s*!\[([^\]]+)\]\([^)]*\)\s*$' -and $next -notmatch '^\s*Figure: ') { "Figure: $($Matches[1])"; continue }
            if ($line -match '^\s*!\[([^\]]+)\]\[[^\]]*\]\s*$' -and $next -notmatch '^\s*Figure: ') { "Figure: $($Matches[1])"; continue }
            if ($line -match '^#{1,7} ') { $line -replace '^(#{1,7} .*?)\s+#+\s*$', '$1' }
            elseif ($line -match '^\s*((Table|Figure): .*)$') { $Matches[1] }
        }
        $references = [regex]::Matches(($body -join "`n"), '(?<!\\)\[@[^\]]+\]') | ForEach-Object { "reference $($_.Value)" }
        @($fields) + @($structure) + @($references)
    }

    # Checks a supported round trip against all the acceptance rules.
    function Assert-RoundTrip($Trip, [string] $Source) {
        $Trip.Problems | Should -BeNullOrEmpty -Because 'md-word -Check must accept the recovered Markdown'
        $Trip.CheckExit | Should -Be 0
        $Trip.BExit | Should -Be 0 -Because "md-word must convert the recovered Markdown again: $($Trip.BOutput)"
        $Trip.Warnings | Should -BeNullOrEmpty -Because 'a supported document converts back without warnings'
        Get-Outline $Trip.M1Path -Recovered:(!$Trip.Split) | Should -Be (Get-Outline $Source) -Because 'frontmatter, headings, captions and references must survive'
        $Trip.M1 | Should -Not -Match '\]\(#' -Because 'md-word rejects internal fragment links'
        $a = Get-DocxSummary $Trip.A
        $b = Get-DocxSummary $Trip.B
        $b.Outline | Should -Be $a.Outline -Because 'headings, appendix numbering and captions must match'
        $b.References | Should -Be $a.References -Because 'each reference must show the same text and lead to the same paragraph'
        $b.Media | Should -Be $a.Media -Because 'pictures must keep their bytes'
        $b.Draft | Should -Be $a.Draft
        $labels = @($b.Outline | Where-Object { $_ -match 'Caption\|((?:Table|Figure) [A-Z0-9-]+)' } | ForEach-Object { [regex]::Match($_, '\|((?:Table|Figure) [A-Z0-9-]+)').Groups[1].Value })
        $labels | Group-Object | Where-Object Count -gt 1 | Should -BeNullOrEmpty -Because 'caption labels must not repeat'
        $Trip.M2 | Should -BeExactly $Trip.M1 -Because 'converting the second DOCX back must give the same Markdown'
    }
}

Describe 'Round trip through md-word' -Tag RoundTrip -Skip:(!$HasYaml) {
    It '<Example>.md with <Template>' -ForEach @(
        foreach ($template in 'operations-report', 'procedure-guide', 'technical-memo') {
            @{ Example = 'minimal'; Template = $template }
            @{ Example = 'operations'; Template = $template }
        }
    ) {
        $source = Join-Path $TestDocs "$Example.md"
        $trip = Invoke-RoundTrip $source (Get-TemplateConfig $Template)
        Assert-RoundTrip $trip $source
    }

    It 'minimal.md keeps exactly its three required values' {
        $trip = Invoke-RoundTrip (Join-Path $TestDocs 'minimal.md') (Get-TemplateConfig 'operations-report')
        Get-TestFrontmatter $trip.M1 | Should -Be @("title: 'Shift handover'", "release: '1.0'", "marking: 'Example'")
    }

    It 'operations.md keeps its full cover, including release 1.0 and document number 000123' {
        $trip = Invoke-RoundTrip (Join-Path $TestDocs 'operations.md') (Get-TemplateConfig 'operations-report')
        Get-TestFrontmatter $trip.M1 | Should -Contain "release: '1.0'"
        Get-TestFrontmatter $trip.M1 | Should -Contain "document_number: '000123'"
        Get-TestFrontmatter $trip.M1 | Should -Contain "prepared_by: 'Morgan Lee'"
        Get-TestFrontmatter $trip.M1 | Should -Contain "approved_by: 'Robin Chen'"
    }

    It 'operations.md with its appendices swapped, at contents depth <Depth>' -ForEach @(@{ Depth = 5 }, @{ Depth = 7 }) {
        $source = Get-SwappedAppendices 'operations'
        $trip = Invoke-RoundTrip $source (Get-TemplateConfig 'operations-report' $Depth)
        Assert-RoundTrip $trip $source
        # Codes is now Appendix A, so its table is A-1 and a reference to it says so.
        (Get-DocxSummary $trip.B).References | Should -Contain 'Table A-1 -> TableCaption|Table A-1. Retry codes'
    }

    It 'operations.md at contents depth 7' {
        $source = Join-Path $TestDocs 'operations.md'
        Assert-RoundTrip (Invoke-RoundTrip $source (Get-TemplateConfig 'operations-report' 7)) $source
    }

    It 'headings.md keeps seven levels, typed numbers and their resets, at contents depth 7' {
        $source = Join-Path $TestDocs 'headings.md'
        $trip = Invoke-RoundTrip $source (Get-TemplateConfig 'operations-report' 7)
        Assert-RoundTrip $trip $source
        $trip.M1 | Should -Match '(?m)^####### '
    }

    It 'appendices.md keeps its labels and references, before and after reordering' {
        foreach ($source in (Join-Path $TestDocs 'appendices.md'), (Get-SwappedAppendices 'appendices')) {
            Assert-RoundTrip (Invoke-RoundTrip $source (Get-TemplateConfig 'operations-report')) $source
        }
    }

    It 'draft.md keeps draft status and only its preparer' {
        $source = Join-Path $TestDocs 'draft.md'
        $trip = Invoke-RoundTrip $source (Get-TemplateConfig 'operations-report')
        Assert-RoundTrip $trip $source
        Get-TestFrontmatter $trip.M1 | Should -Contain "status: 'draft'"
        $trip.M1 | Should -Match "(?m)^prepared_by: "
        $trip.M1 | Should -Not -Match "(?m)^(approved_by|document_number): "
        (Get-DocxSummary $trip.B).Draft | Should -BeTrue
    }

    It 'operations.md made with -Draft comes back as a draft' {
        $trip = Invoke-RoundTrip (Join-Path $TestDocs 'operations.md') (Get-TemplateConfig 'operations-report') -Draft
        Get-TestFrontmatter $trip.M1 | Should -Contain "status: 'draft'"
        $trip.Problems | Should -BeNullOrEmpty
        (Get-DocxSummary $trip.A).Draft | Should -BeTrue
        (Get-DocxSummary $trip.B).Draft | Should -BeTrue
        $trip.M2 | Should -BeExactly $trip.M1
    }

    It 'split-document/main.md comes back as one document with its parts, pictures and references in order' {
        $source = Join-Path $TestDocs 'split-document/main.md'
        $trip = Invoke-RoundTrip $source (Get-TemplateConfig 'operations-report')
        Assert-RoundTrip $trip $source
        $trip.M1 | Should -Not -Match '(?m)^(sections|appendices):'
        $trip.M1 | Should -Match '\]\(main_media/image-001\.png\)'
    }

    It '<Example> comes back split, one file per section, with <Template>' -ForEach @(
        @{ Example = 'split-document/main'; Template = 'operations-report' }
        @{ Example = 'operations'; Template = 'procedure-guide' }
        @{ Example = 'technical-report'; Template = 'technical-memo' }
        @{ Example = 'appendices'; Template = 'operations-report' }
    ) {
        $source = Join-Path $TestDocs "$Example.md"
        $trip = Invoke-RoundTrip $source (Get-TemplateConfig $Template) -Split
        Assert-RoundTrip $trip $source
        $trip.M1 | Should -Match '(?m)^sections:'
        $trip.M1 | Should -Match '(?m)^<<< .+_parts/01-'
    }

    It 'split-document/main.md comes back split into the same sections and appendices' {
        $trip = Invoke-RoundTrip (Join-Path $TestDocs 'split-document/main.md') (Get-TemplateConfig 'operations-report') -Split
        ($trip.M1 -split "`n" | Where-Object { $_ -match "^  - " }) | Should -Be @(
            "  - 'main_parts/01-intake.md'", "  - 'main_parts/02-recovery.md'", "  - 'main_parts/appendix-01-reasons.md'", "  - 'main_parts/appendix-02-contacts.md'")
        $trip.M1 | Should -Match '\]\(\.\./main_media/image-001\.png\)'
    }

    It 'technical-report.md keeps release 2.10, its exhibits and references' {
        $source = Join-Path $TestDocs 'technical-report.md'
        $trip = Invoke-RoundTrip $source (Get-TemplateConfig 'operations-report')
        Assert-RoundTrip $trip $source
        Get-TestFrontmatter $trip.M1 | Should -Contain "release: '2.10'"
        (Get-DocxSummary $trip.B).References | Should -Contain 'Table B-1 -> TableCaption|Table B-1. Exception decisions'
    }

    It 'mermaid.md keeps five diagrams as pictures, with captions and references' -Skip:(!$HasBrowser) {
        $source = Join-Path $TestDocs 'mermaid.md'
        $trip = Invoke-RoundTrip $source (Get-TemplateConfig 'operations-report')
        Assert-RoundTrip $trip $source
        @(Get-ChildItem (Join-Path $trip.Folder 'm1/mermaid_media') -Filter *.png).Count | Should -Be 5
        @([regex]::Matches($trip.M1, '(?m)^Figure: ')).Count | Should -Be 5
    }
}

Describe 'Round trip of formatting.md' -Tag RoundTrip -Skip:(!$HasYaml) {
    BeforeAll {
        $script:FormattingSource = Join-Path $TestDocs 'formatting.md'
        $script:Formatting = Invoke-RoundTrip $FormattingSource (Get-TemplateConfig 'operations-report')
    }

    It 'keeps headings, captions, links, emphasis, notes and picture bytes' {
        $outline = Get-Outline $Formatting.M1Path -Recovered | Where-Object { $_ -match '^#' }
        $outline | Should -Be (Get-Outline $FormattingSource | Where-Object { $_ -match '^#' })
        $Formatting.M1 | Should -Match '\[inline link\]\(<https://example\.com>\)'
        $Formatting.M1 | Should -Match 'Bold: \*\*stars\*\* and \*\*underscores\*\*'
        $Formatting.M1 | Should -Match '(?m)^Note: A note with \*\*bold\*\*'
        $Formatting.M1 | Should -Match '(?m)^   Table: Table inside a step$'
        $Formatting.M1 | Should -Match '(?m)^   Figure: Figure inside a step$'
        $a = Get-DocxSummary $Formatting.A
        @(Get-ChildItem (Join-Path $Formatting.Folder 'm1/formatting_media') -Filter *.png | ForEach-Object { [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([IO.File]::ReadAllBytes($_.FullName))) } | Sort-Object) |
            Should -Be @($a.Media | Sort-Object -Unique)
        $Formatting.Warnings | Should -BeNullOrEmpty
    }

    It 'passes md-word -Check' {
        $Formatting.Problems | Should -BeNullOrEmpty
        $Formatting.CheckExit | Should -Be 0
        $Formatting.BExit | Should -Be 0
    }

    It 'keeps code, commands, breaks, lists, checklists, table alignment and landscape pages' {
        $m1 = $Formatting.M1
        $m1 | Should -Match '(?m)^Plain `code`, code with stars `\*\*not bold\*\*`, and code with a backtick ``a ` b``\.$'
        $m1 | Should -Match '~~old text~~'
        $m1 | Should -Match '(?m)\\\n'
        $m1 | Should -Not -Match '<br'
        $m1 | Should -Match '(?m)^```\n<!-- word-exclude-begin -->\nTable: not a caption\n1\. not a step\n<!-- pagebreak -->\n```$'
        $m1 | Should -Match '(?m)^> echo ''second line'' \| sort > "my file\.txt"\n>\n> ls -l'
        $m1 | Should -Match '(?m)^4\. Fourth\n5\. Fifth$'
        $m1 | Should -Match '(?m)^   - Second bullet\n     1\. A numbered item inside a bullet$'
        $m1 | Should -Match '(?m)^   This paragraph belongs to step 2\.$'
        $m1 | Should -Match '(?m)^- \[ \] Empty\n- \[x\] Checked with a small x$'
        $m1 | Should -Match '(?m)^   \| --- \| ---: \|$'
        $m1 | Should -Match '(?m)^\| :--- \| :---: \| ---: \| --- \|$'
        $m1 | Should -Match '(?m)^<!-- landscape-begin -->\n\n\| Region \|'
        $m1 | Should -Match '(?m)^Table: Landscape table\n\n<!-- landscape-end -->$'
    }

    It 'round-trips exactly with <Template>' -ForEach @(
        @{ Template = 'operations-report' }, @{ Template = 'procedure-guide' }, @{ Template = 'technical-memo' }
    ) {
        $trip = if ($Template -eq 'operations-report') { $Formatting } else { Invoke-RoundTrip $FormattingSource (Get-TemplateConfig $Template) }
        Assert-RoundTrip $trip $FormattingSource
    }
}

Describe 'Round trips that need the author' -Tag RoundTrip -Skip:(!$HasYaml) {
    It 'keeps the text of a figure whose picture is missing, warns, and still passes the check' {
        $breakPicture = {
            param($Docx)
            $zip = [IO.Compression.ZipFile]::OpenRead($Docx)
            try {
                $reader = [IO.StreamReader]::new($zip.GetEntry('word/_rels/document.xml.rels').Open())
                try { $rels = $reader.ReadToEnd() } finally { $reader.Dispose() }
            } finally { $zip.Dispose() }
            $target = [regex]::Match($rels, 'Target="(media/[^"]+\.png)"').Groups[1].Value
            Update-TestDocxPart $Docx 'word/_rels/document.xml.rels' @{ "Target=""$target""" = 'Target="media/missing.png"' }
        }
        $trip = Invoke-RoundTrip (Join-Path $TestDocs 'operations.md') (Get-TemplateConfig 'operations-report') -EditA $breakPicture
        $warnings = $trip.Warnings -join "`n"
        $warnings | Should -Match "image '.+' was not extracted because its file is missing"
        $warnings | Should -Match "caption 'Figure A-1\. Review route' .* kept as ordinary text"
        $warnings | Should -Match "the cross-reference 'Figure A-1' points to figure caption 'Figure A-1\. Review route', which was kept as ordinary text"
        $trip.M1 | Should -Match 'see \[@routes\] and Figure A-1\.'
        $trip.M1 | Should -Match '(?m)^Figure A-1\. Review route$'
        $trip.Problems | Should -BeNullOrEmpty
        $trip.CheckExit | Should -Be 0
    }

    It 'reports a missing title from the Word cover, and md-word asks for it' {
        $clearTitle = {
            param($Docx)
            $zip = [IO.Compression.ZipFile]::Open($Docx, 'Update')
            try {
                $entry = $zip.GetEntry('word/document.xml')
                $reader = [IO.StreamReader]::new($entry.Open())
                try { $xml = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
                $ns = [Xml.XmlNamespaceManager]::new($xml.NameTable)
                $ns.AddNamespace('w', $script:WordNs)
                foreach ($t in $xml.SelectNodes('//w:sdt[w:sdtPr/w:tag/@w:val="DocTitle"]/w:sdtContent//w:t', $ns)) { $t.InnerText = '' }
                $entry.Delete()
                $writer = [IO.StreamWriter]::new($zip.CreateEntry('word/document.xml').Open(), [Text.UTF8Encoding]::new($false))
                try { $writer.Write($xml.OuterXml) } finally { $writer.Dispose() }
            } finally { $zip.Dispose() }
        }
        $trip = Invoke-RoundTrip (Join-Path $TestDocs 'minimal.md') (Get-TemplateConfig 'operations-report') -EditA $clearTitle
        $trip.Warnings | Should -Match "The Word cover's 'title' was not found\..*add 'title: \.\.\.'"
        $trip.CheckExit | Should -Be 2
        $trip.Problems.message | Should -Contain "The frontmatter has no 'title'. Add a line such as 'title: ...' between the --- lines."
    }

    It 'reports an appendix heading that skips a level, and md-word asks for its parent' {
        $skipLevel = {
            param($Docx)
            $zip = [IO.Compression.ZipFile]::Open($Docx, 'Update')
            try {
                $entry = $zip.GetEntry('word/document.xml')
                $reader = [IO.StreamReader]::new($entry.Open())
                try { $xml = [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
                $ns = [Xml.XmlNamespaceManager]::new($xml.NameTable)
                $ns.AddNamespace('w', $script:WordNs)
                # The first level 2 heading after an appendix becomes level 4.
                $appendix = $xml.SelectSingleNode('//w:p[w:pPr/w:pStyle/@w:val="Heading1"][w:pPr/w:numPr]', $ns)
                $heading = $appendix.SelectSingleNode('following::w:p[w:pPr/w:pStyle/@w:val="Heading2"][1]', $ns)
                $heading.SelectSingleNode('w:pPr/w:pStyle', $ns).SetAttribute('val', $script:WordNs, 'Heading4')
                $entry.Delete()
                $writer = [IO.StreamWriter]::new($zip.CreateEntry('word/document.xml').Open(), [Text.UTF8Encoding]::new($false))
                try { $writer.Write($xml.OuterXml) } finally { $writer.Dispose() }
            } finally { $zip.Dispose() }
        }
        $trip = Invoke-RoundTrip (Join-Path $TestDocs 'appendices.md') (Get-TemplateConfig 'operations-report') -EditA $skipLevel
        ($trip.Warnings -join "`n") | Should -Match "heading '.+' is level 4 but has no level 2 heading before it"
        $trip.CheckExit | Should -Be 2
        $trip.Problems.message | Should -Contain 'This appendix heading skips a level. Add its parent heading first.'
    }
}
