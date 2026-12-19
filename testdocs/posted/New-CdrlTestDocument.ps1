#requires -Version 7.0
<#
.SYNOPSIS
Makes cdrl-hand-typed.docx: a document typed into the CDRL template in desktop Word, as an engineer would.

.DESCRIPTION
Runs on Windows with Word, in the signed-in desktop session. Word started from SSH alone cannot open
documents. Opens a copy of the CDRL template as posted in Word, and:

- types the cover, header and footer values over the placeholders. COMPANY stays: in the real template it is
  the company's own name, which engineers leave alone;
- pastes a distribution statement over the highlighted guidance on the cover;
- replaces the guidance chapters with made-up ones, using the template's styles. These include bold,
  italic and a link, three bullet levels, steps, headings to level 6, captions with Word's STYLEREF and
  SEQ fields, cross-references made with Word's own command, two pictures, a table without a caption,
  a comment, a page break and a landscape section;
- keeps two highlighted guidance paragraphs: one typed in the body, and the template's own under "Other
  Referenced Documents", whose bold note is not highlighted;
- fills the supplementary tables and the revision record, and writes "Not Applicable" in place of one;
- writes appendix A, with captions copied from the template's style, and adds appendix B in its own
  section, with its own footer.

Everything is made up. testdocs/README.md lists what word-md should make of it. If Word is already open,
Word hands the script that copy: the script then opens and closes only its own document, and puts back the
settings it changed. Otherwise it quits only the Word it started.

.EXAMPLE
pwsh -NoProfile -Command "& .\New-CdrlTestDocument.ps1 -Template posted.docx -Pictures request-handoff.png,exception-route.png -Output cdrl-hand-typed.docx"

Use -Command, not -File: with -File the two pictures arrive as one string.
#>
param(
    [Parameter(Mandatory)] [string] $Template,
    [Parameter(Mandatory)] [string[]] $Pictures,
    [Parameter(Mandatory)] [string] $Output
)
$ErrorActionPreference = 'Stop'
$Template = (Resolve-Path -LiteralPath $Template).ProviderPath
$Pictures = @($Pictures | ForEach-Object { (Resolve-Path -LiteralPath $_).ProviderPath })
$Output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
if (Test-Path -LiteralPath $Output) { throw "Output exists: $Output" }
Copy-Item -LiteralPath $Template -Destination $Output

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
# Word hands a script the copy already running, if there is one. Then that copy is shared: it is not hidden
# or quit, and only this script's own document is closed.
$mine = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.Id -notin $before })
$shared = $mine.Count -eq 0
$userName = $word.UserName
$alerts = $word.DisplayAlerts
$userInitials = $word.UserInitials
$doc = $null
try {
    if (!$shared) { $word.Visible = $false }
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($Output, $false, $false, $false)
    $doc.TrackRevisions = $false
    $sel = $word.Selection

    # ------------------------------------------------------------------ Helpers
    function Set-Everywhere([string] $Find, [string] $Replace) {
        foreach ($story in $doc.StoryRanges) {
            $range = $story
            while ($range) {
                $finder = $range.Find
                $finder.ClearFormatting(); $finder.Replacement.ClearFormatting()
                [void] $finder.Execute($Find, $true, $false, $false, $false, $false, $true, 0, $false, $Replace, 2)
                $range = $range.NextStoryRange
            }
        }
    }
    function Find-Paragraph([string] $Text, [int] $From = 0) {
        foreach ($paragraph in $doc.Paragraphs) {
            if ($paragraph.Range.Start -lt $From) { continue }
            if ($paragraph.Range.Text.Trim() -eq $Text) { return $paragraph }
        }
        throw "Paragraph not found: $Text"
    }
    function Add-Paragraph([string] $Style, [string] $Text) {
        $sel.Style = $doc.Styles.Item($Style)
        $sel.TypeText($Text)
        $sel.TypeParagraph()
    }
    # A paragraph in runs: plain strings, or @{ Text; Bold; Italic; Link } for formatted ones.
    function Add-Rich([string] $Style, [object[]] $Parts) {
        $sel.Style = $doc.Styles.Item($Style)
        foreach ($part in $Parts) {
            if ($part -is [string]) { $sel.TypeText($part); continue }
            if ($part.Link) {
                [void] $doc.Hyperlinks.Add($sel.Range, $part.Link, '', '', $part.Text)
                continue
            }
            $sel.Font.Bold = [int][bool]$part.Bold
            $sel.Font.Italic = [int][bool]$part.Italic
            $sel.TypeText($part.Text)
            $sel.Font.Bold = 0; $sel.Font.Italic = 0
        }
        $sel.TypeParagraph()
    }
    function Add-Field([string] $Code) {
        $field = $sel.Fields.Add($sel.Range, -1, $Code, $false)
        $sel.SetRange($field.Result.End + 1, $field.Result.End + 1)
    }
    # A caption as the template writes one: the label, the chapter from STYLEREF, a non-breaking hyphen, the
    # number from SEQ, two spaces and the title. Prefix is typed before the chapter, as the template's appendix
    # captions type "A".
    function Add-Caption([string] $Label, [string] $Title, [string] $Prefix = '') {
        $sel.Style = $doc.Styles.Item("Caption - $Label")
        $sel.TypeText("$Label $Prefix")
        Add-Field 'STYLEREF 1 \s'
        $sel.TypeText([string][char]30)
        Add-Field "SEQ $Label \* ARABIC \s 1"
        $sel.TypeText("  $Title")
        $sel.TypeParagraph()
    }
    # A cross-reference to a caption, as Insert > Cross-reference > Only label and number makes it.
    function Add-CaptionReference([string] $Label, [string] $Title) {
        $items = @($doc.GetCrossReferenceItems($Label))
        $index = [array]::FindIndex([string[]]$items, [Predicate[string]] { param($i) $i.EndsWith($Title) })
        if ($index -lt 0) { throw "No $Label caption '$Title' to refer to." }
        $sel.InsertCrossReference($Label, 3, $index + 1, $true, $false, $false, ' ')
    }
    # A cross-reference to a numbered heading, as Insert > Cross-reference > Heading number makes it.
    function Add-HeadingReference([string] $Heading) {
        $items = @($doc.GetCrossReferenceItems(1))
        $index = [array]::FindIndex([string[]]$items, [Predicate[string]] { param($i) $i.Trim().EndsWith($Heading) })
        if ($index -lt 0) { throw "No heading '$Heading' to refer to." }
        $sel.InsertCrossReference(1, -4, $index + 1, $true, $false, $false, ' ')
    }
    function Add-Table([string[][]] $Rows, [string] $Header = 'Table Text 10 Bold Centered', [string] $Cell = 'Table Text 10') {
        $sel.TypeParagraph()
        [void] $sel.MoveUp(4, 1)
        $table = $doc.Tables.Add($sel.Range, $Rows.Count, $Rows[0].Count)
        $table.Borders.Enable = 1
        $table.Rows.Alignment = 1
        $table.Rows.Item(1).HeadingFormat = -1
        for ($r = 0; $r -lt $Rows.Count; $r++) {
            for ($c = 0; $c -lt $Rows[$r].Count; $c++) {
                $range = $table.Cell($r + 1, $c + 1).Range
                $range.Style = $doc.Styles.Item($(if ($r -eq 0) { $Header } else { $Cell }))
                $range.Text = $Rows[$r][$c]
            }
        }
        $table.AutoFitBehavior(1)
        $sel.SetRange($table.Range.End, $table.Range.End)
        $table
    }
    function Add-Picture([string] $Path) {
        $sel.Style = $doc.Styles.Item('Figure')
        [void] $sel.InlineShapes.AddPicture($Path, $false, $true)
        $sel.TypeParagraph()
    }
    # Empties a range of whole paragraphs and leaves the selection in one empty paragraph in its place.
    function Clear-Between([int] $Start, [int] $End) {
        $doc.Range($Start, $End).Delete() | Out-Null
        $doc.Range($Start, $Start).InsertParagraphBefore()
        $sel.SetRange($Start, $Start)
    }
    function Remove-EmptyParagraph { $sel.Paragraphs.Item(1).Range.Delete() | Out-Null }

    # ------------------------------------------------------------------ Cover, header and footer
    $word.UserName = 'Reviewer One'
    $word.UserInitials = 'RO'
    foreach ($pair in @(
        @('[TITLE]', 'Pump Station Upgrade'), @('A###-EXC-1XXXXX', 'A001-EXC-10042'), @('[Identifier]', 'A001-EXC-10042'),
        @('Rev ###', 'Rev 002'), @('MM/DD/YYYY', '12/18/2026'), @('CDRL A###', 'CDRL A001'),
        @('Marking Category(ies): ????', 'Marking Category(ies): General'),
        @('Distribution Statement: ????', 'Distribution Statement: D'),
        @('First Last, XXX-XXX-XXXX', 'Sam Example, 555-0100'), @('CAGE Code XXXXX', 'CAGE Code 0EX00'),
        @('YYYY', '2026'))) {
        Set-Everywhere $pair[0] $pair[1]
    }
    # The engineer pastes the distribution statement over the highlighted guidance.
    $guidance = $null
    foreach ($paragraph in $doc.Sections.Item(1).Range.Paragraphs) {
        if ($paragraph.Range.Text -like 'Refer to CDRL Form-1423*') { $guidance = $paragraph; break }
    }
    if (!$guidance) { throw 'The distribution guidance on the cover was not found.' }
    $statement = $guidance.Range
    $statement.MoveEnd(1, -1) | Out-Null
    $statement.Text = 'Distribution authorized to the Example Agency and its contractors only. Other requests go to the program office.'
    $statement.HighlightColorIndex = 0

    # ------------------------------------------------------------------ Body chapters
    $body = $doc.Sections.Item(3).Range
    $introduction = Find-Paragraph 'Introduction' $body.Start
    $supplementary = Find-Paragraph 'Supplementary Information' $body.Start
    Clear-Between $introduction.Range.Start $supplementary.Range.Start

    Add-Paragraph 'heading 1' 'Introduction'
    Add-Rich 'Body Text' @('This plan describes the ', @{ Text = 'pump station upgrade'; Bold = $true }, ' at the ', @{ Text = 'north site'; Italic = $true }, ', following the ', @{ Text = 'vendor guide'; Link = 'https://example.com/pumps' }, '.')
    Add-Paragraph 'heading 2' 'Purpose'
    Add-Paragraph 'Body Text' 'The upgrade replaces two pumps and their controls.'
    Add-Paragraph 'heading 2' 'Applicability'
    Add-Paragraph 'Body Text' 'The plan applies to:'
    Add-Paragraph 'Bullet 1 Dot' 'The north pump house'
    Add-Paragraph 'Bullet 2 Dash' 'Pumps P-101 and P-102'
    Add-Paragraph 'Bullet 3 Clear Dot' 'Their control panels'
    Add-Paragraph 'Bullet 1 Dot' 'The south valve pit'

    Add-Paragraph 'heading 1' 'Pump Station Design'
    Add-Paragraph 'Body Text' 'Follow the order the contract asks for. Otherwise use the layout of this template.'
    $sel.Paragraphs.Item(1).Previous(1).Range.HighlightColorIndex = 7
    Add-Caption 'Table' 'Pump ratings'
    [void] (Add-Table @(@('Pump', 'Flow', 'Rating'), @('P-101', '120 L/s', '40 kW'), @('P-102', '95 L/s', '32 kW')))
    Add-Picture $Pictures[0]
    Add-Caption 'Figure' 'Request handoff'
    $sel.Style = $doc.Styles.Item('Body Text')
    $sel.TypeText('The ratings are in ')
    Add-CaptionReference 'Table' 'Pump ratings'
    $sel.TypeText(', and the handoff is in ')
    Add-CaptionReference 'Figure' 'Request handoff'
    $sel.TypeText('.')
    $commented = $sel.Paragraphs.Item(1).Range
    $sel.TypeParagraph()
    [void] $doc.Comments.Add($commented, 'Confirm the ratings with the vendor.')
    Add-Paragraph 'heading 2' 'Installation'
    Add-Paragraph 'Bullet 1 Number' 'Isolate the pump.'
    Add-Paragraph 'Bullet 1 Number' 'Remove the old motor.'
    Add-Paragraph 'Bullet 1 Number' 'Fit the new motor and test it.'
    Add-Paragraph 'heading 3' 'Motor mounting'
    Add-Paragraph 'heading 4' 'Bolts'
    Add-Paragraph 'heading 5' 'Torque'
    Add-Paragraph 'heading 6' 'Torque sequence'
    Add-Paragraph 'Body Text' 'Tighten the bolts in a cross pattern.'
    Add-Paragraph 'Body Text' 'The spare parts are below. This table has no caption, so md-word asks for one.'
    [void] (Add-Table @(@('Part', 'Quantity'), @('Seal kit', '2')))
    $sel.InsertBreak(7)

    Add-Paragraph 'heading 1' 'Operation'
    $sel.Style = $doc.Styles.Item('Body Text')
    $sel.TypeText('Start the pumps only after the checks in ')
    Add-HeadingReference 'Installation'
    $sel.TypeText(' are complete.')
    $sel.TypeParagraph()
    Add-Caption 'Table' 'Start-up checks'
    [void] (Add-Table @(@('Check', 'Result'), @('Valves open', 'Yes'), @('Power on', 'Yes')))
    # A landscape page for a wide table, with page numbers running on.
    $sel.InsertBreak(2)
    $landscape = $sel.Sections.Item(1)
    $landscape.PageSetup.Orientation = 1
    $landscape.Footers.Item(1).PageNumbers.RestartNumberingAtSection = $false
    Add-Caption 'Table' 'Daily readings'
    [void] (Add-Table @(@('Day', 'P-101 flow', 'P-101 pressure', 'P-102 flow', 'P-102 pressure', 'Notes'), @('Monday', '118 L/s', '4.1 bar', '94 L/s', '3.9 bar', 'Normal'), @('Tuesday', '121 L/s', '4.2 bar', '96 L/s', '4.0 bar', 'Normal')))
    $sel.InsertBreak(2)
    $portrait = $sel.Sections.Item(1)
    $portrait.PageSetup.Orientation = 0
    $portrait.Footers.Item(1).PageNumbers.RestartNumberingAtSection = $false
    Add-Picture $Pictures[1]
    Add-Caption 'Figure' 'Exception route'
    Remove-EmptyParagraph

    # ------------------------------------------------------------------ Supplementary information
    $supplementary = Find-Paragraph 'Supplementary Information' $doc.Sections.Item(3).Range.Start
    # The guidance is highlighted except for a bold note at its end, so it is found by its words. The engineer
    # deletes it under the first two headings and forgets it under "Other Referenced Documents".
    $removeGuidance = @(foreach ($paragraph in $doc.Range($supplementary.Range.Start, $doc.Content.End).Paragraphs) {
        if ($paragraph.Range.Text.Trim() -like 'Delete table and add*') { $paragraph.Range }
    })
    if ($removeGuidance.Count -lt 3) { throw "Expected the guidance under three reference headings, found $($removeGuidance.Count)." }
    $removeGuidance[1].Delete() | Out-Null
    $removeGuidance[0].Delete() | Out-Null
    function Set-Rows($Table, [string[][]] $Rows) {
        while ($Table.Rows.Count -lt $Rows.Count + 1) { [void] $Table.Rows.Add() }
        for ($r = 0; $r -lt $Rows.Count; $r++) { for ($c = 0; $c -lt $Rows[$r].Count; $c++) { $Table.Cell($r + 2, $c + 1).Range.Text = $Rows[$r][$c] } }
    }
    function Get-TableAfter([string] $Heading) {
        $paragraph = Find-Paragraph $Heading $supplementary.Range.Start
        $doc.Range($paragraph.Range.End, $doc.Content.End).Tables.Item(1)
    }
    Set-Rows (Get-TableAfter 'COMPANY Referenced Documents') @(@('2', 'EX-2001', 'Pump Maintenance Standard'), @('3', 'EX-2002', 'Control Panel Wiring'))
    Set-Rows (Get-TableAfter 'Government Referenced Documents') @(, @('2', 'EX-STD-10', 'Example Safety Standard'))
    $other = Get-TableAfter 'Other Referenced Documents'
    $after = $other.Range.Start
    $other.Delete()
    $doc.Range($after, $after).InsertBefore('Not Applicable.')
    Set-Rows (Get-TableAfter 'Definitions') @(@('Duty pump', 'The pump that runs first'), @('Standby pump', 'The pump that starts when the duty pump fails'))
    Set-Rows (Get-TableAfter 'Abbreviations and Acronyms') @(@('kW', 'Kilowatt'), @('L/s', 'Litres per second'), @('PLC', 'Programmable logic controller'))
    $record = Get-TableAfter 'Revision Record'
    Set-Rows $record @(@('000', '03/02/2026', 'N/A', 'Initial release'), @('001', '06/15/2026', 'CCB-07', 'Added the start-up checks'), @('002', '12/18/2026', 'CCB-12', 'Added the landscape readings and appendix B'))

    # ------------------------------------------------------------------ Appendices
    $title = Find-Paragraph "Appendix A $([char]0x2013) First Appendix"
    $titleRange = $title.Range
    $titleRange.MoveEnd(1, -1) | Out-Null
    $titleRange.Text = "Appendix A $([char]0x2013) Port List"
    $appendix = $doc.Sections.Item($doc.Sections.Count)
    $start = (Find-Paragraph "Appendix A $([char]0x2013) Port List").Range.End
    Clear-Between $start ($appendix.Range.End - 1)
    Add-Paragraph 'Heading 1 Appendix A' 'Ports'
    Add-Paragraph 'Body Text' 'The station uses these ports.'
    Add-Caption 'Table' 'Ports in use' 'A'
    [void] (Add-Table @(@('Port', 'Use'), @('443', 'Web'), @('502', 'Modbus')))
    Add-Paragraph 'Heading 2 Appendix A' 'Firewall'
    Add-Paragraph 'Heading 3 Appendix A' 'Rule order'
    Add-Paragraph 'Body Text' 'Allow before deny.'
    Add-Paragraph 'Heading 1 Appendix A' 'Monitoring'
    Add-Picture $Pictures[0]
    Add-Caption 'Figure' 'Monitoring route' 'A'
    # Appendix B in its own section, numbered from B1, with its own footer.
    $sel.InsertBreak(2)
    $sectionB = $sel.Sections.Item(1)
    $footer = $sectionB.Footers.Item(1)
    $footer.LinkToPrevious = $false
    $footer.PageNumbers.RestartNumberingAtSection = $true
    $footer.PageNumbers.StartingNumber = 1
    $find = $footer.Range.Find
    [void] $find.Execute('Page A', $true, $false, $false, $false, $false, $true, 0, $false, 'Page B', 2)
    Add-Paragraph 'Appendix Title Center' "Appendix B $([char]0x2013) Error Codes"
    Add-Paragraph 'Heading 1 Appendix B' 'Codes'
    Add-Caption 'Table' 'Error codes' 'B'
    [void] (Add-Table @(@('Code', 'Meaning'), @('E01', 'Low flow'), @('E02', 'High pressure')))
    Add-Paragraph 'Heading 2 Appendix B' 'Clearing codes'
    Add-Paragraph 'Body Text' 'Clear a code from the panel after fixing its cause.'
    Remove-EmptyParagraph

    $doc.Fields.Update() | Out-Null
    foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
    foreach ($list in $doc.TablesOfFigures) { $list.Update() }
    $doc.Save()
    Write-Output "Created $Output"
} finally {
    $word.UserName = $userName
    $word.UserInitials = $userInitials
    $word.DisplayAlerts = $alerts
    if ($doc) { $doc.Close(0) }
    if (!$shared) { $word.Quit(0) }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    foreach ($process in $mine) { if (!$process.HasExited -and !$process.WaitForExit(10000)) { Stop-Process -Id $process.Id -Force } }
}
