# Read cached index results without refreshing them on reopen.
function Get-TrialIndexPages($Document) {
    foreach ($kind in 'TablesOfContents', 'TablesOfFigures') {
        $indexNumber = 0
        foreach ($index in $Document.$kind) {
            $indexNumber++
            $row = 0
            foreach ($line in ($index.Range.Text -split '\r')) {
                if ($line -match '\t([^\t]+)$') {
                    $row++
                    "$kind/$indexNumber/$row=$($Matches[1].Trim())"
                }
            }
        }
    }
}

function Test-TrialCanQuit($Word, $Blank) {
    # Word can discard the untouched startup document when opening a file.
    if ($Word.Documents.Count -eq 0) { return $true }
    if ($Word.Documents.Count -ne 1) { return $false }
    $remaining = $Word.Documents.Item(1)
    return ($remaining -eq $Blank -and $remaining.Saved -and !$remaining.Path -and !$remaining.Content.Text.Trim())
}
