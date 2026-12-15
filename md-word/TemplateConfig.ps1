$optionalMetadataTags = [ordered]@{
    document_number = 'DocumentNumber'
    prepared_by = 'PreparedBy'
    approved_by = 'ApprovedBy'
}

# The seventh level is an md-word extension to Markdown.
$maxHeadingDepth = 7

function Assert-HeadingConfig($Config) {
    if ($Config.styles.headings -isnot [array] -or $Config.styles.headings.Count -notin (1..$maxHeadingDepth) -or
        $Config.styles.tocEntries -isnot [array] -or $Config.styles.tocEntries.Count -notin (1..$maxHeadingDepth) -or
        ($Config.tocDepth -isnot [int] -and $Config.tocDepth -isnot [long]) -or
        $Config.tocDepth -lt 1 -or $Config.tocDepth -gt $Config.styles.headings.Count -or
        $Config.tocDepth -gt $Config.styles.tocEntries.Count) {
        throw "Provide 1 to $maxHeadingDepth heading and TOC styles. Each level through tocDepth needs both styles."
    }
}
