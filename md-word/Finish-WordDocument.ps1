# Internal helper. The public CLI never accepts a worker or executable path.
function Assert-WordDocument([string] $Path) {
    if ([IO.Path]::GetExtension($Path) -ine '.docx' -or ![IO.File]::Exists($Path)) {
        throw 'Finish requires an existing .docx file.'
    }
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $part = $zip.GetEntry('word/document.xml')
        if (!$part -or !$zip.GetEntry('[Content_Types].xml')) { throw 'Missing Word document parts.' }
        $stream = $part.Open()
        try {
            $reader = [Xml.XmlReader]::Create($stream)
            try {
                [void] $reader.MoveToContent()
                if (!$reader.IsStartElement('document', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')) {
                    throw 'Invalid Word document root.'
                }
                while ($reader.Read()) { }
            } finally { $reader.Dispose() }
        } finally { $stream.Dispose() }
    } finally { $zip.Dispose() }
}

function Invoke-WordFinish([string] $Path, [scriptblock] $Worker) {
    Assert-WordDocument $Path
    $result = @{ status = 'manual'; issues = @() }
    # Enable a real worker only after the separate-instance trial passes.
    if (!$Worker) {
        $result.issues = @('Update the fields in Word before you print or send the document.')
        return $result
    }

    $copy = [IO.Path]::Combine([IO.Path]::GetDirectoryName($Path), "mdword-finish-$([guid]::NewGuid()).docx")
    try {
        $hash = (Get-FileHash -LiteralPath $Path -ErrorAction Stop).Hash
        [IO.File]::Copy($Path, $copy)
        $reply = & $Worker $copy
        if ($reply -isnot [hashtable]) { throw 'Expected a single Word worker result.' }
        if ($reply.status -cin 'manual','review' -and $reply.issues -is [array] -and $reply.issues.Count) {
            $result.status = $reply.status
            $result.issues = $reply.issues
        } elseif ($reply.status -ceq 'updated' -and $reply.issues -is [array] -and !$reply.issues.Count) {
            Assert-WordDocument $copy
            if ((Get-FileHash -LiteralPath $Path -ErrorAction Stop).Hash -ne $hash) {
                throw 'The original changed during finishing. The newer file was kept.'
            }
            [IO.File]::Replace($copy, $Path, [System.Management.Automation.Language.NullString]::Value)
            $result.status = 'updated'
        } else { throw 'The Word worker returned an invalid result.' }
    } catch {
        $result.issues = @($_.Exception.Message)
    } finally {
        try { [IO.File]::Delete($copy) }
        catch { $result.issues += "Could not remove the working copy: $copy" }
    }
    return $result
}
