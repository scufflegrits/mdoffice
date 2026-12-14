# One private browser per batch. Only Invoke-MermaidRender is called by the converter.
function Find-DiagramBrowser([string] $BrowserPath) {
    $paths = [ordered]@{ '-BrowserPath' = $BrowserPath; MDWORD_BROWSER = $env:MDWORD_BROWSER }
    if ($IsWindows) {
        foreach ($hive in 'HKCU:', 'HKLM:') {
            $key = "$hive\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe"
            $paths[$key] = Get-ItemPropertyValue -LiteralPath $key -Name '(default)' -ErrorAction SilentlyContinue
        }
        $paths['ProgramFiles(x86)'] = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
        $paths['ProgramFiles'] = "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe"
    }
    $tried = foreach ($entry in $paths.GetEnumerator()) { "$($entry.Key)=$($entry.Value)" }
    foreach ($path in $paths.Values) {
        if ($path -and [IO.File]::Exists($path)) { return @{ Path = $path; Tried = $tried -join ', ' } }
    }
    throw "No browser found for Mermaid. Checked $($tried -join ', ')."
}

function Send-DiagramCommand($Session, $Method, $Parameters, $Token) {
    $Session.Id++
    $request = @{ id = $Session.Id; method = $Method; params = $Parameters } | ConvertTo-Json -Depth 12 -Compress
    $bytes = [Text.Encoding]::UTF8.GetBytes($request)
    $null = $Session.Socket.SendAsync([ArraySegment[byte]]::new($bytes), 'Text', $true, $Token).GetAwaiter().GetResult()
    while ($true) {
        $stream = [IO.MemoryStream]::new()
        try {
            do {
                $part = $Session.Socket.ReceiveAsync([ArraySegment[byte]]::new($Session.Buffer), $Token).GetAwaiter().GetResult()
                if ($part.MessageType -eq 'Close') { throw 'Browser disconnected.' }
                $stream.Write($Session.Buffer, 0, $part.Count)
            } until ($part.EndOfMessage)
            $reply = [Text.Encoding]::UTF8.GetString($stream.ToArray()) | ConvertFrom-Json -AsHashtable
        } finally { $stream.Dispose() }
        if ($reply['id'] -ne $Session.Id) { continue }
        if ($reply['error']) { throw "$Method failed. $($reply.error.message)" }
        if ($reply.result['exceptionDetails']) { throw "$Method failed. $($reply.result.exceptionDetails.text)" }
        return $reply.result
    }
}

function Invoke-MermaidRender($Items, [string] $BrowserPath) {
    if (!$Items.Count) { return }
    $browser = Find-DiagramBrowser $BrowserPath
    $profileFolder = Join-Path ([IO.Path]::GetTempPath()) "mdword-edge-$([guid]::NewGuid())"
    $session = @{ Socket = [Net.WebSockets.ClientWebSocket]::new(); Id = 0; Buffer = [byte[]]::new(1MB) }
    $session.Socket.Options.Proxy = $null
    $process = $null
    $step = 'starting the browser'
    $timer = [Threading.CancellationTokenSource]::new(30000)
    try {
        $null = [IO.Directory]::CreateDirectory($profileFolder)
        $psi = [Diagnostics.ProcessStartInfo]::new($browser.Path)
        foreach ($arg in '--headless=new','--remote-debugging-port=0',"--user-data-dir=$profileFolder",'--no-first-run',
            '--no-default-browser-check','--disable-extensions','--disable-sync','--disable-background-networking',
            '--disable-component-update','about:blank') { $psi.ArgumentList.Add($arg) }
        $psi.UseShellExecute = $false
        $psi.RedirectStandardError = $psi.RedirectStandardOutput = $true
        $process = [Diagnostics.Process]::Start($psi)
        $null = $process.StandardError.ReadToEndAsync()
        $null = $process.StandardOutput.ReadToEndAsync()
        $file = Join-Path $profileFolder DevToolsActivePort
        $watch = [Diagnostics.Stopwatch]::StartNew()
        do {
            if ($process.HasExited -or $watch.Elapsed.TotalSeconds -gt 20) {
                throw 'No DevTools port within 20 seconds. Check Edge headless and remote debugging policies.'
            }
            Start-Sleep -Milliseconds 50
            $lines = @(Get-Content -LiteralPath $file -ErrorAction SilentlyContinue)
        } until ($lines.Count -ge 2)
        $step = 'connecting to the browser'
        $port = [int]$lines[0]
        $targets = Invoke-RestMethod -NoProxy -TimeoutSec 5 "http://127.0.0.1:$port/json/list"
        $page = $targets | Where-Object { $_.type -eq 'page' -and $_.url -eq 'about:blank' } | Select-Object -First 1
        $uri = [Uri]::new("ws://127.0.0.1:$port/devtools/page/$($page.id)")
        $null = $session.Socket.ConnectAsync($uri, $timer.Token).GetAwaiter().GetResult()
        $step = 'loading Mermaid'
        $null = Send-DiagramCommand -Session $session -Method Network.enable -Parameters @{} -Token $timer.Token
        $null = Send-DiagramCommand -Session $session -Method Network.setBlockedURLs -Parameters @{ urls = @('http://*','https://*','file://*') } -Token $timer.Token
        foreach ($scriptFile in 'vendor/mermaid/mermaid.min.js','MermaidRender.js') {
            $expression = [IO.File]::ReadAllText((Join-Path $PSScriptRoot $scriptFile))
            $null = Send-DiagramCommand -Session $session -Method Runtime.evaluate -Parameters @{expression = $expression + "`n;0"} -Token $timer.Token
        }
        $context = Send-DiagramCommand -Session $session -Method Runtime.evaluate -Parameters @{ expression = 'window' } -Token $timer.Token
        $index = 0
        foreach ($item in $Items) {
            $index++
            $location = if ($item['SourceFile']) { "$($item.SourceFile), line $($item.SourceLine)" } else { "line $($item.Line)" }
            $step = "drawing diagram $index at $location"
            $timer.CancelAfter(30000)
            $reply = Send-DiagramCommand -Session $session -Method Runtime.callFunctionOn -Parameters @{
                functionDeclaration = 'function(source,id){return window.drawDiagram(source,id)}'
                objectId = $context.result.objectId
                arguments = @(@{ value = $item.Source }, @{ value = "mmd-$index" })
                awaitPromise = $true; returnByValue = $true
            } -Token $timer.Token
            $result = $reply.result.value
            if ($result['screenshot']) {
                $shot = Send-DiagramCommand -Session $session -Method Page.captureScreenshot -Parameters @{
                    format = 'png'; captureBeyondViewport = $true
                    clip = @{ x = 0; y = 0; width = $result.w; height = $result.h; scale = $result.scale }
                } -Token $timer.Token
                $result.png = $shot.data
            }
            if (!$result['error'] -and !$result['png']) { throw 'The browser returned no PNG.' }
            @{
                Png = $result['png']; CssWidth = $result['w']; CssHeight = $result['h']; Scale = $result['scale']
                AltText = $result['alt']; Error = $result['error']; ErrorLine = $item.Line + [int]$result['offset']
            }
        }
    } catch {
        $reason = if ($timer.IsCancellationRequested) { 'Timed out after 30 seconds.' } else { $_.Exception.Message }
        if ($IsWindows) {
            foreach ($hive in 'HKLM:', 'HKCU:') {
                $key = "$hive\SOFTWARE\Policies\Microsoft\Edge"
                foreach ($name in 'DeveloperToolsAvailability','RemoteDebuggingAllowed','HeadlessModeEnabled') {
                    $value = Get-ItemPropertyValue -LiteralPath $key -Name $name -ErrorAction SilentlyContinue
                    if ($null -ne $value) { $reason += " $key\$name=$value." }
                }
            }
        }
        throw "Mermaid failed while $step. $reason Checked $($browser.Tried)."
    } finally {
        $timer.Dispose()
        if ($session.Socket.State -eq 'Open') {
            $close = [Threading.CancellationTokenSource]::new(1500)
            try { $null = Send-DiagramCommand -Session $session -Method Browser.close -Parameters @{} -Token $close.Token }
            catch { Write-Verbose "Browser close command failed. $($_.Exception.Message)" } finally { $close.Dispose() }
        }
        $session.Socket.Dispose()
        if ($process) {
            if (!$process.WaitForExit(5000)) { $process.Kill($true) }
            $process.Dispose()
        }
        for ($attempt = 1; $attempt -le 30 -and [IO.Directory]::Exists($profileFolder); $attempt++) {
            try { Remove-Item -LiteralPath $profileFolder -Recurse -Force -ErrorAction Stop }
            catch { if ($attempt -eq 30) { throw }; Start-Sleep -Milliseconds 100 }
        }
    }
}
