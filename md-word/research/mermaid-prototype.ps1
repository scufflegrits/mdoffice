# Tries the Mermaid plan's Edge approach on Windows. Run from this folder in PowerShell 7.
param([string] $Browser)
$ErrorActionPreference = 'Stop'
function Start-Cdp($exe) {
  $prof = Join-Path ([IO.Path]::GetTempPath()) ("mdw-" + [guid]::NewGuid())
  $null = New-Item -ItemType Directory $prof
  $psi = [Diagnostics.ProcessStartInfo]::new($exe)
  foreach ($a in '--headless=new','--remote-debugging-port=0',"--user-data-dir=$prof",'--no-first-run','--no-default-browser-check','--disable-extensions','--disable-sync','--disable-background-networking','--disable-component-update','about:blank') { $psi.ArgumentList.Add($a) }
  $psi.UseShellExecute = $false; $psi.RedirectStandardError = $true; $psi.RedirectStandardOutput = $true
  $p = [Diagnostics.Process]::Start($psi); $null = $p.StandardError.ReadToEndAsync(); $null = $p.StandardOutput.ReadToEndAsync()
  $pf = Join-Path $prof 'DevToolsActivePort'; $dl = (Get-Date).AddSeconds(15)
  while (-not ((Test-Path $pf) -and (Get-Content $pf -ErrorAction SilentlyContinue).Count -ge 2)) { if ($p.HasExited -or (Get-Date) -gt $dl) { throw 'no port' }; Start-Sleep -Milliseconds 50 }
  $port = (Get-Content $pf)[0]
  $t = (Invoke-RestMethod -NoProxy "http://127.0.0.1:$port/json/list") | ? type -eq page | select -First 1
  $ws = [Net.WebSockets.ClientWebSocket]::new()
  $ws.Options.Proxy = $null
  $cts = [Threading.CancellationTokenSource]::new([TimeSpan]::FromSeconds(60))
  $null = $ws.ConnectAsync([Uri]::new($t.webSocketDebuggerUrl), $cts.Token).GetAwaiter().GetResult()
  [pscustomobject]@{ p=$p; prof=$prof; ws=$ws; cts=$cts; id=0 }
}
function Send-Cdp($s, $method, $params) {
  $s.id++
  $bytes = [Text.Encoding]::UTF8.GetBytes((@{ id=$s.id; method=$method; params=$params } | ConvertTo-Json -Depth 10 -Compress))
  $null = $s.ws.SendAsync([ArraySegment[byte]]::new($bytes), 'Text', $true, $s.cts.Token).GetAwaiter().GetResult()
  $buf = [byte[]]::new(1MB)
  while ($true) {
    $ms = [IO.MemoryStream]::new()
    do { $r = $s.ws.ReceiveAsync([ArraySegment[byte]]::new($buf), $s.cts.Token).GetAwaiter().GetResult(); $ms.Write($buf,0,$r.Count) } until ($r.EndOfMessage)
    $o = [Text.Encoding]::UTF8.GetString($ms.ToArray()) | ConvertFrom-Json -Depth 20
    if ($o.id -eq $s.id) { if ($o.error) { throw "CDP $method : $($o.error.message)" }; return @{ obj=$o; len=$ms.Length } }
  }
}
function Stop-Cdp($s) {
  try { $null = Send-Cdp $s 'Browser.close' @{} } catch {}
  if (-not $s.p.WaitForExit(5000)) { $s.p.Kill($true) }
  for ($i=0;$i -lt 30;$i++){ try { Remove-Item $s.prof -Recurse -Force; break } catch { Start-Sleep -Milliseconds 100 } }
}

$diagrams = @'
[{"id": "mmd-1", "src": "---\n# Explicit class colors at the bottom supplement the theme; changing only\n# the theme will not recolor those classes. Light default: export on white.\n# Dark canvas only on request: MMD-STY-03.\nconfig:\n  # The only built-in theme meant to be customized.\n  theme: base\n  # Stabilize the selector/shape contract; Mermaid 12 defaults to neo.\n  look: classic\n  # ELK is the default; also check a dagre copy, which Mermaid 11 hosts\n  # without ELK draw instead. No curve is set: ELK ignores it.\n  layout: elk\n  # Hex colors are quoted: an unquoted # starts a YAML comment.\n  # Set every variable the diagram relies on: hosts such as VS Code pass their\n  # own theme colors, and front matter overrides only the keys it names.\n  themeVariables:\n    darkMode: false\n    background: \"#ffffff\"\n    primaryColor: \"#eff6ff\"\n    primaryTextColor: \"#0f172a\"\n    primaryBorderColor: \"#2563eb\"\n    secondaryColor: \"#f1f5f9\"\n    tertiaryColor: \"#f8fafc\"\n    mainBkg: \"#eff6ff\"\n    nodeBorder: \"#2563eb\"\n    textColor: \"#0f172a\"\n    titleColor: \"#0f172a\"\n    lineColor: \"#64748b\"\n    edgeLabelBackground: \"#ffffff\"\n    clusterBkg: \"#f8fafc\"\n    clusterBorder: \"#64748b\"\n    noteBkgColor: \"#fefce8\"\n    noteTextColor: \"#0f172a\"\n    noteBorderColor: \"#a16207\"\n  flowchart:\n    nodeSpacing: 35\n    rankSpacing: 55\n---\n%% Two sites joined by a carrier network, with a management path and a\n%% planned backup server. Replace with verified topology before use.\nflowchart TB\n  %% 0. White card behind everything, so the diagram reads on a dark page.\n  %% Presentational only: it carries no ownership or network meaning.\n  subgraph SG_CARD[\" \"]\n    %% Repeat the flowchart's direction: dagre turns a wrapper without one.\n    direction TB\n\n    %% 1. Ownership: declare each full node label once inside its site.\n    %% Change quoted labels freely; keep IDs stable for edges and class assignments.\n    %% SG_ identifies a boundary, not another device or a security guarantee.\n    subgraph SG_SITE_A[\"Site A - application services\"]\n      SITE_A_ADMIN_01[\"Admin workstation\"]\n      SITE_A_SW_01[\"Access switch\"]\n      SITE_A_FW_01[\"Edge firewall / router\"]\n      SITE_A_APP_01[\"Application server\"]\n      SITE_A_DB_01[(\"Application database\")]\n    end\n\n    %% The carrier is outside both sites; its internal topology is out of scope.\n    WAN_CARRIER[\"Carrier network\"]\n\n    subgraph SG_SITE_B[\"Site B - backup services\"]\n      SITE_B_FW_01[\"Edge firewall / router\"]\n      SITE_B_SW_01[\"Access switch\"]\n      SITE_B_BACKUP_01[\"Backup server - PLANNED\"]\n    end\n\n    %% Legend swatches reuse the device role classes below. No invisible chain:\n    %% under dagre a chain stretched the legend across every rank; without one\n    %% the swatches packed compactly under both engines.\n    subgraph SG_LEGEND[\"Node roles\"]\n      direction TB\n      LEGEND_NETWORK[\"Network\"]\n      LEGEND_SERVER[\"Server\"]\n      LEGEND_STORAGE[(\"Storage\")]\n      LEGEND_OPERATOR[\"Operator\"]\n      LEGEND_EXTERNAL[\"External\"]\n    end\n\n    %% 2. Data path: solid double arrows mean bidirectional connectivity.\n    %% Labels describe link purpose, not measured speed or verified access policy.\n    %% Name edges that share styles; names survive unrelated edge insertions.\n    %% Each chain is written from inside a site toward the carrier, so both WAN\n    %% links leave through the bottom of their site and never cross a site title.\n    SITE_A_APP_01 edge_site_a_app_sw_data@<-->|\"Service network\"| SITE_A_SW_01\n    SITE_A_DB_01 edge_site_a_db_sw_data@<-->|\"Database network\"| SITE_A_SW_01\n    SITE_A_SW_01 edge_site_a_sw_fw_data@<-->|\"LAN transit\"| SITE_A_FW_01\n    SITE_A_FW_01 edge_site_a_fw_carrier_data@<-->|\"Site A uplink\"| WAN_CARRIER\n    SITE_B_FW_01 edge_site_b_fw_carrier_data@<-->|\"Site B uplink\"| WAN_CARRIER\n    SITE_B_SW_01 edge_site_b_sw_fw_data@<-->|\"LAN transit\"| SITE_B_FW_01\n\n    %% 3. Logical management path: dotted arrow identifies the initiating host.\n    %% It does not imply a separate cable or the absence of return traffic.\n    SITE_A_ADMIN_01 edge_site_a_admin_fw_management@-.->|\"HTTPS / SSH management\"| SITE_A_FW_01\n\n    %% 4. Planned connection: the dashed line and label both indicate future work.\n    %% Do not imply that backups already run merely because this node is present.\n    SITE_B_BACKUP_01 edge_site_b_backup_sw_planned@---|\"Planned attachment\"| SITE_B_SW_01\n  end\n\n  %% 5. Layout helpers: none are needed here. Add them only after rendering.\n  %% Keep any future ~~~ links in the owning group, name them layout_*, and\n  %% assign classDef layoutOnly opacity:0 if global strokes make them visible.\n  %% A layout link must never substitute for an actual prerequisite or data path.\n\n  %% 6. Node roles: pale fill, dark text (8.7:1 or better), mid-tone border.\n  %% Status is separate below; role classes deliberately leave dash patterns unset.\n  classDef nodeNetwork fill:#eff6ff,stroke:#2563eb,color:#1e3a8a,stroke-width:2px\n  classDef nodeServer fill:#f0fdfa,stroke:#0f766e,color:#134e4a,stroke-width:2px\n  classDef nodeStorage fill:#f5f3ff,stroke:#7c3aed,color:#4c1d95,stroke-width:2px\n  classDef nodeOperator fill:#ecfeff,stroke:#0e7490,color:#164e63,stroke-width:2px\n  classDef nodeExternal fill:#f1f5f9,stroke:#64748b,color:#1e293b,stroke-width:2px\n\n  %% Status changes the border pattern without replacing the server's role colors.\n  %% When commissioned, remove both this class assignment and the PLANNED label.\n  classDef statePending stroke-dasharray:6 4\n\n  %% Edge meaning: preserve labels and patterns so meaning does not rely on color.\n  %% Mid-tone strokes stay 3:1 or better on white and on a #0d1117 dark page.\n  classDef edgeData stroke:#64748b,stroke-width:2px\n  classDef edgeManagement stroke:#0e7490,stroke-width:2px\n  classDef edgePlanned stroke:#b45309,stroke-width:2px,stroke-dasharray:6 4\n  classDef groupCard fill:#ffffff,stroke:none\n  classDef groupSite fill:#f8fafc,stroke:#64748b,stroke-width:1px\n  classDef groupLegend fill:#ffffff,stroke:#64748b,stroke-width:1px\n\n  %% 7. Assignments: keep these synchronized when deleting or renaming elements.\n  %% A node may have a role and a status, each in its own class statement.\n  class SITE_A_SW_01,SITE_A_FW_01,SITE_B_FW_01,SITE_B_SW_01 nodeNetwork\n  class SITE_A_APP_01,SITE_B_BACKUP_01 nodeServer\n  class SITE_A_DB_01 nodeStorage\n  class SITE_A_ADMIN_01 nodeOperator\n  class WAN_CARRIER nodeExternal\n  class SITE_B_BACKUP_01 statePending\n  class SG_CARD groupCard\n  class SG_SITE_A,SG_SITE_B groupSite\n  class LEGEND_NETWORK nodeNetwork\n  class LEGEND_SERVER nodeServer\n  class LEGEND_STORAGE nodeStorage\n  class LEGEND_OPERATOR nodeOperator\n  class LEGEND_EXTERNAL nodeExternal\n  class SG_LEGEND groupLegend\n\n  class edge_site_a_app_sw_data,edge_site_a_db_sw_data,edge_site_a_sw_fw_data edgeData\n  class edge_site_a_fw_carrier_data,edge_site_b_fw_carrier_data,edge_site_b_sw_fw_data edgeData\n  class edge_site_a_admin_fw_management edgeManagement\n  class edge_site_b_backup_sw_planned edgePlanned\n"}, {"id": "mmd-2", "src": "flowchart TD\n  accDescr: A short test\n  A[\"Intake\"] --> B[\"Review\"]\n"}, {"id": "mmd-3", "src": "flowchart TD\n  A --> \n"}]
'@
$render = @'
window.__done = (async () => {
  const out = [];
  mermaid.initialize({ startOnLoad: false, securityLevel: 'strict', handDrawnSeed: 1 });
  for (const it of window.__diagrams) {
    try {
      await mermaid.parse(it.src);
      const { svg } = await mermaid.render(it.id, it.src);
      const doc = new DOMParser().parseFromString(svg, 'image/svg+xml');
      const el = doc.documentElement;
      const vb = el.getAttribute('viewBox').split(/[\s,]+/).map(Number);
      const w = Math.ceil(vb[2]), h = Math.ceil(vb[3]);
      el.setAttribute('width', w); el.setAttribute('height', h); el.style.removeProperty('max-width');
      const alt = (el.querySelector('desc') || el.querySelector('title') || {}).textContent || '';
      const s = new XMLSerializer().serializeToString(el);
      const img = new Image();
      img.src = 'data:image/svg+xml;base64,' + btoa(unescape(encodeURIComponent(s)));
      await img.decode();
      const c = document.createElement('canvas'); const k = 2; c.width = w * k; c.height = h * k;
      const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
      g.drawImage(img, 0, 0, c.width, c.height);
      out.push({ id: it.id, ok: true, w, h, alt, htmlLabels: s.includes('foreignObject'), png: c.toDataURL('image/png').slice(22) });
    } catch (e) {
      out.push({ id: it.id, ok: false, line: e && e.hash && e.hash.loc ? e.hash.loc.first_line : null, error: String(e && e.message || e) });
    }
  }
  return out;
})();
'@
$started = Get-Date
"== Windows $([Environment]::OSVersion.VersionString), PowerShell $($PSVersionTable.PSVersion)"
$candidates = @()
foreach ($hive in 'HKCU:', 'HKLM:') {
    $key = "$hive\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe"
    if (Test-Path $key) { $candidates += (Get-ItemProperty $key).'(default)' }
}
$candidates += "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe"
$edge = if ($Browser) { $Browser } else { $candidates | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1 }
"== Edge: $edge  version $((Get-Item $edge).VersionInfo.ProductVersion)"
"   looked in: $($candidates -join '; ')"
"== Edge policies"
foreach ($key in 'HKLM:\SOFTWARE\Policies\Microsoft\Edge', 'HKCU:\SOFTWARE\Policies\Microsoft\Edge') {
    if (Test-Path $key) { "  $key"; (Get-ItemProperty $key | Select-Object * -ExcludeProperty PS* | Format-List | Out-String).Trim() } else { "  $key (none)" }
}
$before = @(Get-Process ($(if ($Browser) { 'Brave*' } else { 'msedge' })) -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
"== Edge processes already running: $($before.Count)"
$sw = [Diagnostics.Stopwatch]::StartNew()
$s = Start-Cdp $edge
"== launched and connected: $($sw.ElapsedMilliseconds) ms, own process $($s.p.Id)"
try {
    $null = Send-Cdp $s 'Page.navigate' @{ url = 'about:blank' }
    $t = $sw.ElapsedMilliseconds
    $r = Send-Cdp $s 'Runtime.evaluate' @{ expression = [IO.File]::ReadAllText("$PSScriptRoot/../vendor/mermaid/mermaid.min.js") + "`n;mermaid.version ?? typeof mermaid"; returnByValue = $true }
    "== Mermaid loaded: $($r.obj.result.result.value), $($sw.ElapsedMilliseconds - $t) ms"
    $null = Send-Cdp $s 'Runtime.evaluate' @{ expression = "window.__diagrams = $($diagrams); 0"; returnByValue = $true }
    $t = $sw.ElapsedMilliseconds
    $r = Send-Cdp $s 'Runtime.evaluate' @{ expression = $render; awaitPromise = $true; returnByValue = $true }
    "== drawn: $($sw.ElapsedMilliseconds - $t) ms"
    foreach ($d in $r.obj.result.result.value) {
        if ($d.ok) {
            [IO.File]::WriteAllBytes("$PWD/$($d.id).png", [Convert]::FromBase64String($d.png))
            "  $($d.id): ok, $($d.w) x $($d.h) CSS px, HTML labels $($d.htmlLabels), alt '$($d.alt)'"
        } else { "  $($d.id): error at diagram line $($d.line): $(($d.error -split "`n")[0])" }
    }
} finally {
    Stop-Cdp $s
    "== stopped: $($sw.ElapsedMilliseconds) ms in all"
}
Start-Sleep -Seconds 2
$after = @(Get-Process ($(if ($Browser) { 'Brave*' } else { 'msedge' })) -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
"== Edge processes still running from before: $(@($before | Where-Object { $_ -in $after }).Count) of $($before.Count)"
"== Edge processes left over from this test: $(@($after | Where-Object { $_ -notin $before }).Count)"
"== profile folder removed: $(-not (Test-Path $s.prof))"
"== Defender detections since start:"
try { if ($IsWindows) { Get-MpThreatDetection | Where-Object { $_.InitialDetectionTime -ge $started } | Format-List | Out-String } } catch { "  could not read: $_" }
