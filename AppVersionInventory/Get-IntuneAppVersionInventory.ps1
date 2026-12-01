<#
.SYNOPSIS
    Lists all Intune managed devices that have a specific app installed, including the exact version.

.DESCRIPTION
    Uses the Intune "Discovered apps" inventory (Graph: /deviceManagement/detectedApps).
    Each app version is a separate detectedApp object; for every matching object the devices
    are resolved via /detectedApps/{id}/managedDevices and enriched with device data
    (UPN, OS, last sync, compliance, serial number).

    Output: console summary per version, CSV export (semicolon-separated, UTF-8 with BOM for Excel),
    optional Out-GridView, optional pipeline output (-PassThru).

.PARAMETER AppName
    App display name or part of it (e.g. "Chrome", "7-Zip", "Adobe Acrobat").

.PARAMETER Exact
    Only match apps whose display name is exactly -AppName (case-insensitive).

.PARAMETER Platform
    Optional platform filter, matched against detectedApp.platform (e.g. windows, macOS, ios,
    androidWorkProfile). If nothing matches, the platforms actually found are listed.

.PARAMETER MinimumVersion
    Optional. Adds column "BelowMinimum": $true / $false, empty if the app version is not parseable.

.PARAMETER ExportPath
    CSV path. Default: .\AppInventory_<AppName>_<yyyyMMdd-HHmm>.csv. Missing folders are created.

.PARAMETER GridView
    Additionally shows the result in Out-GridView.

.PARAMETER HtmlReport
    Additionally writes a self-contained HTML report (same path as the CSV, extension .html)
    and opens it. No external resources - works offline and can be mailed as a single file.

.PARAMETER PassThru
    Returns the report objects to the pipeline.

.EXAMPLE
    .\Get-IntuneAppVersionInventory.ps1 -AppName "Google Chrome" -Exact

.EXAMPLE
    .\Get-IntuneAppVersionInventory.ps1 -AppName "7-Zip" -MinimumVersion 24.09 -GridView

.EXAMPLE
    .\Get-IntuneAppVersionInventory.ps1 -AppName "IrfanView" -MinimumVersion 4.72 -HtmlReport

.NOTES
    Required Graph permission (delegated or application): DeviceManagementManagedDevices.Read.All
    Module: Microsoft.Graph.Authentication
    Works with Windows PowerShell 5.1 and PowerShell 7.
#>

#Requires -Modules Microsoft.Graph.Authentication

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [string]$AppName,

    [switch]$Exact,

    [string]$Platform,

    [string]$MinimumVersion,

    [string]$ExportPath,

    [switch]$GridView,

    [switch]$HtmlReport,

    [switch]$PassThru
)

$ErrorActionPreference = 'Stop'
$graphBase = 'https://graph.microsoft.com/v1.0'

#region Helper functions
function Invoke-GraphPaged {
    param(
        [Parameter(Mandatory)][string]$Uri,
        [string]$Activity    # if set, shows a progress counter while paging
    )

    $results = [System.Collections.Generic.List[object]]::new()
    $page = 0
    do {
        $page++
        if ($Activity) {
            Write-Progress -Activity $Activity -Status ("Loading page {0} ({1} objects so far)" -f $page, $results.Count)
        }
        $response = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject
        if ($response.value) { $results.AddRange([object[]]@($response.value)) }
        $Uri = $response.'@odata.nextLink'
    } while ($Uri)

    if ($Activity) { Write-Progress -Activity $Activity -Completed }
    return $results
}

function ConvertTo-ComparableVersion {
    # Extracts the first numeric version (max. 4 segments) and returns [version], $null if not parseable.
    # Examples: "124.0.6367.91" -> 124.0.6367.91 | "v2.1 (x64)" -> 2.1 | "24" -> 24.0
    # Pre-release suffixes are ignored: "1.2-beta" -> 1.2 (purely numeric comparison).
    param([string]$VersionString)

    if ([string]::IsNullOrWhiteSpace($VersionString)) { return $null }

    $numeric = [regex]::Match($VersionString, '\d+(\.\d+){0,3}').Value
    if (-not $numeric) { return $null }
    if ($numeric -notmatch '\.') { $numeric = "$numeric.0" }   # [version] needs at least Major.Minor

    $parsed = $null
    if ([version]::TryParse($numeric, [ref]$parsed)) { return $parsed }
    return $null
}
#endregion

#region Connect
if (-not (Get-MgContext)) {
    Connect-MgGraph -Scopes 'DeviceManagementManagedDevices.Read.All' -NoWelcome
}
$ctx = Get-MgContext
$identity = if ($ctx.Account) { $ctx.Account } else { "app: $($ctx.AppName)" }
Write-Host "Connected to tenant $($ctx.TenantId) as $identity" -ForegroundColor DarkGray
#endregion

#region Find matching detected apps
Write-Host "Searching discovered apps for '$AppName' ..." -ForegroundColor Cyan

$escapedName = $AppName.Replace("'", "''")
$filter      = [uri]::EscapeDataString("contains(displayName,'$escapedName')")

try {
    $detectedApps = Invoke-GraphPaged -Uri "$graphBase/deviceManagement/detectedApps?`$filter=$filter"
}
catch {
    Write-Warning "Server-side filter rejected ($($_.Exception.Message))."
    Write-Warning 'Loading the full app inventory and filtering locally - this can take several minutes in large tenants.'
    $detectedApps = Invoke-GraphPaged -Uri "$graphBase/deviceManagement/detectedApps" -Activity 'Loading full discovered apps inventory'
}

# Local refinement (exact match / safety net for the server filter)
$detectedApps = @($detectedApps | Where-Object {
    if ($Exact) { $_.displayName -eq $AppName } else { $_.displayName -like "*$AppName*" }
})

if ($detectedApps.Count -eq 0) {
    Write-Warning "No discovered app matches '$AppName'$(if ($Exact) { ' (exact match)' })."
    return
}

if ($Platform) {
    $allPlatforms = $detectedApps | Select-Object -ExpandProperty platform -Unique
    $detectedApps = @($detectedApps | Where-Object { $_.platform -eq $Platform })

    if ($detectedApps.Count -eq 0) {
        Write-Warning ("App '{0}' found, but not for platform '{1}'. Platforms found: {2}" -f $AppName, $Platform, ($allPlatforms -join ', '))
        return
    }
}

Write-Host ("Found {0} app/version entries:" -f $detectedApps.Count) -ForegroundColor Cyan
$detectedApps |
    Sort-Object displayName, { ConvertTo-ComparableVersion $_.version } |
    Format-Table displayName, version, publisher, platform, deviceCount -AutoSize |
    Out-Host
#endregion

#region Load managed devices once (lookup table for enrichment)
$select  = 'id,deviceName,userPrincipalName,operatingSystem,osVersion,lastSyncDateTime,complianceState,serialNumber,model'
$devices = Invoke-GraphPaged -Uri "$graphBase/deviceManagement/managedDevices?`$select=$select" -Activity 'Loading managed devices'

$deviceLookup = @{}
foreach ($d in $devices) { $deviceLookup[$d.id] = $d }
#endregion

#region Resolve devices per app version
$minVersion = $null
if ($MinimumVersion) {
    $minVersion = ConvertTo-ComparableVersion $MinimumVersion
    if (-not $minVersion) { throw "MinimumVersion '$MinimumVersion' is not a valid version." }
}

$report = [System.Collections.Generic.List[object]]::new()
$failed = [System.Collections.Generic.List[object]]::new()
$useSelect = $true
$i = 0

foreach ($app in $detectedApps) {
    $i++
    Write-Progress -Activity 'Resolving devices' -Status "$($app.displayName) $($app.version)" `
        -PercentComplete (($i / $detectedApps.Count) * 100)

    $appDevicesUri = "$graphBase/deviceManagement/detectedApps/$($app.id)/managedDevices"
    try {
        try {
            $uri = if ($useSelect) { "$appDevicesUri`?`$select=id,deviceName" } else { $appDevicesUri }
            $appDevices = Invoke-GraphPaged -Uri $uri
        }
        catch {
            # $select on this navigation property is not verified against Graph:
            # on a 400 retry once without it and skip $select for the rest of the run.
            if ($useSelect -and $_.Exception.Message -match '400|BadRequest') {
                Write-Warning "Graph rejected `$select on detectedApps/{id}/managedDevices - continuing without it."
                $useSelect  = $false
                $appDevices = Invoke-GraphPaged -Uri $appDevicesUri
            }
            else { throw }
        }
    }
    catch {
        Write-Warning "Could not resolve devices for '$($app.displayName)' $($app.version): $($_.Exception.Message)"
        $failed.Add($app)
        continue
    }

    foreach ($ad in $appDevices) {
        $dev = $deviceLookup[$ad.id]

        $row = [ordered]@{
            DeviceName        = if ($dev) { $dev.deviceName } else { $ad.deviceName }
            UserPrincipalName = $dev.userPrincipalName
            AppName           = $app.displayName
            Version           = $app.version
            Publisher         = $app.publisher
            Platform          = $app.platform
            OperatingSystem   = $dev.operatingSystem
            OSVersion         = $dev.osVersion
            Model             = $dev.model
            SerialNumber      = $dev.serialNumber
            ComplianceState   = $dev.complianceState
            LastSync          = if ($dev.lastSyncDateTime) { ([datetime]$dev.lastSyncDateTime).ToLocalTime().ToString('yyyy-MM-dd HH:mm') } else { $null }
            DeviceId          = $ad.id
        }

        if ($minVersion) {
            $v = ConvertTo-ComparableVersion $app.version
            $row['BelowMinimum'] = if ($v) { $v -lt $minVersion } else { $null }
        }

        $report.Add([pscustomobject]$row)
    }
}
Write-Progress -Activity 'Resolving devices' -Completed
#endregion

#region Output
if ($report.Count -eq 0) {
    Write-Warning 'Matching apps found, but no devices returned (inventory possibly outdated or all lookups failed).'
    return
}

$report = @($report | Sort-Object AppName, { ConvertTo-ComparableVersion $_.Version }, DeviceName)

Write-Host "`nSummary per version:" -ForegroundColor Cyan
$report |
    Group-Object AppName, Version |
    Select-Object @{n='App';e={$_.Group[0].AppName}},
                  @{n='Version';e={$_.Group[0].Version}},
                  @{n='Devices';e={$_.Count}} |
    Sort-Object App, { ConvertTo-ComparableVersion $_.Version } |
    Format-Table -AutoSize | Out-Host

$uniqueDevices = @($report | Select-Object -ExpandProperty DeviceId -Unique).Count
Write-Host ("Total: {0} entries on {1} devices" -f $report.Count, $uniqueDevices) -ForegroundColor Green

# Devices reporting several versions of the same app (e.g. leftover installs)
$multiVersionDevices = @($report |
    Group-Object DeviceId, AppName |
    Where-Object Count -gt 1 |
    ForEach-Object { $_.Group[0].DeviceId } |
    Select-Object -Unique)
if ($multiVersionDevices.Count -gt 0) {
    Write-Host ("{0} device(s) report more than one version of the same app." -f $multiVersionDevices.Count) -ForegroundColor Yellow
}

if ($minVersion) {
    $below   = @($report | Where-Object { $_.BelowMinimum -eq $true })
    $unknown = @($report | Where-Object { $null -eq $_.BelowMinimum })
    Write-Host ("{0} device entries below minimum version {1}" -f $below.Count, $MinimumVersion) -ForegroundColor Yellow
    if ($unknown.Count -gt 0) {
        Write-Host ("{0} device entries with non-parseable version (BelowMinimum empty)" -f $unknown.Count) -ForegroundColor Yellow
    }
}

if ($failed.Count -gt 0) {
    Write-Warning ("{0} app version(s) could not be resolved - report is incomplete: {1}" -f $failed.Count, (($failed | ForEach-Object { "$($_.displayName) $($_.version)" }) -join '; '))
}

if (-not $ExportPath) {
    $safeName   = ($AppName -replace '[^\w\-]', '_')
    $ExportPath = Join-Path (Get-Location) ("AppInventory_{0}_{1}.csv" -f $safeName, (Get-Date -Format 'yyyyMMdd-HHmm'))
}
$exportDir = Split-Path -Parent $ExportPath
if ($exportDir -and -not (Test-Path $exportDir)) {
    New-Item -ItemType Directory -Path $exportDir -Force | Out-Null
}

# Excel needs a BOM to show umlauts correctly. PS 5.1 'UTF8' writes a BOM, PS 7 'UTF8' does not.
# -NoTypeInformation is needed in PS 5.1 only; PS 7 omits type info by default and warns on the switch.
$csvParams = @{ Path = $ExportPath; Delimiter = ';' }
if ($PSVersionTable.PSVersion.Major -ge 6) {
    $csvParams.Encoding = 'utf8BOM'
}
else {
    $csvParams.Encoding          = 'UTF8'
    $csvParams.NoTypeInformation = $true
}
$report | Export-Csv @csvParams
Write-Host "CSV exported: $ExportPath" -ForegroundColor Green

if ($HtmlReport) {
    $htmlPath = [System.IO.Path]::ChangeExtension($ExportPath, '.html')

    $htmlRows = $report | Select-Object DeviceName, UserPrincipalName, AppName, Version, Platform,
        OperatingSystem, OSVersion, Model, SerialNumber, ComplianceState, LastSync, BelowMinimum, DeviceId

    $htmlMeta = [ordered]@{
        appName      = $AppName
        exact        = [bool]$Exact
        tenantId     = $ctx.TenantId
        account      = $identity
        generated    = (Get-Date -Format 'dd.MM.yyyy HH:mm')
        minVersion   = $MinimumVersion
        failed       = @($failed | ForEach-Object { "$($_.displayName) $($_.version)" })
        multiVersion = $multiVersionDevices.Count
    }

    # '</' is escaped so data can never close the <script> block
    $jsonRows = (ConvertTo-Json -InputObject @($htmlRows) -Depth 3 -Compress) -replace '</', '<\/'
    $jsonMeta = (ConvertTo-Json -InputObject $htmlMeta -Depth 3 -Compress) -replace '</', '<\/'

    $htmlTemplate = @'
<!DOCTYPE html>
<html lang="de">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>App-Inventar</title>
<style>
  :root {
    --bg: #f5f6f8; --card: #ffffff; --text: #1d2330; --muted: #6b7280; --line: #e5e7eb;
    --accent: #2563eb; --ok: #15803d; --ok-bg: #dcfce7; --warn: #b45309; --warn-bg: #fef3c7;
    --bad: #b91c1c; --bad-bg: #fee2e2; --neutral-bg: #eef0f3; --bar: #94a3b8;
  }
  @media (prefers-color-scheme: dark) {
    :root {
      --bg: #12151b; --card: #1b1f27; --text: #e5e7eb; --muted: #9ca3af; --line: #2c323d;
      --accent: #60a5fa; --ok: #4ade80; --ok-bg: #14321f; --warn: #fbbf24; --warn-bg: #3a2c0c;
      --bad: #f87171; --bad-bg: #3b1616; --neutral-bg: #262b35; --bar: #64748b;
    }
  }
  * { box-sizing: border-box; }
  body { margin: 0; font: 14px/1.45 "Segoe UI", system-ui, sans-serif; background: var(--bg); color: var(--text); }
  .wrap { max-width: 1400px; margin: 0 auto; padding: 28px 24px 48px; }
  header h1 { margin: 0 0 4px; font-size: 22px; font-weight: 600; }
  header .sub { color: var(--muted); font-size: 13px; }
  .kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 12px; margin: 22px 0; }
  .kpi { background: var(--card); border: 1px solid var(--line); border-radius: 10px; padding: 14px 16px; }
  .kpi .label { color: var(--muted); font-size: 12px; text-transform: uppercase; letter-spacing: .04em; }
  .kpi .value { font-size: 26px; font-weight: 600; margin-top: 2px; }
  .kpi .hint { color: var(--muted); font-size: 12px; }
  .kpi.warn .value { color: var(--warn); }
  .kpi.ok .value { color: var(--ok); }
  .panel { background: var(--card); border: 1px solid var(--line); border-radius: 10px; padding: 16px 18px; margin-bottom: 16px; }
  .panel h2 { margin: 0 0 12px; font-size: 15px; font-weight: 600; }
  .bars { display: grid; gap: 8px; }
  .bar-row { display: grid; grid-template-columns: minmax(160px, 260px) 1fr 60px; gap: 12px; align-items: center; cursor: pointer; }
  .bar-row:hover .bar-label { color: var(--accent); }
  .bar-label { white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .bar-track { background: var(--neutral-bg); border-radius: 4px; height: 18px; overflow: hidden; }
  .bar-fill { height: 100%; background: var(--bar); border-radius: 4px; }
  .bar-fill.latest { background: var(--ok); }
  .bar-fill.below { background: var(--warn); }
  .bar-count { text-align: right; font-variant-numeric: tabular-nums; }
  .note { margin-top: 10px; color: var(--muted); font-size: 12px; }
  .alert { background: var(--bad-bg); color: var(--bad); border-radius: 8px; padding: 10px 14px; margin-bottom: 16px; }
  .toolbar { display: flex; gap: 10px; flex-wrap: wrap; align-items: center; margin-bottom: 12px; }
  .toolbar input, .toolbar select { font: inherit; color: var(--text); background: var(--bg); border: 1px solid var(--line); border-radius: 6px; padding: 7px 10px; }
  .toolbar input { flex: 1; min-width: 220px; }
  .toolbar label { display: flex; gap: 6px; align-items: center; color: var(--muted); }
  .toolbar .count { color: var(--muted); margin-left: auto; }
  .table-wrap { overflow-x: auto; }
  table { width: 100%; border-collapse: collapse; }
  th, td { text-align: left; padding: 8px 10px; border-bottom: 1px solid var(--line); white-space: nowrap; }
  th { font-size: 12px; text-transform: uppercase; letter-spacing: .04em; color: var(--muted); cursor: pointer; user-select: none; position: sticky; top: 0; background: var(--card); }
  th:hover { color: var(--text); }
  th .arrow { font-size: 10px; margin-left: 4px; }
  tbody tr:hover { background: var(--neutral-bg); }
  tr.below td { background: var(--warn-bg); }
  .badge { display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 12px; background: var(--neutral-bg); }
  .badge.ok { background: var(--ok-bg); color: var(--ok); }
  .badge.bad { background: var(--bad-bg); color: var(--bad); }
  .badge.warn { background: var(--warn-bg); color: var(--warn); }
  .stale { color: var(--warn); }
  .mono { font-variant-numeric: tabular-nums; }
  footer { color: var(--muted); font-size: 12px; margin-top: 20px; }
  @media print {
    body { background: #fff; } .toolbar { display: none; } .panel, .kpi { break-inside: avoid; }
    th { position: static; }
  }
</style>
</head>
<body>
<div class="wrap">
  <header>
    <h1 id="title"></h1>
    <div class="sub" id="subtitle"></div>
  </header>

  <div id="alerts"></div>
  <section class="kpis" id="kpis"></section>

  <section class="panel">
    <h2>Verteilung nach Version</h2>
    <div class="bars" id="bars"></div>
    <div class="note">Klick auf eine Version filtert die Tabelle. Grün = neueste gefundene Version<span id="legendBelow">, Orange = unter Mindestversion</span>.</div>
  </section>

  <section class="panel">
    <h2>Geräte</h2>
    <div class="toolbar">
      <input type="search" id="search" placeholder="Suche nach Gerät, Benutzer, Seriennummer, Modell ...">
      <select id="versionFilter"><option value="">Alle Versionen</option></select>
      <label id="belowToggle"><input type="checkbox" id="onlyBelow"> nur unter Mindestversion</label>
      <span class="count" id="rowCount"></span>
    </div>
    <div class="table-wrap">
      <table>
        <thead><tr id="headRow"></tr></thead>
        <tbody id="body"></tbody>
      </table>
    </div>
  </section>

  <footer id="footer"></footer>
</div>

<script>
const rows = __ROWS__;
const meta = __META__;

const STALE_DAYS = 7;

function versionParts(v) { return (String(v || '').match(/\d+/g) || []).map(Number); }
function cmpVersion(a, b) {
  const pa = versionParts(a), pb = versionParts(b);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const x = pa[i] || 0, y = pb[i] || 0;
    if (x !== y) return x - y;
  }
  return 0;
}
function parseSync(s) { return s ? new Date(String(s).replace(' ', 'T')) : null; }
function isStale(s) { const d = parseSync(s); return !d || (Date.now() - d.getTime()) > STALE_DAYS * 86400000; }
function el(tag, cls, text) { const e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined && text !== null) e.textContent = text; return e; }
function versionKey(r) { return r.AppName + ' | ' + r.Version; }

const hasMin = !!meta.minVersion;
const uniqueDevices = new Set(rows.map(r => r.DeviceId)).size;

// Group by app + version
const groups = {};
rows.forEach(r => { const k = versionKey(r); (groups[k] = groups[k] || { app: r.AppName, version: r.Version, count: 0, below: r.BelowMinimum === true }).count++; });
const groupList = Object.values(groups).sort((a, b) => a.app.localeCompare(b.app) || cmpVersion(b.version, a.version));
const latestVersion = rows.reduce((max, r) => (max === null || cmpVersion(r.Version, max) > 0) ? r.Version : max, null);
const onLatest = new Set(rows.filter(r => cmpVersion(r.Version, latestVersion) === 0).map(r => r.DeviceId)).size;
const belowCount = rows.filter(r => r.BelowMinimum === true).length;
const staleCount = rows.filter(r => isStale(r.LastSync)).length;

// Header
document.title = 'App-Inventar: ' + meta.appName;
document.getElementById('title').textContent = 'App-Inventar: ' + meta.appName + (meta.exact ? '' : ' (Teilname)');
document.getElementById('subtitle').textContent =
  'Erstellt ' + meta.generated + ' · Tenant ' + meta.tenantId + ' · ' + meta.account +
  (hasMin ? ' · Mindestversion ' + meta.minVersion : '');

// Alerts
const alerts = document.getElementById('alerts');
if (meta.failed && meta.failed.length) {
  alerts.appendChild(el('div', 'alert', 'Report unvollständig – folgende App-Versionen konnten nicht aufgelöst werden: ' + meta.failed.join('; ')));
}

// KPIs
const kpis = document.getElementById('kpis');
function kpi(label, value, hint, cls) {
  const k = el('div', 'kpi' + (cls ? ' ' + cls : ''));
  k.appendChild(el('div', 'label', label)); k.appendChild(el('div', 'value', value));
  if (hint) k.appendChild(el('div', 'hint', hint));
  kpis.appendChild(k);
}
kpi('Geräte', uniqueDevices, rows.length !== uniqueDevices ? rows.length + ' Einträge' : null);
kpi('Versionen', groupList.length, groupList.length > 1 ? 'im Umlauf' : 'einheitlich', groupList.length > 1 ? 'warn' : 'ok');
kpi('Neueste Version', latestVersion || '–', onLatest + ' Geräte (' + Math.round(onLatest / Math.max(uniqueDevices, 1) * 100) + ' %)', 'ok');
if (hasMin) kpi('Unter Mindestversion', belowCount, '< ' + meta.minVersion, belowCount > 0 ? 'warn' : 'ok');
kpi('Sync älter ' + STALE_DAYS + ' Tage', staleCount, 'Inventar evtl. veraltet', staleCount > 0 ? 'warn' : null);
if (meta.multiVersion > 0) kpi('Mehrere Versionen', meta.multiVersion, 'Geräte mit >1 Version', 'warn');

// Bars
const bars = document.getElementById('bars');
const maxCount = Math.max(...groupList.map(g => g.count));
const multiApp = new Set(groupList.map(g => g.app)).size > 1;
groupList.forEach(g => {
  const row = el('div', 'bar-row');
  row.appendChild(el('div', 'bar-label', multiApp ? g.app + ' – ' + g.version : g.version));
  const track = el('div', 'bar-track');
  const fill = el('div', 'bar-fill' + (cmpVersion(g.version, latestVersion) === 0 ? ' latest' : (g.below ? ' below' : '')));
  fill.style.width = (g.count / maxCount * 100) + '%';
  track.appendChild(fill); row.appendChild(track);
  row.appendChild(el('div', 'bar-count', g.count));
  row.title = g.app + ' ' + g.version;
  row.addEventListener('click', () => { versionFilter.value = g.app + ' | ' + g.version; render(); });
  bars.appendChild(row);
});
if (!hasMin) { document.getElementById('legendBelow').remove(); document.getElementById('belowToggle').remove(); }

// Table
const columns = [
  { key: 'DeviceName', label: 'Gerät' },
  { key: 'UserPrincipalName', label: 'Benutzer' },
  { key: 'Version', label: 'Version', type: 'version' },
  { key: 'OSVersion', label: 'OS-Version', type: 'version' },
  { key: 'Model', label: 'Modell' },
  { key: 'SerialNumber', label: 'Seriennummer' },
  { key: 'ComplianceState', label: 'Compliance' },
  { key: 'LastSync', label: 'Letzter Sync' }
];
if (multiApp) columns.splice(2, 0, { key: 'AppName', label: 'App' });

let sortKey = 'Version', sortDir = -1;
const headRow = document.getElementById('headRow');
columns.forEach(c => {
  const th = el('th', null, c.label);
  th.appendChild(el('span', 'arrow'));
  th.addEventListener('click', () => { if (sortKey === c.key) sortDir *= -1; else { sortKey = c.key; sortDir = 1; } render(); });
  c.th = th; headRow.appendChild(th);
});

const versionFilter = document.getElementById('versionFilter');
groupList.forEach(g => { const o = el('option', null, (multiApp ? g.app + ' – ' : '') + g.version + ' (' + g.count + ')'); o.value = g.app + ' | ' + g.version; versionFilter.appendChild(o); });

const search = document.getElementById('search');
const onlyBelow = document.getElementById('onlyBelow');
[search, versionFilter].forEach(e => e.addEventListener('input', render));
if (onlyBelow) onlyBelow.addEventListener('change', render);

function complianceBadge(state) {
  const s = String(state || '').toLowerCase();
  const cls = s === 'compliant' ? 'ok' : (s === 'noncompliant' ? 'bad' : (s === 'ingraceperiod' ? 'warn' : ''));
  return el('span', 'badge ' + cls, state || '–');
}

function render() {
  const q = search.value.trim().toLowerCase();
  const vf = versionFilter.value;
  const nb = onlyBelow && onlyBelow.checked;
  const col = columns.find(c => c.key === sortKey);

  const list = rows.filter(r =>
    (!vf || versionKey(r) === vf) &&
    (!nb || r.BelowMinimum === true) &&
    (!q || [r.DeviceName, r.UserPrincipalName, r.SerialNumber, r.Model, r.Version, r.OSVersion].some(v => String(v || '').toLowerCase().includes(q)))
  ).sort((a, b) => {
    const x = a[sortKey], y = b[sortKey];
    const res = col && col.type === 'version' ? cmpVersion(x, y) : String(x || '').localeCompare(String(y || ''), 'de', { numeric: true });
    return res * sortDir || String(a.DeviceName).localeCompare(String(b.DeviceName));
  });

  columns.forEach(c => { c.th.querySelector('.arrow').textContent = c.key === sortKey ? (sortDir > 0 ? '▲' : '▼') : ''; });

  const body = document.getElementById('body');
  body.replaceChildren();
  list.forEach(r => {
    const tr = el('tr', r.BelowMinimum === true ? 'below' : null);
    columns.forEach(c => {
      let td;
      if (c.key === 'ComplianceState') { td = el('td'); td.appendChild(complianceBadge(r.ComplianceState)); }
      else if (c.key === 'LastSync') { td = el('td', 'mono' + (isStale(r.LastSync) ? ' stale' : ''), r.LastSync || '–'); if (isStale(r.LastSync)) td.title = 'Letzter Sync älter als ' + STALE_DAYS + ' Tage'; }
      else td = el('td', c.type === 'version' ? 'mono' : null, r[c.key] || '–');
      tr.appendChild(td);
    });
    body.appendChild(tr);
  });
  document.getElementById('rowCount').textContent = list.length + ' von ' + rows.length + ' Einträgen';
}
render();

document.getElementById('footer').textContent =
  'Quelle: Intune Discovered Apps (Graph /deviceManagement/detectedApps). Win32-Apps werden etwa alle 24 Stunden inventarisiert – ' +
  'kürzlich installierte oder aktualisierte Versionen können noch fehlen.';
</script>
</body>
</html>
'@

    $html = $htmlTemplate.Replace('__ROWS__', $jsonRows).Replace('__META__', $jsonMeta)
    Set-Content -Path $htmlPath -Value $html -Encoding UTF8
    Write-Host "HTML report: $htmlPath" -ForegroundColor Green
    Invoke-Item -Path $htmlPath
}

if ($GridView) {
    $report | Out-GridView -Title "Intune app inventory: $AppName"
}

if ($PassThru) {
    $report
}
#endregion
