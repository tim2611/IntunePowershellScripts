<#
.SYNOPSIS
    Exports Intune managed devices (default: physical Windows devices) including the last logged-on user to a formatted Excel file.

.DESCRIPTION
    Read-only. Reads all managed devices via Microsoft Graph (beta) and resolves the newest entry of
    'usersLoggedOn' to a user. Creates an .xlsx with two worksheets:
      - Übersicht  key figures and devices per operating system
      - Geräte     one row per device; rows where the last user differs from the primary user are highlighted

    Required permissions (delegated or application):
      DeviceManagementManagedDevices.Read.All, User.ReadBasic.All (application: User.Read.All)

    An existing Graph connection is reused if it fits, otherwise the script signs in interactively.

.PARAMETER TenantId
    Optional: tenant ID (GUID) or domain. Always signs in to exactly this tenant (recommended for multi-tenant
    admins). With an existing app-only connection the script stops unless the GUID matches that connection.

.PARAMETER OutputPath
    Path of the .xlsx file. Default: current folder, Intune-Assetliste_<timestamp>.xlsx

.PARAMETER OperatingSystem
    Platform(s) to export. Default: Windows. Use All for every platform.

.PARAMETER IncludeVirtual
    Also export virtual machines. By default they are excluded, detected by manufacturer/model
    (Hyper-V, Azure/AVD, Windows 365, VMware, VirtualBox, KVM/QEMU, Xen, Parallels, Nutanix, Amazon EC2).

.PARAMETER Open
    Open the file when finished.

.EXAMPLE
    .\Get-IntuneAssetList.ps1 -TenantId contoso.onmicrosoft.com -Open
.EXAMPLE
    .\Get-IntuneAssetList.ps1 -OperatingSystem All -IncludeVirtual -OutputPath C:\Reports\Assetliste.xlsx

.NOTES
    Author:   Timo Schlappinger
    Version:  1.1.1
    Requires: Modules Microsoft.Graph.Authentication and ImportExcel, PowerShell 5.1 or 7.x
#>
[CmdletBinding()]
param(
    [string]$TenantId,
    [string]$OutputPath = ".\Intune-Assetliste_$(Get-Date -Format 'yyyyMMdd_HHmm').xlsx",
    [ValidateSet('All', 'Windows', 'iOS', 'Android', 'macOS', 'Linux')][string[]]$OperatingSystem = 'Windows',
    [switch]$IncludeVirtual,
    [switch]$Open
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'
$graph = 'https://graph.microsoft.com'

#region Modules & connection
foreach ($module in 'Microsoft.Graph.Authentication', 'ImportExcel') {
    if (-not (Get-Module -ListAvailable -Name $module)) {
        throw "Module missing: Install-Module $module -Scope CurrentUser"
    }
    Import-Module $module
}

$scopes = 'DeviceManagementManagedDevices.Read.All', 'User.ReadBasic.All'
$ctx    = Get-MgContext
if ($TenantId -and $ctx -and "$($ctx.AuthType)" -eq 'AppOnly') {
    # Never fall back to the connected tenant silently: the report would contain another customer's devices
    if ("$($ctx.TenantId)" -ne $TenantId) {
        throw "Existing app-only connection points to tenant $($ctx.TenantId), requested was '$TenantId'. Run Disconnect-MgGraph and reconnect, pass the tenant GUID instead of a domain, or omit -TenantId to use the existing connection."
    }
    $TenantId = ''
}
$ok     = $ctx -and -not $TenantId
if ($ok -and "$($ctx.AuthType)" -ne 'AppOnly') {
    $ok = ($ctx.Scopes -match '^DeviceManagementManagedDevices\.Read(Write)?\.All$') -and
          ($ctx.Scopes -match '^(User\.ReadBasic|User\.Read|User\.ReadWrite|Directory\.Read|Directory\.ReadWrite)\.All$')
}
if (-not $ok) {
    $connect = @{ Scopes = $scopes; NoWelcome = $true }
    if ($TenantId) { $connect.TenantId = $TenantId }
    Connect-MgGraph @connect
    $ctx = Get-MgContext
}
Write-Host "Connected to tenant $($ctx.TenantId)" -ForegroundColor Cyan
#endregion

#region Helper functions
function ConvertTo-LocalDate {
    # Graph dates arrive as string or DateTime (UTC); year 1 means "never"
    param($Value)
    if (-not $Value) { return $null }
    $dt = [datetime]::MinValue
    if ($Value -is [datetime]) { $dt = $Value }
    elseif (-not [datetime]::TryParse("$Value", [Globalization.CultureInfo]::InvariantCulture,
                                      [Globalization.DateTimeStyles]::RoundtripKind, [ref]$dt)) { return $null }
    if ($dt.Year -le 1) { return $null }
    if ($dt.Kind -eq [DateTimeKind]::Unspecified) { $dt = [datetime]::SpecifyKind($dt, [DateTimeKind]::Utc) }
    return $dt.ToLocalTime()
}

function Get-ColumnLetter {
    # Column letter(s) of a header; also works beyond column Z
    param([string]$Header)
    $n = [array]::IndexOf($headers, $Header) + 1
    if ($n -lt 1) { throw "Column '$Header' not found." }
    $letters = ''
    while ($n -gt 0) {
        $m       = ($n - 1) % 26
        $letters = "$([char](65 + $m))$letters"
        $n       = ($n - 1 - $m) / 26
    }
    return $letters
}

function ConvertTo-CellText {
    # Device names can be set by users (BYOD): never let a value become an Excel formula
    param($Value)
    if ("$Value" -match '^=') { return "'$Value" }
    return "$Value"
}

function Resolve-UserId {
    # Resolves user IDs via JSON batching (20 per call); returns hashtable id -> @{ Upn; Name }
    param([string[]]$Id)
    $map = @{}
    for ($i = 0; $i -lt $Id.Count; $i += 20) {
        $pending = @($Id[$i..([Math]::Min($i + 19, $Id.Count - 1))])
        for ($attempt = 1; $attempt -le 4 -and $pending.Count -gt 0; $attempt++) {
            if ($attempt -gt 1) { Start-Sleep -Seconds (5 * $attempt) }
            $requests = @($pending | ForEach-Object {
                @{ id = $_; method = 'GET'; url = "/users/$($_)?`$select=id,userPrincipalName,displayName" }
            })
            $body  = @{ requests = $requests } | ConvertTo-Json -Depth 5 -Compress
            $resp  = Invoke-MgGraphRequest -Method POST -Uri "$graph/v1.0/`$batch" -Body $body -ContentType 'application/json'
            $retry = @()
            foreach ($r in $resp.responses) {
                switch ([int]$r.status) {
                    200                         { $map[$r.id] = @{ Upn = $r.body.userPrincipalName; Name = $r.body.displayName } }
                    404                         { $map[$r.id] = @{ Upn = "gelöscht ($($r.id))"; Name = '' } }
                    { $_ -in 429, 503, 504 }    { $retry += $r.id }
                    default                     { $map[$r.id] = @{ Upn = "nicht lesbar, HTTP $_ ($($r.id))"; Name = '' } }
                }
            }
            $pending = $retry
        }
        foreach ($p in $pending) { $map[$p] = @{ Upn = "nicht lesbar ($p)"; Name = '' } }
    }
    return $map
}
#endregion

#region Load data
$select = 'id,deviceName,serialNumber,manufacturer,model,operatingSystem,osVersion,managedDeviceOwnerType,' +
          'complianceState,userId,userPrincipalName,userDisplayName,enrolledDateTime,lastSyncDateTime,usersLoggedOn'
$uri     = "$graph/beta/deviceManagement/managedDevices?`$select=$select"
$devices = [System.Collections.Generic.List[object]]::new()
while ($uri) {
    $page = Invoke-MgGraphRequest -Method GET -Uri $uri
    foreach ($d in $page.value) { $devices.Add($d) }
    $uri = $page.'@odata.nextLink'
}
if ($OperatingSystem -notcontains 'All') {
    $pattern = '^(' + (($OperatingSystem | ForEach-Object { if ($_ -eq 'iOS') { 'iOS|iPadOS' } else { $_ } }) -join '|') + ')'
    $devices = @($devices | Where-Object { "$($_.operatingSystem)" -match $pattern })
}
# Microsoft is also the manufacturer of Surface devices -> for Microsoft only the model decides
$virtualModel  = '^Virtual Machine|^Cloud PC|VMware|VirtualBox|^Standard PC \((i440FX|Q35)|KVM|QEMU|HVM domU|Parallels|^AHV$'
$virtualVendor = 'VMware|innotek|QEMU|^Xen|Parallels|Nutanix|Amazon EC2'
$virtual = @()
if (-not $IncludeVirtual) {
    $virtual = @($devices | Where-Object { "$($_.model)" -match $virtualModel -or "$($_.manufacturer)" -match $virtualVendor })
    $devices = @($devices | Where-Object { -not ("$($_.model)" -match $virtualModel -or "$($_.manufacturer)" -match $virtualVendor) })
    if ($virtual.Count -gt 0) {
        Write-Host "Virtual machines excluded: $($virtual.Count)" -ForegroundColor Yellow
        $virtual | ForEach-Object { Write-Host "  $($_.deviceName) | $($_.manufacturer) | $($_.model)" -ForegroundColor Gray }
    }
}
if ($devices.Count -eq 0) { throw 'No devices found (check filter, permissions and scope tags).' }
Write-Host "Devices: $($devices.Count)" -ForegroundColor Cyan

# Newest logon per device
$emptyId   = [guid]::Empty.ToString()
$lastLogon = @{}
foreach ($d in $devices) {
    $newest = $d.usersLoggedOn | Where-Object { $_.userId -and $_.userId -ne $emptyId } |
              Sort-Object { ConvertTo-LocalDate $_.lastLogOnDateTime } -Descending | Select-Object -First 1
    if ($newest) { $lastLogon[$d.id] = $newest }
}
if ($lastLogon.Count -eq 0) { Write-Warning 'Graph returned no logon data (usersLoggedOn) for any device.' }

$userIds = @($lastLogon.Values | ForEach-Object { "$($_.userId)" } | Sort-Object -Unique)
$users   = if ($userIds.Count -gt 0) { Resolve-UserId -Id $userIds } else { @{} }
#endregion

#region Build rows
$ownership  = @{ company = 'Firma'; personal = 'Privat' }
$compliance = @{ compliant = 'Konform'; noncompliant = 'Nicht konform'; inGracePeriod = 'Karenzzeit'
                 conflict = 'Konflikt'; error = 'Fehler'; configManager = 'ConfigMgr'; unknown = 'Unbekannt' }

$rows = @(foreach ($d in $devices) {
    $logon = $lastLogon[$d.id]
    $user  = if ($logon) { $users["$($logon.userId)"] } else { $null }
    $match = if (-not $logon)                         { 'Keine Anmeldedaten' }
             elseif (-not $d.userId)                  { 'Kein Primary User' }
             elseif ($logon.userId -eq $d.userId)     { 'Ja' }
             else                                     { 'Nein' }
    [pscustomobject][ordered]@{
        'Gerätename'              = ConvertTo-CellText $d.deviceName
        'Letzter Benutzer'        = ConvertTo-CellText $user.Name
        'Letzter Benutzer (UPN)'  = ConvertTo-CellText $user.Upn
        'Letzte Anmeldung'        = if ($logon) { ConvertTo-LocalDate $logon.lastLogOnDateTime } else { $null }
        'Primary User'            = ConvertTo-CellText $d.userDisplayName
        'Primary User (UPN)'      = ConvertTo-CellText $d.userPrincipalName
        'Letzter = Primary'       = $match
        'Betriebssystem'          = "$($d.operatingSystem)"
        'OS-Version'              = "$($d.osVersion)"
        'Hersteller'              = ConvertTo-CellText $d.manufacturer
        'Modell'                  = ConvertTo-CellText $d.model
        'Seriennummer'            = ConvertTo-CellText $d.serialNumber
        'Besitz'                  = if ($ownership["$($d.managedDeviceOwnerType)"]) { $ownership["$($d.managedDeviceOwnerType)"] } else { 'Unbekannt' }
        'Compliance'              = if ($compliance["$($d.complianceState)"]) { $compliance["$($d.complianceState)"] } else { "$($d.complianceState)" }
        'Letzter Check-in'        = ConvertTo-LocalDate $d.lastSyncDateTime
        'Registriert am'          = ConvertTo-LocalDate $d.enrolledDateTime
    }
})
$rows = @($rows | Sort-Object 'Gerätename')
#endregion

#region Excel
$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
$folder = Split-Path $OutputPath -Parent
if (-not (Test-Path $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
if (Test-Path $OutputPath) { Remove-Item $OutputPath -Force }

# -NoNumberConversion: keep serial numbers and versions as text (leading zeros!)
$excel = $rows | Export-Excel -Path $OutputPath -WorksheetName 'Geräte' -TableName 'Geraete' -TableStyle Medium2 `
                              -FreezeTopRowFirstColumn -NoNumberConversion '*' -PassThru
$ws      = $excel.Workbook.Worksheets['Geräte']
$lastRow = $rows.Count + 1
$headers = @($rows[0].PSObject.Properties.Name)

$widths = @{ 'Gerätename' = 24; 'Letzter Benutzer' = 24; 'Letzter Benutzer (UPN)' = 36; 'Primary User' = 24
             'Primary User (UPN)' = 36; 'Letzter = Primary' = 21; 'Modell' = 26; 'Hersteller' = 20; 'Seriennummer' = 22 }
for ($c = 1; $c -le $headers.Count; $c++) {
    $h = $headers[$c - 1]
    $ws.Column($c).Width = if ($widths[$h]) { $widths[$h] } else { 18 }
    if ($h -in 'Letzte Anmeldung', 'Letzter Check-in', 'Registriert am') {
        $ws.Cells[2, $c, $lastRow, $c].Style.Numberformat.Format = 'dd.mm.yyyy hh:mm'
        $ws.Cells[1, $c, $lastRow, $c].Style.HorizontalAlignment = 'Left'
    }
}
$col     = Get-ColumnLetter 'Letzter = Primary'
$lastCol = Get-ColumnLetter $headers[-1]
Add-ConditionalFormatting -Worksheet $ws -Address "A2:$lastCol$lastRow" -RuleType Expression `
    -ConditionValue "`$$col`2=`"Nein`"" -BackgroundColor ([Drawing.Color]::FromArgb(255, 235, 156))
$ws.PrinterSettings.Orientation = 'Landscape'
$ws.PrinterSettings.FitToPage   = $true
$ws.PrinterSettings.FitToHeight = 0

# Overview: formulas, so the figures follow manual changes in the table
$ov = Add-Worksheet -ExcelPackage $excel -WorksheetName 'Übersicht' -MoveToStart -Activate
$ov.View.ShowGridLines = $false
$ov.Column(1).Width = 46
$ov.Column(2).Width = 16
$ov.Cells['A1'].Value = 'Intune-Assetliste'
$ov.Cells['A1'].Style.Font.Size = 16
$ov.Cells['A1'].Style.Font.Bold = $true
$ov.Cells['A2'].Value = "Stand: $(Get-Date -Format 'dd.MM.yyyy HH:mm') | Tenant: $($ctx.TenantId)"
$ov.Cells['A2'].Style.Font.Color.SetColor([Drawing.Color]::DimGray)

$osText = if ($OperatingSystem -contains 'All') { 'alle Plattformen' } else { $OperatingSystem -join ', ' }
$vmText = if ($IncludeVirtual) { 'inkl. virtueller Maschinen' } else { "nur physische Geräte ($($virtual.Count) virtuelle ausgeschlossen)" }
$ov.Cells['A3'].Value = "Filter: $osText | $vmText"
$ov.Cells['A3'].Style.Font.Color.SetColor([Drawing.Color]::DimGray)

function Set-Header {
    param([int]$Row, [string]$Text)
    $ov.Cells[$Row, 1].Value = $Text
    $ov.Cells[$Row, 2].Value = 'Anzahl'
    $range = $ov.Cells[$Row, 1, $Row, 2]
    $range.Style.Font.Bold = $true
    $range.Style.Font.Color.SetColor([Drawing.Color]::White)
    $range.Style.Fill.PatternType = 'Solid'
    $range.Style.Fill.BackgroundColor.SetColor([Drawing.Color]::FromArgb(68, 114, 196))
    $ov.Cells[$Row, 2].Style.HorizontalAlignment = 'Right'
}
function Get-Range {
    param([string]$Header)
    $l = Get-ColumnLetter $Header
    "'Geräte'!`$$l`$2:`$$l`$$lastRow"
}
$userRange = Get-Range 'Letzter = Primary'
Set-Header 5 'Kennzahl'
$figures = [ordered]@{
    'Geräte gesamt'                               = "ROWS($(Get-Range 'Gerätename'))"
    'Letzter Benutzer = Primary User'             = "COUNTIF($userRange,`"Ja`")"
    'Letzter Benutzer weicht ab (gelb markiert)'  = "COUNTIF($userRange,`"Nein`")"
    'Kein Primary User gesetzt'                   = "COUNTIF($userRange,`"Kein Primary User`")"
    'Keine Anmeldedaten in Intune'                = "COUNTIF($userRange,`"Keine Anmeldedaten`")"
    'Kein Check-in seit über 30 Tagen'            = "COUNTIF($(Get-Range 'Letzter Check-in'),`"<`"&(TODAY()-30))"
}
$r = 6
foreach ($k in $figures.Keys) { $ov.Cells[$r, 1].Value = $k; $ov.Cells[$r, 2].Formula = $figures[$k]; $r++ }
$r++
Set-Header $r 'Betriebssystem'
$r++
foreach ($os in ($rows.Betriebssystem | Sort-Object -Unique)) {
    $ov.Cells[$r, 1].Value = $os
    $ov.Cells[$r, 2].Formula = "COUNTIF($(Get-Range 'Betriebssystem'),A$r)"
    $r++
}
$ov.Cells[($r + 1), 1].Value = 'Anmeldedaten stammen aus Intune (usersLoggedOn) und sind keine Echtzeitwerte.'
$ov.Cells[($r + 1), 1].Style.Font.Italic = $true
$ov.Cells[($r + 1), 1].Style.Font.Color.SetColor([Drawing.Color]::DimGray)

Close-ExcelPackage $excel -Calculate
#endregion

Write-Host "Report saved: $OutputPath ($($rows.Count) devices)" -ForegroundColor Green
if ($Open) { Invoke-Item $OutputPath }
