# Get-IntuneAppVersionInventory

Lists every Intune managed device that has a specific app installed, together with the exact installed version.

Data source is the Intune **Discovered apps** inventory (Graph `/deviceManagement/detectedApps`). Each app version is a separate detectedApp object; the script resolves the devices per version and enriches them with device data from `/deviceManagement/managedDevices`.

## Output

- Console summary per version
- CSV export (semicolon-separated, UTF-8 with BOM, opens directly in Excel)
- Optional HTML report (`-HtmlReport`): a single self-contained file with no external resources
  - Key figures: devices, versions in use, newest version and its share, devices below the minimum version, devices whose last sync is older than 7 days
  - Version distribution; clicking a bar filters the table
  - Searchable, filterable table that sorts versions numerically
  - Dark mode and print support
- Optional `Out-GridView` (`-GridView`) and pipeline output (`-PassThru`)

## Requirements

- Module `Microsoft.Graph.Authentication`
- Graph permission `DeviceManagementManagedDevices.Read.All` (delegated or application)
- Windows PowerShell 5.1 or PowerShell 7

The script only reads data and makes no changes in the tenant.

## Usage

```powershell
# Exact app name
.\Get-IntuneAppVersionInventory.ps1 -AppName "Google Chrome" -Exact

# Partial name, mark devices below a minimum version, HTML report
.\Get-IntuneAppVersionInventory.ps1 -AppName "IrfanView" -MinimumVersion 4.76 -HtmlReport

# Windows only, show the result in Out-GridView
.\Get-IntuneAppVersionInventory.ps1 -AppName "7-Zip" -Platform windows -GridView
```

| Parameter | Description |
|---|---|
| `-AppName` | App display name or part of it (mandatory) |
| `-Exact` | Match the display name exactly instead of as a partial name |
| `-Platform` | Filter on `detectedApp.platform` (e.g. `windows`, `macOS`, `ios`). If nothing matches, the platforms actually found are listed. |
| `-MinimumVersion` | Adds the column `BelowMinimum` (`True` / `False`, empty if the version cannot be read) |
| `-ExportPath` | CSV path, default `.\AppInventory_<AppName>_<yyyyMMdd-HHmm>.csv`. Missing folders are created. |
| `-HtmlReport` | Writes an HTML report next to the CSV and opens it |
| `-GridView` | Also shows the result in `Out-GridView` |
| `-PassThru` | Returns the report objects to the pipeline |

## Notes

- **The data is not live.** Intune collects inventory for Win32 apps about every 24 hours through the Intune Management Extension. On new devices without a signed-in Entra ID user, the first inventory can take up to seven days. A version installed or updated recently may therefore be missing.
- **`deviceCount` in the first list can differ from the number of devices resolved.** `deviceCount` is a cached figure in Discovered apps; the device list itself is queried directly.
- **Version numbers are compared numerically** (up to four parts). Suffixes such as `-beta` are ignored.
- Some apps include the version in their display name (e.g. `IrfanView 4.70 (64-bit)`). Each version then counts as a separate app, and the HTML report adds an extra "App" column.
- If the Graph server-side filter is rejected, the script loads the full inventory and filters locally. This can take several minutes in large tenants.
- If the device query fails for some app versions (e.g. throttling), the script continues and reports at the end which versions are missing.
