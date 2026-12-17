# Get-IntuneAssetList

Exports Intune managed devices, including the **last logged-on user**, to a formatted Excel file. By default only physical Windows devices are included.

The "All devices" export in the Intune admin center contains the primary user, but not the user who signed in last. The script reads this from the Graph property `usersLoggedOn` (`/beta/deviceManagement/managedDevices`) and resolves the newest entry to a user.

## Output

An `.xlsx` file with two worksheets (labels in German):

- **Übersicht**: total devices, devices whose last user differs from the primary user, devices without a primary user or logon data, no check-in for more than 30 days, devices per operating system, active filter
- **Geräte**: one filterable row per device with last user, last logon, primary user, OS, manufacturer, model, serial number, ownership, compliance, last check-in and enrollment date

Rows where the last user is not the primary user are highlighted.

## Requirements

- Modules `Microsoft.Graph.Authentication` and `ImportExcel` (Excel itself is not required)
- Graph permissions `DeviceManagementManagedDevices.Read.All` and `User.ReadBasic.All` (application: `User.Read.All`)
- Windows PowerShell 5.1 or PowerShell 7

The script only reads data and makes no changes in the tenant.

## Usage

```powershell
# Physical Windows devices, open the file when finished
.\Get-IntuneAssetList.ps1 -TenantId contoso.onmicrosoft.com -Open

# Windows including virtual machines
.\Get-IntuneAssetList.ps1 -IncludeVirtual

# All platforms, all devices
.\Get-IntuneAssetList.ps1 -OperatingSystem All -IncludeVirtual -OutputPath C:\Reports\Assetliste.xlsx
```

| Parameter | Description |
|---|---|
| `-TenantId` | Tenant ID or domain. Signs in to exactly this tenant. With an existing app-only connection, the script stops unless the GUID matches that connection. |
| `-OperatingSystem` | `Windows` (default), `iOS` (incl. iPadOS), `Android`, `macOS`, `Linux` or `All` |
| `-IncludeVirtual` | Also export virtual machines |
| `-OutputPath` | Path of the `.xlsx` file, default `.\Intune-Assetliste_<yyyyMMdd_HHmm>.xlsx`. A missing folder is created, an existing file is overwritten. |
| `-Open` | Opens the file when finished |

## Notes

- **The logon data is not live**, and `usersLoggedOn` is only available in the Graph beta endpoint, so it can change.
- **Virtual machines are detected by manufacturer and model** (Hyper-V, Azure/AVD, Windows 365, VMware, VirtualBox, KVM/QEMU, Xen, Parallels, Nutanix, Amazon EC2). This is a heuristic; excluded devices are listed in the console. Devices without manufacturer and model stay in the list.
- Users that no longer exist in Entra ID are shown as `gelöscht (<ID>)`.
- The file contains personal data (who used which device and when). Check data protection requirements before sharing it.
