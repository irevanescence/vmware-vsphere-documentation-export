# VMware vSphere Documentation Export

A PowerShell script to automatically **document your VMware vSphere environment** (vCenter & ESXi) into a clean, multi-sheet Excel workbook.

![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-blue) ![PowerCLI](https://img.shields.io/badge/VMware-PowerCLI-success) ![Excel](https://img.shields.io/badge/Export-Excel-lightgrey)

## Highlights
- Single command to export **Hosts, Networking, Storage, Logical Disks, Security, and VMs**
- Excel output with **auto-size columns, filters, and frozen header row**
- Works with vCenter or directly with ESXi (via `Connect-VIServer`)

## Features
- **Hosts**: ESXi version/build, vendor/model, CPU, RAM, license, cluster
- **Networking**: vSwitches, PortGroups, VLANs, MTU, uplinks, VMkernel IPs, services (vMotion, vSAN, FT, Management) and **best-effort CDP**
- **Storage**: datastores with capacity and free space
- **Logical Disks**: SCSI LUNs with vendor, model, and multipath policy
- **Security**: SSH, Lockdown Mode, NTP servers, syslog targets
- **VMs**: OS, CPU, RAM, total disk (GB), networks, VMware Tools status

## Requirements
- Windows PowerShell 5.1+ or PowerShell 7+
- [VMware PowerCLI](https://developer.vmware.com/powercli)
- [ImportExcel](https://github.com/dfinke/ImportExcel)

Quick install:
```powershell
./scripts/Install-Prereqs.ps1
```

## Quick Start
Connect to vCenter/ESXi and export:
```powershell
Connect-VIServer -Server <vcsa-or-host>
./VMware_vSphere_Documentation_Export.ps1 -Output ./vSphere_Documentation.xlsx
```
Or use the helper:
```powershell
./scripts/Run-Export.ps1 -Server <vcsa-or-host> -Output ./vSphere_Documentation.xlsx
```

## Output Sheets
- `Host_Info`
- `Networking`
- `Storage`
- `Disks_Logical`
- `Security`
- `VMs`

## Options
- `-AutoInstallImportExcel` — auto-installs ImportExcel if missing
- `-SkipCDP` — skip CDP neighbor lookup

## Troubleshooting
- **`Connect-VIServer` not found**: Install PowerCLI and import the core module
  ```powershell
  Install-Module VMware.PowerCLI -Scope CurrentUser -Force
  Import-Module VMware.VimAutomation.Core
  ```
- **Unsigned VMware SDK file warnings** (NamespaceManagement):
  ```powershell
  Set-ExecutionPolicy RemoteSigned -Scope CurrentUser -Force
  # or
  Get-ChildItem "$env:USERPROFILE\Documents\WindowsPowerShell\Modules\VMware.Sdk.vSphere.vCenter.NamespaceManagement" -Recurse *.ps1 | Unblock-File
  ```
- **Networking warnings about PortGroupName**: Only VMkernel adapters are queried; ensure your PortGroup names are correct.

## SEO Keywords
VMware vSphere Documentation, ESXi Export, vCenter Reporting, PowerCLI Excel Export, vSphere Inventory Audit, VMware Automated Documentation

## License
MIT — see [LICENSE](./LICENSE).
