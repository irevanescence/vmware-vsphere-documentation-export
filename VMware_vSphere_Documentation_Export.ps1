<# 
.SYNOPSIS
  Export VMware vSphere (vCenter & ESXi) inventory and configuration to a multi-sheet Excel workbook.

.DESCRIPTION
  Collects host, networking (with best-effort CDP), storage, logical disks, security, and VM details
  using VMware PowerCLI and outputs an .xlsx file via the ImportExcel module.

.PARAMETER Output
  Path to the Excel file to create. Defaults to a relative file in the current directory.

.PARAMETER AutoInstallImportExcel
  If specified, attempts to auto-install the ImportExcel module when missing.

.PARAMETER SkipCDP
  If specified, skips CDP neighbor collection (faster, avoids warnings if CDP/LLDP is disabled upstream).

.NOTES
  Requires: VMware PowerCLI, ImportExcel
  License: MIT
#>

[CmdletBinding()]
param(
  [string]$Output = ".\vSphere_Documentation.xlsx",
  [switch]$AutoInstallImportExcel,
  [switch]$SkipCDP
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Ensure-Module {
  param([Parameter(Mandatory=$true)][string]$Name)
  if (-not (Get-Module -ListAvailable -Name $Name)) {
    if ($AutoInstallImportExcel -and $Name -eq 'ImportExcel') {
      try {
        Write-Host "Installing module '$Name' for current user..." -ForegroundColor Cyan
        Install-Module -Name $Name -Scope CurrentUser -Force -ErrorAction Stop
      } catch {
        throw "Failed to install module '$Name'. Install it manually: Install-Module $Name"
      }
    } else {
      throw "Required module '$Name' is not installed. Install it: Install-Module $Name"
    }
  }
  Import-Module $Name -ErrorAction Stop | Out-Null
}

# Core PowerCLI module with Connect-VIServer
Ensure-Module -Name 'VMware.VimAutomation.Core'

# Optional: reduce prompts and ignore self-signed cert warnings
try {
  Set-PowerCLIConfiguration -Scope User -ParticipateInCEIP:$false -InvalidCertificateAction Ignore -Confirm:$false | Out-Null
} catch {}

# Verify active VI session
try { $null = Get-View ServiceInstance -ErrorAction Stop } catch { throw "Not connected. Run: Connect-VIServer -Server <vcsa-or-host>" }

# Resolve output path and ensure directory exists
$Output = [System.IO.Path]::GetFullPath($Output)
$dir = Split-Path -Path $Output -Parent
if ($dir -and -not (Test-Path -Path $dir)) { New-Item -Path $dir -ItemType Directory -Force | Out-Null }

# Collect hosts
$hosts = Get-VMHost | Sort-Object Name
if (-not $hosts) { throw "No ESXi hosts found for the current session." }

function Format-LinkSpeed {
  param([object[]]$BitRates)
  if (-not $BitRates) { return '-' }
  $vals = foreach ($b in $BitRates) {
    if ($null -eq $b) { continue }
    $gb = [math]::Round([double]$b / 1e9, 1)
    if ($gb -ge 1) { "$gb Gbps" } else { "{0} Mbps" -f [math]::Round([double]$b / 1e6, 0) }
  }
  if ($vals) { $vals -join ',' } else { '-' }
}

Write-Host "Collecting Host Info..." -ForegroundColor Cyan
$HostInfo = $hosts | Select-Object `
  Name,
  @{N='State';E={$_.State}},
  @{N='ESXi Version';E={$_.Version}},
  @{N='Build Number';E={$_.Build}},
  @{N='Vendor/Model';E={$_.Manufacturer + ' ' + $_.Model}},
  @{N='CPU Model';E={$_.ProcessorType}},
  @{N='CPU Sockets';E={$_.ExtensionData.Hardware.CpuInfo.NumCpuPackages}},
  @{N='Cores/Socket';E={$_.ExtensionData.Hardware.CpuInfo.NumCpuCores}},
  @{N='Total RAM (GB)';E={[math]::Round($_.MemoryTotalGB,2)}},
  @{N='License';E={(Get-VMHostLicense -VMHost $_).Name}},
  @{N='Cluster';E={$_.Parent.Name}}

Write-Host "Collecting Networking..." -ForegroundColor Cyan
$NetInfo = foreach ($h in $hosts) {
  try {
    if ($h.State -in @('Connected','Maintenance')) {
      $physNics = Get-VMHostNetworkAdapter -VMHost $h -Physical
      foreach ($vSwitch in Get-VirtualSwitch -VMHost $h) {
        foreach ($pg in Get-VirtualPortGroup -VirtualSwitch $vSwitch) {
          $vmk = Get-VMHostNetworkAdapter -VMHost $h -VMKernel | Where-Object { $_.PortGroupName -eq $pg.Name }
          if ($vmk) {
            foreach ($a in $vmk) {
              $services = @()
              if ($a.VmotionEnabled) { $services += 'vMotion' }
              if ($a.ManagementTrafficEnabled) { $services += 'Management' }
              if ($a.FaultToleranceLoggingEnabled) { $services += 'FT' }
              if ($a.VsanTrafficEnabled) { $services += 'vSAN' }

              $cdpDevice = '-'; $cdpPort = '-'; $cdpPlatform = '-'
              if (-not $SkipCDP) {
                try {
                  $cdpInfo = $a | Get-CDPNeighbor -ErrorAction Stop
                  if ($cdpInfo) {
                    $cdpDevice   = $cdpInfo.DeviceId
                    $cdpPort     = $cdpInfo.PortId
                    $cdpPlatform = $cdpInfo.Platform
                  }
                } catch {}
              }

              $nicSpeeds = $physNics | Where-Object { $_.Name -in $vSwitch.Nic } | Select-Object -ExpandProperty BitRatePerSec -ErrorAction SilentlyContinue

              [PSCustomObject]@{
                Hostname     = $h.Name
                HostState    = $h.State
                vSwitch      = $vSwitch.Name
                MTU          = $vSwitch.Mtu
                Uplink       = ($vSwitch.Nic -join ',')
                NIC_Speed    = (Format-LinkSpeed $nicSpeeds)
                PortGroup    = $pg.Name
                VLAN_ID      = $pg.VlanId
                VMkernel     = $a.Name
                IP_Address   = $a.IP
                SubnetMask   = $a.SubnetMask
                Gateway      = $h.ExtensionData.Config.Network.IpRouteConfig.DefaultGateway
                Services     = ($services -join ', ')
                CDP_Device   = $cdpDevice
                CDP_Port     = $cdpPort
                CDP_Platform = $cdpPlatform
              }
            }
          } else {
            $nicSpeeds = $physNics | Where-Object { $_.Name -in $vSwitch.Nic } | Select-Object -ExpandProperty BitRatePerSec -ErrorAction SilentlyContinue
            [PSCustomObject]@{
              Hostname     = $h.Name
              HostState    = $h.State
              vSwitch      = $vSwitch.Name
              MTU          = $vSwitch.Mtu
              Uplink       = ($vSwitch.Nic -join ',')
              NIC_Speed    = (Format-LinkSpeed $nicSpeeds)
              PortGroup    = $pg.Name
              VLAN_ID      = $pg.VlanId
              VMkernel     = '-'
              IP_Address   = '-'
              SubnetMask   = '-'
              Gateway      = '-'
              Services     = '-'
              CDP_Device   = '-'
              CDP_Port     = '-'
              CDP_Platform = '-'
            }
          }
        }
      }
    } else {
      [PSCustomObject]@{
        Hostname     = $h.Name
        HostState    = $h.State
        vSwitch      = '-'
        MTU          = '-'
        Uplink       = '-'
        NIC_Speed    = '-'
        PortGroup    = '-'
        VLAN_ID      = '-'
        VMkernel     = '-'
        IP_Address   = '-'
        SubnetMask   = '-'
        Gateway      = '-'
        Services     = '-'
        CDP_Device   = '-'
        CDP_Port     = '-'
        CDP_Platform = '-'
      }
    }
  } catch {
    Write-Warning "Error while getting networking info from host $($h.Name): $_"
    [PSCustomObject]@{
      Hostname     = $h.Name
      HostState    = $h.State
      vSwitch      = 'Error'
      MTU          = '-'
      Uplink       = '-'
      NIC_Speed    = '-'
      PortGroup    = '-'
      VLAN_ID      = '-'
      VMkernel     = '-'
      IP_Address   = '-'
      SubnetMask   = '-'
      Gateway      = '-'
      Services     = '-'
      CDP_Device   = '-'
      CDP_Port     = '-'
      CDP_Platform = '-'
    }
  }
}

Write-Host "Collecting Datastores..." -ForegroundColor Cyan
$StorageInfo = foreach ($h in $hosts) {
  try {
    Get-Datastore -VMHost $h | Select-Object `
      @{N='Hostname';E={$h.Name}},
      Name,
      Type,
      @{N='Capacity(GB)';E={[math]::Round($_.CapacityGB,2)}},
      @{N='Free(GB)';E={[math]::Round($_.FreeSpaceGB,2)}}
  } catch {
    [PSCustomObject]@{
      Hostname       = $h.Name
      Name           = 'Error'
      Type           = '-'
      'Capacity(GB)' = '-'
      'Free(GB)'     = '-'
    }
  }
}

Write-Host "Collecting SCSI LUNs..." -ForegroundColor Cyan
$DisksLogical = foreach ($h in $hosts) {
  try {
    Get-ScsiLun -VmHost $h -LunType disk | Select-Object `
      @{N='VMHost';E={$h.Name}},
      CanonicalName,
      @{N='Capacity(GB)';E={[math]::Round($_.CapacityGB,2)}},
      Vendor,
      Model,
      MultipathPolicy
  } catch {
    [PSCustomObject]@{
      VMHost          = $h.Name
      CanonicalName   = 'Error'
      'Capacity(GB)'  = '-'
      Vendor          = '-'
      Model           = '-'
      MultipathPolicy = '-'
    }
  }
}

Write-Host "Collecting Host Security..." -ForegroundColor Cyan
$SecInfo = foreach ($h in $hosts) {
  $ssh = '-'; $lockdown = '-'; $ntp = '-'; $syslog = '-'
  if ($h.State -eq 'Connected') {
    try { $ssh = (Get-VMHostService -VMHost $h | Where-Object { $_.Key -eq 'TSM-SSH' }).Running } catch { $ssh = 'AccessDenied' }
    try { $lockdown = $h.ExtensionData.Config.LockdownMode } catch { $lockdown = 'AccessDenied' }
    try { $ntp = ($h | Get-VMHostNtpServer) -join ',' } catch { $ntp = 'AccessDenied' }
    try { $syslog = $h.ExtensionData.Config.Syslog.Global.LogHost -join ',' } catch { $syslog = 'AccessDenied' }
  } else {
    $ssh = 'NotConnected'; $lockdown = 'NotConnected'; $ntp = 'NotConnected'; $syslog = 'NotConnected'
  }
  [PSCustomObject]@{
    Hostname   = $h.Name
    SSH        = $ssh
    Lockdown   = $lockdown
    NTPServers = $ntp
    Syslog     = $syslog
  }
}

Write-Host "Collecting VMs..." -ForegroundColor Cyan
$VMInfo = @()
try {
  $VMInfo = Get-VM | Select-Object `
    VMHost,
    Name,
    @{N='OS';E={$_.Guest.OSFullName}},
    NumCpu,
    MemoryGB,
    @{N='Disk(GB)';E={[math]::Round(($_ | Get-HardDisk | Measure-Object -Property CapacityGB -Sum).Sum,2)}},
    @{N='Network';E={(Get-NetworkAdapter -VM $_).NetworkName -join ','}},
    @{N='ToolsStatus';E={$_.ExtensionData.Guest.ToolsStatus}}
} catch {
  Write-Warning 'Error while getting VM info'
}

# Ensure ImportExcel is available
Ensure-Module -Name 'ImportExcel'

Write-Host "Writing Excel to: $Output" -ForegroundColor Green
$xlParams = @{ Path = $Output; AutoSize = $true; AutoFilter = $true; FreezeTopRow = $true; ClearSheet = $true }
$HostInfo     | Export-Excel @xlParams -WorksheetName 'Host_Info'
$NetInfo      | Export-Excel @xlParams -WorksheetName 'Networking'
$StorageInfo  | Export-Excel @xlParams -WorksheetName 'Storage'
$DisksLogical | Export-Excel @xlParams -WorksheetName 'Disks_Logical'
$SecInfo      | Export-Excel @xlParams -WorksheetName 'Security'
$VMInfo       | Export-Excel @xlParams -WorksheetName 'VMs'

Write-Host "Done. Excel file created:" -NoNewline; Write-Host " $Output" -ForegroundColor Yellow
