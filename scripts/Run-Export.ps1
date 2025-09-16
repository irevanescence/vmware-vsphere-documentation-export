param(
  [string]$Server,
  [string]$Output = ".\vSphere_Documentation.xlsx"
)

if (-not $Server) { throw "Please pass -Server <vcsa-or-host>" }

Import-Module VMware.VimAutomation.Core
Connect-VIServer -Server $Server

& "$PSScriptRoot\..\VMware_vSphere_Documentation_Export.ps1" -Output $Output -AutoInstallImportExcel
