# Ensure TLS 1.2
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

# Allow local scripts for current user
Set-ExecutionPolicy RemoteSigned -Scope CurrentUser -Force

# NuGet & PSGallery trust
Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force
Set-PSRepository -Name PSGallery -InstallationPolicy Trusted

# Modules
Install-Module VMware.PowerCLI -Scope CurrentUser -Force
Install-Module ImportExcel     -Scope CurrentUser -Force

# Reduce prompts
Import-Module VMware.VimAutomation.Core
Set-PowerCLIConfiguration -Scope User -ParticipateInCEIP:$false -InvalidCertificateAction Ignore -Confirm:$false
