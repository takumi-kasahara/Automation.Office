<#
.SYNOPSIS
  Builds the modules and creates NuGet packages.

.DESCRIPTION
  This script validates every module manifest in Modules and packages the modules into the Bin folder.
  The script changes its working directory to the script root before processing and exits when a validation fails.

.NOTES
  Requires Windows PowerShell (the Desktop edition).
  Requires the Microsoft.PowerShell.PSResourceGet module.
#>
[CmdletBinding()]
param ()
Set-StrictMode -Version Latest
Set-Location -LiteralPath $PSScriptRoot
if ($PSEdition -ne 'Desktop') {
  return
}

$bin = '.\Bin'
$modules = '.\Modules'
if (-not (Test-Path -LiteralPath $bin)) {
  New-Item -Path $bin -ItemType Directory | Out-Null
}

Get-ChildItem -LiteralPath $modules -File -Filter '*.psd1' |
ForEach-Object {
  Test-ModuleManifest -Path $_.FullName -ErrorAction Stop
  Compress-PSResource -Path $modules -DestinationPath $bin -PassThru
}
