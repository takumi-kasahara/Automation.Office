#Requires -PSEdition Desktop
using module .\Modules\Automation.Office.psd1
<#
.SYNOPSIS
  Compiles the VBA projects into Office files.

.DESCRIPTION
  This script creates the Personal workbook and the Normal template in Bin, then imports the VBA project components from the matching `VBProject.<configuration>.json` files under Apps.
  When compilation fails, the script stops the Office application and removes the partially generated file.

.PARAMETER Release
  Compiles the Release configuration instead of the Debug configuration, which is compiled by default.

.NOTES
  - Requires Office 2016 or later and trust access to the VBA project object model.
  - Run Install.Scripts.ps1 to enable trust access to the VBA project object model.
#>
[CmdletBinding()]
param (
  [switch]
  $Release
)
Set-StrictMode -Version Latest
Set-Location -LiteralPath $PSScriptRoot

$config = if ($Release) {
  'Release'
} else {
  'Debug'
}
$bin = '.\Bin'
if (-not (Test-Path -LiteralPath $bin)) {
  New-Item -Path $bin -ItemType Directory | Out-Null
}

try {
  $target = $bin | Join-Path -ChildPath "Personal.$config.xlsb"
  New-WorkbookFile -Path $target -FileFormat xlExcel12 -Force -Hidden
  $source = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath(".\Apps\Personal.xlsb\VBProject.$config.json")
  Import-WorkbookVBProject -Path $target -Source $source
} catch {
  Get-Process |
  Where-Object -Property Name -EQ 'EXCEL' |
  Stop-Process
  Remove-Item -LiteralPath $target -Force
  Write-Error -ErrorRecord $_
}

try {
  $target = $bin | Join-Path -ChildPath "Normal.$config.dotm"
  New-DocumentFile -Path $target -FileFormat wdFormatXMLTemplateMacroEnabled -Force
  $source = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath(".\Apps\Normal.dotm\VBProject.$config.json")
  Import-DocumentVBProject -Path $target -Source $source
} catch {
  Get-Process |
  Where-Object -Property Name -EQ 'WINWORD' |
  Stop-Process
  Remove-Item -LiteralPath $target -Force
  Write-Error -ErrorRecord $_
}
