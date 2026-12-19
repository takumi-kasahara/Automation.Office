#Requires -PSEdition Desktop
using module .\Modules\Automation.Office.psd1
<#
.SYNOPSIS
  Extracts the VBA projects from the Office files.

.DESCRIPTION
  This script exports the VBA project components of the Personal workbook and the Normal template into Apps as `VBProject.<configuration>.json` files along with their component sources.
  When extraction fails, the script stops the Office application.

.PARAMETER Release
  Exports the installed files in the user's Office folders instead of the Debug files in Bin.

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

try {
  $source = if ($Release) {
    $env:APPDATA | Join-Path -ChildPath 'Microsoft\Excel\XLSTART\Personal.xlsb'
  } else {
    $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath('.\Bin\Personal.Debug.xlsb')
  }
  if ((Test-Path -LiteralPath $source)) {
    $destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath('.\Apps\Personal.xlsb')
    $componentRoot = $destination | Join-Path -ChildPath 'VBProject'
    Export-WorkbookVBProject -Path $source -Destination ($destination | Join-Path -ChildPath "VBProject.$config.json") -ComponentRoot $componentRoot
  } else {
    Write-Warning -Message "$source not found."
  }
} catch {
  Get-Process |
  Where-Object -Property Name -EQ 'EXCEL' |
  Stop-Process
  Write-Error -ErrorRecord $_
}

try {
  $source = if ($Release) {
    $env:APPDATA | Join-Path -ChildPath 'Microsoft\Templates\Normal.dotm'
  } else {
    $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath('.\Bin\Normal.Debug.dotm')
  }
  if ((Test-Path -LiteralPath $source)) {
    $destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath('.\Apps\Normal.dotm')
    $componentRoot = $destination | Join-Path -ChildPath 'VBProject'
    Export-DocumentVBProject -Path $source -Destination ($destination | Join-Path -ChildPath "VBProject.$config.json") -ComponentRoot $componentRoot
  } else {
    Write-Warning -Message "$source not found."
  }
} catch {
  Get-Process |
  Where-Object -Property Name -EQ 'WINWORD' |
  Stop-Process
  Write-Error -ErrorRecord $_
}
