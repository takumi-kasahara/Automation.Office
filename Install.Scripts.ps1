#Requires -PSEdition Desktop
using namespace System.IO
<#
.SYNOPSIS
  Configures Office and installs the macros and Office Scripts.

.DESCRIPTION
  This script trusts access to the VBA project object model, configures VBA error trapping, copies the release workbook and template into the user's Office startup folders, and copies the Office Scripts into the user's Office Scripts folder.
  Missing release files are reported as warnings and skipped, while a missing Office Scripts folder stops the script.

.NOTES
  Requires Windows PowerShell (the Desktop edition).
  Requires Office 2016 or later.
#>
[CmdletBinding()]
param ()
Set-StrictMode -Version Latest
Set-Location -LiteralPath $PSScriptRoot

# Trust Center > Macro Settings > Trust access to the VBA project object model
@(
  'HKCU:\Software\Microsoft\Office\16.0\Access\Security'
  'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
  'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Security'
  'HKCU:\Software\Microsoft\Office\16.0\Word\Security'
) |
Where-Object { Test-Path -LiteralPath $_ } |
ForEach-Object { Set-ItemProperty -LiteralPath $_ -Name AccessVBOM -Value 1 -Type DWord }

# Tools > Options > General > Error Trapping > Break in Class Module
$vba = 'HKCU:\Software\Microsoft\VBA\7.1\Common'
if (Test-Path -LiteralPath $vba) {
  Set-ItemProperty -LiteralPath $vba -Name BreakOnAllErrors -Value 0 -Type DWord
  Set-ItemProperty -LiteralPath $vba -Name BreakOnServerErrors -Value 1 -Type DWord
}

@(
  @{
    LiteralPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath('Bin') | Join-Path -ChildPath 'Personal.Release.xlsb'
    Destination = $env:APPDATA | Join-Path -ChildPath 'Microsoft\Excel\XLSTART\Personal.xlsb'
  }
  @{
    LiteralPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath('Bin') | Join-Path -ChildPath 'Normal.Release.dotm'
    Destination = $env:APPDATA | Join-Path -ChildPath 'Microsoft\Templates\Normal.dotm'
  }
) |
ForEach-Object {
  if (Test-Path -LiteralPath $_.LiteralPath) {
    $parent = [Path]::GetDirectoryName($_.Destination)
    if (-not (Test-Path -LiteralPath $parent)) {
      New-Item -Path $parent -ItemType Directory | Out-Null
    }
    Copy-Item @_ -PassThru
  } else {
    Write-Warning -Message "$($_.LiteralPath) not found."
  }
}

$root = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath('.\Office Scripts')
$target = (Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders').Personal | Join-Path -ChildPath 'Office Scripts'
if (-not (Test-Path -LiteralPath $target)) {
  throw [ItemNotFoundException]::new("$target not found.")
}
Copy-Item -Path ([WildcardPattern]::Escape($root) | Join-Path -ChildPath '*.osts') -Destination $target -PassThru
