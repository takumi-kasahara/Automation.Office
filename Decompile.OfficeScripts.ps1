#Requires -PSEdition Desktop
using namespace System.IO
using namespace System.Management.Automation
using namespace System.Text
<#
.SYNOPSIS
  Extracts the Office Scripts sources into TypeScript files.

.DESCRIPTION
  This script converts every .osts file in the user's Office Scripts folder into a TypeScript file under Office Scripts.
  Line endings are normalized to LF and the files are written as UTF-8 without a byte order mark.

.NOTES
  Requires the Office Scripts folder in the user's OneDrive.
#>
[CmdletBinding()]
param ()
Set-StrictMode -Version Latest
Set-Location -LiteralPath $PSScriptRoot

$root = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath('.\Office Scripts')
$target = (Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders').Personal | Join-Path -ChildPath 'Office Scripts'
if (-not (Test-Path -LiteralPath $target)) {
  throw [ItemNotFoundException]::new("$target not found.")
}
Get-ChildItem -LiteralPath $target -File -Filter '*.osts' |
ForEach-Object {
  $destination = $root | Join-Path -ChildPath "$([Path]::GetFileNameWithoutExtension($_.FullName)).ts"
  $content = Get-Content -LiteralPath $_.FullName -Encoding UTF8 -Raw | ConvertFrom-Json
  $normalized = $content.body -replace "`r`n", "`n"
  [File]::WriteAllText($destination, $normalized, [UTF8Encoding]::new($false))
  Get-Item -Path $destination
}
