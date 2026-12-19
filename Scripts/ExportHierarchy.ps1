<#
.SYNOPSIS
  Exports OneNote hierarchy to CSV and XML files.

.DESCRIPTION
  This script exports the OneNote hierarchy structure to both CSV and XML formats.
  It retrieves the hierarchy using Get-OneNoteHierarchy, filters out recycle bin items, and exports the data to a CSV file and individual XML files for each node.

.NOTES
  The script expects a Config.psd1 file with Output and StartNodeId properties.
#>
using module ..\Modules\Automation.Office.psd1
using namespace System.Xml

[CmdletBinding()]
param ()
Set-StrictMode -Version Latest
Set-Location -LiteralPath $PSScriptRoot

$configPath = 'Config.psd1'
if (-not (Test-Path -LiteralPath $configPath)) {
  Copy-Item -LiteralPath 'Config.tmpl.psd1' -Destination $configPath
}
$config = Import-PowerShellDataFile -LiteralPath $configPath
if ($null -eq $config.Output) {
  throw [InvalidOperationException]::new('Output is required.')
}
if (-not (Test-Path -LiteralPath $config.Output)) {
  New-Item -Path $config.Output -ItemType Directory | Out-Null
}

if (Test-Path -LiteralPath $config.Output) {
  Get-ChildItem -LiteralPath $config.Output -File -Filter '*.csv' | Remove-Item
} else {
  New-Item -Path $config.Output -ItemType Directory | Out-Null
}
$csv = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($config.Output) | Join-Path -ChildPath 'Hierarchy.csv'
$xml = Get-OneNoteHierarchy -Id $config.StartNodeId -HierarchyScope hsPages
$hierarchies = $xml.SelectNodes('//*') |
Where-Object {
  $_ -is [XmlElement] -and
  $_.HasAttribute('ID') -and
  (-not $_.HasAttribute('isInRecycleBin') -or -not [bool]::Parse($_.GetAttribute('isInRecycleBin')))
}

$hierarchies |
ForEach-Object {
  $nodeId = $_.GetAttribute('ID')
  $nodeName = if ($_.HasAttribute('name')) {
    $_.GetAttribute('name')
  } else {
    [string]::Empty
  }
  $parentId = try {
    if ($_.ParentNode -is [XmlElement] -and $_.ParentNode.HasAttribute('ID')) {
      $_.ParentNode.GetAttribute('ID')
    } else {
      [string]::Empty
    }
  } catch {
    [string]::Empty
  }
  $parentName = try {
    if ($_.ParentNode -is [XmlElement] -and $_.ParentNode.HasAttribute('name')) {
      $_.ParentNode.GetAttribute('name')
    } else {
      [string]::Empty
    }
  } catch {
    [string]::Empty
  }
  [PSCustomObject]@{
    LocalName  = $_.LocalName
    Id         = $nodeId
    Name       = $nodeName
    ParentId   = $parentId
    ParentName = $parentName
  }
} |
Sort-Object -Property LocalName |
Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8

$output = $config.Output | Join-Path -ChildPath 'Hierarchy'
if (Test-Path -LiteralPath $output) {
  Get-ChildItem -LiteralPath $output -File -Filter '*.xml' | Remove-Item
} else {
  New-Item -Path $output -ItemType Directory | Out-Null
}

$hierarchies |
ForEach-Object {
  $destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($output)
  Export-OneNoteHierarchy -Id $_.GetAttribute('ID') -Destination $destination
}
if (@(Get-ChildItem -LiteralPath $output -File -Filter '*.xml').Count -gt 0) {
  Compress-Archive -LiteralPath $output -Destination "$output.$(Get-Date -Format 'yyyyMMddHHmmss').zip"
}
