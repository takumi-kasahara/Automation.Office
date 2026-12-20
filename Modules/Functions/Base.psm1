using module .\DialogSuppressor.psm1
using namespace System.Diagnostics.CodeAnalysis
using namespace System.IO
using namespace System.Management.Automation
using namespace System.Reflection

Set-StrictMode -Version Latest

function Get-FileProperty {
  [CmdletBinding()]
  [OutputType([PSCustomObject])]
  [SuppressMessage('PSReviewUnusedParameter', 'Name', Justification = 'Parameter is used by the nested recursive helper, which PSScriptAnalyzer does not track')]
  param (
    [Parameter(Mandatory)]
    [__ComObject]
    $InputObject,
    [string[]]
    $Name,
    [ValidateRange(0, [int]::MaxValue)]
    [int]
    $Depth = 0
  )
  try {
    $activity = 'Processing Object Properties'
    function Get-RecursiveFileProperty {
      [CmdletBinding()]
      [OutputType([PSCustomObject])]
      param (
        [Parameter(Mandatory)]
        [__ComObject]
        $TargetObject,
        [Parameter(Mandatory)]
        [int]
        $RemainingDepth,
        [string]
        $ParentName = [string]::Empty
      )
      if ($null -eq $TargetObject) {
        return $null
      }
      $psobject = [PSCustomObject]@{}
      $members = @(
        Get-Member -InputObject $TargetObject -MemberType Properties -ErrorAction SilentlyContinue
      )
      if ($Name -and $RemainingDepth -eq $Depth) {
        $members = $members |
        Where-Object -Property Name -In -Value $Name
      }
      $members |
      ForEach-Object {
        $displayName = if ($ParentName) {
          "$ParentName.$($_.Name)"
        } else {
          $_.Name
        }
        # Some properties can initialize the mail client and block inside the COM getter.
        if ($_.Name -in 'MailEnvelope') {
          Write-Verbose -Message "$($displayName): Skipped because accessing it can block automation."
          return
        }
        Write-Progress -Activity $activity -Status "Processing: $displayName"
        $propertyInfo = try {
          $TargetObject.GetType().GetProperty($_.Name)
        } catch {
          Write-Warning -Message "$($displayName): $($_.Exception.Message)"
          $null
        }
        if ($propertyInfo) {
          if (-not $propertyInfo.CanRead) {
            Write-Warning -Message "$displayName is write-only."
            return
          }
          $type = $propertyInfo.PropertyType
        } else {
          $property = $TargetObject.PSObject.Properties | Where-Object -Property Name -Value $_.Name -EQ | Select-Object -First 1
          if (-not $property.IsGettable) {
            Write-Warning -Message "$displayName is write-only."
            return
          }
          $type = [type]$property.TypeNameOfValue
        }
        $value = $TargetObject.$($_.Name)
        if ($null -ne $value) {
          try {
            $type = $value.GetType()
          } catch {
            Write-Warning -Message "$($displayName): $($_.Exception.Message)"
          }
        }
        if ($type.IsPrimitive -or $type.IsEnum -or $type -eq [datetime] -or $type -eq [string]) {
          $psobject | Add-Member -MemberType NoteProperty -Name $_.Name -Value $value
          return
        }
        if ($RemainingDepth -eq 0) {
          return
        }
        if ($null -eq $value) {
          $psobject | Add-Member -MemberType NoteProperty -Name $_.Name -Value $null
          return
        }
        if ($value -isnot [__ComObject]) {
          $psobject | Add-Member -MemberType NoteProperty -Name $_.Name -Value $value
          return
        }
        if ($_.Name -in '_NewEnum') {
          $i = 0
          $value = $TargetObject.$($_.Name) |
          ForEach-Object {
            Get-RecursiveFileProperty -TargetObject $_ -RemainingDepth ($RemainingDepth - 1) -ParentName "$displayName[$i]"
            $i++
          }
          $psobject | Add-Member -MemberType NoteProperty -Name $_.Name -Value @($value)
          $psobject | Add-Member -MemberType ScriptMethod -Name 'GetEnumerator' -Value { @($value).GetEnumerator() }.GetNewClosure()
          return
        }
        $child = Get-RecursiveFileProperty -TargetObject $value -RemainingDepth ($RemainingDepth - 1) -ParentName $displayName
        if (@($child.PSObject.Properties).Count -gt 0) {
          $psobject | Add-Member -MemberType NoteProperty -Name $_.Name -Value $child
        } else {
          $psobject | Add-Member -MemberType NoteProperty -Name $_.Name -Value $null
        }
      }
      return $psobject
    }
    $properties = Get-RecursiveFileProperty -TargetObject $InputObject -RemainingDepth $Depth
    if ($null -ne $Name -and @($Name).Count -eq 1) {
      return $properties.$Name
    }
    return $properties
  } finally {
    Get-Variable |
    Where-Object -Property Value -Is [__ComObject] |
    Clear-Variable -Force -WhatIf:$false -Confirm:$false
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Write-Progress -Activity $activity -Completed
  }
}
function Set-FileProperty {
  [CmdletBinding()]
  [OutputType([bool])]
  [SuppressMessage('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Function sets properties on a COM object, which is the intended purpose of the utility')]
  param (
    [Parameter(Mandatory)]
    [__ComObject]
    $InputObject,
    [Parameter(Mandatory)]
    [PSCustomObject]
    $Properties
  )
  try {
    $result = $Properties.PSObject.Properties |
    ForEach-Object {
      $propertyInfo = $InputObject.GetType().GetProperty($_.Name)
      if ($propertyInfo) {
        if (-not $propertyInfo.CanWrite) {
          Write-Warning -Message "$($_.Name) is read-only."
          return $false
        }
        $type = $propertyInfo.PropertyType
      } else {
        $property = $InputObject.PSObject.Properties | Where-Object -Property Name -Value $_.Name -EQ | Select-Object -First 1
        if (-not $property) {
          throw [InvalidOperationException] "Property $($_.Name) does not exist."
          return $false
        }
        if (-not $property.IsSettable) {
          Write-Warning -Message "$($_.Name) is read-only."
          return $false
        }
        $type = [type]$property.TypeNameOfValue
      }
      Write-Verbose -Message "Setting property $($_.Name) of type $type"
      if ($type.IsPrimitive -or $type.IsEnum -or $type -in [datetime], [string], [object]) {
        if ($InputObject.$($_.Name) -eq $_.Value) {
          return $false
        }
        try {
          [__ComObject].InvokeMember($_.Name, [BindingFlags]::SetProperty, $null, $InputObject, $_.Value)
          return $true
        } catch {
          Write-Warning -Message "$($_.Name)`t$($_.Exception.Message)"
          return $false
        }
      }
    }
    return $result -contains $true
  } finally {
    Get-Variable |
    Where-Object -Property Value -Is [__ComObject] |
    Clear-Variable -Force -WhatIf:$false -Confirm:$false
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
  }
}
