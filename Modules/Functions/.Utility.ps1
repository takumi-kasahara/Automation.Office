using namespace System.Diagnostics.CodeAnalysis
using namespace System.IO
using namespace System.Management.Automation

Set-StrictMode -Version Latest

function New-ErrorRecord {
  <#
  .SYNOPSIS
    Creates a new error record for common file-related errors.

  .DESCRIPTION
    Returns a new `System.Management.Automation.ErrorRecord` object based on the specified error ID and target object.

  .PARAMETER ErrorId
    Specifies the type of error to create.

  .PARAMETER TargetObject
    Specifies the object associated with the error, typically a file or item path.

  .LINK
    https://learn.microsoft.com/en-us/dotnet/api/system.management.automation.errorrecord?view=powershellsdk-1.1.0

  .LINK
    https://learn.microsoft.com/en-us/dotnet/api/system.management.automation.cmdlet.throwterminatingerror?view=powershellsdk-1.1.0
  #>
  [CmdletBinding()]
  [OutputType([System.Management.Automation.ErrorRecord])]
  [SuppressMessage('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Function creates error records but does not change state')]
  param (
    [Parameter(Mandatory)]
    [ValidateSet(
      'FileIsReadOnly'
      , 'ItemAlreadyExists'
      , 'ItemNotFound'
    )]
    [string]
    $ErrorId,
    [string]
    $TargetObject
  )
  switch -Exact -CaseSensitive ($ErrorId) {
    'FileIsReadOnly' {
      return [ErrorRecord]::new(
        [IOException]::new("$($TargetObject.FullName) is read-only.")
        , 'FileIsReadOnly'
        , [ErrorCategory]::PermissionDenied
        , $TargetObject
      )
    }
    'ItemAlreadyExists' {
      return [ErrorRecord]::new(
        [IOException]::new("$TargetObject already exists. Use -Force to overwrite the file.")
        , 'ItemAlreadyExists'
        , [ErrorCategory]::ResourceExists
        , $TargetObject
      )
    }
    'ItemNotFound' {
      return [ErrorRecord]::new(
        [ItemNotFoundException]::new("$TargetObject not found.")
        , 'ItemNotFound'
        , [ErrorCategory]::ObjectNotFound
        , $TargetObject
      )
    }
    default {
      throw [ArgumentException]::new("Invalid: $ErrorId", 'ErrorId')
    }
  }
}
