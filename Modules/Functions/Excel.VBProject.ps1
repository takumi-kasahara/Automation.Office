using module .\VBProject.psm1
using namespace System.IO
using namespace System.Text

Set-StrictMode -Version Latest

function Export-WorkbookVBProject {
  <#
  .SYNOPSIS
    Exports VBA project metadata and components from an Excel workbook.

  .DESCRIPTION
    Opens a file and exports references and components into a unified `VBProject.json` format.
    The companion component folder is created next to the destination JSON unless `-ComponentRoot` is specified.

  .PARAMETER Path
    Specifies the workbook path literally. Wildcards are not interpreted.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER Destination
    Specifies the export file path for `VBProject.json`.

  .PARAMETER ComponentRoot
    Specifies the directory path where component files are exported.
    When omitted, the directory is derived from `-Destination` by removing its extension.

  .PARAMETER Force
    Overrides read-only destination file attributes.

  .PARAMETER NoClobber
    Produces an error if -Destination already exists.
    If omitted, existing output is overwritten.

  .EXAMPLE
    ```powershell
    Export-WorkbookVBProject -Path "$env:TEMP\Book.xlsm" -Destination "$env:TEMP\VBProject.json"
    ```

    Exports VBA project metadata and components from an Excel workbook to VBProject.json and creates a companion component folder.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Export-WorkbookVBProject -Path "$env:TEMP\ProtectedBook.xlsm" -PasswordToOpen $password -Destination "$env:TEMP\VBProject.json"
    ```

    Exports VBA project from a workbook protected with an open password.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Export-WorkbookVBProject -Path "$env:TEMP\ProtectedBook.xlsm" -PasswordToModify $password -Destination "$env:TEMP\VBProject.json"
    ```

    Exports VBA project from a workbook protected with a modify password.

  .EXAMPLE
    ```powershell
    Export-WorkbookVBProject -Path "$env:TEMP\Book.xlsm" -Destination "$env:TEMP\VBProject.json" -WhatIf
    ```

    Shows what would happen if the command were executed without actually exporting the VBA project.
  #>
  [CmdletBinding(SupportsShouldProcess)]
  [OutputType([System.IO.FileInfo])]
  param (
    [Alias('FilePath', 'FullName')]
    [Parameter(Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]
    $Path,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [Parameter(Mandatory)]
    [ValidateScript({ (Test-Path -LiteralPath $_ -IsValid) -and -not (Test-Path -LiteralPath $_ -PathType Container) })]
    [string]
    $Destination,
    [string]
    $ComponentRoot,
    [switch]
    $Force,
    [switch]
    $NoClobber
  )
  process {
    if (-not (($Force -and -not $WhatIfPreference) -or $PSCmdlet.ShouldProcess($Path, "Export VBProject to $Destination"))) {
      return
    }
    $app = New-WorkbookObject
    $arguments = @{
      Destination   = $Destination
      ComponentRoot = $ComponentRoot
      Force         = $Force
      NoClobber     = $NoClobber
    }
    try {
      Open-WorkbookFile -Application $app -Path $Path -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -ReadOnly -Action {
        param (
          [Microsoft.Office.Interop.Excel.Workbook]
          $Workbook
        )
        return Export-VBProject -VBProject $Workbook.VBProject @arguments
      }
    } finally {
      try {
        if ($app) {
          $app.Quit()
        }
      } finally {
        Get-Variable |
        Where-Object -Property Value -Is [__ComObject] |
        Clear-Variable -Force -WhatIf:$false -Confirm:$false
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
      }
    }
  }
}
function Import-WorkbookVBProject {
  <#
  .SYNOPSIS
    Imports VBA project metadata and components into an Excel workbook.

  .DESCRIPTION
    Opens a file and imports references and components from unified `VBProject.json` format.

  .PARAMETER Path
    Specifies the workbook path literally. Wildcards are not interpreted.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER Source
    Specifies the source file path for `VBProject.json`.

  .PARAMETER Force
    Forces import processing when a file is marked as read-only recommended.

  .EXAMPLE
    ```powershell
    Import-WorkbookVBProject -Path "$env:TEMP\Book.xlsm" -Source "$env:TEMP\VBProject.json"
    ```

    Imports VBA project from JSON file to Excel workbook.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Import-WorkbookVBProject -Path "$env:TEMP\Book.xlsm" -Source "$env:TEMP\VBProject.json" -PasswordToOpen $password
    ```

    Imports into workbook protected with an open password.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Import-WorkbookVBProject -Path "$env:TEMP\Book.xlsm" -Source "$env:TEMP\VBProject.json" -PasswordToModify $password
    ```

    Imports into workbook protected with a modify password.

  .NOTES
    If a file is read-only recommended and -Force is not specified, the cmdlet throws an exception.
  #>
  [CmdletBinding(SupportsShouldProcess)]
  [OutputType([void])]
  param (
    [Alias('FilePath', 'FullName')]
    [Parameter(Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]
    $Path,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]
    $Source,
    [switch]
    $Force
  )
  process {
    if (-not (($Force -and -not $WhatIfPreference) -or $PSCmdlet.ShouldProcess($Path, "Import VBProject from $Source"))) {
      return
    }
    if ((Get-Item -LiteralPath $Path -Force).IsReadOnly) {
      $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $Path))
    }
    $app = New-WorkbookObject
    try {
      Open-WorkbookFile -Application $app -Path $Path -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Force:$Force -Action {
        param (
          [Microsoft.Office.Interop.Excel.Workbook]
          $Workbook
        )
        if ($Workbook.ReadOnly) {
          $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $Path))
        }
        Import-VBProject -VBProject $Workbook.VBProject -Source $Source -TargetExe 'EXCEL.EXE'
        $Workbook.Save()
      }
    } finally {
      try {
        if ($app) {
          $app.Quit()
        }
      } finally {
        Get-Variable |
        Where-Object -Property Value -Is [__ComObject] |
        Clear-Variable -Force -WhatIf:$false -Confirm:$false
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
      }
    }
  }
}
