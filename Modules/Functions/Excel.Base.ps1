using assembly Microsoft.Office.Interop.Excel
using module .\Base.psm1
using namespace Microsoft.Office.Interop.Excel
using namespace System.Diagnostics.CodeAnalysis
using namespace System.IO
using namespace System.Management.Automation
using namespace System.Net
using namespace System.Runtime.InteropServices

Set-StrictMode -Version Latest

#region Private
function New-WorkbookObject {
  [CmdletBinding()]
  [OutputType([__ComObject])]
  [SuppressMessage('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Function creates a new COM object for Excel application and does not change persistent state')]
  param ()
  # https://learn.microsoft.com/en-us/office/vba/api/excel.application(object)
  while ($true) {
    try {
      $app = New-Object -ComObject Excel.Application
      if ($app -and $app.hWnd) {
        break
      }
    } catch [COMException] {
      Write-Warning -Message $_.Exception.Message
    }
    Start-Sleep -Milliseconds 100
  }
  try {
    $app.DisplayAlerts = $false
    $app.Visible = $false
    $app.EnableEvents = $false
    $app.ScreenUpdating = $false
    return $app
  } catch {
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
    $PSCmdlet.ThrowTerminatingError($_)
  } finally {
    Get-Variable |
    Where-Object -Property Value -Is [__ComObject] |
    Clear-Variable -Force -WhatIf:$false -Confirm:$false
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
  }
}
#endregion
#region Public
function Get-ExcelVersionInfo {
  <#
  .SYNOPSIS
    Retrieves the version information of the Excel application.

  .DESCRIPTION
    Returns the FileVersionInfo object for the Excel executable (EXCEL.EXE) located in the Excel installation directory.
    This helps determine which version of Excel is currently installed and available for automation.

  .NOTES
    Requires Excel to be installed and accessible via COM automation.
  #>
  [CmdletBinding()]
  [OutputType([System.Diagnostics.FileVersionInfo])]
  param ()
  (New-WorkbookObject).Path | Join-Path -ChildPath 'EXCEL.EXE' | Get-Item | Select-Object -ExpandProperty VersionInfo
}
function New-Workbook {
  <#
  .SYNOPSIS
    Creates a new Excel workbook file.

  .DESCRIPTION
    Creates a file at the specified path by automating Excel through COM.
    If the destination file already exists, the command stops unless `-Force` is specified.

  .PARAMETER Path
    Specifies the destination path of the workbook file to create.
    This parameter does not support wildcards because it represents a new file path.

  .PARAMETER FileFormat
    Specifies the Excel file format used when saving the workbook.
    The default value is `xlWorkbookDefault`.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER ReadOnlyRecommended
    Saves the workbook with the read-only recommended flag set.
    When this switch is specified, Excel recommends that users open the workbook as read-only.

  .PARAMETER Force
    Overwrites an existing file at `-Path`.
    Without this switch, the cmdlet stops when the destination file already exists.

  .PARAMETER Hidden
    Saves the workbook with its window hidden.
    When specified, the file stores the hidden window state and opens without showing a window.

  .PARAMETER RemovePersonalInformation
    Removes personal information from the new workbook file.

  .PARAMETER Initialize
    Specifies a script block to initialize the workbook before saving.
    The script block receives the workbook object as its first argument.

  .EXAMPLE
    ```powershell
    New-Workbook -Path "$env:TEMP\Book.xlsx"
    ```

    Creates a new workbook.

  .EXAMPLE
    ```powershell
    New-Workbook -Path "$env:TEMP\Book.xlsm" -FileFormat xlOpenXMLWorkbookMacroEnabled -Force
    ```

    Creates or overwrites a macro-enabled workbook.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    New-Workbook -Path "$env:TEMP\Book.xlsx" -PasswordToOpen $password
    ```

    Creates a file protected with an open password.

  .EXAMPLE
    ```powershell
    New-Workbook -Path "$env:TEMP\Book.xlsx" -Hidden
    ```

    Creates a workbook whose window stays hidden when opened.

  .EXAMPLE
    ```powershell
    New-Workbook -Path "$env:TEMP\Book.xlsx" -ReadOnlyRecommended
    ```

    Creates a file that recommends opening as read-only.

  .EXAMPLE
    ```powershell
    New-Workbook -Path "$env:TEMP\Book.xlsx" -Initialize {
      param ($Workbook)
      $Workbook.Sheets.Item(1).Name = 'Data'
    }
    ```

    Creates a workbook and renames the first worksheet.
  #>
  [CmdletBinding(SupportsShouldProcess)]
  [OutputType([System.IO.FileInfo])]
  param (
    [Alias('FullName')]
    [Parameter(Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [ValidateScript({ (Test-Path -LiteralPath $_ -IsValid) -and -not (Test-Path -LiteralPath $_ -PathType Container) })]
    [string]
    $Path,
    # https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.xlfileformat?view=excel-pia
    [Microsoft.Office.Interop.Excel.XlFileFormat]
    $FileFormat = [Microsoft.Office.Interop.Excel.XlFileFormat]::xlOpenXMLWorkbook,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [switch]
    $ReadOnlyRecommended,
    [switch]
    $Force,
    [switch]
    $Hidden,
    [switch]
    $RemovePersonalInformation,
    [ScriptBlock]
    $Initialize
  )
  process {
    $passwordToOpenString = if ($null -eq $PasswordToOpen) {
      [type]::Missing
    } else {
      [NetworkCredential]::new([string]::Empty, $PasswordToOpen).Password
    }
    $passwordToModifyString = if ($null -eq $PasswordToModify) {
      [type]::Missing
    } else {
      [NetworkCredential]::new([string]::Empty, $PasswordToModify).Password
    }
    $resolved = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $exists = Test-Path -LiteralPath $resolved
    if ($exists -and -not $Force) {
      $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'ItemAlreadyExists' -TargetObject $resolved))
    }
    $action = if ($exists) {
      'Overwrite Excel file'
    } else {
      'Create Excel file'
    }
    if (-not (($Force -and -not $WhatIfPreference) -or $PSCmdlet.ShouldProcess($resolved, $action))) {
      return
    }
    if ($exists) {
      Remove-Item -LiteralPath $resolved -Force -WhatIf:$WhatIfPreference -Confirm:$false
    }
    $app = New-WorkbookObject
    try {
      # https://learn.microsoft.com/en-us/office/vba/api/excel.workbooks.add
      $workbook = $app.Workbooks.Add()
      try {
        if ($Hidden) {
          for ($i = 1; $i -le $workbook.Windows.Count; $i++) {
            $workbook.Windows($i).Visible = $false
          }
        }
        if ($RemovePersonalInformation) {
          $workbook.RemovePersonalInformation = $true
        }
        if ($Initialize) {
          & $Initialize $workbook
        }
        # https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.saveas
        $workbook.SaveAs(
          $resolved                        # FileName
          , $FileFormat                    # FileFormat
          , $passwordToOpenString          # Password
          , $passwordToModifyString        # WriteResPassword
          , $ReadOnlyRecommended.IsPresent # ReadOnlyRecommended
        )
        return Get-Item -LiteralPath $resolved -Force
      } finally {
        $workbook.Close()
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
function Open-Workbook {
  <#
  .SYNOPSIS
    Opens an Excel workbook file.

  .DESCRIPTION
    Opens a workbook file by automating Excel through COM.

  .PARAMETER Path
    Specifies the path to the workbook file to open.
    This parameter does not support wildcards because it represents an existing file path.

  .PARAMETER Application
    Specifies the Excel Application COM object to use for opening the workbook.
    If not specified, a new Excel Application object is created automatically.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER ReadOnly
    Opens the workbook in read-only mode.

  .PARAMETER Force
    Ignores the read-only recommended flag when opening the workbook.

  .PARAMETER Action
    Specifies a script block to execute with the opened workbook.
    The script block receives the workbook object as its first argument.
    When this parameter is specified, the workbook is automatically closed after the action completes.

  .EXAMPLE
    ```powershell
    Open-Workbook -Path "$env:TEMP\Book.xlsx"
    ```

    Opens a workbook and returns the workbook object.

  .EXAMPLE
    ```powershell
    Open-Workbook -Path "$env:TEMP\Book.xlsx" -Action {
      param ($Workbook)
      $Workbook.Sheets.Item(1).Name = 'Sheet1'
    }
    ```

    Opens a workbook, renames the first worksheet, and closes the workbook.

  .EXAMPLE
    ```powershell
    $app = New-WorkbookObject
    Open-Workbook -Application $app -Path "$env:TEMP\Book.xlsx" -Action {
      param ($Workbook)
      $Workbook.Sheets.Item(1).Name = 'Sheet1'
    }
    $app.Quit()
    ```

    Opens a workbook using an existing Excel Application object.
  #>
  [CmdletBinding()]
  [OutputType([__ComObject])]
  param (
    [Alias('FullName')]
    [Parameter(Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]
    $Path,
    [__ComObject]
    $Application,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [switch]
    $ReadOnly,
    [switch]
    $Force,
    [ScriptBlock]
    $Action
  )
  process {
    $app = if ($Application) {
      $Application
    } else {
      New-WorkbookObject
    }
    $shouldDisposeApp = -not $Application
    try {
      $resolved = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
      $passwordToOpenString = if ($null -eq $PasswordToOpen) {
        [type]::Missing
      } else {
        [NetworkCredential]::new([string]::Empty, $PasswordToOpen).Password
      }
      $passwordToModifyString = if ($null -eq $PasswordToModify) {
        [type]::Missing
      } else {
        [NetworkCredential]::new([string]::Empty, $PasswordToModify).Password
      }
      $dialogSuppressor = Start-DialogSuppressor -TargetExe 'EXCEL.EXE'
      try {
        # https://learn.microsoft.com/en-us/office/vba/api/excel.application.automationsecurity
        $app.AutomationSecurity = [Microsoft.Office.Core.MsoAutomationSecurity]::msoAutomationSecurityForceDisable
        # https://learn.microsoft.com/en-us/office/vba/api/excel.workbooks.open
        $file = $app.Workbooks.Open(
          $resolved                 # FileName
          , [type]::Missing         # UpdateLinks
          , $ReadOnly.IsPresent     # ReadOnly
          , [type]::Missing         # Format
          , $passwordToOpenString   # Password
          , $passwordToModifyString # WriteResPassword
          , $Force.IsPresent        # IgnoreReadOnlyRecommended
        )
        try {
          if ($Action) {
            return & $Action $file
          }
        } finally {
          $file.Close()
        }
      } finally {
        try {
          if ($dialogSuppressor) {
            Stop-DialogSuppressor -Job $dialogSuppressor
          }
        } finally {
          Get-Variable |
          Where-Object -Property Value -Is [__ComObject] |
          Clear-Variable -Force -WhatIf:$false -Confirm:$false
          [GC]::Collect()
          [GC]::WaitForPendingFinalizers()
        }
      }
    } finally {
      if ($shouldDisposeApp -and $app) {
        $app.Quit()
        Get-Variable |
        Where-Object -Property Value -Is [__ComObject] |
        Clear-Variable -Force -WhatIf:$false -Confirm:$false
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
      }
    }
  }
}
function Get-Workbook {
  <#
  .SYNOPSIS
    Gets workbook file properties.

  .DESCRIPTION
    Opens one or more workbooks and returns file properties as a `PSCustomObject`.
    Some properties are skipped with a warning at every depth because their getters can block automation.

  .PARAMETER Path
    Specifies workbook paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies workbook paths literally. Wildcards are not interpreted.

  .PARAMETER Name
    Filters returned properties by name. If not specified, all properties are returned.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER Depth
    Specifies the number of nested COM object levels to retrieve.

  .EXAMPLE
    ```powershell
    Get-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -Name SaveLinkValues
    ```

    Gets the `SaveLinkValues` workbook property from a file.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Get-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToOpen $password -Name SaveLinkValues
    ```

    Gets file properties from a file protected with an open password.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Get-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToModify $password -Name SaveLinkValues
    ```

    Gets file properties from a file protected with a modify password.

  .EXAMPLE
    ```powershell
    Get-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -Depth 2
    ```

    Gets file properties including nested COM object properties up to 2 levels deep.

  .NOTES
    If a file cannot be opened (for example, incorrect password), the cmdlet throws an error record and continues processing remaining items.
  #>
  [CmdletBinding(DefaultParameterSetName = 'PathSet')]
  [OutputType([PSCustomObject])]
  [SuppressMessage('PSReviewUnusedParameter', 'Name', Justification = 'Parameter is used inside the ScriptBlock')]
  [SuppressMessage('PSReviewUnusedParameter', 'Depth', Justification = 'Parameter is used inside the ScriptBlock')]
  param (
    [Parameter(Mandatory, ParameterSetName = 'PathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'LiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string[]]
    $LiteralPath,
    [Parameter(Position = 1)]
    [ValidateCount(1, [int]::MaxValue)]
    [string[]]
    $Name,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [ValidateRange(0, [int]::MaxValue)]
    [int]
    $Depth = 0
  )
  begin {
    $app = New-WorkbookObject
  }
  process {
    try {
      $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
        'PathSet' {
          Get-Item -Path $Path -Force
        }
        'LiteralPathSet' {
          Get-Item -LiteralPath $LiteralPath -Force
        }
      }
      $items |
      ForEach-Object {
        Open-Workbook -Application $app -Path $_.FullName -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -ReadOnly -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          return Get-FileProperty -InputObject $Workbook -Name $Name -Depth $Depth
        }
      }
    } catch {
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
      $PSCmdlet.ThrowTerminatingError($_)
    }
  }
  end {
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
function Set-Workbook {
  <#
  .SYNOPSIS
    Sets workbook file properties.

  .DESCRIPTION
    Opens one or more workbooks and updates workbook file properties.

  .PARAMETER Path
    Specifies workbook paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies workbook paths literally. Wildcards are not interpreted.

  .PARAMETER Name
    Specifies the workbook property name to update.

  .PARAMETER Value
    Specifies the value assigned to the property.

  .PARAMETER InputObject
    Specifies a `PSObject` whose properties are mapped to workbook property names and values.
    Use this parameter to update multiple properties at once.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER PassThru
    Returns the updated workbook property object when specified.

  .PARAMETER Force
    Forces update processing when a file is marked as read-only recommended.

  .EXAMPLE
    ```powershell
    Set-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -Name Final -Value $true
    ```

    Sets a single workbook property.

  .EXAMPLE
    ```powershell
    Set-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -InputObject ([PSCustomObject]@{ Final = $true })
    ```

    Updates multiple workbook properties in a single call.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Set-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -Name Final -Value $true -PasswordToOpen $password -Force
    ```

    Updates file properties on a protected workbook.

  .EXAMPLE
    ```powershell
    Set-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -Name Final -Value $true -PassThru
    ```

    Updates the property and returns the updated value.
  #>
  [CmdletBinding(DefaultParameterSetName = 'ValuePathSet', SupportsShouldProcess)]
  [OutputType([PSCustomObject], [void])]
  [SuppressMessage('PSReviewUnusedParameter', 'PassThru', Justification = 'Parameter is used inside the ScriptBlock')]
  param (
    [Parameter(Mandatory, ParameterSetName = 'ValuePathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [Parameter(Mandatory, ParameterSetName = 'PSObjectPathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'ValueLiteralPathSet', ValueFromPipelineByPropertyName)]
    [Parameter(Mandatory, ParameterSetName = 'PSObjectLiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string[]]
    $LiteralPath,
    [Parameter(Mandatory, ParameterSetName = 'ValuePathSet', Position = 1, ValueFromPipeline)]
    [Parameter(Mandatory, ParameterSetName = 'ValueLiteralPathSet', Position = 1, ValueFromPipeline)]
    [ValidateNotNullOrEmpty()]
    [string]
    $Name,
    [Parameter(Mandatory, ParameterSetName = 'ValuePathSet', Position = 2)]
    [Parameter(Mandatory, ParameterSetName = 'ValueLiteralPathSet', Position = 2)]
    [object]
    $Value,
    [Parameter(Mandatory, ParameterSetName = 'PSObjectPathSet', Position = 1, ValueFromPipeline)]
    [Parameter(Mandatory, ParameterSetName = 'PSObjectLiteralPathSet', Position = 1, ValueFromPipeline)]
    [PSObject]
    $InputObject,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [switch]
    $PassThru,
    [switch]
    $Force
  )
  begin {
    $app = New-WorkbookObject
  }
  process {
    try {
      $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
        { $_ -in 'ValuePathSet', 'PSObjectPathSet' } {
          Get-Item -Path $Path -Force
        }
        { $_ -in 'ValueLiteralPathSet', 'PSObjectLiteralPathSet' } {
          Get-Item -LiteralPath $LiteralPath -Force
        }
      }
      $items |
      ForEach-Object {
        $item = $_
        $properties = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
          { $_ -in 'ValuePathSet', 'ValueLiteralPathSet' } {
            [PSCustomObject]@{ $Name = $Value }
          }
          { $_ -in 'PSObjectPathSet', 'PSObjectLiteralPathSet' } {
            $InputObject
          }
        }
        $target = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
          { $_ -in 'ValuePathSet', 'ValueLiteralPathSet' } {
            "Item: $($item.FullName) Property: $Name Value: $Value"
          }
          { $_ -in 'PSObjectPathSet', 'PSObjectLiteralPathSet' } {
            "Item: $($item.FullName) Properties: $($InputObject.PSObject.Properties.Name -join ', ')"
          }
        }
        if (-not (($Force -and -not $WhatIfPreference) -or $PSCmdlet.ShouldProcess($target, 'Set FileProperty'))) {
          return
        }
        if ($item.IsReadOnly) {
          $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
        }
        $parameterSetName = $PSCmdlet.ParameterSetName
        Open-Workbook -Application $app -Path $item.FullName -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Force:$Force -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          if ($Workbook.ReadOnly) {
            $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
          }
          $Workbook.Saved = -not (Set-FileProperty -InputObject $Workbook -Properties $properties)
          if (-not $Workbook.Saved) {
            $Workbook.Save()
          }
          if ($PassThru) {
            switch -Exact -CaseSensitive ($parameterSetName) {
              { $_ -in 'ValuePathSet', 'ValueLiteralPathSet' } {
                return Get-FileProperty -InputObject $Workbook -Name $Name
              }
              { $_ -in 'PSObjectPathSet', 'PSObjectLiteralPathSet' } {
                return Get-FileProperty -InputObject $Workbook -Name $InputObject.PSObject.Properties.Name
              }
            }
          }
        }
      }
    } catch {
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
      $PSCmdlet.ThrowTerminatingError($_)
    }
  }
  end {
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
function Test-WorkbookExtension {
  <#
  .SYNOPSIS
    Checks whether the specified file paths are Excel-compatible documents.

  .DESCRIPTION
    Returns `$true` when any supplied path points to an existing file with a supported Excel extension.
    Supports wildcard input through `-Path` and exact paths through `-LiteralPath`.

  .PARAMETER Path
    Specifies one or more file paths to evaluate. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies one or more exact file paths to evaluate.

  .EXAMPLE
    ```powershell
    Test-WorkbookExtension -LiteralPath "$env:TEMP\Book.xlsx"
    ```

    Returns true when the specified file exists and has a supported Excel extension.

  .EXAMPLE
    ```powershell
    Test-WorkbookExtension -LiteralPath "$env:TEMP\Book.xlsx"
    ```

    Returns true when the exact file path exists and is recognized as a Excel workbook.

  .EXAMPLE
    ```powershell
    Test-WorkbookExtension -Path "$env:TEMP\*.txt"
    ```

    Returns false when matched files do not use a supported Excel extension.

  .OUTPUTS
    System.Boolean
      Returns `$true` if a supported Excel file exists; otherwise, returns `$false`.
  #>
  [CmdletBinding(DefaultParameterSetName = 'PathSet')]
  [OutputType([bool])]
  param (
    [Parameter(Mandatory, ParameterSetName = 'PathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'LiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -IsValid })]
    [string[]]
    $LiteralPath
  )
  process {
    try {
      $items = @(
        switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
          'PathSet' {
            Get-Item -Path $Path -Force
          }
          'LiteralPathSet' {
            Get-Item -LiteralPath $LiteralPath -Force
          }
        }
      )
    } catch [ItemNotFoundException] {
      return $false
    }
    return @(
      $items |
      Where-Object {
        if (-not (Test-Path -LiteralPath $_ -PathType Leaf)) {
          return $false
        }
        return [Path]::GetExtension($_.FullName) -imatch '^\.(ods|xl|xla|xlam|xlm|xls|xlsb|xlsm|xlsx|xlt|xltm|xltx|xlw)$'
      }
    ).Count -gt 0
  }
}
function Get-WorkbookName {
  <#
  .SYNOPSIS
    Gets defined name properties from a workbook.

  .DESCRIPTION
    Opens one or more workbooks and returns items from the workbook's `Names` collection as `PSCustomObject` objects.
    Each returned object represents a defined name in the workbook.

  .PARAMETER Path
    Specifies workbook paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies workbook paths literally. Wildcards are not interpreted.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER Depth
    Specifies the number of nested COM object levels to retrieve.

  .EXAMPLE
    ```powershell
    Get-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx"
    ```

    Gets all defined names from a file.

  .EXAMPLE
    ```powershell
    Get-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -Name MyName
    ```

    Gets the defined name named `MyName` from a file.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Get-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToOpen $password -Name MyName
    ```

    Gets a defined name from a file protected with an open password.

  .NOTES
    If a file cannot be opened (for example, incorrect password), the cmdlet throws an error record and continues processing remaining items.

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.names
  #>
  [CmdletBinding(DefaultParameterSetName = 'PathSet')]
  [SuppressMessage('PSReviewUnusedParameter', 'Depth', Justification = 'Parameter is used inside the ScriptBlock')]
  [OutputType([PSCustomObject])]
  param (
    [Parameter(Mandatory, ParameterSetName = 'PathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'LiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string[]]
    $LiteralPath,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [ValidateRange(0, [int]::MaxValue)]
    [int]
    $Depth = 0
  )
  begin {
    $app = New-WorkbookObject
  }
  process {
    try {
      $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
        'PathSet' {
          Get-Item -Path $Path -Force
        }
        'LiteralPathSet' {
          Get-Item -LiteralPath $LiteralPath -Force
        }
      }
      $items |
      ForEach-Object {
        Open-Workbook -Application $app -Path $_.FullName -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -ReadOnly -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          return Get-FileProperty -InputObject $Workbook.Names -Name '_NewEnum' -Depth ($Depth + 1)
        }
      }
    } catch {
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
      $PSCmdlet.ThrowTerminatingError($_)
    }
  }
  end {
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
function Set-WorkbookName {
  <#
  .SYNOPSIS
    Sets name properties in a workbook.

  .DESCRIPTION
    Opens one or more workbooks and updates defined names in the workbook's `Names` collection.
    Use `-Index` and `-RefersTo` to set a single name.
    Use `-InputObject` to set multiple names in one operation.
    By default, read-only items and read-only recommended files throw an exception.
    Use `-Force` to ignore the read-only recommended flag when opening a file.

  .PARAMETER Path
    Specifies workbook paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies workbook paths literally. Wildcards are not interpreted.

  .PARAMETER Index
    Specifies the name or index of the defined name to set.

  .PARAMETER RefersTo
    Specifies the reference assigned to the defined name.
    The reference is passed to `Names.Add` / `Name.RefersTo` as the `RefersTo` argument.

  .PARAMETER InputObject
    Specifies a `PSObject` whose properties are mapped to defined name names and references.
    Use this parameter to set multiple names at once.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER PassThru
    Returns the updated defined name objects when specified.

  .PARAMETER Force
    Forces update processing when a file is marked as read-only recommended.

  .EXAMPLE
    ```powershell
    Set-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -RefersTo MyName -RefersTo "=Sheet1!$A$1"
    ```

    Sets a single defined name by name.

  .EXAMPLE
    ```powershell
    Set-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -Index 1 -RefersTo "=Sheet1!$A$1"
    ```

    Sets a single defined name by index.

  .EXAMPLE
    ```powershell
    Set-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -InputObject ([PSCustomObject]@{ MyName = "=Sheet1!$A$1" })
    ```

    Updates multiple defined names in a single call.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Set-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -RefersTo MyName -RefersTo "=Sheet1!$A$1" -PasswordToOpen $password -Force
    ```

    Updates a defined name on a protected workbook.

  .EXAMPLE
    ```powershell
    Set-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -RefersTo MyName -RefersTo "=Sheet1!$A$1" -PassThru
    ```

    Updates the defined name and returns the updated object.

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.names
  #>
  [CmdletBinding(DefaultParameterSetName = 'ValuePathSet', SupportsShouldProcess)]
  [OutputType([PSCustomObject], [void])]
  [SuppressMessage('PSReviewUnusedParameter', 'PassThru', Justification = 'Parameter is used inside the ScriptBlock')]
  param (
    [Parameter(Mandatory, ParameterSetName = 'ValuePathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [Parameter(Mandatory, ParameterSetName = 'PSObjectPathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'ValueLiteralPathSet', ValueFromPipelineByPropertyName)]
    [Parameter(Mandatory, ParameterSetName = 'PSObjectLiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string[]]
    $LiteralPath,
    [Parameter(ParameterSetName = 'ValuePathSet', Position = 1)]
    [Parameter(ParameterSetName = 'ValueLiteralPathSet', Position = 1)]
    [ValidateScript({ ($_ -is [int] -and $_ -gt 0) -or ($_ -is [string] -and -not [string]::IsNullOrWhiteSpace($_)) })]
    [object]
    $Index,
    [Parameter(ParameterSetName = 'ValuePathSet')]
    [Parameter(ParameterSetName = 'ValueLiteralPathSet')]
    [ValidateNotNullOrEmpty()]
    [string]
    $RefersTo,
    [Parameter(Mandatory, ParameterSetName = 'PSObjectPathSet', Position = 1)]
    [Parameter(Mandatory, ParameterSetName = 'PSObjectLiteralPathSet', Position = 1)]
    [PSObject]
    $InputObject,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [switch]
    $PassThru,
    [switch]
    $Force
  )
  begin {
    $app = New-WorkbookObject
  }
  process {
    try {
      $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
        { $_ -in 'ValuePathSet', 'PSObjectPathSet' } {
          Get-Item -Path $Path -Force
        }
        { $_ -in 'ValueLiteralPathSet', 'PSObjectLiteralPathSet' } {
          Get-Item -LiteralPath $LiteralPath -Force
        }
      }
      $items |
      ForEach-Object {
        $item = $_
        $pairs = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
          { $_ -in 'ValuePathSet', 'ValueLiteralPathSet' } {
            @{ Index = $Index; RefersTo = $RefersTo }
          }
          { $_ -in 'PSObjectPathSet', 'PSObjectLiteralPathSet' } {
            $InputObject.PSObject.Properties |
            ForEach-Object {
              @{ Index = $_.Name; RefersTo = $_.Value }
            }
          }
        }
        $target = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
          { $_ -in 'RefersToPathSet', 'RefersToLiteralPathSet' } {
            "Item: $($item.FullName) Index: $Index RefersTo: $RefersTo"
          }
          { $_ -in 'PSObjectPathSet', 'PSObjectLiteralPathSet' } {
            "Item: $($item.FullName) Names: $($InputObject.PSObject.Properties.Name -join ', ')"
          }
        }
        if (-not (($Force -and -not $WhatIfPreference) -or $PSCmdlet.ShouldProcess($target, 'Set WorkbookName'))) {
          return
        }
        if ($item.IsReadOnly) {
          $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
        }
        $parameterSetName = $PSCmdlet.ParameterSetName
        Open-Workbook -Application $app -Path $item.FullName -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Force:$Force -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          foreach ($pair in $pairs) {
            try {
              # https://learn.microsoft.com/en-us/office/vba/api/excel.names.item
              $Workbook.Names.Item($pair.Index).RefersTo = $pair.RefersTo
            } catch [COMException] {
              if ($pair.Index -is [int]) {
                # https://learn.microsoft.com/en-us/office/vba/api/excel.names.add
                $PSCmdlet.ThrowTerminatingError($_)
              }
              $Workbook.Names.Add($pair.Index, $pair.RefersTo)
            }
          }
          if (-not $Workbook.Saved) {
            $Workbook.Save()
          }
          if ($PassThru) {
            switch -Exact -CaseSensitive ($parameterSetName) {
              { $_ -in 'ValuePathSet', 'ValueLiteralPathSet' } {
                if ($Index) {
                  return Get-WorkbookName -LiteralPath $item.FullName -Index $Index
                }
              }
              { $_ -in 'PSObjectPathSet', 'PSObjectLiteralPathSet' } {
                return Get-WorkbookName -LiteralPath $item.FullName -Index $InputObject.PSObject.Properties.Name
              }
            }
          }
        }
      }
    } catch {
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
      $PSCmdlet.ThrowTerminatingError($_)
    }
  }
  end {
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
function Remove-WorkbookName {
  <#
  .SYNOPSIS
    Removes name properties from a workbook.

  .DESCRIPTION
    Opens one or more workbooks and removes defined names from the workbook's `Names` collection.
    Use `-Index` or `-Name` to specify the name to remove; both cannot be specified at the same time.
    Calls `Name.Delete` on the matching name.
    By default, read-only items and read-only recommended files throw an exception.
    Use `-Force` to ignore the read-only recommended flag when opening a file.

  .PARAMETER Path
    Specifies workbook paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies workbook paths literally. Wildcards are not interpreted.

  .PARAMETER Index
    Specifies the name or index of the defined name to remove.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER Force
    Forces removal processing when a file is marked as read-only recommended.

  .EXAMPLE
    ```powershell
    Remove-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -Name MyName
    ```

    Removes the defined name named `MyName` from a file.

  .EXAMPLE
    ```powershell
    Remove-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -Index 1
    ```

    Removes the first defined name from a file.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Remove-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -Name MyName -PasswordToOpen $password -Force
    ```

    Removes a defined name from a protected workbook.

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.name.delete
  #>
  [CmdletBinding(DefaultParameterSetName = 'PathSet', SupportsShouldProcess)]
  param (
    [Parameter(Mandatory, ParameterSetName = 'PathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'LiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string[]]
    $LiteralPath,
    [ValidateCount(1, [int]::MaxValue)]
    [ValidateScript({ ($_ -is [int] -and $_ -gt 0) -or ($_ -is [string] -and -not [string]::IsNullOrWhiteSpace($_)) })]
    [object[]]
    $Index,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [switch]
    $Force
  )
  begin {
    $app = New-WorkbookObject
  }
  process {
    try {
      $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
        'PathSet' {
          Get-Item -Path $Path -Force
        }
        'LiteralPathSet' {
          Get-Item -LiteralPath $LiteralPath -Force
        }
      }
      $items |
      ForEach-Object {
        $item = $_
        $target = "Item: $($item.FullName) Index: $Index"
        if (-not (($Force -and -not $WhatIfPreference) -or $PSCmdlet.ShouldProcess($target, 'Remove WorkbookName'))) {
          return
        }
        if ($item.IsReadOnly) {
          $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
        }
        Open-Workbook -Application $app -Path $item.FullName -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Force:$Force -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          if ($Workbook.ReadOnly) {
            $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
          }
          $Index |
          Sort-Object -Descending -Unique |
          ForEach-Object {
            try {
              $Workbook.Names.Item($_).Delete()
            } catch [COMException] {
              Write-Warning -Message $_.Exception.Message
            }
          }
          if (-not $Workbook.Saved) {
            $Workbook.Save()
          }
        }
      }
    } catch {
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
      $PSCmdlet.ThrowTerminatingError($_)
    }
  }
  end {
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
function Get-Worksheet {
  <#
  .SYNOPSIS
    Gets worksheet properties from a workbook.

  .DESCRIPTION
    Opens one or more workbooks and returns worksheet properties as a `PSCustomObject`.

  .PARAMETER Path
    Specifies workbook paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies workbook paths literally. Wildcards are not interpreted.

  .PARAMETER Index
    Specifies the name or index of the worksheet to return.
    If a single name or index is specified, a single worksheet is returned.
    If multiple names or indexes are specified, an array of worksheets is returned.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER Depth
    Specifies the number of nested COM object levels to retrieve.

  .EXAMPLE
    ```powershell
    Get-Worksheet -LiteralPath "$env:TEMP\Book.xlsx"
    ```

    Gets all worksheets from a file.

  .EXAMPLE
    ```powershell
    Get-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -Index Sheet1
    ```

    Gets the worksheet named `Sheet1` from a file.

  .EXAMPLE
    ```powershell
    Get-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -Index 1
    ```

    Gets the first worksheet from a file.

  .EXAMPLE
    ```powershell
    Get-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -Index 1, 2
    ```

    Gets the first and second worksheets from a file.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Get-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToOpen $password
    ```

    Gets worksheet properties from a file protected with an open password.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Get-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToModify $password
    ```

    Gets worksheet properties from a file protected with a modify password.

  .NOTES
    If a file cannot be opened (for example, incorrect password), the cmdlet throws an error record and continues processing remaining items.

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.worksheets

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.Sheets
  #>
  [CmdletBinding(DefaultParameterSetName = 'PathSet')]
  [SuppressMessage('PSReviewUnusedParameter', 'Index', Justification = 'Parameter is used inside the ScriptBlock')]
  [SuppressMessage('PSReviewUnusedParameter', 'Depth', Justification = 'Parameter is used inside the ScriptBlock')]
  [OutputType([PSCustomObject])]
  param (
    [Parameter(Mandatory, ParameterSetName = 'PathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'LiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string[]]
    $LiteralPath,
    [Parameter(Position = 1)]
    [ValidateCount(1, [int]::MaxValue)]
    [ValidateScript({ ($_ -is [int] -and $_ -gt 0) -or ($_ -is [string] -and -not [string]::IsNullOrWhiteSpace($_)) })]
    [object[]]
    $Index,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [int]
    $Depth = 0
  )
  begin {
    $app = New-WorkbookObject
  }
  process {
    try {
      $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
        'PathSet' {
          Get-Item -Path $Path -Force
        }
        'LiteralPathSet' {
          Get-Item -LiteralPath $LiteralPath -Force
        }
      }
      $items |
      ForEach-Object {
        Open-Workbook -Application $app -Path $_.FullName -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -ReadOnly -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          if ($Index) {
            return $Index | ForEach-Object { Get-FileProperty -InputObject $Workbook.Sheets.Item($_) -Depth $Depth }
          }
          return Get-FileProperty -InputObject $Workbook.Sheets -Name '_NewEnum' -Depth ($Depth + 1)
        }
      }
    } catch {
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
      $PSCmdlet.ThrowTerminatingError($_)
    }
  }
  end {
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
function Set-Worksheet {
  <#
  .SYNOPSIS
    Sets worksheet properties in a workbook.

  .DESCRIPTION
    Opens one or more workbooks and updates worksheet properties.
    Use `-Index` and `-Value` to set a single property on a specific worksheet.
    Use `-InputObject` to set multiple properties in one operation.
    By default, read-only items throw an exception.
    Use `-Force` to ignore the read-only flag when opening a file.

  .PARAMETER Path
    Specifies workbook paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies workbook paths literally. Wildcards are not interpreted.

  .PARAMETER Index
    Specifies the name or index of the worksheet to update.

  .PARAMETER Value
    Specifies the value assigned to the property.

  .PARAMETER InputObject
    Specifies a `PSObject` whose properties are mapped to worksheet property names and values.
    Use this parameter to update multiple properties at once.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER Name
    Specifies the name of the worksheet property to update.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER PassThru
    Returns the updated worksheet property object when specified.

  .PARAMETER Force
    Forces update processing when a file is marked as read-only recommended.

  .EXAMPLE
    ```powershell
    Set-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -Name Final -Value $true
    ```

    Sets a single worksheet property on the first worksheet.

  .EXAMPLE
    ```powershell
    Set-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -Index 2 -Name Final -Value $true
    ```

    Sets a single worksheet property on the second worksheet.

  .EXAMPLE
    ```powershell
    Set-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -InputObject ([PSCustomObject]@{ Final = $true })
    ```

    Updates multiple worksheet properties in a single call.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Set-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -Name Final -Value $true -PasswordToOpen $password -Force
    ```

    Updates worksheet properties on a protected workbook.

  .EXAMPLE
    ```powershell
    Set-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -Name Final -Value $true -PassThru
    ```

    Updates the property and returns the updated value.
  #>
  [CmdletBinding(DefaultParameterSetName = 'ValuePathSet', SupportsShouldProcess)]
  [OutputType([PSCustomObject], [void])]
  [SuppressMessage('PSReviewUnusedParameter', 'Index', Justification = 'Parameter is used inside the ScriptBlock')]
  [SuppressMessage('PSReviewUnusedParameter', 'PassThru', Justification = 'Parameter is used inside the ScriptBlock')]
  param (
    [Parameter(Mandatory, ParameterSetName = 'ValuePathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [Parameter(Mandatory, ParameterSetName = 'PSObjectPathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'ValueLiteralPathSet', ValueFromPipelineByPropertyName)]
    [Parameter(Mandatory, ParameterSetName = 'PSObjectLiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string[]]
    $LiteralPath,
    [Parameter(Mandatory, Position = 1)]
    [ValidateScript({ ($_ -is [int] -and $_ -gt 0) -or ($_ -is [string] -and -not [string]::IsNullOrWhiteSpace($_)) })]
    [object]
    $Index,
    [Parameter(Mandatory, ParameterSetName = 'ValuePathSet', Position = 2, ValueFromPipeline)]
    [Parameter(Mandatory, ParameterSetName = 'ValueLiteralPathSet', Position = 2, ValueFromPipeline)]
    [ValidateNotNullOrEmpty()]
    [string]
    $Name,
    [Parameter(Mandatory, ParameterSetName = 'ValuePathSet', Position = 3)]
    [Parameter(Mandatory, ParameterSetName = 'ValueLiteralPathSet', Position = 3)]
    [object]
    $Value,
    [Parameter(Mandatory, ParameterSetName = 'PSObjectPathSet', Position = 2, ValueFromPipeline)]
    [Parameter(Mandatory, ParameterSetName = 'PSObjectLiteralPathSet', Position = 2, ValueFromPipeline)]
    [PSObject]
    $InputObject,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [switch]
    $PassThru,
    [switch]
    $Force
  )
  begin {
    $app = New-WorkbookObject
  }
  process {
    try {
      $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
        { $_ -in 'ValuePathSet', 'PSObjectPathSet' } {
          Get-Item -Path $Path -Force
        }
        { $_ -in 'ValueLiteralPathSet', 'PSObjectLiteralPathSet' } {
          Get-Item -LiteralPath $LiteralPath -Force
        }
      }
      $items |
      ForEach-Object {
        $item = $_
        $properties = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
          { $_ -in 'ValuePathSet', 'ValueLiteralPathSet' } {
            [PSCustomObject]@{ $Name = $Value }
          }
          { $_ -in 'PSObjectPathSet', 'PSObjectLiteralPathSet' } {
            $InputObject
          }
        }
        $target = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
          { $_ -in 'ValuePathSet', 'ValueLiteralPathSet' } {
            "Item: $($item.FullName) Property: $Name Value: $Value"
          }
          { $_ -in 'PSObjectPathSet', 'PSObjectLiteralPathSet' } {
            "Item: $($item.FullName) Properties: $($InputObject.PSObject.Properties.Name -join ', ')"
          }
        }
        if (-not (($Force -and -not $WhatIfPreference) -or $PSCmdlet.ShouldProcess($target, 'Set ObjectProperty'))) {
          return
        }
        if ($item.IsReadOnly) {
          $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
        }
        $parameterSetName = $PSCmdlet.ParameterSetName
        Open-Workbook -Application $app -Path $item.FullName -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Force:$Force -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          if ($Workbook.ReadOnly) {
            $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
          }
          $sheet = $Workbook.Sheets.Item($Index)
          $Workbook.Saved = -not (Set-FileProperty -InputObject $sheet -Properties $properties)
          if (-not $Workbook.Saved) {
            $Workbook.Save()
          }
          if ($PassThru) {
            switch -Exact -CaseSensitive ($parameterSetName) {
              { $_ -in 'ValuePathSet', 'ValueLiteralPathSet' } {
                return Get-FileProperty -InputObject $sheet -Name $Name
              }
              { $_ -in 'PSObjectPathSet', 'PSObjectLiteralPathSet' } {
                return Get-FileProperty -InputObject $sheet -Name $InputObject.PSObject.Properties.Name
              }
            }
          }
        }
      }
    } catch {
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
      $PSCmdlet.ThrowTerminatingError($_)
    }
  }
  end {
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
function Protect-Workbook {
  <#
  .SYNOPSIS
    Protects one or more workbooks.

  .DESCRIPTION
    Protects them using the specified password.
    By default, read-only items and read-only recommended files throw an exception.
    Use `-Force` to ignore the read-only recommended flag when protecting a file.

  .PARAMETER Path
    Specifies workbook paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies workbook paths literally. Wildcards are not interpreted.

  .PARAMETER PasswordToProtect
    Specifies the password required to unprotect the workbook.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER Force
    Forces removal processing when a file is marked as read-only recommended.

  .EXAMPLE
    ```powershell
    Protect-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password
    ```

    Protects the workbook using the specified password to protect.

  .EXAMPLE
    ```powershell
    Protect-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password
    ```

    Protects the workbook using the specified password to protect.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Protect-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password -Force
    ```

    Protects a protected workbook using the specified password to protect.

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.protect

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.protectstructure
  #>
  [CmdletBinding(DefaultParameterSetName = 'PathSet', SupportsShouldProcess)]
  param (
    [Parameter(Mandatory, ParameterSetName = 'PathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'LiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string[]]
    $LiteralPath,
    [SecureString]
    $PasswordToProtect = $null,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [switch]
    $Force
  )
  begin {
    $passwordString = if ($null -eq $PasswordToProtect) {
      [type]::Missing
    } else {
      [NetworkCredential]::new([string]::Empty, $PasswordToProtect).Password
    }
  }
  process {
    try {
      $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
        'PathSet' {
          Get-Item -Path $Path -Force
        }
        'LiteralPathSet' {
          Get-Item -LiteralPath $LiteralPath -Force
        }
      }
      $items |
      ForEach-Object {
        $item = $_
        if (-not (($Force -and -not $WhatIfPreference) -or $PSCmdlet.ShouldProcess($item.FullName, 'Protect Workbook'))) {
          return
        }
        if ($item.IsReadOnly) {
          $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
        }
        Open-Workbook -Path $item.FullName -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Force:$Force -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          if ($Workbook.ReadOnly) {
            $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
          }
          if ($Workbook.ProtectStructure) {
            Write-Warning -Message 'Workbook is already protected.'
            return
          }
          $Workbook.Protect($passwordString)
          if ($Workbook.ProtectStructure) {
            $Workbook.Save()
          }
        }
      }
    } catch {
      Get-Variable |
      Where-Object -Property Value -Is [__ComObject] |
      Clear-Variable -Force -WhatIf:$false -Confirm:$false
      [GC]::Collect()
      [GC]::WaitForPendingFinalizers()
      $PSCmdlet.ThrowTerminatingError($_)
    }
  }
  end {
    Get-Variable |
    Where-Object -Property Value -Is [__ComObject] |
    Clear-Variable -Force -WhatIf:$false -Confirm:$false
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
  }
}
function Unprotect-Workbook {
  <#
  .SYNOPSIS
    Unprotects one or more protected workbooks.

  .DESCRIPTION
    Unprotects them using the specified password.
    By default, read-only items and read-only recommended files throw an exception.
    Use `-Force` to ignore the read-only recommended flag when unprotecting a file.

  .PARAMETER Path
    Specifies workbook paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies workbook paths literally. Wildcards are not interpreted.

  .PARAMETER PasswordToProtect
    Specifies the password used to protect the workbook.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER Force
    Forces protection processing when a file is marked as read-only recommended.

  .EXAMPLE
    ```powershell
    Unprotect-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password
    ```

    Unprotects the workbook using the specified password to protect.

  .EXAMPLE
    ```powershell
    Unprotect-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password
    ```

    Unprotects the workbook using the specified password to protect.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Unprotect-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password -Force
    ```

    Unprotects a protected workbook using the specified password to protect.

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.unprotect

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.protectstructure
  #>
  [CmdletBinding(DefaultParameterSetName = 'PathSet', SupportsShouldProcess)]
  param (
    [Parameter(Mandatory, ParameterSetName = 'PathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'LiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string[]]
    $LiteralPath,
    [SecureString]
    $PasswordToProtect = $null,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [switch]
    $Force
  )
  begin {
    $passwordString = if ($null -eq $PasswordToProtect) {
      [type]::Missing
    } else {
      [NetworkCredential]::new([string]::Empty, $PasswordToProtect).Password
    }
  }
  process {
    try {
      $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
        'PathSet' {
          Get-Item -Path $Path -Force
        }
        'LiteralPathSet' {
          Get-Item -LiteralPath $LiteralPath -Force
        }
      }
      $items |
      ForEach-Object {
        $item = $_
        if (-not (($Force -and -not $WhatIfPreference) -or $PSCmdlet.ShouldProcess($item.FullName, 'Unprotect Workbook'))) {
          return
        }
        if ($item.IsReadOnly) {
          $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
        }
        Open-Workbook -Path $item.FullName -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Force:$Force -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          if ($Workbook.ReadOnly) {
            $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
          }
          if (-not $Workbook.ProtectStructure) {
            Write-Warning -Message 'Workbook is not protected.'
            return
          }
          $Workbook.Unprotect($passwordString)
          if (-not $Workbook.ProtectStructure) {
            $Workbook.Save()
          }
        }
      }
    } catch {
      Get-Variable |
      Where-Object -Property Value -Is [__ComObject] |
      Clear-Variable -Force -WhatIf:$false -Confirm:$false
      [GC]::Collect()
      [GC]::WaitForPendingFinalizers()
      $PSCmdlet.ThrowTerminatingError($_)
    }
  }
  end {
    Get-Variable |
    Where-Object -Property Value -Is [__ComObject] |
    Clear-Variable -Force -WhatIf:$false -Confirm:$false
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
  }
}
function Protect-Worksheet {
  <#
  .SYNOPSIS
    Protects one or more worksheets.

  .DESCRIPTION
    Protects them using the specified password.
    By default, read-only items and read-only recommended files throw an exception.
    Use `-Force` to ignore the read-only recommended flag when protecting a worksheet.

  .PARAMETER Path
    Specifies workbook paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies workbook paths literally. Wildcards are not interpreted.

  .PARAMETER PasswordToProtect
    Specifies the password required to unprotect the worksheet.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the workbook.

  .PARAMETER Index
    Specifies the index of the worksheet to protect.

  .PARAMETER Force
    Forces removal processing when a worksheet is marked as read-only recommended.

  .EXAMPLE
    ```powershell
    Protect-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password
    ```

    Protects the worksheet using the specified password to protect.

  .EXAMPLE
    ```powershell
    Protect-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password
    ```

    Protects the worksheet using the specified password to protect.

  .EXAMPLE
    ```powershell
    $password = Read-Host -AsSecureString
    Protect-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password -Force
    ```

    Protects a protected worksheet using the specified password to protect.

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.protect

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.protectcontents
  #>
  [SuppressMessage('PSReviewUnusedParameter', 'Index', Justification = 'Parameter is used inside the ScriptBlock')]
  [CmdletBinding(DefaultParameterSetName = 'PathSet', SupportsShouldProcess)]
  param (
    [Parameter(Mandatory, ParameterSetName = 'PathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'LiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string[]]
    $LiteralPath,
    [Parameter(Position = 1)]
    [ValidateScript({ ($_ -is [int] -and $_ -gt 0) -or ($_ -is [string] -and -not [string]::IsNullOrWhiteSpace($_)) })]
    [object]
    $Index,
    [SecureString]
    $PasswordToProtect = $null,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [switch]
    $Force
  )
  begin {
    $passwordString = if ($null -eq $PasswordToProtect) {
      [type]::Missing
    } else {
      [NetworkCredential]::new([string]::Empty, $PasswordToProtect).Password
    }
  }
  process {
    try {
      $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
        'PathSet' {
          Get-Item -Path $Path -Force
        }
        'LiteralPathSet' {
          Get-Item -LiteralPath $LiteralPath -Force
        }
      }
      $items |
      ForEach-Object {
        $item = $_
        if (-not (($Force -and -not $WhatIfPreference) -or $PSCmdlet.ShouldProcess($item.FullName, 'Protect Worksheet'))) {
          return
        }
        if ($item.IsReadOnly) {
          $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
        }
        Open-Workbook -Path $item.FullName -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Force:$Force -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          if ($Workbook.ReadOnly) {
            $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
          }
          $worksheet = $Workbook.Sheets.Item($Index)
          if ($worksheet.ProtectContents) {
            Write-Warning -Message 'Worksheet is already protected.'
            return
          }
          $worksheet.Protect($passwordString)
          if ($worksheet.ProtectContents) {
            $Workbook.Save()
          }
        }
      }
    } catch {
      Get-Variable |
      Where-Object -Property Value -Is [__ComObject] |
      Clear-Variable -Force -WhatIf:$false -Confirm:$false
      [GC]::Collect()
      [GC]::WaitForPendingFinalizers()
      $PSCmdlet.ThrowTerminatingError($_)
    }
  }
  end {
    Get-Variable |
    Where-Object -Property Value -Is [__ComObject] |
    Clear-Variable -Force -WhatIf:$false -Confirm:$false
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
  }
}
function Unprotect-Worksheet {
  <#
  .SYNOPSIS
    Unprotects one or more protected worksheets.

  .DESCRIPTION
    Unprotects them using the specified password.
    By default, read-only items and read-only recommended files throw an exception.
    Use `-Force` to ignore the read-only recommended flag when unprotecting a file.

  .PARAMETER Path
    Specifies workbook paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies workbook paths literally. Wildcards are not interpreted.

  .PARAMETER Index
    Specifies the index of the worksheet to unprotect.

  .PARAMETER PasswordToProtect
    Specifies the password used to protect the worksheet.

  .PARAMETER PasswordToOpen
    Specifies the password required to open the workbook.

  .PARAMETER PasswordToModify
    Specifies the password required to modify the worksheet.

  .PARAMETER Force
    Forces protection processing when a file is marked as read-only recommended.

  .EXAMPLE
    ```powershell
    Unprotect-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password
    ```

    Unprotects the workbook using the specified password to protect.

  .EXAMPLE
    ```powershell
    Unprotect-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password -PasswordToModify $password
    ```

    Unprotects the worksheet using the specified password to protect and the specified password to modify.

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.unprotect

  .LINK
    https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.protectcontents
  #>
  [SuppressMessage('PSReviewUnusedParameter', 'Index', Justification = 'Parameter is used inside the ScriptBlock')]
  [CmdletBinding(DefaultParameterSetName = 'PathSet', SupportsShouldProcess)]
  param (
    [Parameter(Mandatory, ParameterSetName = 'PathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'LiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string[]]
    $LiteralPath,
    [Parameter(ParameterSetName = 'PathSet', Position = 1)]
    [Parameter(ParameterSetName = 'LiteralPathSet', Position = 1)]
    [ValidateScript({ ($_ -is [int] -and $_ -gt 0) -or ($_ -is [string] -and -not [string]::IsNullOrWhiteSpace($_)) })]
    [object]
    $Index,
    [SecureString]
    $PasswordToProtect = $null,
    [SecureString]
    $PasswordToOpen = $null,
    [SecureString]
    $PasswordToModify = $null,
    [switch]
    $Force
  )
  begin {
    $passwordString = if ($null -eq $PasswordToProtect) {
      [type]::Missing
    } else {
      [NetworkCredential]::new([string]::Empty, $PasswordToProtect).Password
    }
  }
  process {
    try {
      $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
        'PathSet' {
          Get-Item -Path $Path -Force
        }
        'LiteralPathSet' {
          Get-Item -LiteralPath $LiteralPath -Force
        }
      }
      $items |
      ForEach-Object {
        $item = $_
        if (-not (($Force -and -not $WhatIfPreference) -or $PSCmdlet.ShouldProcess($item.FullName, 'Unprotect Worksheet'))) {
          return
        }
        if ($item.IsReadOnly) {
          $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
        }
        Open-Workbook -Path $item.FullName -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Force:$Force -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          if ($Workbook.ReadOnly) {
            $PSCmdlet.ThrowTerminatingError((New-ErrorRecord -ErrorId 'FileIsReadOnly' -TargetObject $item))
          }
          $worksheet = $Workbook.Worksheets.Item($Index)
          if (-not $worksheet.ProtectContents) {
            Write-Warning -Message 'Worksheet is not protected.'
            return
          }
          $worksheet.Unprotect($passwordString)
          if (-not $worksheet.ProtectContents) {
            $Workbook.Save()
          }
        }
      }
    } catch {
      Get-Variable |
      Where-Object -Property Value -Is [__ComObject] |
      Clear-Variable -Force -WhatIf:$false -Confirm:$false
      [GC]::Collect()
      [GC]::WaitForPendingFinalizers()
      $PSCmdlet.ThrowTerminatingError($_)
    }
  }
  end {
    Get-Variable |
    Where-Object -Property Value -Is [__ComObject] |
    Clear-Variable -Force -WhatIf:$false -Confirm:$false
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
  }
}
#endregion
