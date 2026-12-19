#Requires -Modules Pester
using assembly Microsoft.Office.Interop.Excel
using assembly System.Web
using module .\..\Automation.Office.psd1
using namespace Microsoft.Office.Interop.Excel
using namespace System.Diagnostics.CodeAnalysis
using namespace System.IO
using namespace System.Management.Automation

[CmdletBinding()]
[SuppressMessage('PSUseDeclaredVarsMoreThanAssignments', '', Justification = 'Test scripts often use variables for setup and verification that may not be assigned in a way that satisfies this rule')]
param ()
Set-StrictMode -Version Latest

InModuleScope -ModuleName 'Automation.Office' {
  BeforeAll {
    function Get-Password {
      [CmdletBinding()]
      [OutputType([System.Security.SecureString])]
      [SuppressMessage('PSAvoidUsingConvertToSecureStringWithPlainText', '', Justification = 'Used in tests to generate random passwords for verification purposes')]
      param ()
      return ConvertTo-SecureString -String ([System.Web.Security.Membership]::GeneratePassword(15, 0)) -AsPlainText -Force
    }
    function Get-TempFile {
      [CmdletBinding()]
      [OutputType([string])]
      param (
        [string]
        $Extension = '.xlsx'
      )
      return $TestDrive | Join-Path -ChildPath "Book.$([guid]::NewGuid().ToString('N'))$Extension"
    }
  }
  Describe 'New-WorkbookFile' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'creates a file at the requested path' {
        $item = New-WorkbookFile -Path $path

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file by Path with ValueFromPipeline' {
        $item = $path | New-WorkbookFile

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file by Path with ValueFromPipelineByPropertyName' {
        $item = [PSCustomObject]@{ FullName = $path } | New-WorkbookFile

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
    }
    Context 'SupportsShouldProcess' {
      It 'overwrites an existing workbook when Force is specified' {
        New-Item -Path $path -ItemType File | Out-Null

        New-WorkbookFile -Path $path -Force -Confirm

        (Get-Item -LiteralPath $path).Length | Should-BeGreaterThan -Expected 0
      }
    }
    Context 'Other parameters' {
      It 'creates a file using the requested file format' {
        $path = Get-TempFile -Extension '.xlsm'
        $item = New-WorkbookFile -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with PasswordToOpen' {
        $item = New-WorkbookFile -Path $path -PasswordToOpen $password

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with PasswordToModify' {
        $item = New-WorkbookFile -Path $path -PasswordToModify $password

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with ReadOnlyRecommended' {
        New-WorkbookFile -Path $path -ReadOnlyRecommended

        Get-WorkbookObjectProperty -LiteralPath $path -Name ReadOnlyRecommended | Should-BeTrue
      }
      It 'creates a file with RemovePersonalInformation' {
        $item = New-WorkbookFile -Path $path -RemovePersonalInformation

        Get-WorkbookObjectProperty -LiteralPath $path -Name RemovePersonalInformation | Should-BeTrue
      }
      It 'creates a file with Hidden' {
        New-WorkbookFile -Path $path -Hidden

        Open-WorkbookFile -Path $path -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          for ($i = 1; $i -le $Workbook.Windows.Count; $i++) {
            $Workbook.Windows($i).Visible | Should-BeFalse
          }
        }
      }
      It 'creates a file with Initialize script block' {
        {
          New-WorkbookFile -Path $path -Initialize {
            param (
              [Microsoft.Office.Interop.Excel.Workbook]
              $Workbook
            )
            $Workbook.Worksheets.Item(1).Name = 'TestData'
          }
        } | Should -Not -Throw
      }
    }
    Context 'Edge cases' {
    }
  }
  Describe 'New-WorkbookFile' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not create a file when WhatIf is specified' {
        Mock -CommandName New-WorkbookObject -MockWith { throw }

        New-WorkbookFile -Path $path -Force -WhatIf

        Should-NotInvoke -CommandName New-WorkbookObject
        Test-Path -LiteralPath $path | Should-BeFalse
      }
    }
    Context 'Edge cases' {
      It 'throws when the file exists and Force is not specified' {
        New-Item -Path $path -ItemType File -Force | Out-Null

        { New-WorkbookFile -Path $path } | Should-Throw
      }
    }
  }
  Describe 'Open-WorkbookFile' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'opens a file by Path' {
        New-WorkbookFile -Path $path

        Open-WorkbookFile -Path $path | Should-BeNull
      }
      It 'opens a file by Path with ValueFromPipeline' {
        New-WorkbookFile -Path $path

        $path | Open-WorkbookFile | Should-BeNull
      }
      It 'opens a file by Path with ValueFromPipelineByPropertyName' {
        New-WorkbookFile -Path $path

        [PSCustomObject]@{ FullName = $path } | Open-WorkbookFile | Should-BeNull
      }
    }
    Context 'Other parameters' {
      It 'opens a file with PasswordToOpen' {
        New-WorkbookFile -Path $path -PasswordToOpen $password

        Open-WorkbookFile -Path $path -PasswordToOpen $password | Should-BeNull
      }
      It 'opens a file with PasswordToModify' {
        New-WorkbookFile -Path $path -PasswordToModify $password

        Open-WorkbookFile -Path $path -PasswordToModify $password | Should-BeNull
      }
      It 'opens a file with ReadOnly' {
        New-WorkbookFile -Path $path

        Open-WorkbookFile -Path $path -ReadOnly | Should-BeNull
      }
      It 'opens a file with Force' {
        New-WorkbookFile -Path $path -ReadOnlyRecommended

        Open-WorkbookFile -Path $path -Force | Should-BeNull
      }
      It 'opens a file with Action script block' {
        New-WorkbookFile -Path $path

        $value = Open-WorkbookFile -Path $path -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          $Workbook.Worksheets.Item(1).Name = 'Sheet1'
          return $Workbook.Worksheets.Item(1).Name
        }

        $value | Should-BeString -Expected 'Sheet1'
      }
      It 'opens a file using an existing Application object' {
        New-WorkbookFile -Path $path

        $app = New-WorkbookObject
        try {
          Open-WorkbookFile -Application $app -Path $path | Should-BeNull
        } finally {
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
  Describe 'Open-WorkbookFile' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Get-WorkbookObjectProperty' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'returns selected file properties by Path' {
        New-WorkbookFile -Path $path

        $properties = Get-WorkbookObjectProperty -Path $path -Name Final, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by LiteralPath' {
        New-WorkbookFile -Path $path

        $properties = Get-WorkbookObjectProperty -LiteralPath $path -Name Final, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by Path with ValueFromPipeline' {
        New-WorkbookFile -Path $path

        $properties = $path | Get-WorkbookObjectProperty -Name Final, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by Path with ValueFromPipelineByPropertyName' {
        New-WorkbookFile -Path $path

        $properties = [PSCustomObject]@{ PSPath = $path } | Get-WorkbookObjectProperty -Name Final, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
    }
    Context 'Other parameters' {
      It 'returns file properties from a file protected with PasswordToOpen' {
        New-WorkbookFile -Path $path -PasswordToOpen $password

        { Get-WorkbookObjectProperty -LiteralPath $path -Name FullName } | Should-Throw
        { Get-WorkbookObjectProperty -LiteralPath $path -Name FullName -PasswordToOpen (Get-Password) } | Should-Throw
        { Get-WorkbookObjectProperty -LiteralPath $path -Name FullName -PasswordToOpen $password } | Should -Not -Throw
      }
      It 'returns file properties from a file protected with PasswordToModify' {
        New-WorkbookFile -Path $path -PasswordToModify $password

        { Get-WorkbookObjectProperty -LiteralPath $path -Name FullName } | Should -Not -Throw
        { Get-WorkbookObjectProperty -LiteralPath $path -Name FullName -PasswordToModify (Get-Password) } | Should -Not -Throw
        { Get-WorkbookObjectProperty -LiteralPath $path -Name FullName -PasswordToModify $password } | Should -Not -Throw
      }
      It 'returns the property directly when only one name is provided' {
        New-WorkbookFile -Path $path

        Get-WorkbookObjectProperty -LiteralPath $path -Name Final | Should-BeFalse
      }
      It 'returns file properties with Depth' {
        New-WorkbookFile -Path $path

        $properties = Get-WorkbookObjectProperty -Path $path -Name Worksheets -Depth 2

        $properties.Application | Should-HaveType -Expected [PSCustomObject]
      }
    }
  }
  Describe 'Get-WorkbookObjectProperty' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Set-WorkbookObjectProperty' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $name = 'Final'
      $value = $true
    }
    Context 'ParameterSetName' {
      It 'updates a file property by Path with Name and Value' {
        New-WorkbookFile -Path $path

        Set-WorkbookObjectProperty -Path $path -Name $name -Value $value

        Get-WorkbookObjectProperty -Path $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by LiteralPath with Name and Value' {
        New-WorkbookFile -Path $path

        Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value

        Get-WorkbookObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with InputObject' {
        New-WorkbookFile -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        Set-WorkbookObjectProperty -Path $path -InputObject $properties

        Get-WorkbookObjectProperty -Path $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by LiteralPath with InputObject' {
        New-WorkbookFile -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        Set-WorkbookObjectProperty -LiteralPath $path -InputObject $properties

        Get-WorkbookObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with ValueFromPipeline' {
        New-WorkbookFile -Path $path

        $path | Set-WorkbookObjectProperty -Name $name -Value $value

        Get-WorkbookObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with ValueFromPipelineByPropertyName' {
        New-WorkbookFile -Path $path

        [PSCustomObject]@{ PSPath = $path } | Set-WorkbookObjectProperty -Name $name -Value $value

        Get-WorkbookObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not update properties when WhatIf is specified' {
        New-WorkbookFile -Path $path

        Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value -Force -WhatIf

        Get-WorkbookObjectProperty -LiteralPath $path -Name $name | Should-BeFalse
      }
      It 'updates a read-only recommended workbook when Force is specified' {
        New-WorkbookFile -Path $path -ReadOnlyRecommended

        Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value -Force -Confirm

        Get-WorkbookObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
    }
    Context 'Other parameters' {
      It 'updates a file protected with PasswordToOpen' {
        New-WorkbookFile -Path $path -PasswordToOpen $password

        { Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value -PasswordToOpen (Get-Password) } | Should-Throw
        { Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value -PasswordToOpen $password } | Should -Not -Throw
        Get-WorkbookObjectProperty -LiteralPath $path -Name $name -PasswordToOpen $password | Should-BeTrue
      }
      It 'updates a file protected with PasswordToModify' {
        New-WorkbookFile -Path $path -PasswordToModify $password

        { Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value -PasswordToModify (Get-Password) } | Should-Throw
        { Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value -PasswordToModify $password } | Should -Not -Throw
        Get-WorkbookObjectProperty -LiteralPath $path -Name $name -PasswordToModify $password | Should-BeTrue
      }
      It 'returns updated file properties when PassThru is specified' {
        New-WorkbookFile -Path $path

        $property = Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value -PassThru

        $property | Should-BeTrue
      }
      It 'returns updated file properties when PassThru is specified with InputObject' {
        New-WorkbookFile -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        $property = Set-WorkbookObjectProperty -LiteralPath $path -InputObject $properties -PassThru

        $property | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'throws when trying to set a property that does not exist.' {
        New-WorkbookFile -Path $path

        { Set-WorkbookObjectProperty -LiteralPath $path -Name 'Dummy' -Value $value } | Should-Throw
      }
      It 'throws an error when read-only recommended file without Force' {
        New-WorkbookFile -Path $path -ReadOnlyRecommended

        { Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
      }
    }
  }
  Describe 'Set-WorkbookObjectProperty' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      $name = 'Final'
      $value = $true
      New-Item -Path $path -ItemType File -Force | Out-Null

      $app = [PSCustomObject]@{}
      $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }

      $file = [PSCustomObject]@{ ReadOnly = $false }
      $file | Add-Member -MemberType ScriptMethod -Name Save -Value { }
      $file | Add-Member -MemberType ScriptMethod -Name Close -Value { }

      Mock -CommandName New-WorkbookObject -MockWith { $app }
      Mock -CommandName Open-WorkbookFile -MockWith { $file }
      Mock -CommandName Set-ObjectProperty
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value -WhatIf

        Should-NotInvoke -CommandName Open-WorkbookFile
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Set-WorkbookObjectProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        Should-NotInvoke -CommandName Open-WorkbookFile
      }
    }
  }
  Describe 'Test-WorkbookExtension' -Tag 'CI', 'Mock' {
    BeforeEach {
      Mock -CommandName Test-Path -MockWith { $true }
      Mock -CommandName Get-Item -MockWith {
        param (
          [string]
          $LiteralPath
        )
        [PSCustomObject]@{
          PSIsContainer = $false
          PSPath        = ($TestDrive | Join-Path -ChildPath $LiteralPath)
          FullName      = ($TestDrive | Join-Path -ChildPath $LiteralPath)
        }
      }
    }
    Context 'ParameterSetName' {
      It 'returns true for *.xlsx files by Path' {
        Mock -CommandName Get-Item -ParameterFilter { $Path -eq '*.txt' } -MockWith {
          1, 2 |
          ForEach-Object {
            [PSCustomObject]@{
              PSIsContainer = $false
              PSPath        = ($TestDrive | Join-Path -ChildPath "$_.txt")
              FullName      = ($TestDrive | Join-Path -ChildPath "$_.txt")
            }
          }
        }
        Mock -CommandName Get-Item -ParameterFilter { $Path -eq '*.xlsx' } -MockWith {
          1, 2 |
          ForEach-Object {
            [PSCustomObject]@{
              PSIsContainer = $false
              PSPath        = ($TestDrive | Join-Path -ChildPath "$_.xlsx")
              FullName      = ($TestDrive | Join-Path -ChildPath "$_.xlsx")
            }
          }
        }

        Test-WorkbookExtension -Path '*.txt' | Should-BeFalse
        Test-WorkbookExtension -Path '*.xlsx' | Should-BeTrue
      }
      It 'returns true for *.xlsx files by LiteralPath' {
        Test-WorkbookExtension -LiteralPath 'Book.txt' | Should-BeFalse
        Test-WorkbookExtension -LiteralPath 'Book.xlsx' | Should-BeTrue
      }
    }
    Context 'Output' {
      It 'returns true for <Extension> files' -ForEach @(
        @{ Extension = '.ods' }
        @{ Extension = '.xl' }
        @{ Extension = '.xla' }
        @{ Extension = '.xlam' }
        @{ Extension = '.xlm' }
        @{ Extension = '.xls' }
        @{ Extension = '.xlsb' }
        @{ Extension = '.xlsm' }
        @{ Extension = '.xlsx' }
        @{ Extension = '.xlt' }
        @{ Extension = '.xltm' }
        @{ Extension = '.xltx' }
        @{ Extension = '.xlw' }
      ) {
        param (
          [string]
          $Extension
        )
        Test-WorkbookExtension -LiteralPath "Book$Extension" | Should-BeTrue
      }
      It 'returns a single boolean when multiple files match' {
        Mock -CommandName Get-Item -ParameterFilter { $Path -eq '*.xls*' } -MockWith {
          '.txt', '.xlsx', '.xlsm' |
          ForEach-Object {
            [PSCustomObject]@{
              PSIsContainer = $false
              FullName      = ($TestDrive | Join-Path -ChildPath "Book$_")
            }
          }
        }

        $result = @(Test-WorkbookExtension -Path '*.xls*')
        $result | Should-BeCollection -Count 1
        $result[0] | Should-HaveType -Expected [bool]
        $result[0] | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'returns false for <Extension> files' -ForEach @(
        @{ Extension = '.csv' }
        @{ Extension = '.txt' }
      ) {
        param (
          [string]
          $Extension
        )
        Test-WorkbookExtension -LiteralPath "Book$Extension" | Should-BeFalse
      }
      It 'returns false when the supported extension is not the final extension' {
        Test-WorkbookExtension -LiteralPath 'Book.xlsx.txt' | Should-BeFalse
      }
      It 'returns false when Get-Item throws ItemNotFoundException' {
        Mock -CommandName Get-Item -MockWith {
          throw [ItemNotFoundException]::new('not found')
        }

        Test-WorkbookExtension -Path '*.xlsx' | Should-BeFalse
      }
      It 'returns false when matched items are not leaf paths' {
        Mock -CommandName Get-Item -MockWith {
          [PSCustomObject]@{
            FullName = ($TestDrive | Join-Path -ChildPath 'Book.xlsx')
          }
        }
        Mock -CommandName Test-Path -ParameterFilter { $IsValid } -MockWith { $true }
        Mock -CommandName Test-Path -ParameterFilter { $PathType -eq 'Leaf' } -MockWith { $false }

        Test-WorkbookExtension -LiteralPath 'Book.xlsx' | Should-BeFalse
      }
    }
  }
}
