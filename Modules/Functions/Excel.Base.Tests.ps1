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
  Describe 'New-Workbook' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'creates a file at the requested path' {
        $item = New-Workbook -Path $path

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file by Path with ValueFromPipeline' {
        $item = $path | New-Workbook

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file by Path with ValueFromPipelineByPropertyName' {
        $item = [PSCustomObject]@{ FullName = $path } | New-Workbook

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
    }
    Context 'SupportsShouldProcess' {
      It 'overwrites an existing workbook when Force is specified' {
        New-Item -Path $path -ItemType File | Out-Null

        New-Workbook -Path $path -Force -Confirm

        (Get-Item -LiteralPath $path).Length | Should-BeGreaterThan -Expected 0
      }
    }
    Context 'Other parameters' {
      It 'creates a file using the requested file format' {
        $path = Get-TempFile -Extension '.xlsm'
        $item = New-Workbook -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with PasswordToOpen' {
        $item = New-Workbook -Path $path -PasswordToOpen $password

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with PasswordToModify' {
        $item = New-Workbook -Path $path -PasswordToModify $password

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with ReadOnlyRecommended' {
        New-Workbook -Path $path -ReadOnlyRecommended

        Get-Workbook -LiteralPath $path -Name ReadOnlyRecommended | Should-BeTrue
      }
      It 'creates a file with RemovePersonalInformation' {
        $item = New-Workbook -Path $path -RemovePersonalInformation

        Get-Workbook -LiteralPath $path -Name RemovePersonalInformation | Should-BeTrue
      }
      It 'creates a file with Hidden' {
        New-Workbook -Path $path -Hidden

        Open-Workbook -Path $path -Action {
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
          New-Workbook -Path $path -Initialize {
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
  Describe 'New-Workbook' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not create a file when WhatIf is specified' {
        Mock -CommandName New-WorkbookObject -MockWith { throw }

        New-Workbook -Path $path -Force -WhatIf

        Should-NotInvoke -CommandName New-WorkbookObject
        Test-Path -LiteralPath $path | Should-BeFalse
      }
    }
    Context 'Edge cases' {
      It 'throws when the file exists and Force is not specified' {
        New-Item -Path $path -ItemType File -Force | Out-Null

        { New-Workbook -Path $path } | Should-Throw
      }
    }
  }
  Describe 'Open-Workbook' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'opens a file by Path' {
        New-Workbook -Path $path

        Open-Workbook -Path $path | Should-BeNull
      }
      It 'opens a file by Path with ValueFromPipeline' {
        New-Workbook -Path $path

        $path | Open-Workbook | Should-BeNull
      }
      It 'opens a file by Path with ValueFromPipelineByPropertyName' {
        New-Workbook -Path $path

        [PSCustomObject]@{ FullName = $path } | Open-Workbook | Should-BeNull
      }
    }
    Context 'Other parameters' {
      It 'opens a file with PasswordToOpen' {
        New-Workbook -Path $path -PasswordToOpen $password

        Open-Workbook -Path $path -PasswordToOpen $password | Should-BeNull
      }
      It 'opens a file with PasswordToModify' {
        New-Workbook -Path $path -PasswordToModify $password

        Open-Workbook -Path $path -PasswordToModify $password | Should-BeNull
      }
      It 'opens a file with ReadOnly' {
        New-Workbook -Path $path

        Open-Workbook -Path $path -ReadOnly | Should-BeNull
      }
      It 'opens a file with Force' {
        New-Workbook -Path $path -ReadOnlyRecommended

        Open-Workbook -Path $path -Force | Should-BeNull
      }
      It 'opens a file with Action script block' {
        New-Workbook -Path $path

        $value = Open-Workbook -Path $path -Action {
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
        New-Workbook -Path $path

        $app = New-WorkbookObject
        try {
          Open-Workbook -Application $app -Path $path | Should-BeNull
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
  Describe 'Open-Workbook' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Get-Workbook' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'returns selected file properties by Path' {
        New-Workbook -Path $path

        $properties = Get-Workbook -Path $path

        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by LiteralPath' {
        New-Workbook -Path $path

        $properties = Get-Workbook -LiteralPath $path

        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by Path with ValueFromPipeline' {
        New-Workbook -Path $path

        $properties = $path | Get-Workbook

        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by Path with ValueFromPipelineByPropertyName' {
        New-Workbook -Path $path

        $properties = [PSCustomObject]@{ PSPath = $path } | Get-Workbook

        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
    }
    Context 'Other parameters' {
      It 'returns file properties from a file protected with PasswordToOpen' {
        New-Workbook -Path $path -PasswordToOpen $password

        { Get-Workbook -LiteralPath $path -Name FullName } | Should-Throw
        { Get-Workbook -LiteralPath $path -Name FullName -PasswordToOpen (Get-Password) } | Should-Throw
        { Get-Workbook -LiteralPath $path -Name FullName -PasswordToOpen $password } | Should -Not -Throw
      }
      It 'returns file properties from a file protected with PasswordToModify' {
        New-Workbook -Path $path -PasswordToModify $password

        { Get-Workbook -LiteralPath $path -Name FullName } | Should -Not -Throw
        { Get-Workbook -LiteralPath $path -Name FullName -PasswordToModify (Get-Password) } | Should -Not -Throw
        { Get-Workbook -LiteralPath $path -Name FullName -PasswordToModify $password } | Should -Not -Throw
      }
      It 'gets a single property by Name' {
        New-Workbook -Path $path

        Get-Workbook -LiteralPath $path -Name Final | Should-BeFalse
      }
      It 'gets multiple properties by Name' {
        New-Workbook -Path $path

        $properties = Get-Workbook -Path $path -Name Final, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns file properties with Depth' {
        New-Workbook -Path $path

        $properties = Get-Workbook -Path $path -Name Worksheets -Depth 1

        $properties.Count | Should-HaveType -Expected [int]
      }
    }
  }
  Describe 'Set-Workbook' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $name = 'Final'
      $value = $true
    }
    Context 'ParameterSetName' {
      It 'updates a file property by Path with Name and Value' {
        New-Workbook -Path $path

        Set-Workbook -Path $path -Name $name -Value $value

        Get-Workbook -Path $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by LiteralPath with Name and Value' {
        New-Workbook -Path $path

        Set-Workbook -LiteralPath $path -Name $name -Value $value

        Get-Workbook -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with InputObject' {
        New-Workbook -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        Set-Workbook -Path $path -InputObject $properties

        Get-Workbook -Path $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by LiteralPath with InputObject' {
        New-Workbook -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        Set-Workbook -LiteralPath $path -InputObject $properties

        Get-Workbook -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with ValueFromPipeline' {
        New-Workbook -Path $path

        $path | Set-Workbook -Name $name -Value $value

        Get-Workbook -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with ValueFromPipelineByPropertyName' {
        New-Workbook -Path $path

        [PSCustomObject]@{ PSPath = $path } | Set-Workbook -Name $name -Value $value

        Get-Workbook -LiteralPath $path -Name $name | Should-BeTrue
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not update properties when WhatIf is specified' {
        New-Workbook -Path $path

        Set-Workbook -LiteralPath $path -Name $name -Value $value -Force -WhatIf

        Get-Workbook -LiteralPath $path -Name $name | Should-BeFalse
      }
      It 'updates a read-only recommended file when Force is specified' {
        New-Workbook -Path $path -ReadOnlyRecommended

        Set-Workbook -LiteralPath $path -Name $name -Value $value -Force -Confirm

        Get-Workbook -LiteralPath $path -Name $name | Should-BeTrue
      }
    }
    Context 'Other parameters' {
      It 'updates a file protected with PasswordToOpen' {
        New-Workbook -Path $path -PasswordToOpen $password

        { Set-Workbook -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-Workbook -LiteralPath $path -Name $name -Value $value -PasswordToOpen (Get-Password) } | Should-Throw
        { Set-Workbook -LiteralPath $path -Name $name -Value $value -PasswordToOpen $password } | Should -Not -Throw
      }
      It 'updates a file protected with PasswordToModify' {
        New-Workbook -Path $path -PasswordToModify $password

        { Set-Workbook -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-Workbook -LiteralPath $path -Name $name -Value $value -PasswordToModify (Get-Password) } | Should-Throw
        { Set-Workbook -LiteralPath $path -Name $name -Value $value -PasswordToModify $password } | Should -Not -Throw
      }
      It 'returns updated file properties when PassThru is specified' {
        New-Workbook -Path $path

        $property = Set-Workbook -LiteralPath $path -Name $name -Value $value -PassThru

        $property | Should-BeTrue
      }
      It 'returns updated file properties when PassThru is specified with InputObject' {
        New-Workbook -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        $property = Set-Workbook -LiteralPath $path -InputObject $properties -PassThru

        $property | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'throws when read-only recommended file without Force' {
        New-Workbook -Path $path -ReadOnlyRecommended

        { Set-Workbook -LiteralPath $path -Name $name -Value $value } | Should-Throw
      }
      It 'throws when invalid property is specified' {
        New-Workbook -Path $path

        { Set-Workbook -LiteralPath $path -Name 'Dummy' -Value $value } | Should-Throw
      }
    }
  }
  Describe 'Set-Workbook' -Tag 'CI', 'Mock' {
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
      Mock -CommandName Open-Workbook -MockWith { $file }
      Mock -CommandName Set-FileProperty
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Set-Workbook -LiteralPath $path -Name $name -Value $value -WhatIf

        Should-NotInvoke -CommandName Open-Workbook
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Set-Workbook -LiteralPath $path -Name $name -Value $value } | Should-Throw
        Should-NotInvoke -CommandName Open-Workbook
      }
    }
  }
  Describe 'Get-WorkbookName' {
    BeforeAll {
      function Initialize-WorkbookFixture {
        [CmdletBinding()]
        param (
          [string]
          $Path,
          [SecureString]
          $PasswordToOpen = $null,
          [SecureString]
          $PasswordToModify = $null
        )
        $extension = [Path]::GetExtension($Path)
        $fileFormat = switch -Exact -CaseSensitive ($extension) {
          '.xlsx' {
            [Microsoft.Office.Interop.Excel.XlFileFormat]::xlOpenXMLWorkbook
          }
          '.xlsm' {
            [Microsoft.Office.Interop.Excel.XlFileFormat]::xlOpenXMLWorkbookMacroEnabled
          }
        }
        New-Workbook -Path $Path -FileFormat $fileFormat -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Initialize {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          $Workbook.Names.Add('TestName1', '=Sheet1!$A$1')
          $Workbook.Names.Add('TestName2', '=Sheet1!$A$2')
        }
      }
    }
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile -Extension '.xlsx'
    }
    Context 'ParameterSetName' {
      It 'gets names by Path' {
        Initialize-WorkbookFixture -Path $path

        $names = Get-WorkbookName -Path $path

        $names | Should-NotBeNull
        $names | Should-BeCollection -Count 2
      }
      It 'gets names by LiteralPath' {
        Initialize-WorkbookFixture -Path $path

        $names = Get-WorkbookName -LiteralPath $path

        $names | Should-NotBeNull
      }
      It 'gets names by Path with ValueFromPipeline' {
        Initialize-WorkbookFixture -Path $path

        $names = $path | Get-WorkbookName

        $names | Should-NotBeNull
        $names | Should-BeCollection -Count 2
      }
      It 'gets names by Path with ValueFromPipelineByPropertyName' {
        Initialize-WorkbookFixture -Path $path

        $names = [PSCustomObject]@{ PSPath = $path } | Get-WorkbookName

        $names | Should-NotBeNull
        $names | Should-BeCollection -Count 2
      }
    }
    Context 'Other parameters' {
      It 'gets names from a file protected with PasswordToOpen' {
        Initialize-WorkbookFixture -Path $path -PasswordToOpen $password

        { Get-WorkbookName -LiteralPath $path } | Should-Throw
        { Get-WorkbookName -LiteralPath $path -PasswordToOpen (Get-Password) } | Should-Throw
        { Get-WorkbookName -LiteralPath $path -PasswordToOpen $password } | Should -Not -Throw
      }
      It 'gets names from a file protected with PasswordToModify' {
        Initialize-WorkbookFixture -Path $path -PasswordToModify $password

        { Get-WorkbookName -LiteralPath $path } | Should -Not -Throw
        { Get-WorkbookName -LiteralPath $path -PasswordToModify (Get-Password) } | Should -Not -Throw
        { Get-WorkbookName -LiteralPath $path -PasswordToModify $password } | Should -Not -Throw
      }
      It 'gets names by single Name' {
        Initialize-WorkbookFixture -Path $path

        $name = Get-WorkbookName -LiteralPath $path

        $name | Should-NotBeNull
        $name | Should-BeCollection -Count 2
        $name[0].Name | Should-BeString -Expected 'TestName1'
        $name[0].Value | Should-BeString -Expected '=Sheet1!$A$1'
        $name[1].Name | Should-BeString -Expected 'TestName2'
        $name[1].Value | Should-BeString -Expected '=Sheet1!$A$2'
      }
      It 'gets names with Depth' {
        Initialize-WorkbookFixture -Path $path

        $names = Get-WorkbookName -LiteralPath $path -Depth 1

        $names | Should-NotBeNull
      }
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Set-WorkbookName' {
    BeforeAll {
      function Initialize-WorkbookFixture {
        [CmdletBinding()]
        param (
          [string]
          $Path,
          [SecureString]
          $PasswordToOpen = $null,
          [SecureString]
          $PasswordToModify = $null,
          [switch]
          $ReadOnlyRecommended
        )
        $extension = [Path]::GetExtension($Path)
        $fileFormat = switch -Exact -CaseSensitive ($extension) {
          '.xlsx' {
            [Microsoft.Office.Interop.Excel.XlFileFormat]::xlOpenXMLWorkbook
          }
          '.xlsm' {
            [Microsoft.Office.Interop.Excel.XlFileFormat]::xlOpenXMLWorkbookMacroEnabled
          }
        }
        New-Workbook -Path $Path -FileFormat $fileFormat -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -ReadOnlyRecommended:$ReadOnlyRecommended -Initialize {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          $Workbook.Names.Add('TestName1', '=Sheet1!$A$1')
          $Workbook.Names.Add('TestName2', '=Sheet1!$A$2')
        }
      }
    }
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile -Extension '.xlsx'
    }
    Context 'ParameterSetName' {
      It 'sets a name by Path with Index and Value' {
        Initialize-WorkbookFixture -Path $path

        Set-WorkbookName -Path $path -Index 1 -RefersTo '=Sheet1!$B$1'

        $name = Get-WorkbookName -LiteralPath $path | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName1'
        $name.RefersTo | Should-BeString -Expected '=Sheet1!$B$1'
      }
      It 'sets a name by LiteralPath with Index and Value' {
        Initialize-WorkbookFixture -Path $path

        Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1'

        $name = Get-WorkbookName -LiteralPath $path | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName1'
        $name.RefersTo | Should-BeString -Expected '=Sheet1!$B$1'
      }
      It 'sets a name by Path with ValueFromPipeline' {
        Initialize-WorkbookFixture -Path $path

        $path | Set-WorkbookName -Index 1 -RefersTo '=Sheet1!$B$1'

        $name = Get-WorkbookName -LiteralPath $path | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName1'
        $name.RefersTo | Should-BeString -Expected '=Sheet1!$B$1'
      }
      It 'sets a name by Path with ValueFromPipelineByPropertyName' {
        Initialize-WorkbookFixture -Path $path

        [PSCustomObject]@{ PSPath = $path } | Set-WorkbookName -Index 1 -RefersTo '=Sheet1!$B$1'

        $name = Get-WorkbookName -LiteralPath $path | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName1'
        $name.RefersTo | Should-BeString -Expected '=Sheet1!$B$1'
      }
      It 'sets multiple names by InputObject' {
        Initialize-WorkbookFixture -Path $path

        Set-WorkbookName -LiteralPath $path -InputObject (
          [PSCustomObject]@{
            TestName1 = '=Sheet1!$B$1'
            TestName2 = '=Sheet1!$B$2'
          }
        )

        $names = Get-WorkbookName -LiteralPath $path
        $names | Should-NotBeNull
        $names | Should-BeCollection -Count 2
        $names[0].Name | Should-BeString -Expected 'TestName1'
        $names[0].RefersTo | Should-BeString -Expected '=Sheet1!$B$1'
        $names[1].Name | Should-BeString -Expected 'TestName2'
        $names[1].RefersTo | Should-BeString -Expected '=Sheet1!$B$2'
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not update names when WhatIf is specified' {
        Initialize-WorkbookFixture -Path $path

        Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1' -WhatIf

        $name = Get-WorkbookName -LiteralPath $path | Select-Object -First 1
        $name | Should-NotBeNull
        $name.RefersTo | Should-BeString -Expected '=Sheet1!$A$1'
      }
      It 'updates a read-only recommended file when Force is specified' {
        Initialize-WorkbookFixture -Path $path -ReadOnlyRecommended

        Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1' -Force -Confirm

        $name = Get-WorkbookName -LiteralPath $path | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName1'
        $name.RefersTo | Should-BeString -Expected '=Sheet1!$B$1'
      }
    }
    Context 'Other parameters' {
      It 'sets a name in a file protected with PasswordToOpen' {
        Initialize-WorkbookFixture -Path $path -PasswordToOpen $password

        { Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1' } | Should-Throw
        { Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1' -PasswordToOpen (Get-Password) } | Should-Throw
        { Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1' -PasswordToOpen $password } | Should -Not -Throw
        $name = Get-WorkbookName -LiteralPath $path -Index 1 -PasswordToOpen $password
        $name | Should-NotBeNull
        $name.Index | Should-Be -Expected 1
        $name.Name | Should-BeString -Expected 'TestName1'
        $name.RefersTo | Should-BeString -Expected '=Sheet1!$B$1'
      }
      It 'sets a name in a file protected with PasswordToModify' {
        Initialize-WorkbookFixture -Path $path -PasswordToModify $password

        { Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1' } | Should-Throw
        { Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1' -PasswordToModify (Get-Password) } | Should-Throw
        { Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1' -PasswordToModify $password } | Should -Not -Throw
        $name = Get-WorkbookName -LiteralPath $path -Index 1 -PasswordToModify $password
        $name | Should-NotBeNull
        $name.Index | Should-Be -Expected 1
        $name.Name | Should-BeString -Expected 'TestName1'
        $name.RefersTo | Should-BeString -Expected '=Sheet1!$B$1'
      }
      It 'sets a name by Name and Value' {
        Initialize-WorkbookFixture -Path $path

        Set-WorkbookName -LiteralPath $path -Index 'TestName1' -RefersTo '=Sheet1!$B$1'

        $name = Get-WorkbookName -LiteralPath $path | Where-Object -Property Name -EQ 'TestName1' | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName1'
        $name.RefersTo | Should-BeString -Expected '=Sheet1!$B$1'
      }
      It 'returns updated name when PassThru is specified' {
        Initialize-WorkbookFixture -Path $path

        $name = Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1' -PassThru

        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName1'
        $name.RefersTo | Should-BeString -Expected '=Sheet1!$B$1'
      }
      It 'returns updated names when PassThru is specified with InputObject' {
        Initialize-WorkbookFixture -Path $path

        $properties = [PSCustomObject]@{
          TestName1 = '=Sheet1!$B$1'
          TestName2 = '=Sheet1!$B$2'
        }
        $names = Set-WorkbookName -LiteralPath $path -InputObject $properties -PassThru

        $names | Should-BeCollection -Count 2
        $names[0].Name | Should-BeString -Expected 'TestName1'
        $names[0].RefersTo | Should-BeString -Expected '=Sheet1!$B$1'
        $names[1].Name | Should-BeString -Expected 'TestName2'
        $names[1].RefersTo | Should-BeString -Expected '=Sheet1!$B$2'
      }
    }
    Context 'Edge cases' {
      It 'throws when read-only recommended file without Force' {
        New-Workbook -Path $path -ReadOnlyRecommended

        { Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1' } | Should-Throw
      }
      It 'throws when it cannot find the specified Index' {
        Initialize-WorkbookFixture -Path $path

        { Set-WorkbookName -LiteralPath $path -Index 3 -RefersTo '=Sheet1!$C$1' } | Should-Throw
      }
      It 'adds a new name when it cannot find the specified Name' {
        Initialize-WorkbookFixture -Path $path

        Set-WorkbookName -LiteralPath $path -Index 'TestName3' -RefersTo '=Sheet1!$C$1'

        $name = Get-WorkbookName -LiteralPath $path | Where-Object -Property Name -EQ 'TestName3' | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName3'
        $name.RefersTo | Should-BeString -Expected '=Sheet1!$C$1'
      }
    }
  }
  Describe 'Set-WorkbookName' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null

      $app = [PSCustomObject]@{}
      $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }

      $file = [PSCustomObject]@{ ReadOnly = $false }
      $file | Add-Member -MemberType ScriptMethod -Name Save -Value { }
      $file | Add-Member -MemberType ScriptMethod -Name Close -Value { }

      Mock -CommandName New-WorkbookObject -MockWith { $app }
      Mock -CommandName Open-Workbook -MockWith { $file }
      Mock -CommandName Get-Workbook
      Mock -CommandName New-ErrorRecord
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1' -WhatIf

        Should-NotInvoke -CommandName Open-Workbook
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Set-WorkbookName -LiteralPath $path -Index 1 -RefersTo '=Sheet1!$B$1' } | Should-Throw
        Should-NotInvoke -CommandName Open-Workbook
      }
    }
  }
  Describe 'Remove-WorkbookName' {
    BeforeAll {
      function Initialize-WorkbookFixture {
        [CmdletBinding()]
        param (
          [string]
          $Path,
          [SecureString]
          $PasswordToOpen = $null,
          [SecureString]
          $PasswordToModify = $null,
          [switch]
          $ReadOnlyRecommended
        )
        $extension = [Path]::GetExtension($Path)
        $fileFormat = switch -Exact -CaseSensitive ($extension) {
          '.xlsx' {
            [Microsoft.Office.Interop.Excel.XlFileFormat]::xlOpenXMLWorkbook
          }
          '.xlsm' {
            [Microsoft.Office.Interop.Excel.XlFileFormat]::xlOpenXMLWorkbookMacroEnabled
          }
        }
        New-Workbook -Path $Path -FileFormat $fileFormat -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -ReadOnlyRecommended:$ReadOnlyRecommended -Initialize {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          $Workbook.Names.Add('TestName1', '=Sheet1!$A$1')
          $Workbook.Names.Add('TestName2', '=Sheet1!$A$2')
        }
      }
    }
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'removes a name by Path' {
        Initialize-WorkbookFixture -Path $path

        Remove-WorkbookName -Path $path -Index 1

        $name = Get-WorkbookName -Path $path | Where-Object -Property Name -EQ 'TestName2' | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName2'
      }
      It 'removes a name by LiteralPath' {
        Initialize-WorkbookFixture -Path $path

        Remove-WorkbookName -LiteralPath $path -Index 1

        $name = Get-WorkbookName -LiteralPath $path | Where-Object -Property Name -EQ 'TestName2' | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName2'
      }
      It 'removes a name by ValueFromPipeline' {
        Initialize-WorkbookFixture -Path $path

        $path | Remove-WorkbookName -Index 1

        $name = Get-WorkbookName -LiteralPath $path | Where-Object -Property Name -EQ 'TestName2' | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName2'
      }
      It 'removes a name by ValueFromPipelineByPropertyName' {
        Initialize-WorkbookFixture -Path $path

        [PSCustomObject]@{ PSPath = $path } | Remove-WorkbookName -Index 1

        $name = Get-WorkbookName -LiteralPath $path | Where-Object -Property Name -EQ 'TestName2' | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName2'
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not remove names when WhatIf is specified' {
        Initialize-WorkbookFixture -Path $path

        Remove-WorkbookName -LiteralPath $path -Index 1 -WhatIf

        $names = Get-WorkbookName -LiteralPath $path
        $names | Should-BeCollection -Count 2
      }
      It 'removes a name from a read-only recommended file when Force is specified' {
        Initialize-WorkbookFixture -Path $path -ReadOnlyRecommended

        Remove-WorkbookName -LiteralPath $path -Index 1 -Force -Confirm

        $name = Get-WorkbookName -LiteralPath $path | Where-Object -Property Name -EQ 'TestName2' | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Name | Should-BeString -Expected 'TestName2'
      }
    }
    Context 'Other parameters' {
      It 'removes a name in a file protected with PasswordToOpen' {
        Initialize-WorkbookFixture -Path $path -PasswordToOpen $password

        { Remove-WorkbookName -LiteralPath $path -Index 1 } | Should-Throw
        { Remove-WorkbookName -LiteralPath $path -Index 1 -PasswordToOpen (Get-Password) } | Should-Throw
        { Remove-WorkbookName -LiteralPath $path -Index 1 -PasswordToOpen $password } | Should -Not -Throw
      }
      It 'removes a name in a file protected with PasswordToModify' {
        Initialize-WorkbookFixture -Path $path -PasswordToModify $password

        { Remove-WorkbookName -LiteralPath $path -Index 1 } | Should-Throw
        { Remove-WorkbookName -LiteralPath $path -Index 1 -PasswordToModify (Get-Password) } | Should-Throw
        { Remove-WorkbookName -LiteralPath $path -Index 1 -PasswordToModify $password } | Should -Not -Throw
      }
      It 'removes multiple names by Index' {
        Initialize-WorkbookFixture -Path $path

        Remove-WorkbookName -LiteralPath $path -Index 1, 2

        Get-WorkbookName -LiteralPath $path | Should-BeNull
      }
      It 'removes a name by Name' {
        Initialize-WorkbookFixture -Path $path

        Remove-WorkbookName -LiteralPath $path -Index 'TestName1'

        Get-WorkbookName -LiteralPath $path | Where-Object -Property Name -EQ 'TestName1' | Should-BeNull
      }
      It 'removes multiple names by Name' {
        Initialize-WorkbookFixture -Path $path

        Remove-WorkbookName -LiteralPath $path -Index 'TestName1', 'TestName2'

        Get-WorkbookName -LiteralPath $path | Should-BeNull
      }
    }
    Context 'Edge cases' {
      It 'throws when read-only recommended file without Force' {
        Initialize-WorkbookFixture -Path $path -ReadOnlyRecommended

        { Remove-WorkbookName -LiteralPath $path -Index 1 } | Should-Throw
      }
      It 'does not throw when Index does not exist' {
        Initialize-WorkbookFixture -Path $path

        { Remove-WorkbookName -LiteralPath $path -Index 3 } | Should -Not -Throw
      }
      It 'does not throw when Name does not exist' {
        Initialize-WorkbookFixture -Path $path

        { Remove-WorkbookName -LiteralPath $path -Name 'TestName3' } | Should -Not -Throw
      }
    }
  }
  Describe 'Remove-WorkbookName' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null

      $app = [PSCustomObject]@{}
      $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }

      $file = [PSCustomObject]@{ ReadOnly = $false }
      $file | Add-Member -MemberType ScriptMethod -Name Save -Value { }
      $file | Add-Member -MemberType ScriptMethod -Name Close -Value { }

      Mock -CommandName New-WorkbookObject -MockWith { $app }
      Mock -CommandName Open-Workbook -MockWith { $file }
      Mock -CommandName Get-Workbook
      Mock -CommandName New-ErrorRecord
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Remove-WorkbookName -LiteralPath $path -Index 1 -WhatIf

        Should-NotInvoke -CommandName Open-Workbook
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Remove-WorkbookName -LiteralPath $path -Index 1 } | Should-Throw
        Should-NotInvoke -CommandName Open-Workbook
      }
    }
  }
  Describe 'Get-Worksheet' {
    BeforeAll {
      function Initialize-WorkbookFixture {
        [CmdletBinding()]
        param (
          [string]
          $Path,
          [SecureString]
          $PasswordToOpen = $null,
          [SecureString]
          $PasswordToModify = $null
        )
        $extension = [Path]::GetExtension($Path)
        $fileFormat = switch -Exact -CaseSensitive ($extension) {
          '.xlsx' {
            [Microsoft.Office.Interop.Excel.XlFileFormat]::xlOpenXMLWorkbook
          }
          '.xlsm' {
            [Microsoft.Office.Interop.Excel.XlFileFormat]::xlOpenXMLWorkbookMacroEnabled
          }
        }
        New-Workbook -Path $Path -FileFormat $fileFormat -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Initialize {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          $Workbook.Worksheets.Add(
            [Type]::Missing,
            $Workbook.Worksheets.Item($Workbook.Worksheets.Count)
          )
        }
      }
    }
    BeforeEach {
      $path = Get-TempFile -Extension '.xlsx'
    }
    Context 'ParameterSetName' {
      It 'gets worksheets by Path' {
        Initialize-WorkbookFixture -Path $path

        $worksheets = Get-Worksheet -Path $path

        $worksheets | Should-NotBeNull
        $worksheets | Should-BeCollection -Count 2
      }
      It 'gets worksheets by LiteralPath' {
        Initialize-WorkbookFixture -Path $path

        $worksheets = Get-Worksheet -LiteralPath $path

        $worksheets | Should-NotBeNull
        $worksheets | Should-BeCollection -Count 2
      }
      It 'gets worksheets by ValueFromPipeline' {
        Initialize-WorkbookFixture -Path $path

        $worksheets = $path | Get-Worksheet

        $worksheets | Should-NotBeNull
        $worksheets | Should-BeCollection -Count 2
      }
      It 'gets worksheets by ValueFromPipelineByPropertyName' {
        Initialize-WorkbookFixture -Path $path

        $worksheets = [PSCustomObject]@{ PSPath = $path } | Get-Worksheet

        $worksheets | Should-NotBeNull
        $worksheets | Should-BeCollection -Count 2
      }
    }
    Context 'Other parameters' {
      It 'works with xlsm files' {
        $path = Get-TempFile -Extension '.xlsm'
        Initialize-WorkbookFixture -Path $path

        $worksheets = Get-Worksheet -LiteralPath $path

        $worksheets | Should-NotBeNull
        $worksheets | Should-BeCollection -Count 2
      }
      It 'gets worksheets from a file protected with PasswordToOpen' {
        $password = Get-Password
        Initialize-WorkbookFixture -Path $path -PasswordToOpen $password

        { Get-Worksheet -LiteralPath $path } | Should-Throw
        { Get-Worksheet -LiteralPath $path -PasswordToOpen (Get-Password) } | Should-Throw
        { Get-Worksheet -LiteralPath $path -PasswordToOpen $password } | Should -Not -Throw
      }
      It 'gets worksheets from a file protected with PasswordToModify' {
        $password = Get-Password
        Initialize-WorkbookFixture -Path $path -PasswordToModify $password

        { Get-Worksheet -LiteralPath $path } | Should -Not -Throw
        { Get-Worksheet -LiteralPath $path -PasswordToModify (Get-Password) } | Should -Not -Throw
        { Get-Worksheet -LiteralPath $path -PasswordToModify $password } | Should -Not -Throw
      }
      It 'gets a single worksheet by Index' {
        Initialize-WorkbookFixture -Path $path

        $worksheet = Get-Worksheet -LiteralPath $path -Index 1

        $worksheet | Should-NotBeNull
        $worksheet | Should-HaveType -Expected [PSCustomObject]
      }
      It 'gets multiple worksheets by Index' {
        Initialize-WorkbookFixture -Path $path

        $worksheets = Get-Worksheet -LiteralPath $path -Index 1, 2

        $worksheets | Should-NotBeNull
        $worksheets | Should-BeCollection -Count 2
      }
      It 'gets a single worksheet by Name' {
        Initialize-WorkbookFixture -Path $path

        $worksheet = Get-Worksheet -LiteralPath $path -Index 'Sheet1'

        $worksheet | Should-NotBeNull
        $worksheet | Should-HaveType -Expected [PSCustomObject]
      }
      It 'gets multiple worksheets by Name' {
        Initialize-WorkbookFixture -Path $path

        $worksheets = Get-Worksheet -LiteralPath $path -Index 'Sheet1', 'Sheet2'

        $worksheets | Should-NotBeNull
        $worksheets | Should-BeCollection -Count 2
      }
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Set-Worksheet' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $name = 'Name'
      $value = 'Sheet'
    }
    Context 'ParameterSetName' {
      It 'updates a worksheet property by Path with Name and Value' {
        New-Workbook -Path $path

        Set-Worksheet -Path $path -Index 1 -Name $name -Value $value

        $worksheet = Get-Worksheet -Path $path -Index 1
        $worksheet.$name | Should-BeString -Expected $value
      }
      It 'updates a worksheet property by LiteralPath with Name and Value' {
        New-Workbook -Path $path

        Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value

        $worksheet = Get-Worksheet -LiteralPath $path -Index 1
        $worksheet.$name | Should-BeString -Expected $value
      }
      It 'updates a worksheet property by Path with InputObject' {
        New-Workbook -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        Set-Worksheet -Path $path -Index 1 -InputObject $properties

        $worksheet = Get-Worksheet -Path $path -Index 1
        $worksheet.$name | Should-BeString -Expected $value
      }
      It 'updates a worksheet property by LiteralPath with InputObject' {
        New-Workbook -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        Set-Worksheet -LiteralPath $path -Index 1 -InputObject $properties

        $worksheet = Get-Worksheet -LiteralPath $path -Index 1
        $worksheet.$name | Should-BeString -Expected $value
      }
      It 'updates a worksheet property by Path with ValueFromPipeline' {
        New-Workbook -Path $path

        $path | Set-Worksheet -Index 1 -Name $name -Value $value

        $worksheet = Get-Worksheet -Path $path -Index 1
        $worksheet.$name | Should-BeString -Expected $value
      }
      It 'updates a worksheet property by Path with ValueFromPipelineByPropertyName' {
        New-Workbook -Path $path

        [PSCustomObject]@{ PSPath = $path } | Set-Worksheet -Index 1 -Name $name -Value $value

        $worksheet = Get-Worksheet -LiteralPath $path -Index 1
        $worksheet.$name | Should-BeString -Expected $value
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not update properties when WhatIf is specified' {
        New-Workbook -Path $path

        Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value -Force -WhatIf

        $worksheet = Get-Worksheet -LiteralPath $path -Index 1
        $worksheet.$name | Should-NotBeString -Expected $value
      }
      It 'updates a read-only recommended file when Force is specified' {
        New-Workbook -Path $path -ReadOnlyRecommended

        Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value -Force -Confirm

        $worksheet = Get-Worksheet -LiteralPath $path -Index 1
        $worksheet.$name | Should-BeString -Expected $value
      }
    }
    Context 'Other parameters' {
      It 'updates a file protected with PasswordToOpen' {
        New-Workbook -Path $path -PasswordToOpen $password

        { Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value } | Should-Throw
        { Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value -PasswordToOpen (Get-Password) } | Should-Throw
        { Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value -PasswordToOpen $password } | Should -Not -Throw
      }
      It 'updates a file protected with PasswordToModify' {
        New-Workbook -Path $path -PasswordToModify $password

        { Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value } | Should-Throw
        { Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value -PasswordToModify (Get-Password) } | Should-Throw
        { Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value -PasswordToModify $password } | Should -Not -Throw
      }
      It 'returns updated worksheet properties when PassThru is specified' {
        New-Workbook -Path $path

        $property = Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value -PassThru

        $property | Should-BeString -Expected $value
      }
      It 'returns updated worksheet properties when PassThru is specified with InputObject' {
        New-Workbook -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        $property = Set-Worksheet -LiteralPath $path -Index 1 -InputObject $properties -PassThru

        $property | Should-BeString -Expected $value
      }
    }
    Context 'Edge cases' {
      It 'throws when read-only recommended file without Force' {
        New-Workbook -Path $path -ReadOnlyRecommended

        { Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value } | Should-Throw
      }
      It 'throws when invalid property is specified' {
        New-Workbook -Path $path

        { Set-Worksheet -LiteralPath $path -Index 1 -Name 'Dummy' -Value $value } | Should-Throw
      }
    }
  }
  Describe 'Set-Worksheet' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      $name = 'Name'
      $value = 'Sheet'
      New-Item -Path $path -ItemType File -Force | Out-Null

      $app = [PSCustomObject]@{}
      $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }

      $file = [PSCustomObject]@{ ReadOnly = $false }
      $file | Add-Member -MemberType ScriptMethod -Name Save -Value { }
      $file | Add-Member -MemberType ScriptMethod -Name Close -Value { }

      Mock -CommandName New-WorkbookObject -MockWith { $app }
      Mock -CommandName Open-Workbook -MockWith { $file }
      Mock -CommandName Set-FileProperty
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value -WhatIf

        Should-NotInvoke -CommandName Open-Workbook
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Set-Worksheet -LiteralPath $path -Index 1 -Name $name -Value $value } | Should-Throw
        Should-NotInvoke -CommandName Open-Workbook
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
  Describe 'Protect-Workbook' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'protects a workbook by Path with Password' {
        New-Workbook -Path $path

        Protect-Workbook -Path $path -PasswordToProtect $password

        Get-Workbook -Path $path -Name 'ProtectStructure' | Should-BeTrue
      }
      It 'protects a workbook by Path with ValueFromPipeline' {
        New-Workbook -Path $path

        $path | Protect-Workbook -PasswordToProtect $password

        Get-Workbook -Path $path -Name 'ProtectStructure' | Should-BeTrue
      }
      It 'protects a workbook by Path with ValueFromPipelineByPropertyName' {
        New-Workbook -Path $path

        [PSCustomObject]@{ PSPath = $path } | Protect-Workbook -PasswordToProtect $password

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' | Should-BeTrue
      }
      It 'protects a workbook by LiteralPath with Password' {
        New-Workbook -Path $path

        Protect-Workbook -LiteralPath $path -PasswordToProtect $password

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' | Should-BeTrue
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not protect a workbook when WhatIf is specified' {
        New-Workbook -Path $path

        Protect-Workbook -LiteralPath $path -PasswordToProtect $password -WhatIf

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' | Should-BeFalse
      }
      It 'protects a read-only recommended file when Force is specified' {
        New-Workbook -Path $path -ReadOnlyRecommended

        Protect-Workbook -LiteralPath $path -PasswordToProtect $password -Force -Confirm

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' | Should-BeTrue
      }
    }
    Context 'Other parameters' {
      It 'protects a workbook with PasswordToOpen' {
        New-Workbook -Path $path -PasswordToOpen $password

        { Protect-Workbook -Path $path -PasswordToProtect $password } | Should-Throw
        { Protect-Workbook -Path $path -PasswordToProtect $password -PasswordToOpen (Get-Password) } | Should-Throw
        { Protect-Workbook -Path $path -PasswordToProtect $password -PasswordToOpen $password } | Should -Not -Throw

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' -PasswordToOpen $password | Should-BeTrue
      }
      It 'protects a workbook with PasswordToModify' {
        New-Workbook -Path $path -PasswordToModify $password

        { Protect-Workbook -Path $path -PasswordToProtect $password } | Should-Throw
        { Protect-Workbook -Path $path -PasswordToProtect $password -PasswordToModify (Get-Password) } | Should-Throw
        { Protect-Workbook -Path $path -PasswordToProtect $password -PasswordToModify $password } | Should -Not -Throw

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' | Should-BeTrue
      }
      It 'protects a workbook without Password' {
        New-Workbook -Path $path

        Protect-Workbook -Path $path

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'throws when read-only recommended file without Force' {
        New-Workbook -Path $path -ReadOnlyRecommended

        { Protect-Workbook -LiteralPath $path -PasswordToProtect $password } | Should-Throw
      }
    }
  }
  Describe 'Protect-Workbook' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null

      $app = [PSCustomObject]@{}
      $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }

      Mock -CommandName New-WorkbookObject -MockWith { $app }
      Mock -CommandName Open-Workbook -MockWith {  }
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Protect-Workbook -LiteralPath $path -WhatIf

        Should-NotInvoke -CommandName Open-Workbook
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Protect-Workbook -LiteralPath $path } | Should-Throw
        Should-NotInvoke -CommandName Open-Workbook
      }
    }
  }
  Describe 'Unprotect-Workbook' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'unprotects a workbook by Path with Password' {
        New-Workbook -Path $path
        Protect-Workbook -Path $path -PasswordToProtect $password

        Unprotect-Workbook -Path $path -PasswordToProtect $password

        Get-Workbook -Path $path -Name 'ProtectStructure' | Should-BeFalse
      }
      It 'unprotects a workbook by LiteralPath with Password' {
        New-Workbook -Path $path
        Protect-Workbook -Path $path -PasswordToProtect $password

        Unprotect-Workbook -LiteralPath $path -PasswordToProtect $password

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' | Should-BeFalse
      }
      It 'unprotects a workbook by Path with ValueFromPipeline' {
        New-Workbook -Path $path
        Protect-Workbook -Path $path -PasswordToProtect $password

        $path | Unprotect-Workbook -PasswordToProtect $password

        Get-Workbook -Path $path -Name 'ProtectStructure' | Should-BeFalse
      }
      It 'unprotects a workbook by Path with ValueFromPipelineByPropertyName' {
        New-Workbook -Path $path
        Protect-Workbook -Path $path -PasswordToProtect $password

        [PSCustomObject]@{ PSPath = $path } | Unprotect-Workbook -PasswordToProtect $password

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' | Should-BeFalse
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not unprotect a workbook when WhatIf is specified' {
        New-Workbook -Path $path
        Protect-Workbook -Path $path -PasswordToProtect $password

        Unprotect-Workbook -LiteralPath $path -PasswordToProtect $password -WhatIf

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' | Should-BeTrue
      }
      It 'unprotects a read-only recommended file when Force is specified' {
        New-Workbook -Path $path -ReadOnlyRecommended
        Protect-Workbook -Path $path -PasswordToProtect $password -Force -Confirm

        Unprotect-Workbook -LiteralPath $path -PasswordToProtect $password -Force -Confirm

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' | Should-BeFalse
      }
    }
    Context 'Other parameters' {
      It 'unprotects a workbook with PasswordToOpen' {
        New-Workbook -Path $path -PasswordToOpen $password
        Protect-Workbook -Path $path -PasswordToProtect $password -PasswordToOpen $password

        { Unprotect-Workbook -LiteralPath $path -PasswordToProtect $password } | Should-Throw
        { Unprotect-Workbook -LiteralPath $path -PasswordToProtect $password -PasswordToOpen (Get-Password) } | Should-Throw
        { Unprotect-Workbook -LiteralPath $path -PasswordToProtect $password -PasswordToOpen $password } | Should -Not -Throw

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure'-PasswordToOpen $password | Should-BeFalse
      }
      It 'unprotects a workbook with PasswordToModify' {
        New-Workbook -Path $path -PasswordToModify $password
        Protect-Workbook -Path $path -PasswordToProtect $password -PasswordToModify $password

        { Unprotect-Workbook -LiteralPath $path -PasswordToProtect $password } | Should-Throw
        { Unprotect-Workbook -LiteralPath $path -PasswordToProtect $password -PasswordToModify (Get-Password) } | Should-Throw
        { Unprotect-Workbook -LiteralPath $path -PasswordToProtect $password -PasswordToModify $password } | Should -Not -Throw

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' | Should-BeFalse
      }
      It 'unprotects a workbook without Password' {
        New-Workbook -Path $path
        Protect-Workbook -Path $path

        Unprotect-Workbook -LiteralPath $path

        Get-Workbook -LiteralPath $path -Name 'ProtectStructure' | Should-BeFalse
      }
    }
    Context 'Edge cases' {
      It 'throws when the workbook is protected with a password and no password is provided' {
        New-Workbook -Path $path
        Protect-Workbook -Path $path -PasswordToProtect $password

        { Unprotect-Workbook -LiteralPath $path } | Should-Throw
      }
    }
  }
  Describe 'Unprotect-Workbook' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null

      $app = [PSCustomObject]@{}
      $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }

      Mock -CommandName New-WorkbookObject -MockWith { $app }
      Mock -CommandName Open-Workbook -MockWith { }
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Unprotect-Workbook -LiteralPath $path -WhatIf

        Should-NotInvoke -CommandName Open-Workbook
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Unprotect-Workbook -LiteralPath $path } | Should-Throw
        Should-NotInvoke -CommandName Open-Workbook
      }
    }
  }
  Describe 'Protect-Worksheet' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'protects a worksheet by Path with Password' {
        New-Workbook -Path $path

        Protect-Worksheet -Path $path -Index 1 -PasswordToProtect $password

        (Get-Worksheet -Path $path -Index 1).ProtectContents | Should-BeTrue
      }
      It 'protects a worksheet by LiteralPath with Password' {
        New-Workbook -Path $path

        Protect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password

        (Get-Worksheet -LiteralPath $path -Index 1).ProtectContents | Should-BeTrue
      }
      It 'protects a worksheet by Path with ValueFromPipeline' {
        New-Workbook -Path $path

        $path | Protect-Worksheet -Index 1 -PasswordToProtect $password

        (Get-Worksheet -Path $path -Index 1).ProtectContents | Should-BeTrue
      }
      It 'protects a worksheet by Path with ValueFromPipelineByPropertyName' {
        New-Workbook -Path $path

        [PSCustomObject]@{ PSPath = $path } | Protect-Worksheet -Index 1 -PasswordToProtect $password

        (Get-Worksheet -LiteralPath $path -Index 1).ProtectContents | Should-BeTrue
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not protect a worksheet when WhatIf is specified' {
        New-Workbook -Path $path

        Protect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password -WhatIf

        (Get-Worksheet -LiteralPath $path -Index 1).ProtectContents | Should-BeFalse
      }
      It 'protects a read-only recommended file when Force is specified' {
        New-Workbook -Path $path -ReadOnlyRecommended

        Protect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password -Force -Confirm

        (Get-Worksheet -LiteralPath $path -Index 1).ProtectContents | Should-BeTrue
      }
    }
    Context 'Other parameters' {
      It 'protects a worksheet with PasswordToOpen' {
        New-Workbook -Path $path -PasswordToOpen $password

        { Protect-Worksheet -Path $path -PasswordToProtect $password -Index 1 } | Should-Throw
        { Protect-Worksheet -Path $path -PasswordToProtect $password -Index 1 -PasswordToOpen (Get-Password) } | Should-Throw
        { Protect-Worksheet -Path $path -PasswordToProtect $password -Index 1 -PasswordToOpen $password } | Should -Not -Throw

        (Get-Worksheet -LiteralPath $path -Index 1 -PasswordToOpen $password).ProtectContents | Should-BeTrue
      }
      It 'protects a worksheet with PasswordToModify' {
        New-Workbook -Path $path -PasswordToModify $password

        { Protect-Worksheet -Path $path -PasswordToProtect $password -Index 1 } | Should-Throw
        { Protect-Worksheet -Path $path -PasswordToProtect $password -Index 1 -PasswordToModify (Get-Password) } | Should-Throw
        { Protect-Worksheet -Path $path -PasswordToProtect $password -Index 1 -PasswordToModify $password } | Should -Not -Throw

        (Get-Worksheet -LiteralPath $path -Index 1).ProtectContents | Should-BeTrue
      }
      It 'protects a worksheet without Password' {
        New-Workbook -Path $path

        Protect-Worksheet -Path $path -Index 1

        (Get-Worksheet -LiteralPath $path -Index 1).ProtectContents | Should-BeTrue
      }
      It 'warns when the worksheet is already protected' {
        New-Workbook -Path $path

        Protect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password

        (Get-Worksheet -LiteralPath $path -Index 1).ProtectContents | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'throws when read-only recommended file without Force' {
        New-Workbook -Path $path -ReadOnlyRecommended

        { Protect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password } | Should-Throw
      }
      It 'throws when the worksheet does not exist.' {
        New-Workbook -Path $path

        { Protect-Worksheet -LiteralPath $path -Index 2 -PasswordToProtect $password } | Should-Throw
      }
    }
  }
  Describe 'Protect-Worksheet' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null

      $app = [PSCustomObject]@{}
      $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }

      Mock -CommandName New-WorkbookObject -MockWith { $app }
      Mock -CommandName Open-Workbook -MockWith { }
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Protect-Worksheet -LiteralPath $path -WhatIf

        Should-NotInvoke -CommandName Open-Workbook
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Protect-Worksheet -LiteralPath $path } | Should-Throw
        Should-NotInvoke -CommandName Open-Workbook
      }
    }
  }
  Describe 'Unprotect-Worksheet' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'unprotects a worksheet by Path with Password' {
        New-Workbook -Path $path
        Protect-Worksheet -Path $path -Index 1 -PasswordToProtect $password

        Unprotect-Worksheet -Path $path -Index 1 -PasswordToProtect $password

        (Get-Worksheet -Path $path -Index 1).ProtectContents | Should-BeFalse
      }
      It 'unprotects a worksheet by Path with ValueFromPipeline' {
        New-Workbook -Path $path
        Protect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password

        $path | Unprotect-Worksheet -Index 1 -PasswordToProtect $password

        (Get-Worksheet -Path $path -Index 1).ProtectContents | Should-BeFalse
      }
      It 'unprotects a worksheet by Path with ValueFromPipelineByPropertyName' {
        New-Workbook -Path $path
        Protect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password

        [PSCustomObject]@{ PSPath = $path } | Unprotect-Worksheet -Index 1 -PasswordToProtect $password

        (Get-Worksheet -Path $path -Index 1).ProtectContents | Should-BeFalse
      }
      It 'unprotects a worksheet by LiteralPath with Password' {
        New-Workbook -Path $path
        Protect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password

        Unprotect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password

        (Get-Worksheet -Path $path -Index 1).ProtectContents | Should-BeFalse
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not unprotect a worksheet when WhatIf is specified' {
        New-Workbook -Path $path
        Protect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password

        Unprotect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password -WhatIf

        (Get-Worksheet -Path $path -Index 1).ProtectContents | Should-BeTrue
      }
      It 'unprotects a read-only recommended file when Force is specified' {
        New-Workbook -Path $path -ReadOnlyRecommended
        Protect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password -Force -Confirm

        Unprotect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password -Force -Confirm

        (Get-Worksheet -Path $path -Index 1).ProtectContents | Should-BeFalse
      }
    }
    Context 'Other parameters' {
      It 'unprotects a worksheet with PasswordToOpen' {
        New-Workbook -Path $path -PasswordToOpen $password
        Protect-Worksheet -Path $path -Index 1 -PasswordToProtect $password -PasswordToOpen $password

        { Unprotect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password } | Should-Throw
        { Unprotect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password -PasswordToOpen (Get-Password) } | Should-Throw
        { Unprotect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password -PasswordToOpen $password } | Should -Not -Throw

        (Get-Worksheet -Path $path -Index 1 -PasswordToOpen $password).ProtectContents | Should-BeFalse
      }
      It 'unprotects a worksheet with PasswordToModify' {
        New-Workbook -Path $path -PasswordToModify $password
        Protect-Worksheet -Path $path -Index 1 -PasswordToProtect $password -PasswordToModify $password

        { Unprotect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password } | Should-Throw
        { Unprotect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password -PasswordToModify (Get-Password) } | Should-Throw
        { Unprotect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password -PasswordToModify $password } | Should -Not -Throw

        (Get-Worksheet -Path $path -Index 1).ProtectContents | Should-BeFalse
      }
      It 'unprotects a worksheet without Password' {
        New-Workbook -Path $path
        Protect-Worksheet -Path $path -Index 1

        Unprotect-Worksheet -LiteralPath $path -Index 1

        (Get-Worksheet -Path $path -Index 1).ProtectContents | Should-BeFalse
      }
    }
    Context 'Edge cases' {
      It 'throws when read-only recommended file without Force' {
        New-Workbook -Path $path -ReadOnlyRecommended

        { Unprotect-Worksheet -LiteralPath $path -Index 1 -PasswordToProtect $password } | Should-Throw
      }
      It 'throws when the worksheet is protected with a password and no password is provided' {
        New-Workbook -Path $path
        Protect-Worksheet -Path $path -Index 1 -PasswordToProtect $password

        { Unprotect-Worksheet -LiteralPath $path -Index 1 } | Should-Throw
      }
    }
  }
  Describe 'Unprotect-Worksheet' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null

      $app = [PSCustomObject]@{}
      $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }

      Mock -CommandName New-WorkbookObject -MockWith { $app }
      Mock -CommandName Open-Workbook -MockWith { }
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Unprotect-Worksheet -LiteralPath $path -WhatIf

        Should-NotInvoke -CommandName Open-Workbook
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Unprotect-Worksheet -LiteralPath $path -Index 1 } | Should-Throw
        Should-NotInvoke -CommandName Open-Workbook
      }
    }
  }
}
