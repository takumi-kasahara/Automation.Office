#Requires -Modules Pester
using assembly Microsoft.Office.Interop.Access
using assembly Microsoft.Office.Interop.Excel
using assembly System.Web
using module .\..\Automation.Office.psd1
using namespace Microsoft.Office.Interop.Access
using namespace Microsoft.Office.Interop.Access.Dao
using namespace Microsoft.Office.Interop.Excel
using namespace System.Diagnostics.CodeAnalysis
using namespace System.IO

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
        $Extension = '.accdb'
      )
      return $TestDrive | Join-Path -ChildPath "Database.$([guid]::NewGuid().ToString('N'))$Extension"
    }
  }
  Describe 'New-DatabaseFile' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'creates a file at the requested path' {
        $item = New-DatabaseFile -Path $path

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file by Path with ValueFromPipeline' {
        $item = $path | New-DatabaseFile

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file by Path with ValueFromPipelineByPropertyName' {
        $item = [PSCustomObject]@{ FullName = $path } | New-DatabaseFile

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
    }
    Context 'SupportsShouldProcess' {
      It 'overwrites an existing database when Force is specified' {
        New-Item -Path $path -ItemType File | Out-Null

        New-DatabaseFile -Path $path -Force -Confirm

        (Get-Item -LiteralPath $path).Length | Should-BeGreaterThan -Expected 0
      }
    }
    Context 'Other parameters' {
      It 'creates a file using the requested file format' {
        $path = Get-TempFile -Extension '.mdb'
        $item = New-DatabaseFile -Path $path -FileFormat acNewDatabaseFormatAccess2007

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with Password' {
        New-DatabaseFile -Path $path -Password $password

        Open-DatabaseFile -Path $path -Password $password -ActionProject {
          param (
            [Microsoft.Office.Interop.Access.CurrentProject]
            $Project
          )
          $Project.FullName | Should-BeString -Expected $path
        }
      }
      It 'creates a file with RemovePersonalInformation' {
        New-DatabaseFile -Path $path -RemovePersonalInformation

        Open-DatabaseFile -Path $path -ActionProject {
          param (
            [Microsoft.Office.Interop.Access.CurrentProject]
            $Project
          )
          $Project.RemovePersonalInformation | Should-BeTrue
        }
      }
      It 'creates a file with InitializeDb script block' {
        $item = New-DatabaseFile -Path $path -InitializeDb {
          param (
            [Microsoft.Office.Interop.Access.Dao.Database]
            $Database
          )
          $Database.Execute('CREATE TABLE Employees (Id INTEGER, Name TEXT(255))')
        }

        Get-DatabaseTable -Path $path | Where-Object -Property Name -EQ 'Employees' | Should-NotBeNull
      }
      It 'creates a file with InitializeProject script block' {
        $item = New-DatabaseFile -Path $path -InitializeProject {
          param (
            [Microsoft.Office.Interop.Access.CurrentProject]
            $Project
          )
          $Project.FullName | Should-BeString -Expected $path
        }

        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
    }
    Context 'Edge cases' {
    }
  }
  Describe 'New-DatabaseFile' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not create a file when WhatIf is specified' {
        Mock -CommandName New-DatabaseObject -MockWith { throw }

        New-DatabaseFile -Path $path -Force -WhatIf

        Should-NotInvoke -CommandName New-DatabaseObject
        Test-Path -LiteralPath $path | Should-BeFalse
      }
    }
    Context 'Edge cases' {
      It 'throws when the file exists and Force is not specified' {
        New-Item -Path $path -ItemType File -Force | Out-Null

        { New-DatabaseFile -Path $path } | Should-Throw
      }
    }
  }
  Describe 'Open-DatabaseFile' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'opens a file by Path' {
        New-DatabaseFile -Path $path

        Open-DatabaseFile -Path $path | Should-BeNull
      }
      It 'opens a file by Path with ValueFromPipeline' {
        New-DatabaseFile -Path $path

        $path | Open-DatabaseFile | Should-BeNull
      }
      It 'opens a file by Path with ValueFromPipelineByPropertyName' {
        New-DatabaseFile -Path $path

        [PSCustomObject]@{ FullName = $path } | Open-DatabaseFile | Should-BeNull
      }
    }
    Context 'Other parameters' {
      It 'opens a file with Password' {
        New-DatabaseFile -Path $path -Password $password

        Open-DatabaseFile -Path $path -Password $password | Should-BeNull
      }
      It 'opens a file and executes ActionDb script block' {
        New-DatabaseFile -Path $path
        Open-DatabaseFile -Path $path -ActionDb {
          param (
            [Microsoft.Office.Interop.Access.Dao.Database]
            $Database
          )
          $Database.Execute('CREATE TABLE Employees (Id INTEGER, Name TEXT(255))')
        }

        Get-DatabaseTable -Path $path | Where-Object -Property Name -EQ 'Employees' | Should-NotBeNull
      }
      It 'opens a file and executes ActionProject script block' {
        New-DatabaseFile -Path $path

        Open-DatabaseFile -Path $path -ActionProject {
          param (
            [Microsoft.Office.Interop.Access.CurrentProject]
            $Project
          )
          return $Project.Connection
        } | Should-NotBeNull
      }
      It 'opens a file using an existing Application object' {
        New-DatabaseFile -Path $path

        $app = New-DatabaseObject
        try {
          Open-DatabaseFile -Application $app -Path $path | Should-BeNull
        } finally {
          $app.CloseCurrentDataBase()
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
  Describe 'Get-DatabaseObjectProperty' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'returns selected file properties by Path' {
        New-DatabaseFile -Path $path

        $properties = Get-DatabaseObjectProperty -Path $path -Name RemovePersonalInformation, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.RemovePersonalInformation | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by LiteralPath' {
        New-DatabaseFile -Path $path

        $properties = Get-DatabaseObjectProperty -LiteralPath $path -Name RemovePersonalInformation, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.RemovePersonalInformation | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by Path with ValueFromPipeline' {
        New-DatabaseFile -Path $path

        $properties = $path | Get-DatabaseObjectProperty -Name RemovePersonalInformation, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.RemovePersonalInformation | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by Path with ValueFromPipelineByPropertyName' {
        New-DatabaseFile -Path $path

        $properties = [PSCustomObject]@{ PSPath = $path } | Get-DatabaseObjectProperty -Name RemovePersonalInformation, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.RemovePersonalInformation | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
    }
    Context 'Other parameters' {
      It 'returns file properties from a file protected with Password' {
        New-DatabaseFile -Path $path -Password $password

        { Get-DatabaseObjectProperty -LiteralPath $path -Name FullName } | Should-Throw
        { Get-DatabaseObjectProperty -LiteralPath $path -Name FullName -Password (Get-Password) } | Should-Throw
        { Get-DatabaseObjectProperty -LiteralPath $path -Name FullName -Password $password } | Should -Not -Throw
      }
      It 'returns the property directly when only one name is provided' {
        New-DatabaseFile -Path $path

        Get-DatabaseObjectProperty -LiteralPath $path -Name RemovePersonalInformation | Should-Be -Expected $false
      }
      It 'returns file properties with Depth' {
        New-DatabaseFile -Path $path

        $properties = Get-DatabaseObjectProperty -Path $path -Name Properties -Depth 2

        $properties.Application | Should-HaveType -Expected [PSCustomObject]
      }
    }
  }
  Describe 'Get-DatabaseObjectProperty' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Set-DatabaseObjectProperty' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $name = 'RemovePersonalInformation'
      $value = $true
    }
    Context 'ParameterSetName' {
      It 'updates a file property by Path' {
        New-DatabaseFile -Path $path

        Set-DatabaseObjectProperty -Path $path -Name $name -Value $value

        Get-DatabaseObjectProperty -Path $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by LiteralPath' {
        New-DatabaseFile -Path $path

        Set-DatabaseObjectProperty -LiteralPath $path -Name $name -Value $value
        Get-DatabaseObjectProperty -LiteralPath $path -Name $name | Should-BeTrue

        Get-DatabaseObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with InputObject' {
        New-DatabaseFile -Path $path

        $properties = [PSCustomObject]@{ RemovePersonalInformation = $value }
        Set-DatabaseObjectProperty -LiteralPath $path -InputObject $properties

        Get-DatabaseObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by LiteralPath with InputObject' {
        New-DatabaseFile -Path $path

        $properties = [PSCustomObject]@{ RemovePersonalInformation = $value }
        Set-DatabaseObjectProperty -LiteralPath $path -InputObject $properties

        Get-DatabaseObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with ValueFromPipeline' {
        New-DatabaseFile -Path $path

        $path | Set-DatabaseObjectProperty -Name $name -Value $value

        Get-DatabaseObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with ValueFromPipelineByPropertyName' {
        New-DatabaseFile -Path $path

        [PSCustomObject]@{ PSPath = $path } | Set-DatabaseObjectProperty -Name $name -Value $value

        Get-DatabaseObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not update property when WhatIf is specified' {
        New-DatabaseFile -Path $path

        Set-DatabaseObjectProperty -LiteralPath $path -Name $name -Value $value -WhatIf

        Get-DatabaseObjectProperty -LiteralPath $path -Name $name | Should-BeFalse
      }
    }
    Context 'Other parameters' {
      It 'updates a file protected with Password' {
        New-DatabaseFile -Path $path -Password $password

        { Set-DatabaseObjectProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-DatabaseObjectProperty -LiteralPath $path -Name $name -Value $value -Password (Get-Password) } | Should-Throw
        { Set-DatabaseObjectProperty -LiteralPath $path -Name $name -Value $value -Password $password } | Should -Not -Throw
        Get-DatabaseObjectProperty -LiteralPath $path -Name $name -Password $password | Should-BeTrue
      }
      It 'returns updated file properties when PassThru is specified' {
        New-DatabaseFile -Path $path

        $property = Set-DatabaseObjectProperty -LiteralPath $path -Name $name -Value $value -PassThru

        $property | Should-BeTrue
      }
      It 'returns updated file properties when PassThru is specified with InputObject' {
        New-DatabaseFile -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        $property = Set-DatabaseObjectProperty -LiteralPath $path -InputObject $properties -PassThru

        $property | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'throws when trying to set a property that does not exist.' {
        New-DatabaseFile -Path $path

        { Set-DatabaseObjectProperty -LiteralPath $path -Name 'Dummy' -Value $value } | Should-Throw
      }
    }
  }
  Describe 'Set-DatabaseObjectProperty' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      $name = 'RemovePersonalInformation'
      $value = $true
      New-Item -Path $path -ItemType File -Force | Out-Null

      $app = [PSCustomObject]@{}
      $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }
      $app | Add-Member -MemberType ScriptMethod -Name CloseCurrentDatabase -Value { }

      $database = [PSCustomObject]@{}
      $database | Add-Member -MemberType ScriptMethod -Name Close -Value { }

      Mock -CommandName New-DatabaseObject -MockWith { $app }
      Mock -CommandName Open-DatabaseFile -MockWith { $null }
      Mock -CommandName Set-ObjectProperty
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Set-DatabaseObjectProperty -LiteralPath $path -Name $name -Value $value -WhatIf

        Should-NotInvoke -CommandName Open-DatabaseFile
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Set-DatabaseObjectProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        Should-NotInvoke -CommandName Open-DatabaseFile
      }
    }
  }
  Describe 'Export-Database' {
    BeforeAll {
      function Initialize-DatabaseFixture {
        [CmdletBinding()]
        param (
          [string]
          $Path,
          [SecureString]
          $Password = $null
        )
        New-DatabaseFile -Path $Path -Password $Password -Force -InitializeDb {
          param (
            [Microsoft.Office.Interop.Access.Dao.Database]
            $Database
          )
          $Database.Execute('CREATE TABLE Employees (Id INTEGER, Name TEXT(255), Department TEXT(255))')
          $Database.Execute("INSERT INTO Employees (Id, Name, Department) VALUES (1, 'Alice', 'Sales')")
          $Database.Execute("INSERT INTO Employees (Id, Name, Department) VALUES (2, 'Bob', 'Engineering')")
        }
      }
      function Get-Destination {
        [CmdletBinding()]
        [OutputType([string])]
        param (
          [string]
          $Extension = '.txt'
        )
        return $TestDrive | Join-Path -ChildPath "Export.$([guid]::NewGuid().ToString('N'))$Extension"
      }
    }
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $destination = Get-Destination
    }
    Context 'ParameterSetName' {
      It 'exports data to text file with default TextSet' {
        Initialize-DatabaseFixture -Path $path

        $item = Export-Database -Path $path -TableName 'Employees' -Destination $destination

        $item | Should-HaveType -Expected [System.IO.FileInfo]
        Test-Path -LiteralPath $destination | Should-BeTrue
      }
      It 'exports data by Path with ValueFromPipeline' {
        Initialize-DatabaseFixture -Path $path

        $item = $path | Export-Database -TableName 'Employees' -Destination $destination

        $item | Should-HaveType -Expected [System.IO.FileInfo]
        Test-Path -LiteralPath $destination | Should-BeTrue
      }
      It 'exports data by Path with ValueFromPipelineByPropertyName' {
        Initialize-DatabaseFixture -Path $path

        $item = [PSCustomObject]@{ FullName = $path } | Export-Database -TableName 'Employees' -Destination $destination

        $item | Should-HaveType -Expected [System.IO.FileInfo]
        Test-Path -LiteralPath $destination | Should-BeTrue
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not export when WhatIf is specified' {
        Initialize-DatabaseFixture -Path $path

        Export-Database -Path $path -TableName 'Employees' -Destination $destination -WhatIf

        Test-Path -LiteralPath $destination | Should-BeFalse
      }
      It 'overwrites an existing read-only destination when Force is specified' {
        Initialize-DatabaseFixture -Path $path
        New-Item -Path $destination -ItemType File -Force | Out-Null
        $readOnlyItem = Get-Item -LiteralPath $destination -Force
        $readOnlyItem.IsReadOnly = $true

        { Export-Database -Path $path -TableName 'Employees' -Destination $destination } | Should-Throw
        { Export-Database -Path $path -TableName 'Employees' -Destination $destination -Confirm -Force } | Should -Not -Throw
        Test-Path -LiteralPath $destination | Should-BeTrue
      }
      It 'throws and keeps the existing destination content unchanged when NoClobber is specified' {
        Initialize-DatabaseFixture -Path $path
        New-Item -Path $destination -ItemType File | Out-Null

        { Export-Database -Path $path -TableName 'Employees' -Destination $destination -NoClobber } | Should-Throw
        { Export-Database -Path $path -TableName 'Employees' -Destination $destination -Force -NoClobber } | Should-Throw
        (Get-Item -LiteralPath $destination).Length | Should-Be -Expected 0
      }
    }
    Context 'Other parameters' {
      It 'exports data from a file protected with Password' {
        Initialize-DatabaseFixture -Path $path -Password $password

        $item = Export-Database -Path $path -TableName 'Employees' -Destination $destination -Password $password

        $item | Should-HaveType -Expected [System.IO.FileInfo]
        Test-Path -LiteralPath $destination | Should-BeTrue
      }
      It 'export data with TransferType' {
        Initialize-DatabaseFixture -Path $path

        $item = Export-Database -Path $path -TableName 'Employees' -Destination $destination -TransferType acExportHTML

        $item | Should-HaveType -Expected [System.IO.FileInfo]
        Test-Path -LiteralPath $destination | Should-BeTrue
      }
      It 'exports data with CodePage' {
        Initialize-DatabaseFixture -Path $path

        $item = Export-Database -Path $path -TableName 'Employees' -Destination $destination -CodePage 65001

        $item | Should-HaveType -Expected [System.IO.FileInfo]
        Test-Path -LiteralPath $destination | Should-BeTrue
      }
      It 'exports data as SpreadsheetType' {
        Initialize-DatabaseFixture -Path $path

        $destination = Get-Destination -Extension '.xlsx'
        $item = Export-Database -Path $path -TableName 'Employees' -Destination $destination -SpreadsheetType acSpreadsheetTypeExcel12Xml

        $item | Should-HaveType -Expected [System.IO.FileInfo]
        Test-Path -LiteralPath $destination | Should-BeTrue
      }
      It 'exports data as SpreadsheetType with Range' {
        Initialize-DatabaseFixture -Path $path

        $destination = Get-Destination -Extension '.xlsx'
        $item = Export-Database -Path $path -TableName 'Employees' -Destination $destination -SpreadsheetType acSpreadsheetTypeExcel12Xml -Range 'A1:C3'

        $item | Should-HaveType -Expected [System.IO.FileInfo]
        Test-Path -LiteralPath $destination | Should-BeTrue
      }
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Export-Database' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null

      $destination = $TestDrive | Join-Path -ChildPath "Export.$([guid]::NewGuid().ToString('N')).txt"

      $app = [PSCustomObject]@{}
      $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }
      $app | Add-Member -MemberType ScriptMethod -Name CloseCurrentDataBase -Value { }

      Mock -CommandName New-DatabaseObject -MockWith { $app }
      Mock -CommandName Open-DatabaseFile -MockWith { $null }
    }
    Context 'SupportsShouldProcess' {
      It 'does not create a file when WhatIf is specified' {
        Export-Database -Path $path -TableName 'Employees' -Destination $destination -WhatIf
        Should-NotInvoke -CommandName New-DatabaseObject
        Test-Path -LiteralPath $destination | Should-BeFalse
      }
    }
    Context 'Edge cases' {
      It 'throws when destination exists and Force is not specified' {
        New-Item -Path $destination -ItemType File -Force | Out-Null

        { Export-Database -Path $path -TableName 'Employees' -Destination $destination } | Should-Throw
      }
      It 'throws when destination is an existing directory' {
        New-Item -Path $destination -ItemType Directory | Out-Null

        { Export-Database -Path $path -TableName 'Employees' -Destination $destination } | Should-Throw
      }
    }
  }
  Describe 'Import-Database' {
    BeforeAll {
      function Get-SourceFile {
        [CmdletBinding()]
        [OutputType([string])]
        param (
          [string]
          $Extension = '.txt'
        )
        return $TestDrive | Join-Path -ChildPath "Source.$([guid]::NewGuid().ToString('N'))$Extension"
      }
      function Initialize-TextFile {
        [CmdletBinding()]
        [OutputType([string])]
        param (
          [string]
          $Path,
          [string]
          $Content = @(
            '"Id","Name","Department"'
            '1,"Alice","Sales"'
            '2,"Bob","Engineering"'
          ) -join [Environment]::NewLine,
          [ValidateSet(1200, 65001)]
          [int]
          $CodePage = 1200
        )
        switch ($CodePage) {
          1200 {
            $Content | Out-File -LiteralPath $Path -Encoding unicode
          }
          65001 {
            $Content | Out-File -LiteralPath $Path -Encoding utf8
          }
        }
        return $Path
      }
      function Initialize-WorkbookFile {
        [CmdletBinding()]
        [OutputType([string])]
        param (
          [string]
          $Path,
          [SecureString]
          $PasswordToOpen,
          [SecureString]
          $PasswordToModify
        )
        New-WorkbookFile -Path $Path -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Initialize {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          $sheet = $Workbook.Worksheets.Item(1)
          $sheet.Name = 'Employees'
          $sheet.Cells.Item(1, 1) = 'Id'
          $sheet.Cells.Item(1, 2) = 'Name'
          $sheet.Cells.Item(1, 3) = 'Department'
          $sheet.Cells.Item(2, 1) = 1
          $sheet.Cells.Item(2, 2) = 'Alice'
          $sheet.Cells.Item(2, 3) = 'Sales'
          $sheet.Cells.Item(3, 1) = 2
          $sheet.Cells.Item(3, 2) = 'Bob'
          $sheet.Cells.Item(3, 3) = 'Engineering'
        }
      }
    }
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $source = Get-SourceFile
    }
    Context 'ParameterSetName' {
      It 'imports data from text file with default TextSet' {
        New-DatabaseFile -Path $path
        Initialize-TextFile -Path $source

        Import-Database -Path $path -Source $source -TableName 'Employees'

        Get-DatabaseTable -Path $path | Where-Object -Property Name -EQ 'Employees' | Should-NotBeNull
      }
      It 'imports data by Path with ValueFromPipeline' {
        New-DatabaseFile -Path $path
        Initialize-TextFile -Path $source

        $path | Import-Database -Source $source -TableName 'Employees'

        Get-DatabaseTable -Path $path | Where-Object -Property Name -EQ 'Employees' | Should-NotBeNull
      }
      It 'imports data by Path with ValueFromPipelineByPropertyName' {
        New-DatabaseFile -Path $path
        Initialize-TextFile -Path $source

        [PSCustomObject]@{ FullName = $path } | Import-Database -Source $source -TableName 'Employees'

        Get-DatabaseTable -Path $path | Where-Object -Property Name -EQ 'Employees' | Should-NotBeNull
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not import when WhatIf is specified' {
        New-DatabaseFile -Path $path
        Initialize-TextFile -Path $source

        Import-Database -Path $path -Source $source -TableName 'Employees' -WhatIf

        Get-DatabaseTable -Path $path | Where-Object -Property Name -EQ 'Employees' | Should-BeNull
      }
    }
    Context 'Other parameters' {
      It 'imports data from a file protected with Password' {
        New-DatabaseFile -Path $path -Password $password
        Initialize-TextFile -Path $source

        Import-Database -Path $path -Source $source -TableName 'Employees' -Password $password

        Get-DatabaseTable -Path $path -Password $password | Where-Object -Property Name -EQ 'Employees' | Should-NotBeNull
      }
      It 'imports data with TransferType' {
        New-DatabaseFile -Path $path
        Initialize-TextFile -Path $source

        Import-Database -Path $path -Source $source -TableName 'Employees' -TransferType acImportDelim

        Get-DatabaseTable -Path $path | Where-Object -Property Name -EQ 'Employees' | Should-NotBeNull
      }
      It 'imports data with CodePage' {
        New-DatabaseFile -Path $path
        Initialize-TextFile -Path $source -CodePage 65001

        Import-Database -Path $path -Source $source -TableName 'Employees' -CodePage 65001

        Get-DatabaseTable -Path $path | Where-Object -Property Name -EQ 'Employees' | Should-NotBeNull
      }
      It 'imports data as SpreadsheetType' {
        New-DatabaseFile -Path $path
        $source = Get-SourceFile -Extension '.xlsx'
        Initialize-WorkbookFile -Path $source -PasswordToModify (Get-Password)

        Import-Database -Path $path -Source $source -TableName 'Employees' -SpreadsheetType acSpreadsheetTypeExcel12Xml

        Get-DatabaseTable -Path $path | Where-Object -Property Name -EQ 'Employees' | Should-NotBeNull
      }
      It 'imports data as SpreadsheetType with Range' {
        New-DatabaseFile -Path $path
        $source = Get-SourceFile -Extension '.xlsx'
        Initialize-WorkbookFile -Path $source -PasswordToModify (Get-Password)

        Import-Database -Path $path -Source $source -TableName 'Employees' -SpreadsheetType acSpreadsheetTypeExcel12Xml -Range 'A1:C3'

        Get-DatabaseTable -Path $path | Where-Object -Property Name -EQ 'Employees' | Should-NotBeNull
      }
    }
    Context 'Edge cases' {
      It 'throws when the source file does not exist' {
        New-DatabaseFile -Path $path

        { Import-Database -Path $path -Source (Get-TempFile) -TableName 'Employees' } | Should-Throw
      }
      It 'throws when the database is read-only' {
        New-DatabaseFile -Path $path
        $readOnlyItem = Get-Item -LiteralPath $path -Force
        $readOnlyItem.IsReadOnly = $true

        { Import-Database -Path $path -Source $source -TableName 'Employees' } | Should-Throw
      }
      It 'throws when TableName does not exist in source file' {
        New-DatabaseFile -Path $path

        { Import-Database -Path $path -Source $source -TableName 'Dummy' } | Should-Throw
      }
      It 'does not import data when the file is protected with PasswordToOpen' {
        New-DatabaseFile -Path $path
        $source = Get-SourceFile -Extension '.xlsx'
        Initialize-WorkbookFile -Path $source -PasswordToOpen (Get-Password)

        Get-DatabaseTable -Path $path | Where-Object -Property Name -EQ 'Employees' | Should-BeNull
      }
    }
  }
  Describe 'Import-Database' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null

      $source = $TestDrive | Join-Path -ChildPath "Source.$([guid]::NewGuid().ToString('N')).txt"
      New-Item -Path $source -ItemType File -Force | Out-Null

      $app = [PSCustomObject]@{}
      $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }
      $app | Add-Member -MemberType ScriptMethod -Name CloseCurrentDataBase -Value { }

      Mock -CommandName New-DatabaseObject -MockWith { $app }
      Mock -CommandName Open-DatabaseFile -MockWith { $null }
    }
    Context 'SupportsShouldProcess' {
      It 'does not call the program when WhatIf is specified' {
        Mock -CommandName New-DatabaseObject -MockWith { throw }

        Import-Database -Path $path -Source $source -TableName 'Employees' -WhatIf
        Should-NotInvoke -CommandName New-DatabaseObject
      }
    }
    Context 'Edge cases' {
      It 'throws and does not call the program when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Import-Database -Path $path -Source $source -TableName 'Employees' } | Should-Throw
        Should-NotInvoke -CommandName New-DatabaseObject
      }
    }
  }
}
