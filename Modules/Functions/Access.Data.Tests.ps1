#Requires -Modules Pester
using assembly Microsoft.Office.Interop.Access
using assembly System.Web
using module .\..\Automation.Office.psd1
using namespace Microsoft.Office.Interop.Access
using namespace Microsoft.Office.Interop.Access.Dao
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
        $Database.CreateQueryDef('vwSalesEmployees', "SELECT Id, Name FROM Employees WHERE Department = 'Sales'")
      }
    }
  }
  Describe 'Get-DatabaseTable' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile -Extension '.accdb'
    }
    Context 'ParameterSetName' {
      It 'gets tables by Path' {
        Initialize-DatabaseFixture -Path $path

        $tables = Get-DatabaseTable -Path $path

        ($tables | Where-Object -Property Name -EQ 'Employees') | Should-NotBeNull
      }
      It 'gets tables by LiteralPath' {
        Initialize-DatabaseFixture -Path $path

        $tables = Get-DatabaseTable -LiteralPath $path

        ($tables | Where-Object -Property Name -EQ 'Employees') | Should-NotBeNull
      }
      It 'gets tables by ValueFromPipeline' {
        Initialize-DatabaseFixture -Path $path

        $tables = $path | Get-DatabaseTable

        ($tables | Where-Object -Property Name -EQ 'Employees') | Should-NotBeNull
      }
      It 'gets tables by ValueFromPipelineByPropertyName' {
        Initialize-DatabaseFixture -Path $path

        $tables = [PSCustomObject]@{ PSPath = $path } | Get-DatabaseTable

        ($tables | Where-Object -Property Name -EQ 'Employees') | Should-NotBeNull
      }
    }
    Context 'Output' {
      It 'returns expected properties' {
        Initialize-DatabaseFixture -Path $path

        $table = Get-DatabaseTable -LiteralPath $path | Where-Object -Property Name -EQ 'Employees' | Select-Object -First 1

        $table | Should-NotBeNull
        $table.Path | Should-BeString -Expected $path
        $table.Type | Should-BeString -Expected 'TABLE'
        $table.Name | Should-BeString -Expected 'Employees'
      }
    }
    Context 'Other parameters' {
      It 'works with mdb files' {
        $path = Get-TempFile -Extension '.mdb'
        Initialize-DatabaseFixture -Path $path

        $tables = Get-DatabaseTable -LiteralPath $path

        ($tables | Where-Object -Property Name -EQ 'Employees') | Should-NotBeNull
      }
      It 'gets tables from a file protected with Password' {
        Initialize-DatabaseFixture -Path $path -Password $password

        { Get-DatabaseTable -LiteralPath $path } | Should-Throw
        { Get-DatabaseTable -LiteralPath $path -Password (Get-Password) } | Should-Throw
        { Get-DatabaseTable -LiteralPath $path -Password $password } | Should -Not -Throw
      }
    }
    Context 'Edge cases' {
      It 'throws for unsupported extensions' {
        $path = Get-TempFile -Extension '.txt'
        New-Item -Path $path -ItemType File -Force | Out-Null

        { Get-DatabaseTable -LiteralPath $path } | Should-Throw
      }
    }
  }
  Describe 'Get-DatabaseTableColumn' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile -Extension '.accdb'
    }
    Context 'ParameterSetName' {
      It 'gets table columns by Path' {
        Initialize-DatabaseFixture -Path $path

        $columns = Get-DatabaseTableColumn -Path $path -Table 'Employees'

        $columns | Should-NotBeNull
      }
      It 'gets table columns by LiteralPath' {
        Initialize-DatabaseFixture -Path $path

        $columns = Get-DatabaseTableColumn -LiteralPath $path -Table 'Employees'

        $columns | Should-NotBeNull
      }
      It 'gets table columns by ValueFromPipeline' {
        Initialize-DatabaseFixture -Path $path

        $columns = $path | Get-DatabaseTableColumn -Table 'Employees'

        $columns | Should-NotBeNull
      }
      It 'gets table columns by ValueFromPipelineByPropertyName' {
        Initialize-DatabaseFixture -Path $path

        $columns = [PSCustomObject]@{ PSPath = $path } | Get-DatabaseTableColumn -Table 'Employees'

        $columns | Should-NotBeNull
      }
    }
    Context 'Output' {
      It 'returns expected column metadata' {
        Initialize-DatabaseFixture -Path $path

        $columns = Get-DatabaseTableColumn -LiteralPath $path -Table 'Employees'

        $id = $columns | Where-Object -Property ColumnName -EQ 'Id' | Select-Object -First 1
        $id | Should-NotBeNull
        $id.Path | Should-BeString -Expected $path
        $id.ObjectType | Should-BeString -Expected 'Table'
        $id.ObjectName | Should-BeString -Expected 'Employees'
        $id.ColumnName | Should-BeString -Expected 'Id'
        $id.Ordinal | Should-HaveType -Expected [int]
        $id.DataType | Should-NotBeNull
        $name = $columns | Where-Object -Property ColumnName -EQ 'Name' | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Path | Should-BeString -Expected $path
        $name.ObjectType | Should-BeString -Expected 'Table'
        $name.ObjectName | Should-BeString -Expected 'Employees'
        $name.ColumnName | Should-BeString -Expected 'Name'
        $name.Ordinal | Should-HaveType -Expected [int]
        $name.DataType | Should-NotBeNull
      }
    }
    Context 'Other parameters' {
      It 'works with mdb files' {
        $path = Get-TempFile -Extension '.mdb'
        Initialize-DatabaseFixture -Path $path

        $columns = Get-DatabaseTableColumn -LiteralPath $path -Table 'Employees'

        $columns | Should-NotBeNull
      }
      It 'gets table columns from a file protected with Password' {
        Initialize-DatabaseFixture -Path $path -Password $password

        { Get-DatabaseTableColumn -LiteralPath $path -Table 'Employees' } | Should-Throw
        { Get-DatabaseTableColumn -LiteralPath $path -Table 'Employees' -Password (Get-Password) } | Should-Throw
        { Get-DatabaseTableColumn -LiteralPath $path -Table 'Employees' -Password $password } | Should -Not -Throw
      }
    }
    Context 'Edge cases' {
      It 'throws for missing table' {
        Initialize-DatabaseFixture -Path $path

        { Get-DatabaseTableColumn -LiteralPath $path -Table 'Dummy' } | Should-Throw
      }
    }
  }
  Describe 'Invoke-DatabaseQuery' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile -Extension '.accdb'
    }
    Context 'ParameterSetName' {
      It 'gets table data by Path' {
        Initialize-DatabaseFixture -Path $path

        $rows = Invoke-DatabaseQuery -Path $path -Table 'Employees'

        $rows | Should-BeCollection -Count 2
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Table'
        $rows[0].ObjectName | Should-BeString -Expected 'Employees'
        $rows[0].Id | Should-Be -Expected 1
        $rows[0].Name | Should-BeString -Expected 'Alice'
        $rows[0].Department | Should-BeString -Expected 'Sales'
      }
      It 'gets table data by LiteralPath' {
        Initialize-DatabaseFixture -Path $path

        $rows = Invoke-DatabaseQuery -LiteralPath $path -Table 'Employees'

        $rows | Should-BeCollection -Count 2
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Table'
        $rows[0].ObjectName | Should-BeString -Expected 'Employees'
        $rows[0].Id | Should-Be -Expected 1
        $rows[0].Name | Should-BeString -Expected 'Alice'
        $rows[0].Department | Should-BeString -Expected 'Sales'
      }
      It 'gets table data by ValueFromPipeline' {
        Initialize-DatabaseFixture -Path $path

        $rows = $path | Invoke-DatabaseQuery -Table 'Employees'

        $rows | Should-BeCollection -Count 2
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Table'
        $rows[0].ObjectName | Should-BeString -Expected 'Employees'
        $rows[0].Id | Should-Be -Expected 1
        $rows[0].Name | Should-BeString -Expected 'Alice'
        $rows[0].Department | Should-BeString -Expected 'Sales'
      }
      It 'gets table data by ValueFromPipelineByPropertyName' {
        Initialize-DatabaseFixture -Path $path

        $rows = [PSCustomObject]@{ PSPath = $path } | Invoke-DatabaseQuery -Table 'Employees'

        $rows | Should-BeCollection -Count 2
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Table'
        $rows[0].ObjectName | Should-BeString -Expected 'Employees'
        $rows[0].Id | Should-Be -Expected 1
        $rows[0].Name | Should-BeString -Expected 'Alice'
        $rows[0].Department | Should-BeString -Expected 'Sales'
      }
      It 'gets table data with selected columns' {
        Initialize-DatabaseFixture -Path $path

        $rows = Invoke-DatabaseQuery -LiteralPath $path -Table 'Employees' -Columns Id, Name

        $rows | Should-BeCollection -Count 2
        $rows[0].PSObject.Properties.Name | Should-ContainCollection -Expected 'Id'
        $rows[0].PSObject.Properties.Name | Should-ContainCollection -Expected 'Name'
        $rows[0].PSObject.Properties.Name | Should-NotContainCollection -Expected 'Department'
      }
      It 'gets view data with selected columns' {
        Initialize-DatabaseFixture -Path $path

        $rows = Invoke-DatabaseQuery -LiteralPath $path -View vwSalesEmployees -Columns Id, Name

        $rows | Should-BeCollection -Count 1
        $rows[0].PSObject.Properties.Name | Should-ContainCollection -Expected 'Id'
        $rows[0].PSObject.Properties.Name | Should-ContainCollection -Expected 'Name'
      }
      It 'gets data by Query' {
        Initialize-DatabaseFixture -Path $path

        $select = 'SELECT [Id], [Name] FROM Employees WHERE [Id] = 1'
        $rows = Invoke-DatabaseQuery -LiteralPath $path -Query $select

        $rows | Should-BeCollection -Count 1
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Query'
        $rows[0].ObjectName | Should-BeString -Expected $select
        $rows[0].Id | Should-Be -Expected 1
        $rows[0].Name | Should-BeString -Expected 'Alice'

      }
    }
    Context 'Input' {
      It 'inserts rows and returns affected count' {
        $insert = "INSERT INTO [Employees] (Id, Name, Department) VALUES (3, 'Carol', 'Marketing')"
        $select = 'SELECT * FROM [Employees] WHERE [Id] = 3'
        Initialize-DatabaseFixture -Path $path

        $result = Invoke-DatabaseQuery -LiteralPath $path -Query $insert
        $result | Should-NotBeNull
        $result.Path | Should-BeString -Expected $path
        $result.ObjectType | Should-BeString -Expected 'Query'
        $result.ObjectName | Should-BeString -Expected $insert
        $result.RecordsAffected | Should-Be -Expected 1
        $rows = Invoke-DatabaseQuery -LiteralPath $path -Query $select
        $rows | Should-BeCollection -Count 1
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Query'
        $rows[0].ObjectName | Should-BeString -Expected $select
        $rows[0].Id | Should-Be -Expected 3
        $rows[0].Name | Should-BeString -Expected 'Carol'
        $rows[0].Department | Should-BeString -Expected 'Marketing'
      }
      It 'updates rows and returns affected count' {
        $update = "UPDATE [Employees] SET [Department] = 'Marketing' WHERE [Id] = 1"
        $select = 'SELECT * FROM [Employees] WHERE [Id] = 1'
        Initialize-DatabaseFixture -Path $path

        $result = Invoke-DatabaseQuery -LiteralPath $path -Query $update
        $result | Should-NotBeNull
        $result.Path | Should-BeString -Expected $path
        $result.ObjectType | Should-BeString -Expected 'Query'
        $result.ObjectName | Should-BeString -Expected $update
        $result.RecordsAffected | Should-Be -Expected 1
        $rows = Invoke-DatabaseQuery -LiteralPath $path -Query $select
        $rows | Should-BeCollection -Count 1
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Query'
        $rows[0].ObjectName | Should-BeString -Expected $select
        $rows[0].Id | Should-Be -Expected 1
        $rows[0].Name | Should-BeString -Expected 'Alice'
        $rows[0].Department | Should-BeString -Expected 'Marketing'
      }
      It 'deletes rows and returns affected count' {
        Initialize-DatabaseFixture -Path $path

        $delete = 'DELETE FROM [Employees] WHERE [Id] = 2'
        $result = Invoke-DatabaseQuery -LiteralPath $path -Query $delete

        $result | Should-NotBeNull
        $result.Path | Should-BeString -Expected $path
        $result.ObjectType | Should-BeString -Expected 'Query'
        $result.ObjectName | Should-BeString -Expected $delete
        $result.RecordsAffected | Should-Be -Expected 1
      }
      It 'returns zero affected count when no rows match' {
        Initialize-DatabaseFixture -Path $path

        $delete = 'DELETE FROM [Employees] WHERE [Id] = 999'
        $result = Invoke-DatabaseQuery -LiteralPath $path -Query $delete

        $result | Should-NotBeNull
        $result.Path | Should-BeString -Expected $path
        $result.ObjectType | Should-BeString -Expected 'Query'
        $result.ObjectName | Should-BeString -Expected $delete
        $result.RecordsAffected | Should-Be -Expected 0
      }
    }
    Context 'Output' {
      It 'returns row metadata and column values for table data' {
        Initialize-DatabaseFixture -Path $path

        $row = Invoke-DatabaseQuery -LiteralPath $path -Table 'Employees' | Where-Object -Property Id -EQ 1 | Select-Object -First 1

        $row | Should-NotBeNull
        $row.Path | Should-BeString -Expected $path
        $row.ObjectType | Should-BeString -Expected 'Table'
        $row.ObjectName | Should-BeString -Expected 'Employees'
        $row.Id | Should-Be -Expected 1
        $row.Name | Should-BeString -Expected 'Alice'
      }
      It 'returns row metadata and column values for view data' {
        Initialize-DatabaseFixture -Path $path

        $row = Invoke-DatabaseQuery -LiteralPath $path -View vwSalesEmployees | Select-Object -First 1

        $row | Should-NotBeNull
        $row.Path | Should-BeString -Expected $path
        $row.ObjectType | Should-BeString -Expected 'View'
        $row.ObjectName | Should-BeString -Expected 'vwSalesEmployees'
        $row.Id | Should-Be -Expected 1
        $row.Name | Should-BeString -Expected 'Alice'
      }
    }
    Context 'Other parameters' {
      It 'works with mdb files' {
        $path = Get-TempFile -Extension '.mdb'
        Initialize-DatabaseFixture -Path $path

        $rows = Invoke-DatabaseQuery -LiteralPath $path -Table 'Employees'

        $rows | Should-BeCollection -Count 2
      }
      It 'gets table data from a file protected with Password' {
        Initialize-DatabaseFixture -Path $path -Password $password

        $rows = Invoke-DatabaseQuery -LiteralPath $path -Table 'Employees' -Password $password

        $rows | Should-BeCollection -Count 2
      }
      It 'gets view data from a file protected with Password' {
        Initialize-DatabaseFixture -Path $path -Password $password

        $rows = Invoke-DatabaseQuery -LiteralPath $path -View vwSalesEmployees -Password $password

        $rows | Should-BeCollection -Count 1
      }
      It 'gets query data from a file protected with Password' {
        Initialize-DatabaseFixture -Path $path -Password $password

        { Invoke-DatabaseQuery -LiteralPath $path -Table 'Employees' } | Should-Throw
        { Invoke-DatabaseQuery -LiteralPath $path -Table 'Employees' -Password (Get-Password) } | Should-Throw
        { Invoke-DatabaseQuery -LiteralPath $path -Table 'Employees' -Password $password } | Should -Not -Throw
      }
    }
    Context 'Edge cases' -Tag 'CI', 'Mock' {
      It 'throws when Query is used with Columns' {
        { Invoke-DatabaseQuery -LiteralPath $path -Query 'SELECT * FROM Employees' -Columns Id } | Should-Throw
      }
      It 'throws for missing table' {
        { Invoke-DatabaseQuery -LiteralPath $path -Table 'Dummy' } | Should-Throw
      }
      It 'throws for missing view' {
        { Invoke-DatabaseQuery -LiteralPath $path -View 'Dummy' } | Should-Throw
      }
    }
  }
  Describe 'Get-DatabaseView' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile -Extension '.accdb'
    }
    Context 'ParameterSetName' {
      It 'gets views by Path' {
        Initialize-DatabaseFixture -Path $path

        $views = Get-DatabaseView -Path $path

        ($views | Where-Object -Property Name -EQ 'vwSalesEmployees') | Should-NotBeNull
      }
      It 'gets views by LiteralPath' {
        Initialize-DatabaseFixture -Path $path

        $views = Get-DatabaseView -LiteralPath $path

        ($views | Where-Object -Property Name -EQ 'vwSalesEmployees') | Should-NotBeNull
      }
      It 'gets views by ValueFromPipeline' {
        Initialize-DatabaseFixture -Path $path

        $views = $path | Get-DatabaseView

        ($views | Where-Object -Property Name -EQ 'vwSalesEmployees') | Should-NotBeNull
      }
      It 'gets views by ValueFromPipelineByPropertyName' {
        Initialize-DatabaseFixture -Path $path

        $views = [PSCustomObject]@{ PSPath = $path } | Get-DatabaseView

        ($views | Where-Object -Property Name -EQ 'vwSalesEmployees') | Should-NotBeNull
      }
    }
    Context 'Output' {
      It 'returns expected properties' {
        Initialize-DatabaseFixture -Path $path

        $view = Get-DatabaseView -LiteralPath $path | Where-Object -Property Name -EQ 'vwSalesEmployees' | Select-Object -First 1

        $view | Should-NotBeNull
        $view.Path | Should-BeString -Expected $path
        $view.Type | Should-BeString -Expected 'VIEW'
        $view.Name | Should-BeString -Expected 'vwSalesEmployees'
      }
    }
    Context 'Other parameters' {
      It 'works with mdb files' {
        $path = Get-TempFile -Extension '.mdb'
        Initialize-DatabaseFixture -Path $path

        $views = Get-DatabaseView -LiteralPath $path

        ($views | Where-Object -Property Name -EQ 'vwSalesEmployees') | Should-NotBeNull
      }
      It 'gets views from a file protected with Password' {
        Initialize-DatabaseFixture -Path $path -Password $password

        { Get-DatabaseView -LiteralPath $path } | Should-Throw
        { Get-DatabaseView -LiteralPath $path -Password (Get-Password) } | Should-Throw
        { Get-DatabaseView -LiteralPath $path -Password $password } | Should -Not -Throw
      }
    }
    Context 'Edge cases' {
      It 'throws for unsupported extensions' {
        $path = Get-TempFile -Extension '.txt'

        New-Item -Path $path -ItemType File -Force | Out-Null

        { Get-DatabaseView -LiteralPath $path } | Should-Throw
      }
    }
  }
  Describe 'Get-DatabaseViewColumn' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile -Extension '.accdb'
    }
    Context 'ParameterSetName' {
      It 'gets view columns by Path' {
        Initialize-DatabaseFixture -Path $path

        $columns = Get-DatabaseViewColumn -Path $path -View vwSalesEmployees

        $columns | Should-NotBeNull
      }
      It 'gets view columns by LiteralPath' {
        Initialize-DatabaseFixture -Path $path

        $columns = Get-DatabaseViewColumn -LiteralPath $path -View vwSalesEmployees

        $columns | Should-NotBeNull
      }
      It 'gets view columns by ValueFromPipeline' {
        Initialize-DatabaseFixture -Path $path

        $columns = $path | Get-DatabaseViewColumn -View vwSalesEmployees

        $columns | Should-NotBeNull
      }
      It 'gets view columns by ValueFromPipelineByPropertyName' {
        Initialize-DatabaseFixture -Path $path

        $columns = [PSCustomObject]@{ PSPath = $path } | Get-DatabaseViewColumn -View vwSalesEmployees

        $columns | Should-NotBeNull
      }
    }
    Context 'Output' {
      It 'returns expected column metadata' {
        Initialize-DatabaseFixture -Path $path

        $columns = Get-DatabaseViewColumn -LiteralPath $path -View vwSalesEmployees

        $id = $columns | Where-Object -Property ColumnName -EQ 'Id' | Select-Object -First 1
        $id | Should-NotBeNull
        $id.Path | Should-BeString -Expected $path
        $id.ObjectType | Should-BeString -Expected 'View'
        $id.ObjectName | Should-BeString -Expected 'vwSalesEmployees'
        $id.ColumnName | Should-BeString -Expected 'Id'
        $id.Ordinal | Should-HaveType -Expected [int]
        $id.DataType | Should-NotBeNull
        $name = $columns | Where-Object -Property ColumnName -EQ 'Name' | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Path | Should-BeString -Expected $path
        $name.ObjectType | Should-BeString -Expected 'View'
        $name.ObjectName | Should-BeString -Expected 'vwSalesEmployees'
        $name.ColumnName | Should-BeString -Expected 'Name'
        $name.Ordinal | Should-HaveType -Expected [int]
        $name.DataType | Should-NotBeNull
      }
    }
    Context 'Other parameters' {
      It 'works with mdb files' {
        $path = Get-TempFile -Extension '.mdb'
        Initialize-DatabaseFixture -Path $path

        $columns = Get-DatabaseViewColumn -LiteralPath $path -View vwSalesEmployees

        $columns | Should-NotBeNull
      }
      It 'gets view columns from a file protected with Password' {
        Initialize-DatabaseFixture -Path $path -Password $password

        { Get-DatabaseViewColumn -LiteralPath $path -View vwSalesEmployees } | Should-Throw
        { Get-DatabaseViewColumn -LiteralPath $path -View vwSalesEmployees -Password (Get-Password) } | Should-Throw
        { Get-DatabaseViewColumn -LiteralPath $path -View vwSalesEmployees -Password $password } | Should -Not -Throw
      }
    }
    Context 'Edge cases' {
      It 'throws for missing view' {
        Initialize-DatabaseFixture -Path $path

        { Get-DatabaseViewColumn -LiteralPath $path -View 'Dummy' } | Should-Throw
      }
    }
  }
}
