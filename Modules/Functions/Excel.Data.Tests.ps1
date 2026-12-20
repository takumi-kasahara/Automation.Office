#Requires -Modules Pester
using assembly Microsoft.Office.Interop.Excel
using assembly System.Web
using module .\..\Automation.Office.psd1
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
        $Extension = '.xlsx'
      )
      return $TestDrive | Join-Path -ChildPath "Book.$([guid]::NewGuid().ToString('N'))$Extension"
    }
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
        $sheet = $Workbook.Worksheets.Item($Workbook.Worksheets.Count)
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
  Describe 'Get-WorkbookTable' {
    BeforeEach {
      $path = Get-TempFile -Extension '.xlsx'
    }
    Context 'ParameterSetName' {
      It 'gets tables by Path' {
        Initialize-WorkbookFixture -Path $path

        $tables = Get-WorkbookTable -Path $path

        ($tables | Where-Object -Property Name -EQ 'Employees$') | Should-NotBeNull
      }
      It 'gets tables by LiteralPath' {
        Initialize-WorkbookFixture -Path $path

        $tables = Get-WorkbookTable -LiteralPath $path

        ($tables | Where-Object -Property Name -EQ 'Employees$') | Should-NotBeNull
      }
      It 'gets tables by ValueFromPipeline' {
        Initialize-WorkbookFixture -Path $path

        $tables = $path | Get-WorkbookTable

        ($tables | Where-Object -Property Name -EQ 'Employees$') | Should-NotBeNull
      }
      It 'gets tables by ValueFromPipelineByPropertyName' {
        Initialize-WorkbookFixture -Path $path

        $tables = [PSCustomObject]@{ PSPath = $path } | Get-WorkbookTable

        ($tables | Where-Object -Property Name -EQ 'Employees$') | Should-NotBeNull
      }
    }
    Context 'Output' {
      It 'returns expected properties' {
        Initialize-WorkbookFixture -Path $path

        $table = Get-WorkbookTable -LiteralPath $path | Where-Object -Property Name -EQ 'Employees$' | Select-Object -First 1

        $table | Should-NotBeNull
        $table.Path | Should-BeString -Expected $path
        $table.Type | Should-BeString -Expected 'TABLE'
        $table.Name | Should-BeString -Expected 'Employees$'
      }
    }
    Context 'Other parameters' {
      It 'works with xlsm files' {
        $path = Get-TempFile -Extension '.xlsm'
        Initialize-WorkbookFixture -Path $path

        $tables = Get-WorkbookTable -LiteralPath $path

        ($tables | Where-Object -Property Name -EQ 'Employees$') | Should-NotBeNull
      }
      It 'gets tables with ReadOnly' {
        Initialize-WorkbookFixture -Path $path

        $tables = Get-WorkbookTable -LiteralPath $path -ReadOnly

        ($tables | Where-Object -Property Name -EQ 'Employees$') | Should-NotBeNull
      }
    }
    Context 'Edge cases' {
      It 'throws for unsupported extensions' {
        $path = Get-TempFile -Extension '.txt'
        New-Item -Path $path -ItemType File -Force | Out-Null

        { Get-WorkbookTable -LiteralPath $path } | Should-Throw
      }
    }
  }
  Describe 'Get-WorkbookTableColumn' {
    BeforeEach {
      $path = Get-TempFile -Extension '.xlsx'
    }
    Context 'ParameterSetName' {
      It 'gets table columns by Path' {
        Initialize-WorkbookFixture -Path $path

        $columns = Get-WorkbookTableColumn -Path $path -Table 'Employees$'

        $columns | Should-NotBeNull
      }
      It 'gets table columns by LiteralPath' {
        Initialize-WorkbookFixture -Path $path

        $columns = Get-WorkbookTableColumn -LiteralPath $path -Table 'Employees$'

        $columns | Should-NotBeNull
      }
      It 'gets table columns by ValueFromPipeline' {
        Initialize-WorkbookFixture -Path $path

        $columns = $path | Get-WorkbookTableColumn -Table 'Employees$'

        $columns | Should-NotBeNull
      }
      It 'gets table columns by ValueFromPipelineByPropertyName' {
        Initialize-WorkbookFixture -Path $path

        $columns = [PSCustomObject]@{ PSPath = $path } | Get-WorkbookTableColumn -Table 'Employees$'

        $columns | Should-NotBeNull
      }
    }
    Context 'Output' {
      It 'returns expected column metadata' {
        Initialize-WorkbookFixture -Path $path

        $columns = Get-WorkbookTableColumn -LiteralPath $path -Table 'Employees$'

        $id = $columns | Where-Object -Property ColumnName -EQ 'Id' | Select-Object -First 1
        $id | Should-NotBeNull
        $id.Path | Should-BeString -Expected $path
        $id.ObjectType | Should-BeString -Expected 'Table'
        $id.ObjectName | Should-BeString -Expected 'Employees$'
        $id.ColumnName | Should-BeString -Expected 'Id'
        $id.Ordinal | Should-HaveType -Expected [int]
        $id.DataType | Should-NotBeNull
        $name = $columns | Where-Object -Property ColumnName -EQ 'Name' | Select-Object -First 1
        $name | Should-NotBeNull
        $name.Path | Should-BeString -Expected $path
        $name.ObjectType | Should-BeString -Expected 'Table'
        $name.ObjectName | Should-BeString -Expected 'Employees$'
        $name.ColumnName | Should-BeString -Expected 'Name'
        $name.Ordinal | Should-HaveType -Expected [int]
        $name.DataType | Should-NotBeNull
      }
    }
    Context 'Other parameters' {
      It 'works with xlsm files' {
        $path = Get-TempFile -Extension '.xlsm'
        Initialize-WorkbookFixture -Path $path

        $columns = Get-WorkbookTableColumn -LiteralPath $path -Table 'Employees$'

        $columns | Should-NotBeNull
      }
      It 'gets table columns with ReadOnly' {
        Initialize-WorkbookFixture -Path $path

        $columns = Get-WorkbookTableColumn -LiteralPath $path -Table 'Employees$' -ReadOnly

        $columns | Should-NotBeNull
      }
    }
    Context 'Edge cases' {
      It 'throws for missing table' {
        Initialize-WorkbookFixture -Path $path

        { Get-WorkbookTableColumn -LiteralPath $path -Table 'Dummy' } | Should-Throw
      }
      It 'throws when protected with PasswordToOpen' {
        Initialize-WorkbookFixture -Path $path -PasswordToOpen (Get-Password)

        { Get-WorkbookTableColumn -LiteralPath $path -Table 'Employees$' } | Should-Throw
      }
    }
  }
  Describe 'Invoke-WorkbookQuery' {
    BeforeEach {
      $path = Get-TempFile -Extension '.xlsx'
    }
    Context 'ParameterSetName' {
      It 'gets rows by Path' {
        Initialize-WorkbookFixture -Path $path

        $rows = Invoke-WorkbookQuery -Path $path -Table 'Employees$'

        $rows | Should-BeCollection -Count 2
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Table'
        $rows[0].ObjectName | Should-BeString -Expected 'Employees$'
        $rows[0].Id | Should-Be -Expected 1
        $rows[0].Name | Should-BeString -Expected 'Alice'
        $rows[0].Department | Should-BeString -Expected 'Sales'
      }
      It 'gets rows by LiteralPath' {
        Initialize-WorkbookFixture -Path $path

        $rows = Invoke-WorkbookQuery -LiteralPath $path -Table 'Employees$'

        $rows | Should-BeCollection -Count 2
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Table'
        $rows[0].ObjectName | Should-BeString -Expected 'Employees$'
        $rows[0].Id | Should-Be -Expected 1
        $rows[0].Name | Should-BeString -Expected 'Alice'
        $rows[0].Department | Should-BeString -Expected 'Sales'
      }
      It 'gets rows by ValueFromPipeline' {
        Initialize-WorkbookFixture -Path $path

        $rows = $path | Invoke-WorkbookQuery -Table 'Employees$'

        $rows | Should-BeCollection -Count 2
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Table'
        $rows[0].ObjectName | Should-BeString -Expected 'Employees$'
        $rows[0].Id | Should-Be -Expected 1
        $rows[0].Name | Should-BeString -Expected 'Alice'
        $rows[0].Department | Should-BeString -Expected 'Sales'
      }
      It 'gets rows by ValueFromPipelineByPropertyName' {
        Initialize-WorkbookFixture -Path $path

        $rows = [PSCustomObject]@{ PSPath = $path } | Invoke-WorkbookQuery -Table 'Employees$'

        $rows | Should-BeCollection -Count 2
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Table'
        $rows[0].ObjectName | Should-BeString -Expected 'Employees$'
        $rows[0].Id | Should-Be -Expected 1
        $rows[0].Name | Should-BeString -Expected 'Alice'
        $rows[0].Department | Should-BeString -Expected 'Sales'
      }
      It 'gets rows with selected columns' {
        Initialize-WorkbookFixture -Path $path

        $rows = Invoke-WorkbookQuery -LiteralPath $path -Table 'Employees$' -Columns Id, Name

        $rows | Should-BeCollection -Count 2
        $rows[0].PSObject.Properties.Name | Should-ContainCollection -Expected 'Id'
        $rows[0].PSObject.Properties.Name | Should-ContainCollection -Expected 'Name'
        $rows[0].PSObject.Properties.Name | Should-NotContainCollection -Expected 'Department'
      }
      It 'gets rows by Query' {
        Initialize-WorkbookFixture -Path $path

        $select = 'SELECT [Id], [Name] FROM [Employees$] WHERE [Id] = 1'
        $rows = Invoke-WorkbookQuery -LiteralPath $path -Query $select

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
        $insert = "INSERT INTO [Employees$] (Id, Name, Department) VALUES (3, 'Carol', 'Marketing')"
        $select = 'SELECT * FROM [Employees$] WHERE [Id] = 3'
        Initialize-WorkbookFixture -Path $path

        $result = Invoke-WorkbookQuery -LiteralPath $path -Query $insert
        $result | Should-NotBeNull
        $result.Path | Should-BeString -Expected $path
        $result.ObjectType | Should-BeString -Expected 'Query'
        $result.ObjectName | Should-BeString -Expected $insert
        $result.RecordsAffected | Should-Be -Expected 1
        $rows = Invoke-WorkbookQuery -LiteralPath $path -Query $select
        $rows | Should-BeCollection -Count 1
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Query'
        $rows[0].ObjectName | Should-BeString -Expected $select
        $rows[0].Id | Should-Be -Expected 3
        $rows[0].Name | Should-BeString -Expected 'Carol'
        $rows[0].Department | Should-BeString -Expected 'Marketing'
      }
      It 'updates rows and returns affected count' {
        $update = "UPDATE [Employees$] SET [Department] = 'Marketing' WHERE [Id] = 1"
        $select = 'SELECT * FROM [Employees$] WHERE [Id] = 1'
        Initialize-WorkbookFixture -Path $path

        $result = Invoke-WorkbookQuery -LiteralPath $path -Query $update
        $result | Should-NotBeNull
        $result.Path | Should-BeString -Expected $path
        $result.ObjectType | Should-BeString -Expected 'Query'
        $result.ObjectName | Should-BeString -Expected $update
        $result.RecordsAffected | Should-Be -Expected 1
        $rows = Invoke-WorkbookQuery -LiteralPath $path -Query $select
        $rows | Should-BeCollection -Count 1
        $rows[0].Path | Should-BeString -Expected $path
        $rows[0].ObjectType | Should-BeString -Expected 'Query'
        $rows[0].ObjectName | Should-BeString -Expected $select
        $rows[0].Id | Should-Be -Expected 1
        $rows[0].Name | Should-BeString -Expected 'Alice'
        $rows[0].Department | Should-BeString -Expected 'Marketing'
      }
      It 'throws when executing DELETE' {
        Initialize-WorkbookFixture -Path $path

        { Invoke-WorkbookQuery -LiteralPath $path -Query 'DELETE FROM [Employees$] WHERE [Id] = 1' } | Should-Throw
      }
      It 'returns zero affected count when no rows match' {
        Initialize-WorkbookFixture -Path $path

        $update = "UPDATE [Employees$] SET [Department] = 'Marketing' WHERE [Id] = 999"
        $result = Invoke-WorkbookQuery -LiteralPath $path -Query $update

        $result | Should-NotBeNull
        $result.Path | Should-BeString -Expected $path
        $result.ObjectType | Should-BeString -Expected 'Query'
        $result.ObjectName | Should-BeString -Expected $update
        $result.RecordsAffected | Should-Be -Expected 0
      }
    }
    Context 'Output' {
      It 'returns row metadata and column values for table data' {
        Initialize-WorkbookFixture -Path $path

        $row = Invoke-WorkbookQuery -LiteralPath $path -Table 'Employees$' | Where-Object -Property Id -EQ 1 | Select-Object -First 1

        $row | Should-NotBeNull
        $row.Path | Should-BeString -Expected $path
        $row.ObjectType | Should-BeString -Expected 'Table'
        $row.ObjectName | Should-BeString -Expected 'Employees$'
        $row.Id | Should-Be -Expected 1
        $row.Name | Should-BeString -Expected 'Alice'
        $row.Department | Should-BeString -Expected 'Sales'
      }
    }
    Context 'Other parameters' {
      It 'works with xlsm files' {
        $path = Get-TempFile -Extension '.xlsm'
        Initialize-WorkbookFixture -Path $path

        $rows = Invoke-WorkbookQuery -LiteralPath $path -Table 'Employees$'

        $rows | Should-BeCollection -Count 2
      }
      It 'gets rows with address range' {
        Initialize-WorkbookFixture -Path $path
        $rows = Invoke-WorkbookQuery -LiteralPath $path -Table 'Employees$' -Address 'A1:C2'

        $rows | Should-BeCollection -Count 1
      }
      It 'gets rows with address range and selected columns' {
        Initialize-WorkbookFixture -Path $path

        $rows = Invoke-WorkbookQuery -LiteralPath $path -Table 'Employees$' -Address 'A1:B3' -Columns Id, Name

        $rows | Should-BeCollection -Count 2
        $rows[0].PSObject.Properties.Name | Should-ContainCollection -Expected 'Id'
        $rows[0].PSObject.Properties.Name | Should-ContainCollection -Expected 'Name'
        $rows[0].PSObject.Properties.Name | Should-NotContainCollection -Expected 'Department'
      }
      It 'throws when address count does not match table count' {
        Initialize-WorkbookFixture -Path $path

        { Invoke-WorkbookQuery -LiteralPath $path -Table 'Employees$', 'Other$' -Address 'A1:C2' } | Should-Throw
      }
      It 'gets rows with NoHeader' {
        $path = Get-TempFile -Extension '.xlsm'
        Initialize-WorkbookFixture -Path $path

        $rows = Invoke-WorkbookQuery -LiteralPath $path -Table 'Employees$' -NoHeader

        $rows | Should-BeCollection -Count 3
        $rows[0].PSObject.Properties.Name | Should-ContainCollection -Expected 'F1'
        $rows[0].PSObject.Properties.Name | Should-ContainCollection -Expected 'F2'
        $rows[0].PSObject.Properties.Name | Should-ContainCollection -Expected 'F3'
      }
      It 'gets rows with NoIMEX' {
        Initialize-WorkbookFixture -Path $path

        $rows = Invoke-WorkbookQuery -LiteralPath $path -Table 'Employees$' -NoIMEX

        $rows | Should-BeCollection -Count 2
      }
      It 'gets rows with NoHeader and NoIMEX' {
        Initialize-WorkbookFixture -Path $path

        $rows = Invoke-WorkbookQuery -LiteralPath $path -Table 'Employees$' -NoHeader -NoIMEX

        $rows | Should-BeCollection -Count 2
      }
      It 'gets rows with ReadOnly' {
        Initialize-WorkbookFixture -Path $path

        $rows = Invoke-WorkbookQuery -LiteralPath $path -Table 'Employees$' -ReadOnly

        $rows | Should-BeCollection -Count 2
      }
    }
    Context 'Edge cases' {
      It 'throws when Query is used with Columns' {
        { Invoke-WorkbookQuery -LiteralPath $path -Query 'SELECT * FROM Employees' -Columns Id } | Should-Throw
      }
      It 'throws for missing table' {
        Initialize-WorkbookFixture -Path $path

        { Invoke-WorkbookQuery -LiteralPath $path -Table 'Dummy' } | Should-Throw
      }
      It 'throws when protected with PasswordToOpen' {
        New-Workbook -Path $path -PasswordToOpen (Get-Password)

        { Invoke-WorkbookQuery -LiteralPath $path -Table 'Employees$' } | Should-Throw
      }
    }
  }
}
