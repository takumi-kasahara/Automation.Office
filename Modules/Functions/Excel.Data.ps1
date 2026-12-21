using module .\Data.psm1
using namespace System.Data
using namespace System.Data.Odbc
using namespace System.Data.OleDb
using namespace System.Diagnostics.CodeAnalysis
using namespace System.IO

Set-StrictMode -Version Latest

function Get-WorkbookTable {
  <#
  .SYNOPSIS
    Gets tables in Excel workbook files.

  .DESCRIPTION
    Opens one or more Excel workbook files (.xlsx, .xls, .xlsm, .xlsb) through OLE DB/ODBC and returns table entries.

  .PARAMETER Path
    Specifies Excel workbook file paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies Excel workbook file paths literally. Wildcards are not interpreted.

  .PARAMETER ReadOnly
    Opens the connection in read-only mode.
    When this switch is specified, the OLE DB/ODBC connection uses read-only mode to prevent any write operations.

  .EXAMPLE
    ```powershell
    Get-WorkbookTable -LiteralPath "$env:TEMP\Workbook.xlsx"
    ```

    Gets all tables in the specified Excel workbook file.

  .EXAMPLE
    ```powershell
    Get-WorkbookTable -LiteralPath "$env:TEMP\Workbook.xlsx"
    ```

    Gets all tables using a literal path (wildcards not interpreted).

  .EXAMPLE
    ```powershell
    "$env:TEMP\Workbook.xlsx" | Get-WorkbookTable
    ```

    Gets all tables by piping the file path to the cmdlet.

  .EXAMPLE
    ```powershell
    Get-WorkbookTable -Path "$env:TEMP\*.xlsx"
    ```

    Gets all tables from all .xlsx files in the specified directory using wildcards.

  .EXAMPLE
    ```powershell
    Get-WorkbookTable -LiteralPath "$env:TEMP\Workbook.xls"
    ```

    Gets all tables from an .xls format workbook file.

  .EXAMPLE
    ```powershell
    Get-WorkbookTable -LiteralPath '$env:TEMP\Workbook.xlsm' -ReadOnly
    ```

    Gets all tables from a macro-enabled workbook in read-only mode.

  .OUTPUTS
    System.Management.Automation.PSObject
  #>
  [CmdletBinding(DefaultParameterSetName = 'PathSet')]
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
    $Password = $null,
    [switch]
    $ReadOnly
  )
  process {
    $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
      'PathSet' {
        Get-Item -Path $Path -Force
      }
      'LiteralPathSet' {
        Get-Item -LiteralPath $LiteralPath -Force
      }
    }
    foreach ($item in $items) {
      $connection = Open-DbConnection -Path $item.FullName -Password $Password -ReadOnly:$ReadOnly
      try {
        $schema = Get-DbTableSchema -Connection $connection
        foreach ($row in $schema) {
          $name = [string]$row['TABLE_NAME']
          $type = [string]$row['TABLE_TYPE']
          [PSCustomObject]@{
            Path = $item.FullName
            Name = $name
            Type = $type
          }
        }
      } finally {
        if ($connection) {
          $connection.Dispose()
        }
      }
    }
  }
}
function Get-WorkbookTableColumn {
  <#
  .SYNOPSIS
    Gets table column metadata in Excel workbook files.

  .DESCRIPTION
    Opens one or more Excel workbook files (.xlsx, .xls, .xlsm, .xlsb) through OLE DB/ODBC and returns column metadata for specified tables.

  .PARAMETER Path
    Specifies Excel workbook file paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies Excel workbook file paths literally. Wildcards are not interpreted.

  .PARAMETER Table
    Specifies one or more table names whose column metadata is returned.

  .PARAMETER ReadOnly
    Opens the connection in read-only mode.
    When this switch is specified, the OLE DB/ODBC connection uses read-only mode to prevent any write operations.

  .EXAMPLE
    ```powershell
    Get-WorkbookTableColumn -Path "$env:TEMP\Workbook.xlsx" -Table 'Employees$'
    ```

    Gets column metadata for the Employees$ table in the specified Excel workbook file.

  .EXAMPLE
    ```powershell
    Get-WorkbookTableColumn -LiteralPath "$env:TEMP\Workbook.xlsx" -Table 'Employees$'
    ```

    Gets column metadata using a literal path (wildcards not interpreted).

  .EXAMPLE
    ```powershell
    "$env:TEMP\Workbook.xlsx" | Get-WorkbookTableColumn -Table 'Employees$'
    ```

    Gets column metadata by piping the file path to the cmdlet.

  .EXAMPLE
    ```powershell
    Get-WorkbookTableColumn -Path "$env:TEMP\*.xlsx" -Table 'Employees$'
    ```

    Gets column metadata from all .xlsx files in the specified directory using wildcards.

  .EXAMPLE
    ```powershell
    Get-WorkbookTableColumn -LiteralPath "$env:TEMP\Workbook.xls" -Table 'Employees$'
    ```

    Gets column metadata from an .xls format workbook file.

  .EXAMPLE
    ```powershell
    Get-WorkbookTableColumn -LiteralPath "$env:TEMP\Workbook.xlsm" -Table 'Employees$' -ReadOnly
    ```

    Gets column metadata from a macro-enabled workbook in read-only mode.

  .OUTPUTS
    System.Management.Automation.PSObject
  #>
  [CmdletBinding(DefaultParameterSetName = 'PathSet')]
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
    [Parameter(Mandatory, Position = 1)]
    [ValidateCount(1, [int]::MaxValue)]
    [string[]]
    $Table,
    [SecureString]
    $Password = $null,
    [switch]
    $ReadOnly
  )
  process {
    $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
      'PathSet' {
        Get-Item -Path $Path -Force
      }
      'LiteralPathSet' {
        Get-Item -LiteralPath $LiteralPath -Force
      }
    }
    foreach ($item in $items) {
      $connection = Open-DbConnection -Path $item.FullName -Password $Password -ReadOnly:$ReadOnly
      try {
        $schema = Get-DbTableSchema -Connection $connection
        $tableNames = $schema | ForEach-Object { [string]$_.TABLE_NAME }
        foreach ($tableName in $Table) {
          if ($tableNames -notcontains $tableName) {
            throw [ArgumentException]::new("Table not found: $tableName", 'Table')
          }
          $columns = Get-DbColumn -Connection $connection -ObjectName $tableName
          foreach ($column in $columns) {
            [PSCustomObject]@{
              Path       = $item.FullName
              ObjectType = 'Table'
              ObjectName = $tableName
              ColumnName = $column.ColumnName
              Ordinal    = [int]$column.Ordinal
              DataType   = $column.DataType.FullName
            }
          }
        }
      } finally {
        if ($connection) {
          $connection.Dispose()
        }
      }
    }
  }
}
function Invoke-WorkbookQuery {
  <#
  .SYNOPSIS
    Executes a SQL statement against Excel workbook files and returns rows or affected-row metadata.

  .DESCRIPTION
    Opens one or more Excel workbook files (.xlsx, .xls, .xlsm, .xlsb) through OLE DB/ODBC and executes the specified SQL statement.
    For `SELECT` statements, rows are returned as PSCustomObject with Path, ObjectType, ObjectName, and column properties.
    For `INSERT` and `UPDATE` statements, a single PSCustomObject with Path, ObjectType, ObjectName, and RecordsAffected is returned.
    `DELETE` statements are not supported by the Excel OLE DB provider.

  .PARAMETER Path
    Specifies Excel workbook file paths. Wildcards are supported.

  .PARAMETER LiteralPath
    Specifies Excel workbook file paths literally. Wildcards are not interpreted.

  .PARAMETER Table
    Specifies one or more table names to query.

  .PARAMETER Address
    Specifies one or more cell ranges to query within the corresponding table.
    Use A1-style notation such as A1:B10. The range is appended to the table name in the form [Sheet1$A1:B10].
    This parameter must have the same number of elements as -Table.
    Reference: [Import from Excel or Export to Excel with SQL Server Integration Services (SSIS)](https://learn.microsoft.com/en-us/sql/integration-services/load-data-to-from-excel-with-ssis?view=sql-server-ver17)

  .PARAMETER Columns
    Specifies the columns to return when querying tables by name.
    When omitted, all columns are returned.

  .PARAMETER Query
    Specifies a SQL statement to execute against the database.
    `SELECT`, `INSERT`, and `UPDATE` are supported.
    `DELETE` is not supported by the Excel OLE DB provider.

  .PARAMETER NoHeader
    Specifies that the first row of the Excel range does not contain column names.
    When this switch is specified, the OLE DB connection uses `HDR=NO` instead of the default `HDR=YES`.
    Column names appear as F1, F2, F3, and so on.
    Reference: [Initializing the Microsoft Excel driver](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/initializing-the-microsoft-excel-driver)

  .PARAMETER NoIMEX
    Disables IMEX mode for the OLE DB connection.
    When this switch is specified, the OLE DB connection uses `IMEX=0` instead of the default `IMEX=1`.
    With IMEX disabled, the driver may return null for cells whose data type does not match the guessed column type.
    DML statements automatically use `IMEX=0` because the Excel provider requires an updateable connection.

  .PARAMETER ReadOnly
    Opens the connection in read-only mode.
    When this switch is specified, the OLE DB/ODBC connection uses read-only mode to prevent any write operations.
    This switch is ignored when executing DML statements.

  .EXAMPLE
    ```powershell
    Invoke-WorkbookQuery -LiteralPath "$env:TEMP\Workbook.xlsx" -Table 'Employees$'
    ```

    Gets all rows from the Employees$ table in the specified Excel workbook.

  .EXAMPLE
    ```powershell
    Invoke-WorkbookQuery -LiteralPath "$env:TEMP\Workbook.xlsx" -Table 'Employees$' -Columns Id, Name
    ```

    Gets only the Id and Name columns from the Employees$ table.

  .EXAMPLE
    ```powershell
    Invoke-WorkbookQuery -LiteralPath "$env:TEMP\Workbook.xlsx" -Query 'SELECT [Id], [Name] FROM [Employees$] WHERE [Id] = 1'
    ```

    Executes a custom SQL query against the workbook.

  .EXAMPLE
    ```powershell
    Invoke-WorkbookQuery -LiteralPath "$env:TEMP\Workbook.xlsx" -Query "INSERT INTO [Employees$] (Id, Name, Department) VALUES (3, 'Carol', 'Marketing')"
    ```

    Inserts a new row and returns the number of affected rows.

  .EXAMPLE
    ```powershell
    Invoke-WorkbookQuery -LiteralPath "$env:TEMP\Workbook.xlsx" -Query "UPDATE [Employees$] SET [Department] = 'Marketing' WHERE [Id] = 1"
    ```

    Updates existing rows and returns the number of affected rows.

  .EXAMPLE
    ```powershell
    Invoke-WorkbookQuery -LiteralPath "$env:TEMP\Workbook.xlsx" -Table 'Employees$' -Address 'A1:C2'
    ```

    Queries a specific cell range (A1:C2) within the Employees$ table.

  .EXAMPLE
    ```powershell
    Invoke-WorkbookQuery -LiteralPath "$env:TEMP\Workbook.xlsx" -Table 'Employees$' -NoHeader
    ```

    Queries the table treating the first row as data (no header row), resulting in column names F1, F2, F3.

  .EXAMPLE
    ```powershell
    Invoke-WorkbookQuery -LiteralPath "$env:TEMP\Workbook.xlsx" -Table 'Employees$' -ReadOnly
    ```

    Queries the table in read-only mode to prevent any write operations.

  .EXAMPLE
    ```powershell
    Invoke-WorkbookQuery -LiteralPath "$env:TEMP\Workbook.xlsm" -Table 'Employees$'
    ```

    Queries a macro-enabled workbook (.xlsm format).

  .OUTPUTS
    System.Management.Automation.PSObject

  .NOTES
    SQL syntax is based on the Jet/ACE SQL dialect used by the Microsoft Access database engine. For a complete SQL reference, see:
    <https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/microsoft-access-sql-reference>

    Excel does not support `DELETE` statements. `UPDATE` requires an updateable connection (`IMEX=0`).

    DDL statements (`CREATE TABLE`, `DROP TABLE`, `ALTER TABLE`) are not supported.
    To create or delete tables, use the Excel COM object or the OpenXML SDK.

    For connection string details, see:
    <https://www.connectionstrings.com/excel/>
  #>
  [CmdletBinding(DefaultParameterSetName = 'TablePathSet')]
  [OutputType([PSCustomObject])]
  param (
    [Parameter(Mandatory, ParameterSetName = 'TablePathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [Parameter(Mandatory, ParameterSetName = 'QueryPathSet', Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [SupportsWildcards()]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string[]]
    $Path,
    [Alias('PSPath', 'LP')]
    [Parameter(Mandatory, ParameterSetName = 'TableLiteralPathSet', ValueFromPipelineByPropertyName)]
    [Parameter(Mandatory, ParameterSetName = 'QueryLiteralPathSet', ValueFromPipelineByPropertyName)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string[]]
    $LiteralPath,
    [Parameter(Mandatory, ParameterSetName = 'TablePathSet', Position = 1)]
    [Parameter(Mandatory, ParameterSetName = 'TableLiteralPathSet', Position = 1)]
    [ValidateCount(1, [int]::MaxValue)]
    [string[]]
    $Table,
    [Parameter(ParameterSetName = 'TablePathSet')]
    [Parameter(ParameterSetName = 'TableLiteralPathSet')]
    [ValidateCount(1, [int]::MaxValue)]
    [string[]]
    $Address,
    [Parameter(ParameterSetName = 'TablePathSet')]
    [Parameter(ParameterSetName = 'TableLiteralPathSet')]
    [ValidateCount(1, [int]::MaxValue)]
    [string[]]
    $Columns,
    [Parameter(Mandatory, ParameterSetName = 'QueryPathSet', Position = 1)]
    [Parameter(Mandatory, ParameterSetName = 'QueryLiteralPathSet', Position = 1)]
    [ValidateNotNullOrEmpty()]
    [string]
    $Query,
    [Parameter(ParameterSetName = 'TablePathSet')]
    [Parameter(ParameterSetName = 'TableLiteralPathSet')]
    [Parameter(ParameterSetName = 'QueryPathSet')]
    [Parameter(ParameterSetName = 'QueryLiteralPathSet')]
    [switch]
    $NoHeader,
    [Parameter(ParameterSetName = 'TablePathSet')]
    [Parameter(ParameterSetName = 'TableLiteralPathSet')]
    [Parameter(ParameterSetName = 'QueryPathSet')]
    [Parameter(ParameterSetName = 'QueryLiteralPathSet')]
    [switch]
    $NoIMEX,
    [Parameter(ParameterSetName = 'TablePathSet')]
    [Parameter(ParameterSetName = 'TableLiteralPathSet')]
    [Parameter(ParameterSetName = 'QueryPathSet')]
    [Parameter(ParameterSetName = 'QueryLiteralPathSet')]
    [switch]
    $ReadOnly
  )
  process {
    $items = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
      { $_ -in 'TablePathSet', 'QueryPathSet' } {
        Get-Item -Path $Path -Force
      }
      { $_ -in 'TableLiteralPathSet', 'QueryLiteralPathSet' } {
        Get-Item -LiteralPath $LiteralPath -Force
      }
    }
    $targets = switch -Exact -CaseSensitive ($PSCmdlet.ParameterSetName) {
      { $_ -in 'TablePathSet', 'TableLiteralPathSet' } {
        if ($Address -and $Address.Count -ne $Table.Count) {
          throw [ArgumentException]::new('The number of elements in -Address must match the number of elements in -Table.', 'Address')
        }
        for ($i = 0; $i -lt $Table.Count; $i++) {
          $name = $Table[$i]
          if ($Address) {
            $name = "$name$($Address[$i])"
          }
          [PSCustomObject]@{
            Name       = $name
            ObjectType = 'Table'
          }
        }
      }
      { $_ -in 'QueryPathSet', 'QueryLiteralPathSet' } {
        [PSCustomObject]@{
          Name       = $Query.TrimStart()
          ObjectType = 'Query'
        }
      }
    }
    foreach ($item in $items) {
      $isDml = $targets | Where-Object { $_.ObjectType -eq 'Query' -and $_.Name -imatch '^\s*(INSERT|UPDATE|DELETE)\b' }
      if ($isDml) {
        $connection = Open-DbConnection -Path $item.FullName -NoHeader:$NoHeader -NoIMEX
      } else {
        $connection = Open-DbConnection -Path $item.FullName -NoHeader:$NoHeader -NoIMEX:$NoIMEX -ReadOnly:$ReadOnly
      }
      try {
        foreach ($target in $targets) {
          $sql = if ($target.ObjectType -eq 'Query') {
            $target.Name
          } else {
            $escapedName = if ($target.Name -match '\$[A-Za-z]+\d+(:[A-Za-z]+\d+)?$') {
              $target.Name -replace '([\]\\])', '$1$1' -replace '^(.+)$', '[$1]'
            } else {
              ConvertTo-SqlIdentifier -Name $target.Name
            }
            $selectList = if ($Columns) {
              ($Columns | ForEach-Object { ConvertTo-SqlIdentifier -Name $_ }) -join ', '
            } else {
              '*'
            }
            "SELECT $selectList FROM $escapedName"
          }
          $queryOutput = Invoke-Query -Connection $connection -Query $sql
          $dataTable = $queryOutput.Table
          if (-not ($dataTable -is [DataTable])) {
            throw [InvalidOperationException]::new("Invalid query result type: $($dataTable.GetType().FullName)")
          }
          if ($target.ObjectType -eq 'Query' -and $queryOutput.PSObject.Properties.Name -contains 'RecordsAffected' -and $dataTable.Rows.Count -eq 0) {
            [PSCustomObject]@{
              Path            = $item.FullName
              ObjectType      = $target.ObjectType
              ObjectName      = $target.Name
              RecordsAffected = $queryOutput.RecordsAffected
            }
          } else {
            foreach ($rowData in $dataTable.Rows) {
              $result = [ordered]@{}
              $result.Path = $item.FullName
              $result.ObjectType = $target.ObjectType
              $result.ObjectName = $target.Name
              foreach ($column in $dataTable.Columns) {
                $value = $rowData[$column.ColumnName]
                $result[$column.ColumnName] = if ($value -is [DBNull]) {
                  $null
                } else {
                  $value
                }
              }
              [PSCustomObject]$result
            }
          }
        }
      } finally {
        if ($connection) {
          $connection.Dispose()
        }
      }
    }
  }
}
