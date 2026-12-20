---
document type: cmdlet
external help file: Automation.Office-Help.xml
HelpUri: https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.worksheets
Locale: ja-JP
Module Name: Automation.Office
ms.date: 01/01/2027
PlatyPS schema version: 2024-05-01
title: Get-Worksheet
---

# Get-Worksheet

## SYNOPSIS

Gets worksheet properties from a workbook.

## SYNTAX

### PathSet (Default)

```
Get-Worksheet [-Path] <string[]> [[-Index] <Object[]>] [-PasswordToOpen <securestring>]
 [-PasswordToModify <securestring>] [-Depth <int>] [<CommonParameters>]
```

### LiteralPathSet

```
Get-Worksheet [[-Index] <Object[]>] -LiteralPath <string[]> [-PasswordToOpen <securestring>]
 [-PasswordToModify <securestring>] [-Depth <int>] [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
{{Insert list of aliases}}

## DESCRIPTION

Opens one or more workbooks and returns worksheet properties as a `PSCustomObject`.

## EXAMPLES

### EXAMPLE 1

```powershell
Get-Worksheet -LiteralPath "$env:TEMP\Book.xlsx"
```

Gets all worksheets from a file.

### EXAMPLE 2

```powershell
Get-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -Index Sheet1
```

Gets the worksheet named `Sheet1` from a file.

### EXAMPLE 3

```powershell
Get-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -Index 1
```

Gets the first worksheet from a file.

### EXAMPLE 4

```powershell
Get-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -Index 1, 2
```

Gets the first and second worksheets from a file.

### EXAMPLE 5

```powershell
$password = Read-Host -AsSecureString
Get-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToOpen $password
```

Gets worksheet properties from a file protected with an open password.

### EXAMPLE 6

```powershell
$password = Read-Host -AsSecureString
Get-Worksheet -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToModify $password
```

Gets worksheet properties from a file protected with a modify password.

## PARAMETERS

### -Depth

Specifies the number of nested COM object levels to retrieve.

```yaml
Type: System.Int32
DefaultValue: 0
SupportsWildcards: false
Aliases: []
ParameterSets:
  - Name: (All)
    Position: Named
    IsRequired: false
    ValueFromPipeline: false
    ValueFromPipelineByPropertyName: false
    ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -Index

Specifies the name or index of the worksheet to return.
If a single name or index is specified, a single worksheet is returned.
If multiple names or indexes are specified, an array of worksheets is returned.

```yaml
Type: System.Object[]
DefaultValue: ''
SupportsWildcards: false
Aliases: []
ParameterSets:
  - Name: (All)
    Position: 1
    IsRequired: false
    ValueFromPipeline: false
    ValueFromPipelineByPropertyName: false
    ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -LiteralPath

Specifies workbook paths literally.
Wildcards are not interpreted.

```yaml
Type: System.String[]
DefaultValue: ''
SupportsWildcards: false
Aliases:
  - PSPath
  - LP
ParameterSets:
  - Name: LiteralPathSet
    Position: Named
    IsRequired: true
    ValueFromPipeline: false
    ValueFromPipelineByPropertyName: true
    ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -PasswordToModify

Specifies the password required to modify the workbook.

```yaml
Type: System.Security.SecureString
DefaultValue: ''
SupportsWildcards: false
Aliases: []
ParameterSets:
  - Name: (All)
    Position: Named
    IsRequired: false
    ValueFromPipeline: false
    ValueFromPipelineByPropertyName: false
    ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -PasswordToOpen

Specifies the password required to open the workbook.

```yaml
Type: System.Security.SecureString
DefaultValue: ''
SupportsWildcards: false
Aliases: []
ParameterSets:
  - Name: (All)
    Position: Named
    IsRequired: false
    ValueFromPipeline: false
    ValueFromPipelineByPropertyName: false
    ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -Path

Specifies workbook paths.
Wildcards are supported.

```yaml
Type: System.String[]
DefaultValue: ''
SupportsWildcards: true
Aliases: []
ParameterSets:
  - Name: PathSet
    Position: 0
    IsRequired: true
    ValueFromPipeline: true
    ValueFromPipelineByPropertyName: true
    ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### CommonParameters

This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable,
-InformationAction, -InformationVariable, -OutBuffer, -OutVariable, -PipelineVariable,
-ProgressAction, -Verbose, -WarningAction, and -WarningVariable. For more information, see
[about_CommonParameters](https://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

### System.String[]

{{ Fill in the Description }}

## OUTPUTS

### System.Management.Automation.PSObject

{{ Fill in the Description }}

## NOTES

If a file cannot be opened (for example, incorrect password), the cmdlet throws an error record and continues processing remaining items.

## RELATED LINKS

- [Workbook.Worksheets property](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.worksheets)
- [Worksheets object](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheets)
