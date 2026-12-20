---
document type: cmdlet
external help file: Automation.Office-Help.xml
HelpUri: https://learn.microsoft.com/en-us/office/vba/api/excel.names
Locale: ja-JP
Module Name: Automation.Office
ms.date: 01/01/2027
PlatyPS schema version: 2024-05-01
title: Get-WorkbookName
---

# Get-WorkbookName

## SYNOPSIS

Gets defined name properties from a workbook.

## SYNTAX

### PathSet (Default)

```
Get-WorkbookName [-Path] <string[]> [-PasswordToOpen <securestring>] [-PasswordToModify <securestring>] [-Depth <int>] [<CommonParameters>]
```

### LiteralPathSet

```
Get-WorkbookName -LiteralPath <string[]> [-PasswordToOpen <securestring>] [-PasswordToModify <securestring>] [-Depth <int>] [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
{{Insert list of aliases}}

## DESCRIPTION

Opens one or more workbooks and returns items from the workbook's `Names` collection as `PSCustomObject` objects.
Each returned object represents a defined name in the workbook.

## EXAMPLES

### EXAMPLE 1

```powershell
Get-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx"
```

Gets all defined names from a file.

### EXAMPLE 2

```powershell
Get-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -Name MyName
```

Gets the defined name named `MyName` from a file.

### EXAMPLE 3

```powershell
$password = Read-Host -AsSecureString
Get-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToOpen $password -Name MyName
```

Gets a defined name from a file protected with an open password.

```powershell
$password = Read-Host -AsSecureString
Get-WorkbookName -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToOpen $password -Name MyName
```

Gets a defined name from a file protected with an open password.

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

- [](https://learn.microsoft.com/en-us/office/vba/api/excel.names)
