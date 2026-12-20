---
document type: cmdlet
external help file: Automation.Office-Help.xml
HelpUri: https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.unprotect
Locale: ja-JP
Module Name: Automation.Office
ms.date: 01/01/2027
PlatyPS schema version: 2024-05-01
title: Unprotect-Workbook
---

# Unprotect-Workbook

## SYNOPSIS

Unprotects one or more protected workbooks.

## SYNTAX

### PathSet (Default)

```
Unprotect-Workbook [-Path] <string[]> [-PasswordToProtect <securestring>]
 [-PasswordToOpen <securestring>] [-PasswordToModify <securestring>] [-Force] [-WhatIf] [-Confirm]
 [<CommonParameters>]
```

### LiteralPathSet

```
Unprotect-Workbook -LiteralPath <string[]> [-PasswordToProtect <securestring>]
 [-PasswordToOpen <securestring>] [-PasswordToModify <securestring>] [-Force] [-WhatIf] [-Confirm]
 [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
{{Insert list of aliases}}

## DESCRIPTION

Unprotects them using the specified password.
By default, read-only items and read-only recommended files throw an exception.
Use `-Force` to ignore the read-only recommended flag when unprotecting a file.

## EXAMPLES

### EXAMPLE 1

```powershell
Unprotect-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password
```

Unprotects the workbook using the specified password to protect.

### EXAMPLE 2

```powershell
Unprotect-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password
```

Unprotects the workbook using the specified password to protect.

### EXAMPLE 3

```powershell
$password = Read-Host -AsSecureString
Unprotect-Workbook -LiteralPath "$env:TEMP\Book.xlsx" -PasswordToProtect $password -Force
```

Unprotects a protected workbook using the specified password to protect.

## PARAMETERS

### -Confirm

Prompts you for confirmation before running the cmdlet.

```yaml
Type: System.Management.Automation.SwitchParameter
DefaultValue: ''
SupportsWildcards: false
Aliases:
  - cf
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

### -Force

Forces protection processing when a file is marked as read-only recommended.

```yaml
Type: System.Management.Automation.SwitchParameter
DefaultValue: False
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

### -PasswordToProtect

Specifies the password used to protect the workbook.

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

### -WhatIf

Runs the command in a mode that only reports what would happen without performing the actions.

```yaml
Type: System.Management.Automation.SwitchParameter
DefaultValue: ''
SupportsWildcards: false
Aliases:
  - wi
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

### CommonParameters

This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable,
-InformationAction, -InformationVariable, -OutBuffer, -OutVariable, -PipelineVariable,
-ProgressAction, -Verbose, -WarningAction, and -WarningVariable. For more information, see
[about_CommonParameters](https://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

### System.String[]

{{ Fill in the Description }}

## OUTPUTS

## NOTES

## RELATED LINKS

- [Workbook.Unprotect method](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.unprotect)
- [Workbook.ProtectStructure property](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.protectstructure)
