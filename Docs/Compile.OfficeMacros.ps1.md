---
document type: cmdlet
external help file: Compile.OfficeMacros.ps1-Help.xml
HelpUri: ''
Locale: ja-JP
Module Name: ''
ms.date: 01/01/2027
PlatyPS schema version: 2024-05-01
title: Compile.OfficeMacros.ps1
---

# Compile.OfficeMacros.ps1

## SYNOPSIS

Compiles the VBA projects into Office files.

## SYNTAX

### __AllParameterSets

```
Compile.OfficeMacros.ps1 [-Release] [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
{{Insert list of aliases}}

## DESCRIPTION

This script creates the Personal workbook and the Normal template in Bin, then imports the VBA project components from the matching `VBProject.<configuration>.json` files under Apps.
When compilation fails, the script stops the Office application and removes the partially generated file.

## EXAMPLES

### Example 1

{{ Add example description here }}

## PARAMETERS

### -Release

Compiles the Release configuration instead of the Debug configuration, which is compiled by default.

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

### CommonParameters

This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable,
-InformationAction, -InformationVariable, -OutBuffer, -OutVariable, -PipelineVariable,
-ProgressAction, -Verbose, -WarningAction, and -WarningVariable. For more information, see
[about_CommonParameters](https://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

## OUTPUTS

## NOTES

- Requires Office 2016 or later and trust access to the VBA project object model.
- Run Install.Scripts.ps1 to enable trust access to the VBA project object model.

## RELATED LINKS

{{ Fill in the related links here }}
