---
document type: cmdlet
external help file: RegisterCommandBars.ps1-Help.xml
HelpUri: ''
Locale: ja-JP
Module Name: ''
ms.date: 01/01/2027
PlatyPS schema version: 2024-05-01
title: RegisterCommandBars.ps1
---

# RegisterCommandBars.ps1

## SYNOPSIS

Registers CommandBar configurations from Excel VBA to the Excel ribbon.

## SYNTAX

### __AllParameterSets

```
RegisterCommandBars.ps1 [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
{{Insert list of aliases}}

## DESCRIPTION

This script registers CommandBar configurations from Excel VBA to the Excel ribbon.
It resets the CommandBars and updates their captions and styles for proper display.

## EXAMPLES

## PARAMETERS

### CommonParameters

This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable,
-InformationAction, -InformationVariable, -OutBuffer, -OutVariable, -PipelineVariable,
-ProgressAction, -Verbose, -WarningAction, and -WarningVariable. For more information, see
[about_CommonParameters](https://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

## OUTPUTS

## NOTES

The script creates an Excel.Application COM object to access the VBE CommandBars.

## RELATED LINKS

{{ Fill in the related links here }}
