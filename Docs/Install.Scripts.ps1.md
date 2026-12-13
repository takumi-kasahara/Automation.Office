---
document type: cmdlet
external help file: Install.Scripts.ps1-Help.xml
HelpUri: ''
Locale: ja-JP
Module Name: ''
ms.date: 01/01/2027
PlatyPS schema version: 2024-05-01
title: Install.Scripts.ps1
---

# Install.Scripts.ps1

## SYNOPSIS

Configures Office and installs the macros and Office Scripts.

## SYNTAX

### __AllParameterSets

```
Install.Scripts.ps1 [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
{{Insert list of aliases}}

## DESCRIPTION

This script trusts access to the VBA project object model, configures VBA error trapping, copies the release workbook and template into the user's Office startup folders, and copies the Office Scripts into the user's Office Scripts folder.
Missing release files are reported as warnings and skipped, while a missing Office Scripts folder stops the script.

## EXAMPLES

### Example 1

{{ Add example description here }}

## PARAMETERS

### CommonParameters

This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable,
-InformationAction, -InformationVariable, -OutBuffer, -OutVariable, -PipelineVariable,
-ProgressAction, -Verbose, -WarningAction, and -WarningVariable. For more information, see
[about_CommonParameters](https://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

## OUTPUTS

## NOTES

Requires Windows PowerShell (the Desktop edition).
Requires Office 2016 or later.

## RELATED LINKS

{{ Fill in the related links here }}
