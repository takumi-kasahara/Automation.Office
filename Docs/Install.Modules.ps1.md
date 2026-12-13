---
document type: cmdlet
external help file: Install.Modules.ps1-Help.xml
HelpUri: ''
Locale: ja-JP
Module Name: ''
ms.date: 01/01/2027
PlatyPS schema version: 2024-05-01
title: Install.Modules.ps1
---

# Install.Modules.ps1

## SYNOPSIS

Configures Office and installs the modules into the current user's module folder.

## SYNTAX

### __AllParameterSets

```
Install.Modules.ps1 [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
{{Insert list of aliases}}

## DESCRIPTION

This script disables the cloud focused save experience in Office, then copies every module in Modules into the Modules folder next to the current user's all hosts profile, excluding test files.
Existing files are overwritten.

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
