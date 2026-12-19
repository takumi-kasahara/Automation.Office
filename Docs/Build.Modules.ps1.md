---
document type: cmdlet
external help file: Build.Modules.ps1-Help.xml
HelpUri: ''
Locale: ja-JP
Module Name: ''
ms.date: 01/01/2027
PlatyPS schema version: 2024-05-01
title: Build.Modules.ps1
---

# Build.Modules.ps1

## SYNOPSIS

Builds the modules and creates NuGet packages.

## SYNTAX

### __AllParameterSets

```
Build.Modules.ps1 [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
{{Insert list of aliases}}

## DESCRIPTION

This script validates every module manifest in Modules and packages the modules into the Bin folder.
The script changes its working directory to the script root before processing and exits when a validation fails.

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
Requires the Microsoft.PowerShell.PSResourceGet module.

## RELATED LINKS

{{ Fill in the related links here }}
