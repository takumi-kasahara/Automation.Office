using namespace System.IO

[CmdletBinding()]
param ()
Set-StrictMode -Version Latest

Describe 'DialogSuppressor.cs' {
  It 'compiles' {
    Add-Type -LiteralPath ($PSScriptRoot | Join-Path -ChildPath 'DialogSuppressor.cs')

    'DialogSuppressor' -as [type] | Should-NotBeNull
    'NUIDialogSuppressor' -as [type] | Should-NotBeNull
  }
}
