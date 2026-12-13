#Requires -Modules Pester
using assembly System.Web
using module .\..\Automation.Office.psd1
using namespace System.Diagnostics.CodeAnalysis
using namespace System.IO

[CmdletBinding()]
[SuppressMessage('PSUseDeclaredVarsMoreThanAssignments', '', Justification = 'Test scripts often use variables for setup and verification that may not be assigned in a way that satisfies this rule')]
param ()
Set-StrictMode -Version Latest

InModuleScope -ModuleName 'Automation.Office' {
  BeforeAll {
    function Get-Password {
      [CmdletBinding()]
      [OutputType([System.Security.SecureString])]
      [SuppressMessage('PSAvoidUsingConvertToSecureStringWithPlainText', '', Justification = 'Used in tests to generate random passwords for verification purposes')]
      param ()
      return ConvertTo-SecureString -String ([System.Web.Security.Membership]::GeneratePassword(15, 0)) -AsPlainText -Force
    }
    function Get-TempFile {
      [CmdletBinding()]
      [OutputType([string])]
      param (
        [string]
        $Extension = '.xlsm'
      )
      return $TestDrive | Join-Path -ChildPath "Book.$([guid]::NewGuid().ToString('N'))$Extension"
    }
    function Get-Destination {
      [CmdletBinding()]
      [OutputType([string])]
      param ()
      return $TestDrive | Join-Path -ChildPath "VBProject.$([guid]::NewGuid().ToString('N')).json"
    }
    function Get-ComparableVBProjectFromJson {
      [CmdletBinding()]
      [OutputType([PSCustomObject])]
      param (
        [Parameter(Mandatory)]
        [string]
        $LiteralPath
      )
      return Get-Content -LiteralPath $LiteralPath -Encoding UTF8 | ConvertFrom-Json
    }
    function Get-ComparableVBProjectFromFile {
      [CmdletBinding()]
      [OutputType([PSCustomObject])]
      param (
        [Parameter(Mandatory)]
        [string]
        $LiteralPath,
        [SecureString]
        $PasswordToOpen = $null,
        [SecureString]
        $PasswordToModify = $null
      )
      $tempDir = $TestDrive | Join-Path -ChildPath ([guid]::NewGuid().ToString('N'))
      $destination = $tempDir | Join-Path -ChildPath 'VBProject.json'
      New-Item -Path $tempDir -ItemType Directory | Out-Null
      Export-WorkbookVBProject -Path $LiteralPath -Destination $destination -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify | Out-Null
      return Get-ComparableVBProjectFromJson -LiteralPath $destination
    }
    $fixture = $PSScriptRoot | Join-Path -ChildPath '..\..\Tests\Bin\Book.xlsm'
    $source = $PSScriptRoot | Join-Path -ChildPath '..\..\Tests\Modules\Book\VBProject.json'
    New-WorkbookFile -Path $fixture -FileFormat xlOpenXMLWorkbookMacroEnabled -Force
    try {
      Import-WorkbookVBProject -Path $fixture -Source $source
    } catch {
      Remove-Item -LiteralPath $fixture -Force
      throw $_
    }
  }
  Describe 'Export-WorkbookVBProject' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $destination = Get-Destination
      $componentRoot = [Path]::ChangeExtension($destination, $null).TrimEnd('.')
    }
    Context 'ParameterSetName' {
      It 'exports VBProject by Path as JSON' {
        $item = Export-WorkbookVBProject -Path $fixture -Destination $destination
        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json

        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
        $item.FullName | Should-Be -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($destination)
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
      }
      It 'exports VBProject by Path with ValueFromPipeline' {
        $item = $fixture | Export-WorkbookVBProject -Destination $destination
        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json

        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
        $item.FullName | Should-Be -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($destination)
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
      }
      It 'exports VBProject by Path with ValueFromPipelineByPropertyName' {
        $item = [PSCustomObject]@{ Path = $fixture } | Export-WorkbookVBProject -Destination $destination
        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json

        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
        $item.FullName | Should-Be -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($destination)
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
      }
      It 'exports VBProject components to the specified ComponentRoot' {
        $customRoot = $TestDrive | Join-Path -ChildPath "VBComponents.$([guid]::NewGuid().ToString('N'))"
        $item = Export-WorkbookVBProject -Path $fixture -Destination $destination -ComponentRoot $customRoot
        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json

        Test-Path -LiteralPath $customRoot -PathType Container | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeFalse
        $item.FullName | Should-Be -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($destination)
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not create outputs when WhatIf is specified' {
        Export-WorkbookVBProject -Path $fixture -Destination $destination -Force -WhatIf

        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeFalse
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeFalse
      }
      It 'overwrites an existing read-only destination when Force is specified' {
        (New-Item -Path $destination -ItemType File).IsReadOnly = $true

        { Export-WorkbookVBProject -Path $fixture -Destination $destination } | Should-Throw
        { Export-WorkbookVBProject -Path $fixture -Destination $destination -Force -Confirm } | Should -Not -Throw
        (Get-Item -LiteralPath $destination -Force).IsReadOnly | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
      It 'overwrites an existing read-only component when Force is specified' {
        New-Item -Path $componentRoot -ItemType Directory | Out-Null
        $vba = New-Item -Path ($componentRoot | Join-Path -ChildPath 'ThisWorkbook.vba') -ItemType File
        $vba.IsReadOnly = $true

        { Export-WorkbookVBProject -Path $fixture -Destination $destination } | Should-Throw
        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeFalse
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
        { Export-WorkbookVBProject -Path $fixture -Destination $destination -Force -Confirm } | Should -Not -Throw
        $vba.IsReadOnly | Should-BeTrue
        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
      It 'throws and keeps the existing destination content unchanged when NoClobber is specified' {
        New-Item -Path $destination -ItemType File | Out-Null

        { Export-WorkbookVBProject -Path $fixture -Destination $destination -NoClobber } | Should-Throw
        { Export-WorkbookVBProject -Path $fixture -Destination $destination -Force -NoClobber } | Should-Throw
        (Get-Item -LiteralPath $destination).Length | Should-Be -Expected 0
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeFalse
      }
      It 'throws and keeps the existing component content unchanged when NoClobber is specified' {
        New-Item -Path $componentRoot -ItemType Directory | Out-Null
        New-Item -Path ($componentRoot | Join-Path -ChildPath 'ThisWorkbook.vba') -ItemType File | Out-Null

        { Export-WorkbookVBProject -Path $fixture -Destination $destination -NoClobber } | Should-Throw
        { Export-WorkbookVBProject -Path $fixture -Destination $destination -Force -NoClobber } | Should-Throw
        Test-Path -LiteralPath ($componentRoot | Join-Path -ChildPath 'ThisWorkbook.vba') -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
    }
    Context 'Other parameters' {
      It 'exports VBProject from a file protected with PasswordToOpen' {
        New-WorkbookFile -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled -PasswordToOpen $password

        { Export-WorkbookVBProject -Path $path -Destination $destination -PasswordToOpen (Get-Password) } | Should-Throw
        { Export-WorkbookVBProject -Path $path -Destination $destination -PasswordToOpen $password } | Should -Not -Throw
        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
      It 'exports VBProject from a file protected with PasswordToModify' {
        New-WorkbookFile -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled -PasswordToModify $password
        Export-WorkbookVBProject -Path $path -Destination $destination -PasswordToModify $password

        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'exports a workbook whose ThisWorkbook module has no code lines' {
        New-WorkbookFile -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled
        Open-WorkbookFile -Path $path -Action {
          param (
            [Microsoft.Office.Interop.Excel.Workbook]
            $Workbook
          )
          $Workbook.VBProject.VBComponents.Item('ThisWorkbook').CodeModule.DeleteLines(1, $Workbook.VBProject.VBComponents.Item('ThisWorkbook').CodeModule.CountOfLines)
          $Workbook.Save()
        }
        Export-WorkbookVBProject -Path $path -Destination $destination

        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath ($componentRoot | Join-Path -ChildPath 'ThisWorkbook.vba') -PathType Leaf | Should-BeTrue
      }
      It 'throws when destination is an existing directory' {
        New-Item -Path $destination -ItemType Directory | Out-Null

        { Export-WorkbookVBProject -Path $fixture -Destination $destination -Force } | Should-Throw

        Test-Path -LiteralPath $destination -PathType Container | Should-BeTrue
      }
      It 'throws when destination path already exists as a directory' {
        New-Item -Path $destination -ItemType Directory | Out-Null

        { Export-WorkbookVBProject -Path $fixture -Destination $destination -NoClobber } | Should-Throw
        { Export-WorkbookVBProject -Path $fixture -Destination $destination -Force -NoClobber } | Should-Throw
        Test-Path -LiteralPath $destination -PathType Container | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeFalse
      }
      It 'throws when the component directory path already exists as a file' {
        New-Item -Path $componentRoot -ItemType File | Out-Null

        { Export-WorkbookVBProject -Path $fixture -Destination $destination -Force } | Should-Throw
        Test-Path -LiteralPath $componentRoot -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $destination | Should-BeFalse
      }
    }
  }
  Describe 'Export-WorkbookVBProject' -Tag 'Mock' {
    BeforeAll {
      Mock -CommandName Test-Path -MockWith { $PathType -ne 'Container' }
    }
    BeforeEach {
      $destination = Get-Destination
    }
    Context 'SupportsShouldProcess' {
      It 'does not call the program when WhatIf is specified' {
        Mock -CommandName New-WorkbookObject -MockWith { throw }

        Export-WorkbookVBProject -Path $fixture -Destination $destination -WhatIf
        Should-NotInvoke -CommandName New-WorkbookObject
      }
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Import-WorkbookVBProject' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'imports VBProject by Path from JSON' {
        New-WorkbookFile -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled

        Import-WorkbookVBProject -Path $path -Source $source

        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
      It 'imports VBProject by Path with ValueFromPipeline' {
        New-WorkbookFile -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled

        $path | Import-WorkbookVBProject -Source $source

        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
      It 'imports VBProject by Path with ValueFromPipelineByPropertyName' {
        New-WorkbookFile -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled

        [PSCustomObject]@{ Path = $path } | Import-WorkbookVBProject -Source $source

        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not import VBProject when WhatIf is specified' {
        New-WorkbookFile -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled
        $ante = Get-ComparableVBProjectFromFile -LiteralPath $path
        Import-WorkbookVBProject -Path $path -Source $source -Force -WhatIf
        $post = Get-ComparableVBProjectFromFile -LiteralPath $path

        ($post | ConvertTo-Json) | Should-Be -Expected ($ante | ConvertTo-Json)
      }
      It 'imports into a read-only recommended workbook when Force is specified' {
        New-WorkbookFile -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled -ReadOnlyRecommended

        Import-WorkbookVBProject -Path $path -Source $source -Force -Confirm

        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
    }
    Context 'Other parameters' {
      It 'imports VBProject into a file protected with PasswordToOpen' {
        New-WorkbookFile -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled -PasswordToOpen $password

        { Import-WorkbookVBProject -Path $path -Source $source } | Should-Throw
        { Import-WorkbookVBProject -Path $path -Source $source -PasswordToOpen (Get-Password) } | Should-Throw
        { Import-WorkbookVBProject -Path $path -Source $source -PasswordToOpen $password } | Should -Not -Throw
        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path -PasswordToOpen $password
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
      It 'imports VBProject into a file protected with PasswordToModify' {
        New-WorkbookFile -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled -PasswordToModify $password

        { Import-WorkbookVBProject -Path $path -Source $source } | Should-Throw
        { Import-WorkbookVBProject -Path $path -Source $source -PasswordToModify (Get-Password) } | Should-Throw
        { Import-WorkbookVBProject -Path $path -Source $source -PasswordToModify $password } | Should -Not -Throw
        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path -PasswordToModify $password
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
    }
    Context 'Edge cases' {
      It 'throws an error when read-only recommended workbook without Force' {
        New-WorkbookFile -Path $path -FileFormat xlOpenXMLWorkbookMacroEnabled -ReadOnlyRecommended

        { Import-WorkbookVBProject -Path $path -Source $source } | Should-Throw
      }
    }
  }
  Describe 'Import-WorkbookVBProject' -Tag 'Mock' {
    BeforeAll {
      Mock -CommandName Test-Path -MockWith { $true }
    }
    BeforeEach {
      $path = Get-TempFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not call the program when WhatIf is specified' {
        Mock -CommandName New-WorkbookObject -MockWith { throw }

        Import-WorkbookVBProject -Path $path -Source $source -WhatIf

        Should-NotInvoke -CommandName New-WorkbookObject
      }
    }
    Context 'Edge cases' {
    }
  }
}
