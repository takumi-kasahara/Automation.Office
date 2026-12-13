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
        $Extension = '.docm'
      )
      return $TestDrive | Join-Path -ChildPath "Document.$([guid]::NewGuid().ToString('N'))$Extension"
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
      Export-DocumentVBProject -Path $LiteralPath -Destination $destination -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify | Out-Null
      return Get-ComparableVBProjectFromJson -LiteralPath $destination
    }
    $fixture = $PSScriptRoot | Join-Path -ChildPath '..\..\Tests\Bin\Document.docm'
    $source = $PSScriptRoot | Join-Path -ChildPath '..\..\Tests\Modules\Document\VBProject.json'
    New-DocumentFile -Path $fixture -FileFormat wdFormatXMLDocumentMacroEnabled -Force
    try {
      Import-DocumentVBProject -Path $fixture -Source $source
    } catch {
      Remove-Item -LiteralPath $fixture -Force
      throw $_
    }
  }
  Describe 'Export-DocumentVBProject' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $destination = Get-Destination
      $componentRoot = [Path]::ChangeExtension($destination, $null).TrimEnd('.')
    }
    Context 'ParameterSetName' {
      It 'exports VBProject by Path as JSON' {
        $item = Export-DocumentVBProject -Path $fixture -Destination $destination
        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json

        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($destination)
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
      }
      It 'exports VBProject by Path with ValueFromPipeline' {
        $item = $fixture | Export-DocumentVBProject -Destination $destination
        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json

        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($destination)
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
      }
      It 'exports VBProject by Path with ValueFromPipelineByPropertyName' {
        $item = [PSCustomObject]@{ Path = $fixture } | Export-DocumentVBProject -Destination $destination
        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json

        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($destination)
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
      }
      It 'exports VBProject components to the specified ComponentRoot' {
        $customRoot = $TestDrive | Join-Path -ChildPath "VBComponents.$([guid]::NewGuid().ToString('N'))"
        $item = Export-DocumentVBProject -Path $fixture -Destination $destination -ComponentRoot $customRoot
        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json

        Test-Path -LiteralPath $customRoot -PathType Container | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeFalse
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($destination)
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not create outputs when WhatIf is specified' {
        Export-DocumentVBProject -Path $fixture -Destination $destination -Force -WhatIf

        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeFalse
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeFalse
      }
      It 'overwrites an existing read-only destination when Force is specified' {
        (New-Item -Path $destination -ItemType File).IsReadOnly = $true

        { Export-DocumentVBProject -Path $fixture -Destination $destination } | Should-Throw
        { Export-DocumentVBProject -Path $fixture -Destination $destination -Force -Confirm } | Should -Not -Throw
        (Get-Item -LiteralPath $destination -Force).IsReadOnly | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
      It 'overwrites an existing read-only component when Force is specified' {
        New-Item -Path $componentRoot -ItemType Directory | Out-Null
        $vba = New-Item -Path ($componentRoot | Join-Path -ChildPath 'ThisDocument.vba') -ItemType File
        $vba.IsReadOnly = $true

        { Export-DocumentVBProject -Path $fixture -Destination $destination } | Should-Throw
        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeFalse
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
        { Export-DocumentVBProject -Path $fixture -Destination $destination -Force -Confirm } | Should -Not -Throw
        $vba.IsReadOnly | Should-BeTrue
        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
      It 'throws and keeps the existing destination content unchanged when NoClobber is specified' {
        New-Item -Path $destination -ItemType File | Out-Null

        { Export-DocumentVBProject -Path $fixture -Destination $destination -NoClobber } | Should-Throw
        { Export-DocumentVBProject -Path $fixture -Destination $destination -Force -NoClobber } | Should-Throw
        (Get-Item -LiteralPath $destination).Length | Should-Be -Expected 0
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeFalse
      }
      It 'throws and keeps the existing component content unchanged when NoClobber is specified' {
        New-Item -Path $componentRoot -ItemType Directory | Out-Null
        New-Item -Path ($componentRoot | Join-Path -ChildPath 'ThisDocument.vba') -ItemType File | Out-Null

        { Export-DocumentVBProject -Path $fixture -Destination $destination -NoClobber } | Should-Throw
        { Export-DocumentVBProject -Path $fixture -Destination $destination -Force -NoClobber } | Should-Throw
        Test-Path -LiteralPath ($componentRoot | Join-Path -ChildPath 'ThisDocument.vba') -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
    }
    Context 'Other parameters' {
      It 'exports VBProject from a file protected with PasswordToOpen' {
        New-DocumentFile -Path $path -FileFormat wdFormatXMLDocumentMacroEnabled -PasswordToOpen $password

        { Export-DocumentVBProject -Path $path -Destination $destination -PasswordToOpen (Get-Password) } | Should-Throw
        { Export-DocumentVBProject -Path $path -Destination $destination -PasswordToOpen $password } | Should -Not -Throw
        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
      It 'exports VBProject from a file protected with PasswordToModify' {
        New-DocumentFile -Path $path -FileFormat wdFormatXMLDocumentMacroEnabled -PasswordToModify $password
        Export-DocumentVBProject -Path $path -Destination $destination -PasswordToModify $password

        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'exports a document whose ThisDocument module has no code lines' {
        New-DocumentFile -Path $path -FileFormat wdFormatXMLDocumentMacroEnabled
        Open-DocumentFile -Path $path -Action {
          param (
            [Microsoft.Office.Interop.Word.Document]
            $Document
          )
          $Document.VBProject.VBComponents.Item('ThisDocument').CodeModule.DeleteLines(1, $Document.VBProject.VBComponents.Item('ThisDocument').CodeModule.CountOfLines)
          $Document.Save()
        }
        Export-DocumentVBProject -Path $path -Destination $destination

        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath ($componentRoot | Join-Path -ChildPath 'ThisDocument.vba') -PathType Leaf | Should-BeTrue
      }
      It 'throws when destination is an existing directory' {
        New-Item -Path $destination -ItemType Directory | Out-Null

        { Export-DocumentVBProject -Path $fixture -Destination $destination -Force } | Should-Throw

        Test-Path -LiteralPath $destination -PathType Container | Should-BeTrue
      }
      It 'throws when destination path already exists as a directory' {
        New-Item -Path $destination -ItemType Directory | Out-Null

        { Export-DocumentVBProject -Path $fixture -Destination $destination -NoClobber } | Should-Throw
        { Export-DocumentVBProject -Path $fixture -Destination $destination -Force -NoClobber } | Should-Throw
        Test-Path -LiteralPath $destination -PathType Container | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeFalse
      }
      It 'throws when the component directory path already exists as a file' {
        New-Item -Path $componentRoot -ItemType File | Out-Null

        { Export-DocumentVBProject -Path $fixture -Destination $destination -Force } | Should-Throw
        Test-Path -LiteralPath $componentRoot -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $destination | Should-BeFalse
      }
    }
  }
  Describe 'Export-DocumentVBProject' -Tag 'Mock' {
    BeforeAll {
      Mock -CommandName Test-Path -MockWith { $PathType -ne 'Container' }
    }
    BeforeEach {
      $destination = Get-Destination
    }
    Context 'SupportsShouldProcess' {
      It 'does not call the program when WhatIf is specified' {
        Mock -CommandName New-DocumentObject -MockWith { throw }

        Export-DocumentVBProject -Path $fixture -Destination $destination -WhatIf
        Should-NotInvoke -CommandName New-DocumentObject
      }
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Import-DocumentVBProject' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'imports VBProject by Path from JSON' {
        New-DocumentFile -Path $path -FileFormat wdFormatXMLDocumentMacroEnabled

        Import-DocumentVBProject -Path $path -Source $source

        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
      It 'imports VBProject by Path with ValueFromPipeline' {
        New-DocumentFile -Path $path -FileFormat wdFormatXMLDocumentMacroEnabled

        $path | Import-DocumentVBProject -Source $source

        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
      It 'imports VBProject by Path with ValueFromPipelineByPropertyName' {
        New-DocumentFile -Path $path -FileFormat wdFormatXMLDocumentMacroEnabled

        [PSCustomObject]@{ Path = $path } | Import-DocumentVBProject -Source $source

        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not import VBProject when WhatIf is specified' {
        New-DocumentFile -Path $path -FileFormat wdFormatXMLDocumentMacroEnabled

        $ante = Get-ComparableVBProjectFromFile -LiteralPath $path
        Import-DocumentVBProject -Path $path -Source $source -WhatIf
        $post = Get-ComparableVBProjectFromFile -LiteralPath $path

        ($post | ConvertTo-Json) | Should-Be -Expected ($ante | ConvertTo-Json)
      }
    }
    Context 'Other parameters' {
      It 'imports VBProject into a file protected with PasswordToOpen' {
        New-DocumentFile -Path $path -FileFormat wdFormatXMLDocumentMacroEnabled -PasswordToOpen $password

        { Import-DocumentVBProject -Path $path -Source $source } | Should-Throw
        { Import-DocumentVBProject -Path $path -Source $source -PasswordToOpen (Get-Password) } | Should-Throw
        { Import-DocumentVBProject -Path $path -Source $source -PasswordToOpen $password } | Should -Not -Throw
        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path -PasswordToOpen $password
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
      It 'imports VBProject into a file protected with PasswordToModify' {
        New-DocumentFile -Path $path -FileFormat wdFormatXMLDocumentMacroEnabled -PasswordToModify $password

        { Import-DocumentVBProject -Path $path -Source $source } | Should-Throw
        { Import-DocumentVBProject -Path $path -Source $source -PasswordToModify (Get-Password) } | Should-Throw
        { Import-DocumentVBProject -Path $path -Source $source -PasswordToModify $password } | Should -Not -Throw
        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path -PasswordToModify $password
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
    }
    Context 'Edge cases' {
      It 'throws an error when read-only recommended document' {
        New-DocumentFile -Path $path -FileFormat wdFormatXMLDocumentMacroEnabled -ReadOnlyRecommended

        { Import-DocumentVBProject -Path $path -Source $source } | Should-Throw
      }
    }
  }
  Describe 'Import-DocumentVBProject' -Tag 'Mock' {
    BeforeAll {
      Mock -CommandName Test-Path -MockWith { $true }
    }
    BeforeEach {
      $path = Get-TempFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not call the program when WhatIf is specified' {
        Mock -CommandName New-DocumentObject -MockWith { throw }

        Import-DocumentVBProject -Path $path -Source $source -WhatIf

        Should-NotInvoke -CommandName New-DocumentObject
      }
    }
    Context 'Edge cases' {
    }
  }
}
