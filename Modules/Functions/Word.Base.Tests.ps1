#Requires -Modules Pester
using assembly Microsoft.Office.Interop.Word
using assembly System.Web
using module .\..\Automation.Office.psd1
using namespace Microsoft.Office.Interop.Word
using namespace System.Diagnostics.CodeAnalysis
using namespace System.IO
using namespace System.Management.Automation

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
        $Extension = '.docx'
      )
      return $TestDrive | Join-Path -ChildPath "Document.$([guid]::NewGuid().ToString('N'))$Extension"
    }
  }
  Describe 'New-Document' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'creates a file at the requested path' {
        $item = New-Document -Path $path

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file by Path with ValueFromPipeline' {
        $item = $path | New-Document

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-Be -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file by Path with ValueFromPipelineByPropertyName' {
        $item = [PSCustomObject]@{ FullName = $path } | New-Document

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-Be -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
    }
    Context 'SupportsShouldProcess' {
      It 'overwrites an existing document when Force is specified' {
        New-Item -Path $path -ItemType File | Out-Null

        New-Document -Path $path -Force -Confirm

        (Get-Item -LiteralPath $path).Length | Should-BeGreaterThan -Expected 0
      }
    }
    Context 'Other parameters' {
      It 'creates a file using the requested file format' {
        $path = Get-TempFile -Extension '.docm'
        $item = New-Document -Path $path -FileFormat wdFormatXMLDocumentMacroEnabled

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-Be -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with PasswordToOpen' {
        $item = New-Document -Path $path -PasswordToOpen $password

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-Be -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with PasswordToModify' {
        $item = New-Document -Path $path -PasswordToModify $password

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-Be -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with ReadOnlyRecommended' {
        New-Document -Path $path -ReadOnlyRecommended

        Get-Document -LiteralPath $path -Name ReadOnlyRecommended | Should-BeTrue
      }
      It 'creates a file with RemovePersonalInformation' {
        New-Document -Path $path -RemovePersonalInformation

        Get-Document -LiteralPath $path -Name RemovePersonalInformation | Should-BeTrue
      }
      It 'creates a file with Initialize script block' {
        { New-Document -Path $path -Initialize {
            param (
              [Microsoft.Office.Interop.Word.Document]
              $Document
            )
            $Document.Range().Text = 'TestData'
          }
        } | Should -Not -Throw
      }
    }
    Context 'Edge cases' {
    }
  }
  Describe 'New-Document' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not create a file when WhatIf is specified' {
        Mock -CommandName New-DocumentObject -MockWith { throw }

        New-Document -Path $path -Force -WhatIf

        Should-NotInvoke -CommandName New-DocumentObject
        Test-Path -LiteralPath $path | Should-BeFalse
      }
    }
    Context 'Edge cases' {
      It 'throws when the file exists and Force is not specified' {
        New-Item -Path $path -ItemType File -Force | Out-Null

        { New-Document -Path $path } | Should-Throw
      }
    }
  }
  Describe 'Open-Document' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'opens a file by Path' {
        New-Document -Path $path

        Open-Document -Path $path | Should-BeNull
      }
      It 'opens a file by Path with ValueFromPipeline' {
        New-Document -Path $path

        $path | Open-Document | Should-BeNull
      }
      It 'opens a file by Path with ValueFromPipelineByPropertyName' {
        New-Document -Path $path

        [PSCustomObject]@{ FullName = $path } | Open-Document | Should-BeNull
      }
    }
    Context 'Other parameters' {
      It 'opens a file with PasswordToOpen' {
        New-Document -Path $path -PasswordToOpen $password

        Open-Document -Path $path -PasswordToOpen $password | Should-BeNull
      }
      It 'opens a file with PasswordToModify' {
        New-Document -Path $path -PasswordToModify $password

        Open-Document -Path $path -PasswordToModify $password | Should-BeNull
      }
      It 'opens a file with ReadOnly' {
        New-Document -Path $path

        Open-Document -Path $path -ReadOnly | Should-BeNull
      }
      It 'opens a file with Action script block' {
        New-Document -Path $path

        $value = Open-Document -Path $path -Action {
          param (
            [Microsoft.Office.Interop.Word.Document]
            $Document
          )
          $Document.Range().Text = 'TestContent'
          return $Document.Range().Text
        }

        $value | Should-BeString -Expected "TestContent`r"
      }
      It 'opens a file using an existing Application object' {
        New-Document -Path $path

        $app = New-DocumentObject
        try {
          Open-Document -Path $path -Application $app | Should-BeNull
        } finally {
          $app.Quit()
          Get-Variable |
          Where-Object -Property Value -Is [__ComObject] |
          Clear-Variable -Force -WhatIf:$false -Confirm:$false
          [GC]::Collect()
          [GC]::WaitForPendingFinalizers()
        }
      }
    }
  }
  Describe 'Open-Document' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Get-Document' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'returns selected file properties by Path' {
        New-Document -Path $path

        $properties = Get-Document -Path $path -Name Final, FullName

        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by LiteralPath' {
        New-Document -Path $path

        $properties = Get-Document -LiteralPath $path -Name Final, FullName

        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by Path with ValueFromPipeline' {
        New-Document -Path $path

        $properties = $path | Get-Document -Name Final, FullName

        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by Path with ValueFromPipelineByPropertyName' {
        New-Document -Path $path

        $properties = [PSCustomObject]@{ PSPath = $path } | Get-Document -Name Final, FullName

        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
    }
    Context 'Other parameters' {
      It 'returns file properties from a file protected with PasswordToOpen' {
        New-Document -Path $path -PasswordToOpen $password

        { Get-Document -LiteralPath $path -Name FullName } | Should-Throw
        { Get-Document -LiteralPath $path -Name FullName -PasswordToOpen (Get-Password) } | Should-Throw
        { Get-Document -LiteralPath $path -Name FullName -PasswordToOpen $password } | Should -Not -Throw
      }
      It 'returns file properties from a file protected with PasswordToModify' {
        New-Document -Path $path -PasswordToModify $password

        { Get-Document -LiteralPath $path -Name FullName } | Should -Not -Throw
        { Get-Document -LiteralPath $path -Name FullName -PasswordToModify (Get-Password) } | Should -Not -Throw
        { Get-Document -LiteralPath $path -Name FullName -PasswordToModify $password } | Should -Not -Throw
      }
      It 'gets a single property by Name' {
        New-Document -Path $path

        Get-Document -LiteralPath $path -Name Final | Should-BeFalse
      }
      It 'gets multiple properties by Name' {
        New-Document -Path $path

        $properties = Get-Document -LiteralPath $path -Name Final, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns file properties with Depth' {
        New-Document -Path $path

        $properties = Get-Document -Path $path -Name CustomXMLParts -Depth 1

        $properties.Count | Should-HaveType -Expected [int]
      }
    }
  }
  Describe 'Set-Document' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $name = 'Final'
      $value = $true
    }
    Context 'ParameterSetName' {
      It 'updates a file property by Path with Name and Value' {
        New-Document -Path $path

        Set-Document -Path $path -Name $name -Value $value

        Get-Document -Path $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by LiteralPath with Name and Value' {
        New-Document -Path $path

        Set-Document -LiteralPath $path -Name $name -Value $value

        Get-Document -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with InputObject' {
        New-Document -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        Set-Document -Path $path -InputObject $properties

        Get-Document -Path $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by LiteralPath with InputObject' {
        New-Document -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        Set-Document -LiteralPath $path -InputObject $properties

        Get-Document -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with ValueFromPipeline' {
        New-Document -Path $path

        $path | Set-Document -Name $name -Value $value

        Get-Document -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with ValueFromPipelineByPropertyName' {
        New-Document -Path $path

        [PSCustomObject]@{ PSPath = $path } | Set-Document -Name $name -Value $value

        Get-Document -LiteralPath $path -Name $name | Should-BeTrue
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not update properties when WhatIf is specified' {
        New-Document -Path $path

        Set-Document -LiteralPath $path -Name $name -Value $value -WhatIf

        Get-Document -LiteralPath $path -Name $name | Should-BeFalse
      }
    }
    Context 'Other parameters' {
      It 'updates a file protected with PasswordToOpen' {
        New-Document -Path $path -PasswordToOpen $password

        { Set-Document -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-Document -LiteralPath $path -Name $name -Value $value -PasswordToOpen (Get-Password) } | Should-Throw
        { Set-Document -LiteralPath $path -Name $name -Value $value -PasswordToOpen $password } | Should -Not -Throw
        Get-Document -LiteralPath $path -Name $name -PasswordToOpen $password | Should-BeTrue
      }
      It 'updates a file protected with PasswordToModify' {
        New-Document -Path $path -PasswordToModify $password

        { Set-Document -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-Document -LiteralPath $path -Name $name -Value $value -PasswordToModify (Get-Password) } | Should-Throw
        { Set-Document -LiteralPath $path -Name $name -Value $value -PasswordToModify $password } | Should -Not -Throw
        Get-Document -LiteralPath $path -Name $name -PasswordToModify $password | Should-BeTrue
      }
      It 'returns updated file properties when PassThru is specified' {
        New-Document -Path $path

        $property = Set-Document -LiteralPath $path -Name $name -Value $value -PassThru

        $property | Should-BeTrue
      }
      It 'returns updated file properties when PassThru is specified with InputObject' {
        New-Document -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        $property = Set-Document -LiteralPath $path -InputObject $properties -PassThru

        $property | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'throws when read-only recommended file' {
        New-Document -Path $path -ReadOnlyRecommended

        { Set-Document -LiteralPath $path -Name $name -Value $value } | Should-Throw
      }
      It 'throws when invalid property is specified' {
        New-Document -Path $path

        { Set-Document -LiteralPath $path -Name 'Dummy' -Value $value } | Should-Throw
      }
    }
  }
  Describe 'Set-Document' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      $name = 'Final'
      $value = $true
      New-Item -Path $path -ItemType File -Force | Out-Null

      $app = [PSCustomObject]@{}
      $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }

      $file = [PSCustomObject]@{ ReadOnly = $false }
      $file | Add-Member -MemberType ScriptMethod -Name Save -Value { }
      $file | Add-Member -MemberType ScriptMethod -Name Close -Value { }

      Mock -CommandName New-DocumentObject -MockWith { $app }
      Mock -CommandName Open-Document -MockWith { $file }
      Mock -CommandName Set-FileProperty
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Set-Document -LiteralPath $path -Name $name -Value $value -WhatIf

        Should-NotInvoke -CommandName Open-Document
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Set-Document -LiteralPath $path -Name $name -Value $value } | Should-Throw
        Should-NotInvoke -CommandName Open-Document
      }
    }
  }
  Describe 'Test-DocumentExtension' -Tag 'CI', 'Mock' {
    BeforeEach {
      Mock -CommandName Test-Path -MockWith { $true }
      Mock -CommandName Get-Item -MockWith {
        param (
          [string]
          $LiteralPath
        )
        [PSCustomObject]@{
          PSIsContainer = $false
          PSPath        = ($TestDrive | Join-Path -ChildPath $LiteralPath)
          FullName      = ($TestDrive | Join-Path -ChildPath $LiteralPath)
        }
      }
    }
    Context 'ParameterSetName' {
      It 'returns true for *.docx files by Path' {
        Mock -CommandName Get-Item -ParameterFilter { $Path -eq '*.txt' } -MockWith {
          1, 2 |
          ForEach-Object {
            [PSCustomObject]@{
              PSIsContainer = $false
              PSPath        = ($TestDrive | Join-Path -ChildPath "$_.txt")
              FullName      = ($TestDrive | Join-Path -ChildPath "$_.txt")
            }
          }
        }
        Mock -CommandName Get-Item -ParameterFilter { $Path -eq '*.docx' } -MockWith {
          1, 2 |
          ForEach-Object {
            [PSCustomObject]@{
              PSIsContainer = $false
              PSPath        = ($TestDrive | Join-Path -ChildPath "$_.docx")
              FullName      = ($TestDrive | Join-Path -ChildPath "$_.docx")
            }
          }
        }

        Test-DocumentExtension -Path '*.txt' | Should-BeFalse
        Test-DocumentExtension -Path '*.docx' | Should-BeTrue
      }
      It 'returns true for *.docx files by LiteralPath' {
        Test-DocumentExtension -LiteralPath 'Document.txt' | Should-BeFalse
        Test-DocumentExtension -LiteralPath 'Document.docx' | Should-BeTrue
      }
    }
    Context 'Output' {
      It 'returns true for <Extension> files' -ForEach @(
        @{ Extension = '.odt' }
        @{ Extension = '.doc' }
        @{ Extension = '.docm' }
        @{ Extension = '.docx' }
        @{ Extension = '.dot' }
        @{ Extension = '.dotm' }
        @{ Extension = '.dotx' }
      ) {
        param (
          [string]
          $Extension
        )
        Test-DocumentExtension -LiteralPath "Document$Extension" | Should-BeTrue
      }
      It 'returns a single boolean when multiple files match' {
        Mock -CommandName Get-Item -ParameterFilter { $Path -eq '*.doc*' } -MockWith {
          '.txt', '.docx', '.docm' |
          ForEach-Object {
            [PSCustomObject]@{
              PSIsContainer = $false
              FullName      = ($TestDrive | Join-Path -ChildPath "Document$_")
            }
          }
        }

        $result = @(Test-DocumentExtension -Path '*.doc*')
        $result | Should-BeCollection -Count 1
        $result[0] | Should-HaveType -Expected [bool]
        $result[0] | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'returns false for <Extension> files' -ForEach @(
        @{ Extension = '.csv' }
        @{ Extension = '.txt' }
      ) {
        param (
          [string]
          $Extension
        )
        Test-DocumentExtension -LiteralPath "Document$Extension" | Should-BeFalse
      }
      It 'returns false when the supported extension is not the final extension' {
        Test-DocumentExtension -LiteralPath 'Document.docx.txt' | Should-BeFalse
      }
      It 'returns false when Get-Item throws ItemNotFoundException' {
        Mock -CommandName Get-Item -MockWith {
          throw [ItemNotFoundException]::new('not found')
        }

        Test-DocumentExtension -Path '*.docx' | Should-BeFalse
      }
      It 'returns false when matched items are not leaf paths' {
        Mock -CommandName Get-Item -MockWith {
          [PSCustomObject]@{
            FullName = ($TestDrive | Join-Path -ChildPath 'Document.docx')
          }
        }
        Mock -CommandName Test-Path -ParameterFilter { $IsValid } -MockWith { $true }
        Mock -CommandName Test-Path -ParameterFilter { $PathType -eq 'Leaf' } -MockWith { $false }

        Test-DocumentExtension -LiteralPath 'Document.docx' | Should-BeFalse
      }
    }
  }
}
