#Requires -Modules Pester
using assembly Microsoft.Office.Interop.PowerPoint
using assembly System.Web
using module .\..\Automation.Office.psd1
using namespace Microsoft.Office.Interop.PowerPoint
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
        $Extension = '.pptx'
      )
      return $TestDrive | Join-Path -ChildPath "Presentation.$([guid]::NewGuid().ToString('N'))$Extension"
    }
  }
  Describe 'New-Presentation' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'creates a file at the requested path' {
        $item = New-Presentation -Path $path

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file by Path with ValueFromPipeline' {
        $item = $path | New-Presentation

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file by Path with ValueFromPipelineByPropertyName' {
        $item = [PSCustomObject]@{ FullName = $path } | New-Presentation

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
    }
    Context 'SupportsShouldProcess' {
      It 'overwrites an existing presentation when Force is specified' {
        New-Item -Path $path -ItemType File | Out-Null

        New-Presentation -Path $path -Force -Confirm

        (Get-Item -LiteralPath $path).Length | Should-BeGreaterThan -Expected 0
      }
    }
    Context 'Other parameters' {
      It 'creates a file using the requested file format' {
        $path = Get-TempFile -Extension '.pptm'
        $item = New-Presentation -Path $path -FileFormat ppSaveAsOpenXMLPresentationMacroEnabled

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with PasswordToOpen' {
        $item = New-Presentation -Path $path -PasswordToOpen $password

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with PasswordToModify' {
        $item = New-Presentation -Path $path -PasswordToModify $password

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with Hidden' {
        $script:visibleDuringCreate = $null
        New-Presentation -Path $path -Hidden -Initialize {
          param (
            [Microsoft.Office.Interop.PowerPoint.Presentation]
            $Presentation
          )
          $script:visibleDuringCreate = $Presentation.Application.Visible
        }

        Test-Path -LiteralPath $path | Should-BeTrue
        $script:visibleDuringCreate | Should-Be -Expected ([Microsoft.Office.Core.MsoTriState]::msoFalse)
      }
      It 'creates a file with a window when Hidden is not specified' {
        $script:visibleDuringCreate = $null
        New-Presentation -Path $path -Initialize {
          param (
            [Microsoft.Office.Interop.PowerPoint.Presentation]
            $Presentation
          )
          $script:visibleDuringCreate = $Presentation.Application.Visible
        }

        Test-Path -LiteralPath $path | Should-BeTrue
        $script:visibleDuringCreate | Should-Be -Expected ([Microsoft.Office.Core.MsoTriState]::msoTrue)
      }
      It 'creates a file with ReadOnlyRecommended' {
        New-Presentation -Path $path -ReadOnlyRecommended

        Get-Presentation -LiteralPath $path -Name ReadOnlyRecommended | Should-BeTrue
      }
      It 'creates a file with Initialize script block' {
        {
          New-Presentation -Path $path -Initialize {
            param (
              [Microsoft.Office.Interop.PowerPoint.Presentation]
              $Presentation
            )
            $Presentation.Slides.Add(1, [Microsoft.Office.Interop.PowerPoint.PpSlideLayout]::ppLayoutTitleOnly) | Out-Null
          }
        } | Should -Not -Throw
      }
    }
    Context 'Edge cases' {
    }
  }
  Describe 'New-Presentation' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not create a file when WhatIf is specified' {
        Mock -CommandName New-PresentationObject -MockWith { throw }

        New-Presentation -Path $path -Force -WhatIf

        Should-NotInvoke -CommandName New-PresentationObject
        Test-Path -LiteralPath $path | Should-BeFalse
      }
    }
    Context 'Edge cases' {
      It 'throws when the file exists and Force is not specified' {
        New-Item -Path $path -ItemType File -Force | Out-Null

        { New-Presentation -Path $path } | Should-Throw
      }
    }
  }
  Describe 'Open-Presentation' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'opens a file by Path' {
        New-Presentation -Path $path

        Open-Presentation -Path $path | Should-BeNull
      }
      It 'opens a file by Path with ValueFromPipeline' {
        New-Presentation -Path $path

        $path | Open-Presentation | Should-BeNull
      }
      It 'opens a file by Path with ValueFromPipelineByPropertyName' {
        New-Presentation -Path $path

        [PSCustomObject]@{ FullName = $path } | Open-Presentation | Should-BeNull
      }
    }
    Context 'Other parameters' {
      It 'opens a file with PasswordToOpen' {
        New-Presentation -Path $path -PasswordToOpen $password

        Open-Presentation -Path $path -PasswordToOpen $password | Should-BeNull
      }
      It 'opens a file with PasswordToModify' {
        New-Presentation -Path $path -PasswordToModify $password

        Open-Presentation -Path $path -PasswordToModify $password | Should-BeNull
      }
      It 'opens a file with ReadOnly' {
        New-Presentation -Path $path

        Open-Presentation -Path $path -ReadOnly | Should-BeNull
      }
      It 'opens a file with Action script block' {
        New-Presentation -Path $path

        $value = Open-Presentation -Path $path -Action {
          param (
            [Microsoft.Office.Interop.PowerPoint.Presentation]
            $Presentation
          )
          $Presentation.Slides.Add(1, [Microsoft.Office.Interop.PowerPoint.PpSlideLayout]::ppLayoutTitleOnly) | Out-Null
          return $Presentation.Slides.Count
        }

        $value | Should-Be -Expected 1
      }
      It 'opens a file using an existing Application object' {
        New-Presentation -Path $path

        $app = New-PresentationObject
        try {
          Open-Presentation -Path $path -Application $app | Should-BeNull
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
  Describe 'Open-Presentation' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Get-Presentation' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'returns selected file properties by Path' {
        New-Presentation -Path $path

        $properties = Get-Presentation -Path $path -Name Final, FullName

        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by LiteralPath' {
        New-Presentation -Path $path

        $properties = Get-Presentation -LiteralPath $path -Name Final, FullName

        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by Path with ValueFromPipeline' {
        New-Presentation -Path $path

        $properties = $path | Get-Presentation -Name Final, FullName

        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by Path with ValueFromPipelineByPropertyName' {
        New-Presentation -Path $path

        $properties = [PSCustomObject]@{ PSPath = $path } | Get-Presentation -Name Final, FullName

        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
    }
    Context 'Other parameters' {
      It 'returns file properties from a file protected with PasswordToOpen' {
        New-Presentation -Path $path -PasswordToOpen $password

        { Get-Presentation -LiteralPath $path -Name FullName } | Should-Throw
        { Get-Presentation -LiteralPath $path -Name FullName -PasswordToOpen (Get-Password) } | Should-Throw
        { Get-Presentation -LiteralPath $path -Name FullName -PasswordToOpen $password } | Should -Not -Throw
      }
      It 'returns file properties from a file protected with PasswordToModify' {
        New-Presentation -Path $path -PasswordToModify $password

        { Get-Presentation -LiteralPath $path -Name FullName } | Should -Not -Throw
        { Get-Presentation -LiteralPath $path -Name FullName -PasswordToModify (Get-Password) } | Should -Not -Throw
        { Get-Presentation -LiteralPath $path -Name FullName -PasswordToModify $password } | Should -Not -Throw
      }
      It 'gets a single property by Name' {
        New-Presentation -Path $path

        Get-Presentation -LiteralPath $path -Name Final | Should-BeFalse
      }
      It 'gets multiple properties by Name' {
        New-Presentation -Path $path

        $properties = Get-Presentation -LiteralPath $path -Name Final, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns file properties with Depth' {
        New-Presentation -Path $path

        $properties = Get-Presentation -Path $path -Name CustomXMLParts -Depth 1

        $properties.Count | Should-HaveType -Expected [int]
      }
    }
  }
  Describe 'Set-Presentation' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $name = 'Final'
      $value = $true
    }
    Context 'ParameterSetName' {
      It 'updates a file property by Path with Name and Value' {
        New-Presentation -Path $path

        Set-Presentation -Path $path -Name $name -Value $value

        Get-Presentation -Path $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by LiteralPath with Name and Value' {
        New-Presentation -Path $path

        Set-Presentation -LiteralPath $path -Name $name -Value $value

        Get-Presentation -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with InputObject' {
        New-Presentation -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        Set-Presentation -Path $path -InputObject $properties

        Get-Presentation -Path $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by LiteralPath with InputObject' {
        New-Presentation -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        Set-Presentation -LiteralPath $path -InputObject $properties

        Get-Presentation -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with ValueFromPipeline' {
        New-Presentation -Path $path

        $path | Set-Presentation -Name $name -Value $value

        Get-Presentation -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with ValueFromPipelineByPropertyName' {
        New-Presentation -Path $path

        [PSCustomObject]@{ PSPath = $path } | Set-Presentation -Name $name -Value $value

        Get-Presentation -LiteralPath $path -Name $name | Should-BeTrue
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not update properties when WhatIf is specified' {
        New-Presentation -Path $path

        Set-Presentation -LiteralPath $path -Name $name -Value $value -WhatIf

        Get-Presentation -LiteralPath $path -Name $name | Should-BeFalse
      }
    }
    Context 'Other parameters' {
      It 'updates a file protected with PasswordToOpen' {
        New-Presentation -Path $path -PasswordToOpen $password

        { Set-Presentation -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-Presentation -LiteralPath $path -Name $name -Value $value -PasswordToOpen (Get-Password) } | Should-Throw
        { Set-Presentation -LiteralPath $path -Name $name -Value $value -PasswordToOpen $password } | Should -Not -Throw
        Get-Presentation -LiteralPath $path -Name $name -PasswordToOpen $password | Should-BeTrue
      }
      It 'updates a file protected with PasswordToModify' {
        New-Presentation -Path $path -PasswordToModify $password

        { Set-Presentation -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-Presentation -LiteralPath $path -Name $name -Value $value -PasswordToModify (Get-Password) } | Should-Throw
        { Set-Presentation -LiteralPath $path -Name $name -Value $value -PasswordToModify $password } | Should -Not -Throw
        Get-Presentation -LiteralPath $path -Name $name -PasswordToModify $password | Should-BeTrue
      }
      It 'returns updated file properties when PassThru is specified' {
        New-Presentation -Path $path

        $property = Set-Presentation -LiteralPath $path -Name $name -Value $value -PassThru

        $property | Should-BeTrue
      }
      It 'returns updated file properties when PassThru is specified with InputObject' {
        New-Presentation -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        $property = Set-Presentation -LiteralPath $path -InputObject $properties -PassThru

        $property | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'throws when read-only recommended file' {
        New-Presentation -Path $path -ReadOnlyRecommended

        { Set-Presentation -LiteralPath $path -Name $name -Value $value } | Should-Throw
      }
      It 'throws when invalid property is specified' {
        New-Presentation -Path $path

        { Set-Presentation -LiteralPath $path -Name 'Dummy' -Value $value } | Should-Throw
      }
    }
  }
  Describe 'Set-Presentation' -Tag 'CI', 'Mock' {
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

      Mock -CommandName New-PresentationObject -MockWith { $app }
      Mock -CommandName Open-Presentation -MockWith { $file }
      Mock -CommandName Set-FileProperty
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Set-Presentation -LiteralPath $path -Name $name -Value $value -WhatIf

        Should-NotInvoke -CommandName Open-Presentation
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Set-Presentation -LiteralPath $path -Name $name -Value $value } | Should-Throw
        Should-NotInvoke -CommandName Open-Presentation
      }
    }
  }
  Describe 'Test-PresentationExtension' -Tag 'CI', 'Mock' {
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
      It 'returns true for *.pptx files by Path' {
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
        Mock -CommandName Get-Item -ParameterFilter { $Path -eq '*.pptx' } -MockWith {
          1, 2 |
          ForEach-Object {
            [PSCustomObject]@{
              PSIsContainer = $false
              PSPath        = ($TestDrive | Join-Path -ChildPath "$_.pptx")
              FullName      = ($TestDrive | Join-Path -ChildPath "$_.pptx")
            }
          }
        }

        Test-PresentationExtension -Path '*.txt' | Should-BeFalse
        Test-PresentationExtension -Path '*.pptx' | Should-BeTrue
      }
      It 'returns true for *.pptx files by LiteralPath' {
        Test-PresentationExtension -LiteralPath 'Presentation.txt' | Should-BeFalse
        Test-PresentationExtension -LiteralPath 'Presentation.pptx' | Should-BeTrue
      }
    }
    Context 'Output' {
      It 'returns true for <Extension> files' -ForEach @(
        @{ Extension = '.odp' }
        @{ Extension = '.pot' }
        @{ Extension = '.potm' }
        @{ Extension = '.potx' }
        @{ Extension = '.ppa' }
        @{ Extension = '.ppam' }
        @{ Extension = '.pps' }
        @{ Extension = '.ppsm' }
        @{ Extension = '.ppsx' }
        @{ Extension = '.ppt' }
        @{ Extension = '.pptm' }
        @{ Extension = '.pptx' }
      ) {
        param (
          [string]
          $Extension
        )
        Test-PresentationExtension -LiteralPath "Presentation$Extension" | Should-BeTrue
      }
      It 'returns a single boolean when multiple files match' {
        Mock -CommandName Get-Item -ParameterFilter { $Path -eq '*.ppt*' } -MockWith {
          '.txt', '.pptx', '.pptm' |
          ForEach-Object {
            [PSCustomObject]@{
              PSIsContainer = $false
              FullName      = ($TestDrive | Join-Path -ChildPath "Presentation$_")
            }
          }
        }

        $result = @(Test-PresentationExtension -Path '*.ppt*')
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
        Test-PresentationExtension -LiteralPath "Presentation$Extension" | Should-BeFalse
      }
      It 'returns false when the supported extension is not the final extension' {
        Test-PresentationExtension -LiteralPath 'Presentation.pptx.txt' | Should-BeFalse
      }
      It 'returns false when Get-Item throws ItemNotFoundException' {
        Mock -CommandName Get-Item -MockWith {
          throw [ItemNotFoundException]::new('not found')
        }

        Test-PresentationExtension -Path '*.pptx' | Should-BeFalse
      }
      It 'returns false when matched items are not leaf paths' {
        Mock -CommandName Get-Item -MockWith {
          [PSCustomObject]@{
            FullName = ($TestDrive | Join-Path -ChildPath 'Presentation.pptx')
          }
        }
        Mock -CommandName Test-Path -ParameterFilter { $IsValid } -MockWith { $true }
        Mock -CommandName Test-Path -ParameterFilter { $PathType -eq 'Leaf' } -MockWith { $false }

        Test-PresentationExtension -LiteralPath 'Presentation.pptx' | Should-BeFalse
      }
    }
  }
}
