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
  Describe 'New-PresentationFile' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'creates a file at the requested path' {
        $item = New-PresentationFile -Path $path

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file by Path with ValueFromPipeline' {
        $item = $path | New-PresentationFile

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file by Path with ValueFromPipelineByPropertyName' {
        $item = [PSCustomObject]@{ FullName = $path } | New-PresentationFile

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
    }
    Context 'SupportsShouldProcess' {
      It 'overwrites an existing presentation when Force is specified' {
        New-Item -Path $path -ItemType File | Out-Null

        New-PresentationFile -Path $path -Force -Confirm

        (Get-Item -LiteralPath $path).Length | Should-BeGreaterThan -Expected 0
      }
    }
    Context 'Other parameters' {
      It 'creates a file using the requested file format' {
        $path = Get-TempFile -Extension '.pptm'
        $item = New-PresentationFile -Path $path -FileFormat ppSaveAsOpenXMLPresentationMacroEnabled

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with PasswordToOpen' {
        $item = New-PresentationFile -Path $path -PasswordToOpen $password

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with PasswordToModify' {
        $item = New-PresentationFile -Path $path -PasswordToModify $password

        Test-Path -LiteralPath $path | Should-BeTrue
        $item | Should-HaveType -Expected [System.IO.FileInfo]
        $item.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
      }
      It 'creates a file with Hidden' {
        $script:visibleDuringCreate = $null
        New-PresentationFile -Path $path -Hidden -Initialize {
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
        New-PresentationFile -Path $path -Initialize {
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
        New-PresentationFile -Path $path -ReadOnlyRecommended

        Get-PresentationObjectProperty -LiteralPath $path -Name ReadOnlyRecommended | Should-BeTrue
      }
      It 'creates a file with Initialize script block' {
        {
          New-PresentationFile -Path $path -Initialize {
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
  Describe 'New-PresentationFile' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not create a file when WhatIf is specified' {
        Mock -CommandName New-PresentationObject -MockWith { throw }

        New-PresentationFile -Path $path -Force -WhatIf

        Should-NotInvoke -CommandName New-PresentationObject
        Test-Path -LiteralPath $path | Should-BeFalse
      }
    }
    Context 'Edge cases' {
      It 'throws when the file exists and Force is not specified' {
        New-Item -Path $path -ItemType File -Force | Out-Null

        { New-PresentationFile -Path $path } | Should-Throw
      }
    }
  }
  Describe 'Open-PresentationFile' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'opens a file by Path' {
        New-PresentationFile -Path $path

        Open-PresentationFile -Path $path | Should-BeNull
      }
      It 'opens a file by Path with ValueFromPipeline' {
        New-PresentationFile -Path $path

        $path | Open-PresentationFile | Should-BeNull
      }
      It 'opens a file by Path with ValueFromPipelineByPropertyName' {
        New-PresentationFile -Path $path

        [PSCustomObject]@{ FullName = $path } | Open-PresentationFile | Should-BeNull
      }
    }
    Context 'Other parameters' {
      It 'opens a file with PasswordToOpen' {
        New-PresentationFile -Path $path -PasswordToOpen $password

        Open-PresentationFile -Path $path -PasswordToOpen $password | Should-BeNull
      }
      It 'opens a file with PasswordToModify' {
        New-PresentationFile -Path $path -PasswordToModify $password

        Open-PresentationFile -Path $path -PasswordToModify $password | Should-BeNull
      }
      It 'opens a file with ReadOnly' {
        New-PresentationFile -Path $path

        Open-PresentationFile -Path $path -ReadOnly | Should-BeNull
      }
      It 'opens a file with Action script block' {
        New-PresentationFile -Path $path

        $value = Open-PresentationFile -Path $path -Action {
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
        New-PresentationFile -Path $path

        $app = New-PresentationObject
        try {
          Open-PresentationFile -Path $path -Application $app | Should-BeNull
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
  Describe 'Open-PresentationFile' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Get-PresentationObjectProperty' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'returns selected file properties by Path' {
        New-PresentationFile -Path $path

        $properties = Get-PresentationObjectProperty -Path $path -Name Final, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by LiteralPath' {
        New-PresentationFile -Path $path

        $properties = Get-PresentationObjectProperty -LiteralPath $path -Name Final, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by Path with ValueFromPipeline' {
        New-PresentationFile -Path $path

        $properties = $path | Get-PresentationObjectProperty -Name Final, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
      It 'returns selected file properties by Path with ValueFromPipelineByPropertyName' {
        New-PresentationFile -Path $path

        $properties = [PSCustomObject]@{ PSPath = $path } | Get-PresentationObjectProperty -Name Final, FullName

        @($properties.PSObject.Properties) | Should-BeCollection -Count 2
        $properties.Final | Should-BeFalse
        $properties.FullName | Should-BeString -Expected $path
      }
    }
    Context 'Other parameters' {
      It 'returns file properties from a file protected with PasswordToOpen' {
        New-PresentationFile -Path $path -PasswordToOpen $password

        { Get-PresentationObjectProperty -LiteralPath $path -Name FullName } | Should-Throw
        { Get-PresentationObjectProperty -LiteralPath $path -Name FullName -PasswordToOpen (Get-Password) } | Should-Throw
        { Get-PresentationObjectProperty -LiteralPath $path -Name FullName -PasswordToOpen $password } | Should -Not -Throw
      }
      It 'returns file properties from a file protected with PasswordToModify' {
        New-PresentationFile -Path $path -PasswordToModify $password

        { Get-PresentationObjectProperty -LiteralPath $path -Name FullName } | Should -Not -Throw
        { Get-PresentationObjectProperty -LiteralPath $path -Name FullName -PasswordToModify (Get-Password) } | Should -Not -Throw
        { Get-PresentationObjectProperty -LiteralPath $path -Name FullName -PasswordToModify $password } | Should -Not -Throw
      }
      It 'returns the property directly when only one name is provided' {
        New-PresentationFile -Path $path

        Get-PresentationObjectProperty -LiteralPath $path -Name Final | Should-BeFalse
      }
      It 'returns file properties with Depth' {
        New-PresentationFile -Path $path

        $properties = Get-PresentationObjectProperty -Path $path -Name CustomXMLParts -Depth 2

        $properties.Application | Should-HaveType -Expected [PSCustomObject]
      }
    }
  }
  Describe 'Get-PresentationObjectProperty' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Set-PresentationObjectProperty' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $name = 'Final'
      $value = $true
    }
    Context 'ParameterSetName' {
      It 'updates a file property by Path with Name and Value' {
        New-PresentationFile -Path $path

        Set-PresentationObjectProperty -Path $path -Name $name -Value $value

        Get-PresentationObjectProperty -Path $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by LiteralPath with Name and Value' {
        New-PresentationFile -Path $path

        Set-PresentationObjectProperty -LiteralPath $path -Name $name -Value $value

        Get-PresentationObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with InputObject' {
        New-PresentationFile -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        Set-PresentationObjectProperty -Path $path -InputObject $properties

        Get-PresentationObjectProperty -Path $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by LiteralPath with InputObject' {
        New-PresentationFile -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        Set-PresentationObjectProperty -LiteralPath $path -InputObject $properties

        Get-PresentationObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with ValueFromPipeline' {
        New-PresentationFile -Path $path

        $path | Set-PresentationObjectProperty -Name $name -Value $value

        Get-PresentationObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
      It 'updates a file property by Path with ValueFromPipelineByPropertyName' {
        New-PresentationFile -Path $path

        [PSCustomObject]@{ PSPath = $path } | Set-PresentationObjectProperty -Name $name -Value $value

        Get-PresentationObjectProperty -LiteralPath $path -Name $name | Should-BeTrue
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not update properties when WhatIf is specified' {
        New-PresentationFile -Path $path

        Set-PresentationObjectProperty -LiteralPath $path -Name $name -Value $value -WhatIf

        Get-PresentationObjectProperty -LiteralPath $path -Name $name | Should-BeFalse
      }
    }
    Context 'Other parameters' {
      It 'updates a file protected with PasswordToOpen' {
        New-PresentationFile -Path $path -PasswordToOpen $password

        { Set-PresentationObjectProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-PresentationObjectProperty -LiteralPath $path -Name $name -Value $value -PasswordToOpen (Get-Password) } | Should-Throw
        { Set-PresentationObjectProperty -LiteralPath $path -Name $name -Value $value -PasswordToOpen $password } | Should -Not -Throw
        Get-PresentationObjectProperty -LiteralPath $path -Name $name -PasswordToOpen $password | Should-BeTrue
      }
      It 'updates a file protected with PasswordToModify' {
        New-PresentationFile -Path $path -PasswordToModify $password

        { Set-PresentationObjectProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-PresentationObjectProperty -LiteralPath $path -Name $name -Value $value -PasswordToModify (Get-Password) } | Should-Throw
        { Set-PresentationObjectProperty -LiteralPath $path -Name $name -Value $value -PasswordToModify $password } | Should -Not -Throw
        Get-PresentationObjectProperty -LiteralPath $path -Name $name -PasswordToModify $password | Should-BeTrue
      }
      It 'returns updated file properties when PassThru is specified' {
        New-PresentationFile -Path $path

        $property = Set-PresentationObjectProperty -LiteralPath $path -Name $name -Value $value -PassThru

        $property | Should-BeTrue
      }
      It 'returns updated file properties when PassThru is specified with InputObject' {
        New-PresentationFile -Path $path

        $properties = [PSCustomObject]@{ $name = $value }
        $property = Set-PresentationObjectProperty -LiteralPath $path -InputObject $properties -PassThru

        $property | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'throws when trying to set a property that does not exist.' {
        New-PresentationFile -Path $path

        { Set-PresentationObjectProperty -LiteralPath $path -Name 'Dummy' -Value $value } | Should-Throw
      }
      It 'throws an error when read-only recommended file' {
        New-PresentationFile -Path $path -ReadOnlyRecommended

        { Set-PresentationObjectProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
      }
    }
  }
  Describe 'Set-PresentationObjectProperty' -Tag 'CI', 'Mock' {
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
      Mock -CommandName Open-PresentationFile -MockWith { $file }
      Mock -CommandName Set-ObjectProperty
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Set-PresentationObjectProperty -LiteralPath $path -Name $name -Value $value -WhatIf

        Should-NotInvoke -CommandName Open-PresentationFile
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Set-PresentationObjectProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        Should-NotInvoke -CommandName Open-PresentationFile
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
