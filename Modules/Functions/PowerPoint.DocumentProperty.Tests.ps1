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
        $Extension = '.pptx'
      )
      return $TestDrive | Join-Path -ChildPath "Presentation.$([guid]::NewGuid().ToString('N'))$Extension"
    }
    function Get-TempFileSet {
      [CmdletBinding()]
      [OutputType([PSCustomObject])]
      param ()
      $parent = $TestDrive | Join-Path -ChildPath ("Presentation.$([guid]::NewGuid().ToString('N'))")
      New-Item -Path $parent -ItemType Directory | Out-Null
      return [PSCustomObject]@{
        Parent    = $parent
        ChildItem = @(
          ($parent | Join-Path -ChildPath '1.pptx')
          ($parent | Join-Path -ChildPath '2.pptx')
        )
        Path      = ($parent | Join-Path -ChildPath '*.pptx')
      }
    }
  }
  Describe 'Get-PresentationProperty' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $pathSet = Get-TempFileSet
      $name = 'Title'
    }
    Context 'ParameterSetName' {
      It 'reads built-in properties by Path' {
        $pathSet.ChildItem | ForEach-Object { New-PresentationFile -Path $_ }

        $properties = @(Get-PresentationProperty -Path $pathSet.Path)

        $properties | Should-BeCollection -Count 2
        $properties | Should-All { @($_.PSObject.Properties).Count | Should-BeGreaterThan -Expected 0 }
      }
      It 'reads built-in properties by Path with ValueFromPipeline' {
        $pathSet.ChildItem | ForEach-Object { New-PresentationFile -Path $_ }

        $properties = @($pathSet.Path | Get-PresentationProperty)

        $properties | Should-BeCollection -Count 2
        $properties | Should-All { @($_.PSObject.Properties).Count | Should-BeGreaterThan -Expected 0 }
      }
      It 'reads built-in properties by LiteralPath' {
        New-PresentationFile -Path $path

        $properties = Get-PresentationProperty -LiteralPath $path

        @($properties.PSObject.Properties).Count | Should-BeGreaterThan -Expected 0
      }
      It 'reads built-in properties by LiteralPath with ValueFromPipelineByPropertyName' {
        New-PresentationFile -Path $path

        $properties = [PSCustomObject]@{ PSPath = $path } | Get-PresentationProperty

        @($properties.PSObject.Properties).Count | Should-BeGreaterThan -Expected 0
      }
    }
    Context 'Other parameters' {
      It 'filters properties by Name' {
        New-PresentationFile -Path $path

        $properties = Get-PresentationProperty -LiteralPath $path -Name $name

        @($properties.PSObject.Properties) | Should-BeCollection -Count 1
        @($properties.PSObject.Properties.Name) | Should-ContainCollection -Expected $name
      }
      It 'reads properties from a file protected with PasswordToOpen' {
        New-PresentationFile -Path $path -PasswordToOpen $password

        { Get-PresentationProperty -LiteralPath $path } | Should-Throw
        { Get-PresentationProperty -LiteralPath $path -PasswordToOpen (Get-Password) } | Should-Throw
        { Get-PresentationProperty -LiteralPath $path -PasswordToOpen $password } | Should -Not -Throw
      }
      It 'reads properties from a file protected with PasswordToModify' {
        New-PresentationFile -Path $path -PasswordToModify (Get-Password)

        { Get-PresentationProperty -LiteralPath $path } | Should -Not -Throw
        { Get-PresentationProperty -LiteralPath $path -PasswordToModify (Get-Password) } | Should -Not -Throw
      }
    }
    Context 'Edge cases' {
      It 'throws when invalid Name is specified' {
        New-PresentationFile -Path $path

        { Get-PresentationProperty -LiteralPath $path -Name 'Dummy' } | Should-Throw
        { Get-PresentationProperty -LiteralPath $path -Name 'Dummy', 'Title' } | Should-Throw
        { Get-PresentationProperty -LiteralPath $path -Name 'Dummy' -Custom } | Should-Throw
      }
      It 'does not return properties when Custom is specified' {
        New-PresentationFile -Path $path

        $properties = Get-PresentationProperty -LiteralPath $path -Custom

        @($properties.PSObject.Properties) | Should-BeCollection -Count 0
      }
    }
  }
  Describe 'Get-PresentationProperty' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Get-PresentationPropertyValue' -Tag 'CI', 'Mock' {
    BeforeAll {
      $name = 'Title'
      Mock -CommandName Test-Path -MockWith { $true }
    }
    Context 'ParameterSetName' {
      It 'returns null when Get-PresentationProperty returns null' {
        Mock -CommandName Get-PresentationProperty

        $result = Get-PresentationPropertyValue -LiteralPath 'dummy.pptx' -Name $name
        $result | Should-BeNull
      }
      It 'returns property values from Get-PresentationProperty output' {
        Mock -CommandName Get-PresentationProperty -MockWith {
          [PSCustomObject]@{
            $name = 'A'
          },
          [PSCustomObject]@{
            $name = 'B'
          }
        }

        $result = @(Get-PresentationPropertyValue -LiteralPath 'dummy.pptx' -Name $name)

        $result | Should-BeCollection -Count 2
        $result | Should-BeCollection -Expected @('A', 'B')
      }
    }
  }
  Describe 'Set-PresentationProperty' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $pathSet = Get-TempFileSet
      $name = 'Title'
      $value = [guid]::NewGuid().ToString('N')
    }
    Context 'ParameterSetName' {
      It 'sets a built-in property by Path' {
        $pathSet.ChildItem | ForEach-Object { New-PresentationFile -Path $_ }
        Set-PresentationProperty -Path $pathSet.Path -Name $name -Value $value

        $values = @(Get-PresentationPropertyValue -Path $pathSet.Path -Name $name)

        $values | Should-BeCollection -Expected (@($value) * $pathSet.ChildItem.Count)
      }
      It 'sets a built-in property by Path with ValueFromPipeline' {
        $pathSet.ChildItem | ForEach-Object { New-PresentationFile -Path $_ }
        $pathSet.Path | Set-PresentationProperty -Name $name -Value $value

        $values = @(Get-PresentationPropertyValue -Path $pathSet.Path -Name $name)

        $values | Should-BeCollection -Expected (@($value) * $pathSet.ChildItem.Count)
      }
      It 'sets multiple built-in properties by Path with InputObject' {
        $pathSet.ChildItem | ForEach-Object { New-PresentationFile -Path $_ }
        $properties = [PSCustomObject]@{
          Title   = [guid]::NewGuid().ToString('N')
          Subject = [guid]::NewGuid().ToString('N')
        }

        Set-PresentationProperty -Path $pathSet.Path -InputObject $properties

        $properties.PSObject.Properties.Name |
        Should-All {
          @(Get-PresentationPropertyValue -Path $pathSet.Path -Name $_) | Should-BeCollection -Expected (@($properties.$_) * $pathSet.ChildItem.Count)
        }
      }
      It 'sets a built-in property by LiteralPath' {
        New-PresentationFile -Path $path

        Set-PresentationProperty -LiteralPath $path -Name $name -Value $value

        Get-PresentationPropertyValue -LiteralPath $path -Name $name | Should-Be -Expected $value
      }
      It 'sets a built-in property by LiteralPath with ValueFromPipelineByPropertyName' {
        New-PresentationFile -Path $path

        [PSCustomObject]@{ PSPath = $path } | Set-PresentationProperty -Name $name -Value $value

        Get-PresentationPropertyValue -LiteralPath $path -Name $name | Should-Be -Expected $value
      }
      It 'sets multiple built-in properties by LiteralPath with InputObject' {
        New-PresentationFile -Path $path
        $properties = [PSCustomObject]@{
          Title   = [guid]::NewGuid().ToString('N')
          Subject = [guid]::NewGuid().ToString('N')
        }

        Set-PresentationProperty -LiteralPath $path -InputObject $properties

        $properties.PSObject.Properties.Name |
        Should-All {
          Get-PresentationPropertyValue -LiteralPath $path -Name $_ | Should-Be -Expected $properties.$_
        }
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not update properties when WhatIf is specified' {
        New-PresentationFile -Path $path

        Set-PresentationProperty -LiteralPath $path -Name $name -Value 'ante value'
        Set-PresentationProperty -LiteralPath $path -Name $name -Value 'post value' -WhatIf

        Get-PresentationPropertyValue -LiteralPath $path -Name $name | Should-BeString -Expected 'ante value'
      }
    }
    Context 'Other parameters' {
      It 'updates a file protected with PasswordToOpen' {
        New-PresentationFile -Path $path -PasswordToOpen $password

        { Set-PresentationProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-PresentationProperty -LiteralPath $path -Name $name -Value $value -PasswordToOpen (Get-Password) } | Should-Throw
        { Set-PresentationProperty -LiteralPath $path -Name $name -Value $value -PasswordToOpen $password } | Should -Not -Throw
        Get-PresentationPropertyValue -LiteralPath $path -Name $name -PasswordToOpen $password | Should-Be -Expected $value
      }
      It 'updates a file protected with PasswordToModify' {
        New-PresentationFile -Path $path -PasswordToModify $password

        { Set-PresentationProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-PresentationProperty -LiteralPath $path -Name $name -Value $value -PasswordToModify (Get-Password) } | Should-Throw
        { Set-PresentationProperty -LiteralPath $path -Name $name -Value $value -PasswordToModify $password } | Should -Not -Throw
        Get-PresentationPropertyValue -LiteralPath $path -Name $name -PasswordToModify $password | Should-Be -Expected $value
      }
      It 'returns the updated built-in property when PassThru is specified' {
        New-PresentationFile -Path $path

        $property = Set-PresentationProperty -LiteralPath $path -Name $name -Value $value -PassThru

        $property | Should-HaveType -Expected [PSCustomObject]
        $property.$name | Should-Be -Expected $value
      }
      It 'returns updated properties when PassThru is specified with InputObject' {
        New-PresentationFile -Path $path

        $properties = [PSCustomObject]@{
          Title   = [guid]::NewGuid().ToString('N')
          Subject = [guid]::NewGuid().ToString('N')
        }
        $property = Set-PresentationProperty -LiteralPath $path -InputObject $properties -PassThru

        $property | Should-HaveType -Expected [PSCustomObject]
        $properties.PSObject.Properties.Name | Should-All { $property.$_ | Should-Be -Expected $properties.$_ }
      }
      It 'sets a custom property' {
        New-PresentationFile -Path $path

        $name = 'MyProperty'
        Set-PresentationProperty -LiteralPath $path -Name $name -Value $value -Custom

        Get-PresentationPropertyValue -LiteralPath $path -Name $name -Custom | Should-Be -Expected $value
      }
      It 'returns the updated custom property when PassThru is specified' {
        New-PresentationFile -Path $path

        $name = 'MyProperty'
        $property = Set-PresentationProperty -LiteralPath $path -Name $name -Value $value -Custom -PassThru

        $property | Should-HaveType -Expected [PSCustomObject]
        $property.$name | Should-Be -Expected $value
      }
    }
    Context 'Edge cases' {
      It 'throws when invalid Name is specified' {
        New-PresentationFile -Path $path

        { Set-PresentationProperty -LiteralPath $path -Name 'Dummy' -Value $value } | Should-Throw
        {
          Set-PresentationProperty -LiteralPath $path -InputObject (
            [PSCustomObject]@{
              Dummy = [guid]::NewGuid().ToString('N')
              Title = [guid]::NewGuid().ToString('N')
            }
          )
        } | Should-Throw
      }
      It 'throws when read-only recommended presentation' {
        New-PresentationFile -Path $path -ReadOnlyRecommended

        { Set-PresentationProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
      }
    }
  }
  Describe 'Set-PresentationProperty' -Tag 'CI', 'Mock' {
    BeforeEach {
      $name = 'Title'
      $value = [guid]::NewGuid().ToString('N')
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null

      Mock -CommandName New-PresentationObject -MockWith {
        $app = [PSCustomObject]@{}
        $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }
        return $app
      }
      Mock -CommandName Open-PresentationFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Set-PresentationProperty -LiteralPath $path -Name $name -Value $value -WhatIf

        Should-NotInvoke -CommandName Open-PresentationFile
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Set-PresentationProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        Should-NotInvoke -CommandName Open-PresentationFile
      }
    }
  }
  Describe 'Remove-PresentationProperty' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $pathSet = Get-TempFileSet
      $name = 'Title'
      $value = [guid]::NewGuid().ToString('N')
    }
    Context 'ParameterSetName' {
      It 'removes built-in properties by Path' {
        $pathSet.ChildItem | ForEach-Object { New-PresentationFile -Path $_ }
        Set-PresentationProperty -Path $pathSet.Path -Name $name -Value $value

        Remove-PresentationProperty -Path $pathSet.Path
        $values = Get-PresentationPropertyValue -Path $pathSet.Path -Name $name

        $values | Should-BeCollection -Count $pathSet.ChildItem.Count
        $values | Should-All { $_ | Should-BeEmptyString }
      }
      It 'removes built-in properties by Path with ValueFromPipeline' {
        $pathSet.ChildItem | ForEach-Object { New-PresentationFile -Path $_ }
        Set-PresentationProperty -Path $pathSet.Path -Name $name -Value $value

        $pathSet.Path | Remove-PresentationProperty
        $values = Get-PresentationPropertyValue -Path $pathSet.Path -Name $name

        $values | Should-BeCollection -Count $pathSet.ChildItem.Count
        $values | Should-All { $_ | Should-BeEmptyString }
      }
      It 'removes built-in properties by LiteralPath' {
        New-PresentationFile -Path $path
        Set-PresentationProperty -LiteralPath $path -Name $name -Value $value

        Remove-PresentationProperty -LiteralPath $path

        Get-PresentationPropertyValue -LiteralPath $path -Name $name | Should-BeEmptyString
      }
      It 'removes built-in properties by LiteralPath with ValueFromPipelineByPropertyName' {
        New-PresentationFile -Path $path
        Set-PresentationProperty -LiteralPath $path -Name $name -Value $value

        [PSCustomObject]@{ PSPath = $path } | Remove-PresentationProperty

        Get-PresentationPropertyValue -LiteralPath $path -Name $name | Should-BeEmptyString
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not remove properties when WhatIf is specified' {
        New-PresentationFile -Path $path
        Set-PresentationProperty -LiteralPath $path -Name $name -Value $value

        Remove-PresentationProperty -LiteralPath $path -WhatIf

        Get-PresentationPropertyValue -LiteralPath $path -Name $name | Should-Be -Expected $value
      }
    }
    Context 'Other parameters' {
      It 'removes properties from a file protected with PasswordToOpen' {
        New-PresentationFile -Path $path -PasswordToOpen $password
        Set-PresentationProperty -LiteralPath $path -Name $name -Value $value -PasswordToOpen $password

        { Remove-PresentationProperty -LiteralPath $path } | Should-Throw
        { Remove-PresentationProperty -LiteralPath $path -PasswordToOpen (Get-Password) } | Should-Throw
        { Remove-PresentationProperty -LiteralPath $path -PasswordToOpen $password } | Should -Not -Throw
        Get-PresentationPropertyValue -LiteralPath $path -Name $name -PasswordToOpen $password | Should-BeEmptyString
      }
      It 'removes properties from a file protected with PasswordToModify' {
        New-PresentationFile -Path $path -PasswordToModify $password
        Set-PresentationProperty -LiteralPath $path -Name $name -Value $value -PasswordToModify $password

        { Remove-PresentationProperty -LiteralPath $path } | Should-Throw
        { Remove-PresentationProperty -LiteralPath $path -PasswordToModify (Get-Password) } | Should-Throw
        { Remove-PresentationProperty -LiteralPath $path -PasswordToModify $password } | Should -Not -Throw
        Get-PresentationPropertyValue -LiteralPath $path -Name $name -PasswordToModify $password | Should-BeEmptyString
      }
      It 'uses RemoveDocInfoType when removing properties' {
        New-PresentationFile -Path $path
        Set-PresentationProperty -LiteralPath $path -Name $name -Value $value

        Remove-PresentationProperty -LiteralPath $path -RemoveDocInfoType ppRDIAll

        Get-PresentationPropertyValue -LiteralPath $path -Name $name | Should-BeEmptyString
      }
    }
    Context 'Edge cases' {
      It 'throws an error when read-only recommended presentation' {
        New-PresentationFile -Path $path -ReadOnlyRecommended

        { Remove-PresentationProperty -LiteralPath $path } | Should-Throw
      }
    }
  }
  Describe 'Remove-PresentationProperty' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null

      Mock -CommandName New-PresentationObject -MockWith {
        $app = [PSCustomObject]@{}
        $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }
        return $app
      }
      Mock -CommandName Open-PresentationFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Remove-PresentationProperty -LiteralPath $path -WhatIf

        Should-NotInvoke -CommandName Open-PresentationFile
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Remove-PresentationProperty -LiteralPath $path } | Should-Throw
        Should-NotInvoke -CommandName Open-PresentationFile
      }
    }
  }
}
