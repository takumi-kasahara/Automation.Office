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
        $Extension = '.xlsx'
      )
      return $TestDrive | Join-Path -ChildPath "Book.$([guid]::NewGuid().ToString('N'))$Extension"
    }
    function Get-TempFileSet {
      [CmdletBinding()]
      [OutputType([PSCustomObject])]
      param ()
      $parent = $TestDrive | Join-Path -ChildPath ("Book.$([guid]::NewGuid().ToString('N'))")
      New-Item -Path $parent -ItemType Directory | Out-Null
      return [PSCustomObject]@{
        Parent    = $parent
        ChildItem = @(
          ($parent | Join-Path -ChildPath '1.xlsx')
          ($parent | Join-Path -ChildPath '2.xlsx')
        )
        Path      = ($parent | Join-Path -ChildPath '*.xlsx')
      }
    }
  }
  Describe 'Get-WorkbookProperty' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $pathSet = Get-TempFileSet
      $name = 'Title'
    }
    Context 'ParameterSetName' {
      It 'reads built-in properties by Path' {
        $pathSet.ChildItem | ForEach-Object { New-WorkbookFile -Path $_ }

        $properties = @(Get-WorkbookProperty -Path $pathSet.Path)

        $properties | Should-BeCollection -Count 2
        $properties | Should-All { @($_.PSObject.Properties).Count | Should-BeGreaterThan -Expected 0 }
      }
      It 'reads built-in properties by Path with ValueFromPipeline' {
        $pathSet.ChildItem | ForEach-Object { New-WorkbookFile -Path $_ }

        $properties = @($pathSet.Path | Get-WorkbookProperty)

        $properties | Should-BeCollection -Count 2
        $properties | Should-All { @($_.PSObject.Properties).Count | Should-BeGreaterThan -Expected 0 }
      }
      It 'reads built-in properties by LiteralPath' {
        New-WorkbookFile -Path $path

        $properties = Get-WorkbookProperty -LiteralPath $path

        @($properties.PSObject.Properties).Count | Should-BeGreaterThan -Expected 0
      }
      It 'reads built-in properties by LiteralPath with ValueFromPipelineByPropertyName' {
        New-WorkbookFile -Path $path

        $properties = [PSCustomObject]@{ PSPath = $path } | Get-WorkbookProperty

        @($properties.PSObject.Properties).Count | Should-BeGreaterThan -Expected 0
      }
    }
    Context 'Other parameters' {
      It 'filters properties by Name' {
        New-WorkbookFile -Path $path

        $properties = Get-WorkbookProperty -LiteralPath $path -Name $name

        @($properties.PSObject.Properties) | Should-BeCollection -Count 1
        @($properties.PSObject.Properties.Name) | Should-ContainCollection -Expected $name
      }
      It 'reads properties from a file protected with PasswordToOpen' {
        New-WorkbookFile -Path $path -PasswordToOpen $password

        { Get-WorkbookProperty -LiteralPath $path } | Should-Throw
        { Get-WorkbookProperty -LiteralPath $path -PasswordToOpen (Get-Password) } | Should-Throw
        { Get-WorkbookProperty -LiteralPath $path -PasswordToOpen $password } | Should -Not -Throw
      }
      It 'reads properties from a file protected with PasswordToModify' {
        New-WorkbookFile -Path $path -PasswordToModify (Get-Password)

        { Get-WorkbookProperty -LiteralPath $path } | Should -Not -Throw
        { Get-WorkbookProperty -LiteralPath $path -PasswordToModify (Get-Password) } | Should -Not -Throw
      }
    }
    Context 'Edge cases' {
      It 'throws when invalid Name is specified' {
        New-WorkbookFile -Path $path

        { Get-WorkbookProperty -LiteralPath $path -Name 'Dummy' } | Should-Throw
        { Get-WorkbookProperty -LiteralPath $path -Name 'Dummy', 'Title' } | Should-Throw
        { Get-WorkbookProperty -LiteralPath $path -Name 'Dummy' -Custom } | Should-Throw
      }
      It 'does not return properties when Custom is specified' {
        New-WorkbookFile -Path $path

        $properties = Get-WorkbookProperty -LiteralPath $path -Custom

        @($properties.PSObject.Properties) | Should-BeCollection -Count 0
      }
    }
  }
  Describe 'Get-WorkbookProperty' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null
    }
    Context 'Edge cases' {
    }
  }
  Describe 'Get-WorkbookPropertyValue' -Tag 'CI', 'Mock' {
    BeforeAll {
      $name = 'Title'
      Mock -CommandName Test-Path -MockWith { $true }
    }
    Context 'ParameterSetName' {
      It 'returns null when Get-WorkbookProperty returns null' {
        Mock -CommandName Get-WorkbookProperty

        $result = Get-WorkbookPropertyValue -LiteralPath 'dummy.xlsx' -Name $name
        $result | Should-BeNull
      }
      It 'returns property values from Get-WorkbookProperty output' {
        Mock -CommandName Get-WorkbookProperty -MockWith {
          [PSCustomObject]@{
            $name = 'A'
          },
          [PSCustomObject]@{
            $name = 'B'
          }
        }

        $result = @(Get-WorkbookPropertyValue -LiteralPath 'dummy.xlsx' -Name $name)

        $result | Should-BeCollection -Count 2
        $result | Should-BeCollection -Expected @('A', 'B')
      }
    }
  }
  Describe 'Set-WorkbookProperty' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $pathSet = Get-TempFileSet
      $name = 'Title'
      $value = [guid]::NewGuid().ToString('N')
    }
    Context 'ParameterSetName' {
      It 'sets a built-in property by Path' {
        $pathSet.ChildItem | ForEach-Object { New-WorkbookFile -Path $_ }
        Set-WorkbookProperty -Path $pathSet.Path -Name $name -Value $value

        $values = @(Get-WorkbookPropertyValue -Path $pathSet.Path -Name $name)

        $values | Should-BeCollection -Expected (@($value) * $pathSet.ChildItem.Count)
      }
      It 'sets a built-in property by Path with ValueFromPipeline' {
        $pathSet.ChildItem | ForEach-Object { New-WorkbookFile -Path $_ }
        $pathSet.Path | Set-WorkbookProperty -Name $name -Value $value

        $values = @(Get-WorkbookPropertyValue -Path $pathSet.Path -Name $name)

        $values | Should-BeCollection -Expected (@($value) * $pathSet.ChildItem.Count)
      }
      It 'sets multiple built-in properties by Path with InputObject' {
        $pathSet.ChildItem | ForEach-Object { New-WorkbookFile -Path $_ }
        $properties = [PSCustomObject]@{
          Title   = [guid]::NewGuid().ToString('N')
          Subject = [guid]::NewGuid().ToString('N')
        }

        Set-WorkbookProperty -Path $pathSet.Path -InputObject $properties

        $properties.PSObject.Properties.Name |
        Should-All {
          @(Get-WorkbookPropertyValue -Path $pathSet.Path -Name $_) | Should-BeCollection -Expected (@($properties.$_) * $pathSet.ChildItem.Count)
        }
      }
      It 'sets a built-in property by LiteralPath' {
        New-WorkbookFile -Path $path

        Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value

        Get-WorkbookPropertyValue -LiteralPath $path -Name $name | Should-Be -Expected $value
      }
      It 'sets a built-in property by LiteralPath with ValueFromPipelineByPropertyName' {
        New-WorkbookFile -Path $path

        [PSCustomObject]@{ PSPath = $path } | Set-WorkbookProperty -Name $name -Value $value

        Get-WorkbookPropertyValue -LiteralPath $path -Name $name | Should-Be -Expected $value
      }
      It 'sets multiple built-in properties by LiteralPath with InputObject' {
        New-WorkbookFile -Path $path
        $properties = [PSCustomObject]@{
          Title   = [guid]::NewGuid().ToString('N')
          Subject = [guid]::NewGuid().ToString('N')
        }

        Set-WorkbookProperty -LiteralPath $path -InputObject $properties

        $properties.PSObject.Properties.Name |
        Should-All {
          Get-WorkbookPropertyValue -LiteralPath $path -Name $_ | Should-Be -Expected $properties.$_
        }
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not update properties when WhatIf is specified' {
        New-WorkbookFile -Path $path

        Set-WorkbookProperty -LiteralPath $path -Name $name -Value 'ante value'
        Set-WorkbookProperty -LiteralPath $path -Name $name -Value 'post value' -Force -WhatIf

        Get-WorkbookPropertyValue -LiteralPath $path -Name $name | Should-BeString -Expected 'ante value'
      }
      It 'updates a read-only recommended workbook when Force is specified' {
        New-WorkbookFile -Path $path -ReadOnlyRecommended

        Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value -Force -Confirm

        Get-WorkbookPropertyValue -LiteralPath $path -Name $name | Should-Be -Expected $value
      }
    }
    Context 'Other parameters' {
      It 'updates a file protected with PasswordToOpen' {
        New-WorkbookFile -Path $path -PasswordToOpen $password

        { Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value -PasswordToOpen (Get-Password) } | Should-Throw
        { Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value -PasswordToOpen $password } | Should -Not -Throw
        Get-WorkbookPropertyValue -LiteralPath $path -Name $name -PasswordToOpen $password | Should-Be -Expected $value
      }
      It 'updates a file protected with PasswordToModify' {
        New-WorkbookFile -Path $path -PasswordToModify $password

        { Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        { Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value -PasswordToModify (Get-Password) } | Should-Throw
        { Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value -PasswordToModify $password } | Should -Not -Throw
        Get-WorkbookPropertyValue -LiteralPath $path -Name $name -PasswordToModify $password | Should-Be -Expected $value
      }
      It 'returns the updated built-in property when PassThru is specified' {
        New-WorkbookFile -Path $path

        $property = Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value -PassThru

        $property | Should-HaveType -Expected [PSCustomObject]
        $property.$name | Should-Be -Expected $value
      }
      It 'returns updated properties when PassThru is specified with InputObject' {
        New-WorkbookFile -Path $path

        $properties = [PSCustomObject]@{
          Title   = [guid]::NewGuid().ToString('N')
          Subject = [guid]::NewGuid().ToString('N')
        }
        $property = Set-WorkbookProperty -LiteralPath $path -InputObject $properties -PassThru

        $property | Should-HaveType -Expected [PSCustomObject]
        $properties.PSObject.Properties.Name | Should-All { $property.$_ | Should-Be -Expected $properties.$_ }
      }
      It 'sets a custom property' {
        New-WorkbookFile -Path $path

        $name = 'MyProperty'
        Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value -Custom

        Get-WorkbookPropertyValue -LiteralPath $path -Name $name -Custom | Should-Be -Expected $value
      }
      It 'returns the updated custom property when PassThru is specified' {
        New-WorkbookFile -Path $path

        $name = 'MyProperty'
        $property = Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value -Custom -PassThru

        $property | Should-HaveType -Expected [PSCustomObject]
        $property.$name | Should-Be -Expected $value
      }
    }
    Context 'Edge cases' {
      It 'throws when invalid Name is specified' {
        New-WorkbookFile -Path $path

        { Set-WorkbookProperty -LiteralPath $path -Name 'Dummy' -Value $value } | Should-Throw
        {
          Set-WorkbookProperty -LiteralPath $path -InputObject (
            [PSCustomObject]@{
              Dummy = [guid]::NewGuid().ToString('N')
              Title = [guid]::NewGuid().ToString('N')
            }
          )
        } | Should-Throw
      }
      It 'throws when read-only recommended workbook without Force' {
        New-WorkbookFile -Path $path -ReadOnlyRecommended

        { Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
      }
    }
  }
  Describe 'Set-WorkbookProperty' -Tag 'CI', 'Mock' {
    BeforeEach {
      $name = 'Title'
      $value = [guid]::NewGuid().ToString('N')
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null

      Mock -CommandName New-WorkbookObject -MockWith {
        $app = [PSCustomObject]@{}
        $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }
        return $app
      }
      Mock -CommandName Open-WorkbookFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value -WhatIf

        Should-NotInvoke -CommandName Open-WorkbookFile
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value } | Should-Throw
        Should-NotInvoke -CommandName Open-WorkbookFile
      }
    }
  }
  Describe 'Remove-WorkbookProperty' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $pathSet = Get-TempFileSet
      $name = 'Title'
      $value = [guid]::NewGuid().ToString('N')
    }
    Context 'ParameterSetName' {
      It 'removes built-in properties by Path' {
        $pathSet.ChildItem | ForEach-Object { New-WorkbookFile -Path $_ }
        Set-WorkbookProperty -Path $pathSet.Path -Name $name -Value $value

        Remove-WorkbookProperty -Path $pathSet.Path
        $values = Get-WorkbookPropertyValue -Path $pathSet.Path -Name $name

        $values | Should-BeCollection -Count $pathSet.ChildItem.Count
        $values | Should-All { $_ | Should-BeEmptyString }
      }
      It 'removes built-in properties by Path with ValueFromPipeline' {
        $pathSet.ChildItem | ForEach-Object { New-WorkbookFile -Path $_ }
        Set-WorkbookProperty -Path $pathSet.Path -Name $name -Value $value

        $pathSet.Path | Remove-WorkbookProperty
        $values = Get-WorkbookPropertyValue -Path $pathSet.Path -Name $name

        $values | Should-BeCollection -Count $pathSet.ChildItem.Count
        $values | Should-All { $_ | Should-BeEmptyString }
      }
      It 'removes built-in properties by LiteralPath' {
        New-WorkbookFile -Path $path
        Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value

        Remove-WorkbookProperty -LiteralPath $path

        Get-WorkbookPropertyValue -LiteralPath $path -Name $name | Should-BeEmptyString
      }
      It 'removes built-in properties by LiteralPath with ValueFromPipelineByPropertyName' {
        New-WorkbookFile -Path $path
        Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value

        [PSCustomObject]@{ PSPath = $path } | Remove-WorkbookProperty

        Get-WorkbookPropertyValue -LiteralPath $path -Name $name | Should-BeEmptyString
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not remove properties when WhatIf is specified' {
        New-WorkbookFile -Path $path
        Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value

        Remove-WorkbookProperty -LiteralPath $path -Force -WhatIf

        Get-WorkbookPropertyValue -LiteralPath $path -Name $name | Should-Be -Expected $value
      }
      It 'removes properties from a read-only recommended workbook when Force is specified' {
        New-WorkbookFile -Path $path -ReadOnlyRecommended
        Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value -Force -Confirm

        Remove-WorkbookProperty -LiteralPath $path -Force -Confirm

        Get-WorkbookPropertyValue -LiteralPath $path -Name $name | Should-BeEmptyString
      }
    }
    Context 'Other parameters' {
      It 'removes properties from a file protected with PasswordToOpen' {
        New-WorkbookFile -Path $path -PasswordToOpen $password
        Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value -PasswordToOpen $password

        { Remove-WorkbookProperty -LiteralPath $path } | Should-Throw
        { Remove-WorkbookProperty -LiteralPath $path -PasswordToOpen (Get-Password) } | Should-Throw
        { Remove-WorkbookProperty -LiteralPath $path -PasswordToOpen $password } | Should -Not -Throw
        Get-WorkbookPropertyValue -LiteralPath $path -Name $name -PasswordToOpen $password | Should-BeEmptyString
      }
      It 'removes properties from a file protected with PasswordToModify' {
        New-WorkbookFile -Path $path -PasswordToModify $password
        Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value -PasswordToModify $password

        { Remove-WorkbookProperty -LiteralPath $path } | Should-Throw
        { Remove-WorkbookProperty -LiteralPath $path -PasswordToModify (Get-Password) } | Should-Throw
        { Remove-WorkbookProperty -LiteralPath $path -PasswordToModify $password } | Should -Not -Throw
        Get-WorkbookPropertyValue -LiteralPath $path -Name $name -PasswordToModify $password | Should-BeEmptyString
      }
      It 'uses RemoveDocInfoType when removing properties' {
        New-WorkbookFile -Path $path
        Set-WorkbookProperty -LiteralPath $path -Name $name -Value $value

        Remove-WorkbookProperty -LiteralPath $path -RemoveDocInfoType xlRDIAll

        Get-WorkbookPropertyValue -LiteralPath $path -Name $name | Should-BeEmptyString
      }
    }
    Context 'Edge cases' {
      It 'throws an error when read-only recommended workbook without Force' {
        New-WorkbookFile -Path $path -ReadOnlyRecommended

        { Remove-WorkbookProperty -LiteralPath $path } | Should-Throw
      }
    }
  }
  Describe 'Remove-WorkbookProperty' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null

      Mock -CommandName New-WorkbookObject -MockWith {
        $app = [PSCustomObject]@{}
        $app | Add-Member -MemberType ScriptMethod -Name Quit -Value { }
        return $app
      }
      Mock -CommandName Open-WorkbookFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not open the file when WhatIf is specified' {
        Remove-WorkbookProperty -LiteralPath $path -WhatIf

        Should-NotInvoke -CommandName Open-WorkbookFile
      }
    }
    Context 'Edge cases' {
      It 'throws when the target is read-only' {
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Remove-WorkbookProperty -LiteralPath $path } | Should-Throw
        Should-NotInvoke -CommandName Open-WorkbookFile
      }
    }
  }
}
