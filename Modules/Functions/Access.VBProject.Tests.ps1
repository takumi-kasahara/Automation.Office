#Requires -Modules Pester
using assembly Microsoft.Office.Interop.Access
using assembly System.Web
using module .\..\Automation.Office.psd1
using namespace Microsoft.Office.Interop.Access
using namespace Microsoft.Office.Interop.Access.Dao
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
        $Extension = '.accdb'
      )
      return $TestDrive | Join-Path -ChildPath "Database.$([guid]::NewGuid().ToString('N'))$Extension"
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
        $Password = $null
      )
      $tempDir = $TestDrive | Join-Path -ChildPath ([guid]::NewGuid().ToString('N'))
      $destination = $tempDir | Join-Path -ChildPath 'VBProject.json'
      New-Item -Path $tempDir -ItemType Directory | Out-Null
      Export-DatabaseVBProject -Path $LiteralPath -Destination $destination -Password $Password | Out-Null
      return Get-ComparableVBProjectFromJson -LiteralPath $destination
    }
    $fixture = $PSScriptRoot | Join-Path -ChildPath '..\..\Tests\Bin\Database.accdb'
    $source = $PSScriptRoot | Join-Path -ChildPath '..\..\Tests\Modules\Database\VBProject.json'
    New-DatabaseFile -Path $fixture -RemovePersonalInformation -Force -InitializeDb {
      param (
        [Microsoft.Office.Interop.Access.Dao.Database]
        $Database
      )
      $Database.Execute('CREATE TABLE Employees (Id INTEGER, Name TEXT(255), Department TEXT(255))')
      $Database.Execute("INSERT INTO Employees (Id, Name, Department) VALUES (1, 'Alice', 'Sales')")
      $Database.Execute("INSERT INTO Employees (Id, Name, Department) VALUES (2, 'Bob', 'Engineering')")
      $Database.CreateQueryDef('vwSalesEmployees', "SELECT Id, Name FROM Employees WHERE Department = 'Sales'")
    } -InitializeProject {
      param (
        [Microsoft.Office.Interop.Access.CurrentProject]
        $Project
      )
      # https://learn.microsoft.com/en-us/office/vba/api/access.application.createform
      $form = $Project.Application.CreateForm()
      $Project.Application.DoCmd.Save([Microsoft.Office.Interop.Access.AcObjectType]::acForm, $form.Name)
      # https://learn.microsoft.com/en-us/office/vba/api/access.application.createreport
      $report = $Project.Application.CreateReport()
      $Project.Application.DoCmd.Save([Microsoft.Office.Interop.Access.AcObjectType]::acReport, $report.Name)
    }
    try {
      Import-DatabaseVBProject -Path $fixture -Source $source
    } catch {
      Remove-Item -LiteralPath $fixture -Force
      throw $_
    }
  }
  Describe 'Export-DatabaseVBProject' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
      $destination = Get-Destination
      $componentRoot = [Path]::ChangeExtension($destination, $null).TrimEnd('.')
    }
    Context 'ParameterSetName' {
      It 'exports VBProject by Path as JSON' {
        $item = Export-DatabaseVBProject -Path $fixture -Destination $destination
        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json

        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
        $item.FullName | Should-Be -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($destination)
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
      }
      It 'exports VBProject by Path with ValueFromPipeline' {
        $item = $fixture | Export-DatabaseVBProject -Destination $destination
        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json

        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
        $item.FullName | Should-Be -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($destination)
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
      }
      It 'exports VBProject by Path with ValueFromPipelineByPropertyName' {
        $item = [PSCustomObject]@{ Path = $fixture } | Export-DatabaseVBProject -Destination $destination
        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json

        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
        $item.FullName | Should-Be -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($destination)
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
      }
      It 'exports VBProject components to the specified ComponentRoot' {
        $customRoot = $TestDrive | Join-Path -ChildPath "VBComponents.$([guid]::NewGuid().ToString('N'))"
        $item = Export-DatabaseVBProject -Path $fixture -Destination $destination -ComponentRoot $customRoot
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
        Export-DatabaseVBProject -Path $fixture -Destination $destination -Force -WhatIf

        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeFalse
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeFalse
      }
      It 'overwrites an existing read-only destination when Force is specified' {
        (New-Item -Path $destination -ItemType File).IsReadOnly = $true

        { Export-DatabaseVBProject -Path $fixture -Destination $destination } | Should-Throw
        { Export-DatabaseVBProject -Path $fixture -Destination $destination -Force -Confirm } | Should -Not -Throw
        (Get-Item -LiteralPath $destination -Force).IsReadOnly | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
      It 'overwrites an existing read-only component when Force is specified' {
        New-Item -Path $componentRoot -ItemType Directory | Out-Null
        $bas = New-Item -Path ($componentRoot | Join-Path -ChildPath 'Module1.bas') -ItemType File
        $bas.IsReadOnly = $true

        { Export-DatabaseVBProject -Path $fixture -Destination $destination } | Should-Throw
        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeFalse
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
        { Export-DatabaseVBProject -Path $fixture -Destination $destination -Force -Confirm } | Should -Not -Throw
        $bas.IsReadOnly | Should-BeTrue
        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
      It 'throws and keeps the existing destination content unchanged when NoClobber is specified' {
        New-Item -Path $destination -ItemType File | Out-Null

        { Export-DatabaseVBProject -Path $fixture -Destination $destination -NoClobber } | Should-Throw
        { Export-DatabaseVBProject -Path $fixture -Destination $destination -Force -NoClobber } | Should-Throw
        (Get-Item -LiteralPath $destination).Length | Should-Be -Expected 0
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeFalse
      }
      It 'throws and keeps the existing component content unchanged when NoClobber is specified' {
        New-Item -Path $componentRoot -ItemType Directory | Out-Null
        New-Item -Path ($componentRoot | Join-Path -ChildPath 'Module1.bas') -ItemType File | Out-Null

        { Export-DatabaseVBProject -Path $fixture -Destination $destination -NoClobber } | Should-Throw
        { Export-DatabaseVBProject -Path $fixture -Destination $destination -Force -NoClobber } | Should-Throw
        Test-Path -LiteralPath ($componentRoot | Join-Path -ChildPath 'Module1.bas') -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
    }
    Context 'Other parameters' {
      It 'exports VBProject from a file protected with Password' {
        New-DatabaseFile -Path $path -Password $password

        { Export-DatabaseVBProject -Path $path -Destination $destination -Password (Get-Password) } | Should-Throw
        { Export-DatabaseVBProject -Path $path -Destination $destination -Password $password } | Should -Not -Throw
        Test-Path -LiteralPath $destination -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeTrue
      }
      It 'exports VBProject with filtered AcObjectType when IncludeAcObjectType is specified' {
        $include = [Microsoft.Office.Interop.Access.AcObjectType[]]@([Microsoft.Office.Interop.Access.AcObjectType]::acForm)
        Export-DatabaseVBProject -Path $fixture -Destination $destination -IncludeAcObjectType $include

        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
        @($exported.VBComponents | Where-Object -Property Type -In $include) | Should-BeCollection -Count 1
      }
      It 'exports VBProject with filtered AcObjectType when ExcludeAcObjectType is specified' {
        $exclude = [Microsoft.Office.Interop.Access.AcObjectType[]]@([Microsoft.Office.Interop.Access.AcObjectType]::acForm)
        Export-DatabaseVBProject -Path $fixture -Destination $destination -ExcludeAcObjectType $exclude

        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json
        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
        @($exported.VBComponents | Where-Object -Property Type -In $exclude) | Should-BeCollection -Count 0
      }
      It 'exports VBProject with filtered AcObjectType when both IncludeAcObjectType and ExcludeAcObjectType are specified' {
        $include = [Microsoft.Office.Interop.Access.AcObjectType[]]@([Microsoft.Office.Interop.Access.AcObjectType]::acForm, [Microsoft.Office.Interop.Access.AcObjectType]::acReport)
        $exclude = [Microsoft.Office.Interop.Access.AcObjectType[]]@([Microsoft.Office.Interop.Access.AcObjectType]::acForm)
        Export-DatabaseVBProject -Path $fixture -Destination $destination -IncludeAcObjectType $include -ExcludeAcObjectType $exclude
        $exported = Get-Content -LiteralPath $destination -Encoding UTF8 | ConvertFrom-Json

        @($exported.VBComponents).Count | Should-BeGreaterThan -Expected 0
        @($exported.References).Count | Should-BeGreaterThan -Expected 0
        @($exported.VBComponents | Where-Object -Property Type -In $include) | Should-BeCollection -Count 1
        @($exported.VBComponents | Where-Object -Property Type -In $exclude) | Should-BeCollection -Count 0
      }
    }
    Context 'Edge cases' {
      It 'throws when destination is an existing directory' {
        New-Item -Path $destination -ItemType Directory | Out-Null

        { Export-DatabaseVBProject -Path $fixture -Destination $destination -Force } | Should-Throw
        Test-Path -LiteralPath $destination -PathType Container | Should-BeTrue
      }
      It 'throws when destination path already exists as a directory' {
        New-Item -Path $destination -ItemType Directory | Out-Null

        { Export-DatabaseVBProject -Path $fixture -Destination $destination -NoClobber } | Should-Throw
        { Export-DatabaseVBProject -Path $fixture -Destination $destination -Force -NoClobber } | Should-Throw
        Test-Path -LiteralPath $destination -PathType Container | Should-BeTrue
        Test-Path -LiteralPath $componentRoot -PathType Container | Should-BeFalse
      }
      It 'throws when the component directory path already exists as a file' {
        New-Item -Path $componentRoot -ItemType File | Out-Null

        { Export-DatabaseVBProject -Path $fixture -Destination $destination -Force } | Should-Throw
        Test-Path -LiteralPath $componentRoot -PathType Leaf | Should-BeTrue
        Test-Path -LiteralPath $destination | Should-BeFalse
      }
    }
  }
  Describe 'Export-DatabaseVBProject' -Tag 'Mock' {
    BeforeAll {
      Mock -CommandName Test-Path -MockWith { $PathType -ne 'Container' }
    }
    BeforeEach {
      $destination = Get-Destination
    }
    Context 'SupportsShouldProcess' {
      It 'does not call the program when WhatIf is specified' {
        Mock -CommandName New-DatabaseObject -MockWith { throw }

        Export-DatabaseVBProject -Path $fixture -Destination $destination -WhatIf

        Should-NotInvoke -CommandName New-DatabaseObject
      }
    }
  }
  Describe 'Import-DatabaseVBProject' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'imports VBProject by Path from JSON' {
        New-DatabaseFile -Path $path -RemovePersonalInformation

        Import-DatabaseVBProject -Path $path -Source $source

        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
      It 'imports VBProject by Path with ValueFromPipeline' {
        New-DatabaseFile -Path $path -RemovePersonalInformation

        $path | Import-DatabaseVBProject -Source $source

        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
      It 'imports VBProject by Path with ValueFromPipelineByPropertyName' {
        New-DatabaseFile -Path $path -RemovePersonalInformation

        [PSCustomObject]@{ Path = $path } | Import-DatabaseVBProject -Source $source

        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
    }
    Context 'SupportsShouldProcess' {
      It 'does not import VBProject when WhatIf is specified' {
        New-DatabaseFile -Path $path -RemovePersonalInformation
        $ante = Get-ComparableVBProjectFromFile -LiteralPath $path
        Import-DatabaseVBProject -Path $path -Source $source -WhatIf
        $post = Get-ComparableVBProjectFromFile -LiteralPath $path

        ($post | ConvertTo-Json) | Should-Be -Expected ($ante | ConvertTo-Json)
      }
    }
    Context 'Other parameters' {
      It 'imports VBProject into a file protected with Password' {
        New-DatabaseFile -Path $path -Password $password

        { Import-DatabaseVBProject -Path $path -Source $source -Password (Get-Password) } | Should-Throw
        { Import-DatabaseVBProject -Path $path -Source $source -Password $password } | Should -Not -Throw
        $expected = Get-ComparableVBProjectFromJson -LiteralPath $source
        $actual = Get-ComparableVBProjectFromFile -LiteralPath $path -Password $password
        ($actual | ConvertTo-Json) | Should-Be -Expected ($expected | ConvertTo-Json)
      }
    }
    Context 'Edge cases' {
      It 'throws an error when the database is read-only' {
        New-DatabaseFile -Path $path -RemovePersonalInformation
        (Get-Item -LiteralPath $path -Force).IsReadOnly = $true

        { Import-DatabaseVBProject -Path $path -Source $source } | Should-Throw
      }
    }
  }
  Describe 'Import-DatabaseVBProject' -Tag 'Mock' {
    BeforeAll {
      Mock -CommandName Test-Path -MockWith { $true }
    }
    BeforeEach {
      $path = Get-TempFile
    }
    Context 'SupportsShouldProcess' {
      It 'does not call the program when WhatIf is specified' {
        Mock -CommandName New-DatabaseObject -MockWith { throw }

        Import-DatabaseVBProject -Path $path -Source $source -WhatIf

        Should-NotInvoke -CommandName New-DatabaseObject
      }
    }
    Context 'Edge cases' {
    }
  }
}
