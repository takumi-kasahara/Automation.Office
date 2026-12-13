#Requires -Modules Pester
using assembly Microsoft.Office.Interop.PowerPoint
using assembly System.Web
using module .\..\Automation.Office.psd1
using namespace Microsoft.Office.Core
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
    function New-PresentationFileWithSpeakerNote {
      [CmdletBinding()]
      [OutputType([void])]
      [SuppressMessage('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Function creates a new COM object for PowerPoint application and does not change persistent state')]
      [SuppressMessage('PSReviewUnusedParameter', 'SlideCount', Justification = 'Parameter is used inside the initializer callback')]
      param (
        [Parameter(Mandatory)]
        [string]
        $Path,
        [SecureString]
        $PasswordToOpen,
        [SecureString]
        $PasswordToModify,
        [Parameter(Mandatory)]
        [ValidateRange(1, [int]::MaxValue)]
        [int]
        $SlideCount
      )
      New-PresentationFile -Path $Path -PasswordToOpen $PasswordToOpen -PasswordToModify $PasswordToModify -Initialize {
        param (
          [Microsoft.Office.Interop.PowerPoint.Presentation]
          $Presentation
        )
        foreach ($index in 1..$SlideCount) {
          $slide = $Presentation.Slides.Add($index, [Microsoft.Office.Interop.PowerPoint.PpSlideLayout]::ppLayoutText)
          $slide.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "page $index note"
        }
      } | Out-Null
    }
    function New-PresentationFileWithHiddenSpeakerNote {
      [CmdletBinding()]
      [OutputType([void])]
      [SuppressMessage('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Function creates a new COM object for PowerPoint application and does not change persistent state')]
      param (
        [Parameter(Mandatory)]
        [string]
        $Path,
        [SecureString]
        $PasswordToOpen,
        [SecureString]
        $PasswordToModify
      )
      New-PresentationFile @PSBoundParameters -Initialize {
        param (
          [Microsoft.Office.Interop.PowerPoint.Presentation]
          $Presentation
        )
        $slide1 = $Presentation.Slides.Add(1, [Microsoft.Office.Interop.PowerPoint.PpSlideLayout]::ppLayoutText)
        $slide2 = $Presentation.Slides.Add(2, [Microsoft.Office.Interop.PowerPoint.PpSlideLayout]::ppLayoutText)

        $slide1.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = 'visible note'
        $slide2.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = 'hidden note'
        $slide2.SlideShowTransition.Hidden = [Microsoft.Office.Core.MsoTriState]::msoTrue
      } | Out-Null
    }
  }
  Describe 'Get-PresentationSpeakerNote' {
    BeforeEach {
      $password = Get-Password
      $path = Get-TempFile
    }
    Context 'ParameterSetName' {
      It 'returns speaker notes by Path' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 2

        $result = Get-PresentationSpeakerNote -Path $path

        $result | Should-NotBeNull
        $result.Path | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
        $result.Items -is [SpeakerNote[]] | Should-BeTrue
        $result.Items[0].Page | Should-Be -Expected 1
        $result.Items[0].Text | Should-BeString -Expected 'page 1 note'
      }
      It 'returns speaker notes by LiteralPath' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 2

        $result = Get-PresentationSpeakerNote -LiteralPath $path

        $result | Should-NotBeNull
        $result.Items[1].Page | Should-Be -Expected 2
        $result.Items[1].Text | Should-BeString -Expected 'page 2 note'
      }
      It 'returns speaker notes by ValueFromPipelineByPropertyName' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 2

        $result = [PSCustomObject]@{ PSPath = $path } | Get-PresentationSpeakerNote

        $result | Should-NotBeNull
        $result.Items[0].Page | Should-Be -Expected 1
        $result.Items[0].Text | Should-BeString -Expected 'page 1 note'
      }
    }
    Context 'Other parameters' {
      It 'does not return notes from hidden slides by default' {
        New-PresentationFileWithHiddenSpeakerNote -Path $path

        $result = Get-PresentationSpeakerNote -Path $path

        $result | Should-NotBeNull
        $result.Items | Should-BeCollection -Count 1
        $result.Items[0].Page | Should-Be -Expected 1
        $result.Items[0].Text | Should-BeString -Expected 'visible note'
      }
      It 'returns notes from hidden slides when Force is specified' {
        New-PresentationFileWithHiddenSpeakerNote -Path $path

        $result = Get-PresentationSpeakerNote -Path $path -Force

        $result | Should-NotBeNull
        $result.Items | Should-BeCollection -Count 2
        $result.Items[1].Page | Should-Be -Expected 2
        $result.Items[1].Text | Should-BeString -Expected 'hidden note'
      }
      It 'throws when PasswordToOpen is incorrect' {
        New-PresentationFile -Path $path -PasswordToOpen $password | Out-Null

        { Get-PresentationSpeakerNote -Path $path -PasswordToOpen (Get-Password) } | Should-Throw
      }
      It 'returns notes only for requested discrete and range mix' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 8

        $result = Get-PresentationSpeakerNote -Path $path -Range '1-3, 5, 7-8'

        $result | Should-NotBeNull
        $result.Items.Page | Should-BeCollection -Expected @(1, 2, 3, 5, 7, 8)
        $result.Items.Text | Should-BeCollection -Expected @('page 1 note', 'page 2 note', 'page 3 note', 'page 5 note', 'page 7 note', 'page 8 note')
      }
      It 'supports spaces in range expression' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 6

        $result = Get-PresentationSpeakerNote -Path $path -Range '2, 4-5'

        $result | Should-NotBeNull
        $result.Items.Page | Should-BeCollection -Expected @(2, 4, 5)
      }
      It 'works with non sorted range token order' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 6

        $result = Get-PresentationSpeakerNote -Path $path -Range '4-6, 2'

        $result | Should-NotBeNull
        $result.Items.Page | Should-BeCollection -Expected @(4, 5, 6, 2)
      }
      It 'supports reverse order range' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 5

        $result = Get-PresentationSpeakerNote -Path $path -Range '3-1'

        $result | Should-NotBeNull
        $result.Items.Page | Should-BeCollection -Expected @(3, 2, 1)
      }
    }
  }
  Describe 'Get-PresentationSpeakerNote' -Tag 'CI', 'Mock' {
    BeforeEach {
      $path = Get-TempFile
      New-Item -Path $path -ItemType File -Force | Out-Null
    }
    Context 'Edge cases' {
      It 'throws for invalid characters in Range' {
        { Get-PresentationSpeakerNote -Path $path -Range 'a' } | Should-Throw
        { Get-PresentationSpeakerNote -Path $path -Range '1-' } | Should-Throw
        { Get-PresentationSpeakerNote -Path $path -Range '1:2' } | Should-Throw
      }
    }
  }
  Describe 'Export-PresentationAsFixedFormat' {
    BeforeEach {
      $path = Get-TempFile
      $passwordToOpen = Get-Password
      $passwordToModify = Get-Password
      $pdf = $TestDrive | Join-Path -ChildPath "Exported.$([guid]::NewGuid().ToString('N')).pdf"
      $xps = $TestDrive | Join-Path -ChildPath "Exported.$([guid]::NewGuid().ToString('N')).xps"
    }
    Context 'ParameterSetName' {
      It 'exports a presentation to PDF by default' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 2

        $result = Export-PresentationAsFixedFormat -Path $path -Destination $pdf

        $result | Should-NotBeNull
        $result.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($pdf)
        Test-Path -LiteralPath $pdf | Should-BeTrue
      }
      It 'exports by ValueFromPipelineByPropertyName using FullName alias' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 2

        $result = [PSCustomObject]@{ FullName = $path } | Export-PresentationAsFixedFormat -Destination $pdf

        $result | Should-NotBeNull
        $result.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($pdf)
        Test-Path -LiteralPath $pdf | Should-BeTrue
      }
    }
    Context 'SupportShouldProcess' {
      It 'does not create file when WhatIf is specified' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 2

        Export-PresentationAsFixedFormat -Path $path -Destination $pdf -WhatIf

        Test-Path -LiteralPath $pdf | Should-BeFalse
      }
      It 'overwrites existing file when Force is specified' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 2

        Export-PresentationAsFixedFormat -Path $path -Destination $pdf

        $result = Export-PresentationAsFixedFormat -Path $path -Destination $pdf -Force
        $result | Should-NotBeNull
        Test-Path -LiteralPath $pdf | Should-BeTrue
      }
      It 'throws when file exists and NoClobber is specified' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 2

        Export-PresentationAsFixedFormat -Path $path -Destination $pdf

        { Export-PresentationAsFixedFormat -Path $path -Destination $pdf -NoClobber } | Should-Throw
      }
    }
    Context 'Other parameters' {
      It 'exports a presentation to PDF with PasswordToOpen' {
        New-PresentationFileWithSpeakerNote -Path $path -PasswordToOpen $passwordToOpen -SlideCount 2
        $result = Export-PresentationAsFixedFormat -Path $path -Destination $pdf -PasswordToOpen $passwordToOpen

        $result | Should-NotBeNull
        $result.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($pdf)
        Test-Path -LiteralPath $pdf | Should-BeTrue
      }
      It 'exports a presentation to PDF with PasswordToModify' {
        New-PresentationFileWithSpeakerNote -Path $path -PasswordToModify $passwordToModify -SlideCount 2
        $result = Export-PresentationAsFixedFormat -Path $path -Destination $pdf -PasswordToModify $passwordToModify

        $result | Should-NotBeNull
        $result.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($pdf)
        Test-Path -LiteralPath $pdf | Should-BeTrue
      }
      It 'throws when PasswordToOpen is incorrect' {
        New-PresentationFileWithSpeakerNote -Path $path -PasswordToOpen $passwordToOpen -SlideCount 2

        { Export-PresentationAsFixedFormat -Path $path -Destination $pdf -PasswordToOpen (Get-Password) } | Should-Throw
      }
      It 'exports a presentation with FixedFormatType' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 2
        $result = Export-PresentationAsFixedFormat -Path $path -Destination $xps -FixedFormatType ([Microsoft.Office.Interop.PowerPoint.PpFixedFormatType]::ppFixedFormatTypeXPS)

        $result | Should-NotBeNull
        $result.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($xps)
        Test-Path -LiteralPath $xps | Should-BeTrue
      }
      It 'exports a presentation with IncludeDocumentProperties' {
        New-PresentationFileWithSpeakerNote -Path $path -SlideCount 2
        $result = Export-PresentationAsFixedFormat -Path $path -Destination $pdf -IncludeDocumentProperties

        $result | Should-NotBeNull
        $result.FullName | Should-BeString -Expected $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($pdf)
        Test-Path -LiteralPath $pdf | Should-BeTrue
      }
    }
    Context 'Edge cases' {
      It 'throws when source file does not exist' {
        $invalidPath = $TestDrive | Join-Path -ChildPath 'NonExistent.pptx'
        { Export-PresentationAsFixedFormat -Path $invalidPath -Destination $pdf } | Should-Throw
      }
      It 'throws when destination is an invalid path' {
        $invalidDest = 'Z:\Invalid\Path\File.pdf'
        { Export-PresentationAsFixedFormat -Path $path -Destination $invalidDest } | Should-Throw
      }
    }
  }
}
