@{
  RootModule        = 'Automation.Office.psm1'
  ModuleVersion     = '1.0.0'
  Author            = 'Kasahara Takumi'
  Description       = 'A PowerShell module for automating Microsoft Office applications (Access / Excel / PowerPoint / Word / OneNote).'
  FunctionsToExport = @(
    #region Access
    'Get-AccessVersionInfo'
    'New-DatabaseFile'
    'Open-DatabaseFile'
    'Get-DatabaseObjectProperty'
    'Set-DatabaseObjectProperty'
    'Get-DatabaseTable'
    'Get-DatabaseTableColumn'
    'Get-DatabaseView'
    'Get-DatabaseViewColumn'
    'Invoke-DatabaseQuery'
    'Export-Database'
    'Import-Database'
    'Export-DatabaseVBProject'
    'Import-DatabaseVBProject'
    #endregion
    #region Excel
    'Get-ExcelVersionInfo'
    'New-WorkbookFile'
    'Open-WorkbookFile'
    'Get-WorkbookObjectProperty'
    'Set-WorkbookObjectProperty'
    'Get-WorkbookTable'
    'Get-WorkbookTableColumn'
    'Invoke-WorkbookQuery'
    'Get-WorkbookProperty'
    'Get-WorkbookPropertyValue'
    'Set-WorkbookProperty'
    'Remove-WorkbookProperty'
    'Export-WorkbookVBProject'
    'Import-WorkbookVBProject'
    #endregion
    #region Word
    'Get-WordVersionInfo'
    'New-DocumentFile'
    'Open-DocumentFile'
    'Get-DocumentObjectProperty'
    'Set-DocumentObjectProperty'
    'Get-DocumentProperty'
    'Get-DocumentPropertyValue'
    'Set-DocumentProperty'
    'Remove-DocumentProperty'
    'Export-DocumentVBProject'
    'Import-DocumentVBProject'
    #endregion
    #region PowerPoint
    'Get-PowerPointVersionInfo'
    'New-PresentationFile'
    'Open-PresentationFile'
    'Get-PresentationObjectProperty'
    'Set-PresentationObjectProperty'
    'Get-PresentationProperty'
    'Get-PresentationPropertyValue'
    'Set-PresentationProperty'
    'Remove-PresentationProperty'
    'Export-PresentationVBProject'
    'Import-PresentationVBProject'
    'Get-PresentationSpeakerNote'
    'Export-PresentationSpeakerNote'
    #endregion
    #region OneNote
    'Get-OneNoteHierarchy'
    'New-OneNoteNotebook'
    'New-OneNoteSection'
    'New-OneNotePage'
    'Export-OneNoteHierarchy'
    'Export-OneNotePageContent'
    'Export-OneNotePageAsDocument'
    'Export-OneNoteBinaryObject'
    'Import-OneNoteHierarchy'
    'Import-OneNotePageContent'
    #endregion
  )
  CmdletsToExport   = @()
  VariablesToExport = @()
  AliasesToExport   = @()
}
