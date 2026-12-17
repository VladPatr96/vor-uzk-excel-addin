Attribute VB_Name = "modRibbon"
Option Explicit

Public Sub Ribbon_OpenPanel(control As IRibbonControl)
    OpenPanelMacro
End Sub

Public Sub Ribbon_RefreshFolders(control As IRibbonControl)
    RefreshFoldersSettingsMacro
End Sub

Public Sub Ribbon_Import(control As IRibbonControl)
    RunImportCheckedFoldersMacro
End Sub

Public Sub Ribbon_AuditActive(control As IRibbonControl)
    AuditActiveSheetInteractiveMacro
End Sub

Public Sub Ribbon_IntegrityAudit(control As IRibbonControl)
    RunIntegrityAuditAllSheetsMacro
End Sub

Public Sub Ribbon_DeepAudit(control As IRibbonControl)
    RunDeepTotalsAuditActiveSheetMacro
End Sub

Public Sub Ribbon_BulkUnits(control As IRibbonControl)
    ApplyBulkUnitsAndRateCodesFixMacro
End Sub

Public Sub Ribbon_BulkNumFmt(control As IRibbonControl)
    ApplyBulkNumberFormatFixMacro
End Sub

Public Sub Ribbon_PdfReconcile(control As IRibbonControl)
    RunPdfReconcileActiveSheetMacro
End Sub

Public Sub Ribbon_PdfFolder(control As IRibbonControl)
    ConfigurePdfRevisionsFolderMacro
End Sub

Public Sub Ribbon_FormatSheet(control As IRibbonControl)
    FormatActiveSheetAsBoqMacro
End Sub

Public Sub Ribbon_ExportSettings(control As IRibbonControl)
    ExportSettingsMacro
End Sub

Public Sub Ribbon_ConvertTables(control As IRibbonControl)
    ConvertAllSheetsToSmartTablesMacro
End Sub

Public Sub Ribbon_ExportXlsx(control As IRibbonControl)
    ExportCleanBoqToXlsxMacro
End Sub
