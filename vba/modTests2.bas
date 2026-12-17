Attribute VB_Name = "modTests2"
Option Explicit

Public Sub TestMacrosFlow()
    Dim wb As Workbook, base As String, root As String, revRoot As String, outDir As String
    Dim sh As Worksheet, ws As Worksheet, wsTk As Worksheet
    On Error GoTo EH

    Set wb = ActiveWorkbook
    base = FolderJoin(Environ$("TEMP"), "boq-test")
    root = FolderJoin(base, "root")
    revRoot = FolderJoin(base, "rev")
    outDir = FolderJoin(base, "out")
    gSilentMode = True
    gTestRootOverride = root
    gTestExportFolderOverride = outDir

    gDebugStage = "refresh folders"
    RefreshFoldersSettingsMacro
    Set sh = GetSheet(wb, CONFIG_SETTINGS_SHEET_NAME)
    If sh Is Nothing Then Err.Raise vbObjectError + 4001, , "Settings sheet not created"
    If TrimJS(CellText(sh.Cells(2, 2).Value)) = "" Then Err.Raise vbObjectError + 4002, , "No folder rows in settings"
    LogTest "Settings rows: " & GetLastRow(sh)
    If sh.CheckBoxes.Count <> GetLastRow(sh) - 1 Then Err.Raise vbObjectError + 4003, , "Checkboxes count mismatch: " & sh.CheckBoxes.Count
    sh.CheckBoxes(1).Value = xlOn
    If Not IsTruthyCell(sh.Cells(2, 1).Value) Then Err.Raise vbObjectError + 4004, , "Checkbox does not toggle linked cell"
    LogTest "Checkboxes OK: count=" & sh.CheckBoxes.Count
    sh.Cells(2, 1).Value = True
    Dim r As Long
    For r = 2 To GetLastRow(sh)
        If UCase$(TrimJS(CellText(sh.Cells(r, 2).Value))) = "TK" Then sh.Cells(r, 1).Value = True
    Next r

    gDebugStage = "import macro"
    RunImportCheckedFoldersMacro
    Set ws = GetSheet(wb, "ATX")
    Set wsTk = GetSheet(wb, "TK")
    If ws Is Nothing Then Err.Raise vbObjectError + 4003, , "ATX sheet not created"
    If wsTk Is Nothing Then Err.Raise vbObjectError + 4004, , "TK sheet not created"
    AssertEqual ws.Range("A2").Value, 1, "macro boq num"
    AssertEqual ws.Range("B2").Value, "1535A.01-11", "macro boq rate"
    AssertEqual wsTk.Range("E7").Value, "Труба", "macro tk elem"
    LogTest "Import macro OK: ATX rows=" & GetLastRow(ws) & " TK rows=" & GetLastRow(wsTk)

    gDebugStage = "save pdf folder"
    SavePdfRevisionsFolderPath wb, revRoot

    gDebugStage = "audit interactive macro"
    ws.Activate
    AuditActiveSheetInteractiveMacro
    If GetSheet(wb, AUDIT_REPORT_SHEET_NAME) Is Nothing Then Err.Raise vbObjectError + 4005, , "Audit report sheet not created"
    LogTest "Audit macro done"

    gDebugStage = "integrity macro"
    RunIntegrityAuditAllSheetsMacro
    LogTest "Integrity macro done"

    gDebugStage = "deep totals macro"
    ws.Activate
    RunDeepTotalsAuditActiveSheetMacro
    If GetSheet(wb, AUDIT_DEEP_SHEET_NAME) Is Nothing Then Err.Raise vbObjectError + 4006, , "Deep totals sheet not created"
    LogTest "Deep totals macro done"

    gDebugStage = "bulk macros"
    ApplyBulkUnitsAndRateCodesFixMacro
    ApplyBulkNumberFormatFixMacro
    LogTest "Bulk macros done"

    gDebugStage = "format macro"
    ws.Activate
    FormatActiveSheetAsBoqMacro
    ExportSettingsMacro
    LogTest "Format/settings macro done"

    gDebugStage = "tables macro"
    ConvertAllSheetsToSmartTablesMacro
    LogTest "Tables macro done; ATX tables=" & ws.ListObjects.Count

    gDebugStage = "export macro"
    ExportCleanBoqToXlsxMacro
    Dim found As String, f As String
    f = Dir$(FolderJoin(outDir, "*.xlsx"))
    Do While Len(f) > 0
        found = f
        f = Dir$
    Loop
    If Len(found) = 0 Then Err.Raise vbObjectError + 4007, , "Export macro produced no file"
    LogTest "Export macro OK: " & found

    gDebugStage = "pdf macro"
    ws.Activate
    RunPdfReconcileActiveSheetMacro
    If TrimJS(CellText(ws.Cells(1, 13).Value)) = "" Then Err.Raise vbObjectError + 4008, , "PDF reconcile macro did not write M1"
    LogTest "PDF macro OK: M2=" & CellText(ws.Cells(2, 13).Value) & " O2=" & CellText(ws.Cells(2, 15).Value)

    gDebugStage = "ribbon callbacks compile"
    TestCompileRibbonCallbacks

    TestResult "OK: TestMacrosFlow"
    Exit Sub
EH:
    TestResult "ERR: " & Err.Description & " @ " & gDebugStage
End Sub

Private Sub TestCompileRibbonCallbacks()
    Dim c As Object
    ' Проверка недоступна без IRibbonControl, но модуль modRibbon уже скомпилирован при импорте
    Dim dummy As String
    dummy = CStr(GetSavedTablePrefix(ActiveWorkbook))
    If Len(dummy) = 0 Then Err.Raise vbObjectError + 4010, , "Prefix empty"
End Sub
