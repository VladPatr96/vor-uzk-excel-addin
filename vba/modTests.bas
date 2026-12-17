Attribute VB_Name = "modTests"
Option Explicit

Public Sub TestFunctionalFlow()
    Dim wb As Workbook, ws As Worksheet, sh As Worksheet, ws2 As Worksheet
    Dim base As String, root As String, revRoot As String, outDir As String
    Dim parsed As Collection, res As Object, stats As Object, audit As Object
    Dim exported As String
    On Error GoTo EH

    LogTest "T: start"
    Set wb = ActiveWorkbook
    base = FolderJoin(Environ$("TEMP"), "boq-test")
    root = FolderJoin(base, "root")
    revRoot = FolderJoin(base, "rev")
    outDir = FolderJoin(base, "out")

    gDebugStage = "setup settings"
    Set sh = GetOrCreateSheet(wb, CONFIG_SETTINGS_SHEET_NAME, 1)
    sh.Cells.Clear
    sh.Range(sh.Cells(1, 1), sh.Cells(1, 7)).Value = Array("Загрузить", "Папка (Лист)", "Путь к папке", "Файлов .xlsx", "Статус", "Строк", "Обновлено")
    sh.Cells(2, 1).Value = True: sh.Cells(2, 2).Value = "ATX": sh.Cells(2, 3).Value = FolderJoin(root, "ATX")
    sh.Cells(3, 1).Value = True: sh.Cells(3, 2).Value = "TK": sh.Cells(3, 3).Value = FolderJoin(root, "TK")
    sh.Cells(1, 9).Value = "PDF": sh.Cells(1, 10).Value = revRoot
    sh.Cells(1, 12).Value = "Root": sh.Cells(1, 13).Value = root

    LogTest "T: settings done"
    gDebugStage = "import BOQ"
    InitFolderSheet wb, "ATX", 2
    LogTest "T: init ATX done"
    Set ws = GetSheet(wb, "ATX")
    Set parsed = ParseSingleExcelFile(FolderJoin(root, "ATX\MNPZ-DCU-RD-4137.14-000-IN-ATX-BOQ-001_r02.xlsx"), "MNPZ-DCU-RD-4137.14-000-IN-ATX-BOQ-001_r02.xlsx", False, "ATX")
    LogTest "T: parsed BOQ count=" & parsed.Count
    If parsed.Count <> 2 Then Err.Raise vbObjectError + 3001, , "BOQ import expected 2 rows, got " & parsed.Count
    AppendParsedRowsToSheet ws, parsed, False
    LogTest "T: appended BOQ"
    FormatBoqSheet ws
    LogTest "T: formatted BOQ"
    LogTest "K2 fmt=" & ws.Cells(2, 11).NumberFormat & " text=" & ws.Cells(2, 11).Text & " type=" & TypeName(ws.Cells(2, 11).Value)
    LogTest "K3 fmt=" & ws.Cells(3, 11).NumberFormat & " text=" & ws.Cells(3, 11).Text & " type=" & TypeName(ws.Cells(3, 11).Value)
    AssertEqual ws.Range("A2").Value, 1, "boq num1"
    AssertEqual ws.Range("B2").Value, "1535A.01-11", "boq rate2"
    AssertEqual ws.Range("F2").Text, "005", "boq section text"
    AssertEqual ws.Range("J2").Value, "м²", "boq unit"
    AssertEqual ws.Range("K2").Value, 12.5, "boq qty"
    AssertEqual ws.Range("K3").Value, 10, "boq qty2"

    gDebugStage = "import TK"
    InitFolderSheet wb, "TK", 3
    Set ws2 = GetSheet(wb, "TK")
    Set parsed = ParseSingleExcelFile(FolderJoin(root, "TK\MNPZ-DCU-RD-4137.14-001-TK-TK-BOQ-001_r03.xlsx"), "MNPZ-DCU-RD-4137.14-001-TK-TK-BOQ-001_r03.xlsx", True, "TK")
    LogTest "T: parsed TK count=" & parsed.Count
    If parsed.Count <> 3 Then Err.Raise vbObjectError + 3002, , "TK import expected 3 rows, got " & parsed.Count
    AppendParsedRowsToSheet ws2, parsed, True
    LogTest "T: appended TK"
    FormatTkSheet ws2
    LogTest "T: formatted TK"
    AssertEqual ws2.Range("A7").Value, "4137.14-001-P-101", "tk line"
    AssertEqual ws2.Range("E7").Value, "Труба", "tk elem1"
    AssertEqual ws2.Range("F7").Value, 125.5, "tk weight"
    AssertEqual ws2.Range("E8").Value, "Опоры", "tk elem2"
    AssertEqual ws2.Range("E9").Value, "Арматура", "tk elem3"
    AssertEqual ws2.Range("F1").HasFormula, True, "tk F1 formula"

    LogTest "T: before audit"
    gDebugStage = "sidebar audit"
    Set res = AuditSheetForSidebar(wb, "ATX")
    LogTest "T: after audit"
    Set gLastAuditResult = res
    Set gFixRecs = res("recs")
    gLastAuditSheetName = "ATX"
    gLastAuditSummary = "test"
    LogTest "ATX audit crit=" & res("critCount") & " warn=" & res("warnCount") & " recs=" & res("recs").Count & " issues=" & res("issues").Count
    Dim i As Long, rec As Object
    For Each rec In res("recs")
        LogTest "  rec " & rec("id") & " count=" & rec("count")
    Next rec
    For Each rec In res("issues")
        If i < 10 Then LogTest "  issue r" & rec.RowNum & " " & rec.Level & " " & rec.Message
        i = i + 1
    Next rec

    LogTest "T: before fixes"
    gDebugStage = "apply fixes"
    Dim ids As New Collection
    ids.Add "fix_numbering"
    ids.Add "fix_formatting"
    ids.Add "fix_desc_clean"
    Set res = ApplyAuditRecommendations(ws, ids)
    LogTest "Fix apply changedRows=" & res("changedRows") & " crit=" & res("audit")("critCount") & " warn=" & res("audit")("warnCount")

    gDebugStage = "bulk fixes"
    Call BulkFixLowLevel(wb)

    LogTest "T: before deep audit"
    gDebugStage = "deep audit"
    Set stats = CompareSheetWithFolder(ws, "ATX", FolderJoin(root, "ATX"))
    LogTest "Deep audit files=" & stats("filesCount") & " mismatches=" & stats("mismatches")
    If stats("filesCount") <> 1 Then Err.Raise vbObjectError + 3003, , "Deep audit expected 1 file"
    WriteDeepTotalsSheet wb, stats("reportRows")

    LogTest "T: before pdf"
    gDebugStage = "pdf reconcile"
    Set stats = ReconcileSheetWithPdf(ws, revRoot)
    LogTest "PDF stats checked=" & stats("checkedRows") & " ok=" & stats("okCount") & " mismatch=" & stats("mismatchCount") & " missing=" & stats("missingInPdfCount") & " nofile=" & stats("noFileCount") & " onlypdf=" & stats("onlyInPdfCount")
    If stats("checkedRows") <> 2 Then Err.Raise vbObjectError + 3004, , "PDF reconcile checked rows expected 2"
    If stats("okCount") < 1 Then Err.Raise vbObjectError + 3005, , "PDF reconcile expected at least 1 OK row"

    LogTest "T: before export"
    gDebugStage = "export"
    exported = CreateCleanBoqExportFile(wb, outDir)
    If Len(Dir$(exported)) = 0 Then Err.Raise vbObjectError + 3006, , "Export file was not created"
    LogTest "Exported=" & exported

    LogTest "T: before forms"
    gDebugStage = "forms load"
    Load frmPanel
    LogTest "T: loaded frmPanel"
    Unload frmPanel
    Load frmFixes
    LogTest "T: loaded frmFixes"
    Unload frmFixes

    TestResult "OK: TestFunctionalFlow"
    Exit Sub
EH:
    TestResult "ERR: " & Err.Description & " @ " & gDebugStage
End Sub

Private Sub BulkFixLowLevel(ByVal wb As Workbook)
    Dim ws As Worksheet, sh As Worksheet, lastRow As Long, vals As Variant
    Set sh = GetSheet(wb, CONFIG_SETTINGS_SHEET_NAME)
    Set ws = GetOrCreateSheet(wb, "BULKTEST", 0)
    ws.Cells.Clear
    ws.Range(ws.Cells(1, 1), ws.Cells(1, 11)).Value = BoqHeaders()
    ws.Range("A2:K2").Value = Array(1, "1535А,01-11", "Описание", "MNPZ-DCU-RD-4137.14-000-IN-ATX-BOQ-001", "4137.14", "000", "IN", "ATX", "02", "м2", "12,5")
    ws.Range("A3:K3").Value = Array(2, "1535.01-11", "Описание 2", "MNPZ-DCU-RD-4137.14-000-IN-ATX-BOQ-001", "4137.14", "1", "IN", "ATX", "2", "шт", "5")
    ' проверим нормализацию через внутренние функции напрямую
    If NormalizeRateCode("1535А,01-11") <> "1535A.01-11" Then Err.Raise vbObjectError + 3010, , "NormalizeRateCode failed"
    If NormalizeUnit("м2") <> "м²" Then Err.Raise vbObjectError + 3011, , "NormalizeUnit failed"
    If FormatRevision("2") <> "02" Then Err.Raise vbObjectError + 3012, , "FormatRevision failed"
    ws.Delete
End Sub
