Attribute VB_Name = "modAudit"
Option Explicit

Public gLastAuditResult As Object
Public gCurrentAuditSheetName As String

Public Sub TestAuditCompile()
    On Error GoTo EH
    Dim c As Variant, r As Object
    c = GetRecCatalog()
    Set r = CreateIssue(1, True, "КРИТ", "Тест", "D", "R", "M", "S")
    TestResult "OK recs=" & (UBound(c) - LBound(c) + 1) & " issue=" & r.Message
    Exit Sub
EH:
    TestResult "ERR: " & Err.Description & " @ " & gDebugStage
End Sub

' ==================== ОБЩИЕ ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ====================

Public Function GetSettingsFolderMap(ByVal wb As Workbook) As Object
    Dim map As Object, ws As Worksheet, lastRow As Long, vals As Variant, i As Long
    Dim name As String, path As String
    Set map = CreateObject("Scripting.Dictionary")
    map.CompareMode = 1
    Set ws = GetSheet(wb, CONFIG_SETTINGS_SHEET_NAME)
    If ws Is Nothing Then
        Set GetSettingsFolderMap = map
        Exit Function
    End If
    lastRow = GetLastRow(ws)
    If lastRow < 2 Then
        Set GetSettingsFolderMap = map
        Exit Function
    End If
    vals = GetRangeValues2D(ws, 2, 1, lastRow, 4)
    For i = 1 To UBound(vals, 1)
        name = TrimJS(CellText(vals(i, 2)))
        path = TrimJS(CellText(vals(i, 3)))
        If Len(name) > 0 And Len(path) > 0 Then
            map(name) = path
            If UCase$(name) = "TK" Then map("TK (форма 1С для трубопроводов)") = path
        End If
    Next i
    Set GetSettingsFolderMap = map
End Function

Public Function CreateIssue(ByVal rowNum As Long, ByVal hasRow As Boolean, ByVal level As String, ByVal category As String, ByVal docCode As String, ByVal rateCode As String, ByVal message As String, ByVal sample As String) As CIssue
    Dim it As CIssue
    Set it = New CIssue
    it.RowNum = rowNum
    it.HasRow = hasRow
    it.Level = level
    it.Category = category
    it.DocCode = docCode
    it.RateCode = rateCode
    it.Message = message
    it.Sample = Left$(sample, 180)
    Set CreateIssue = it
End Function

Public Sub IssueAdd(ByVal issues As Collection, ByVal levelCounts As Object, ByVal rowNum As Long, ByVal hasRow As Boolean, ByVal level As String, ByVal category As String, ByVal docCode As String, ByVal rateCode As String, ByVal message As String, ByVal sample As String, Optional ByVal maxIssues As Long = 2000)
    Dim it As CIssue
    If level = "КРИТ" Then
        levelCounts("crit") = CLng(levelCounts("crit")) + 1
    Else
        levelCounts("warn") = CLng(levelCounts("warn")) + 1
    End If
    If issues.Count < maxIssues Then
        Set it = CreateIssue(rowNum, hasRow, level, category, docCode, rateCode, message, Left$(sample, 140))
        it.SheetName = gCurrentAuditSheetName
        issues.Add it
    End If
End Sub

Public Sub TrackMark(ByVal recCounts As Object, ByVal recExamples As Object, ByVal key As String, ByVal sample As String)
    Dim ex As Collection
    If Not recCounts.Exists(key) Then recCounts(key) = 0
    recCounts(key) = CLng(recCounts(key)) + 1
    If Len(sample) > 0 Then
        If recExamples.Exists(key) Then
            Set ex = recExamples(key)
        Else
            Set ex = New Collection
            Set recExamples(key) = ex
        End If
        If ex.Count < 3 Then ex.Add Left$(sample, 90)
    End If
End Sub

' ==================== АУДИТ ЦЕЛОСТНОСТИ ====================

Public Sub RunIntegrityAuditAllSheetsMacro()
    Dim wb As Workbook, dataSheets As Collection, summaryRows As Collection, issues As Collection
    Dim levelCounts As Object, folderMap As Object, ws As Worksheet
    Set wb = ActiveTargetWorkbook()
    Set folderMap = GetSettingsFolderMap(wb)
    Set dataSheets = GetDataSheetsCollection(wb)
    Set summaryRows = New Collection
    Set issues = New Collection
    Set levelCounts = CreateObject("Scripting.Dictionary")
    levelCounts("crit") = 0: levelCounts("warn") = 0

    If dataSheets.Count = 0 Then
        UiMsg "Нет выгруженных листов ВОР для проверки.", vbInformation, "ВОР / УЗК"
        Exit Sub
    End If

    On Error GoTo EH
    Application.ScreenUpdating = False
    SetStatus "Аудит целостности..."
    For Each ws In dataSheets
        summaryRows.Add AuditIntegritySingleSheet(wb, ws, folderMap, issues, levelCounts)
    Next ws
    WriteAuditReportSheet wb, summaryRows, issues
    Application.ScreenUpdating = True
    ClearStatus
    UiMsg "Проверка завершена!" & vbCrLf & _
        "Проверено листов: " & summaryRows.Count & vbCrLf & _
        "Всего замечаний: " & (CLng(levelCounts("crit")) + CLng(levelCounts("warn"))) & vbCrLf & _
        "Подробности на листе «" & AUDIT_REPORT_SHEET_NAME & "».", vbInformation, "ВОР / УЗК"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    ClearStatus
    UiMsg "Ошибка аудита: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub

Public Function AuditIntegritySingleSheet(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal folderMap As Object, ByVal issues As Collection, ByVal levelCounts As Object) As Variant
    Dim sheetName As String, isTk As Boolean, expected As Variant, headerRow As Long, dataStart As Long
    Dim lastRow As Long, lastCol As Long, h As Long
    Dim vals As Variant, raw As Variant
    Dim sheetCrit As Long, sheetWarn As Long, beforeCrit As Long, beforeWarn As Long
    Dim docsOnSheet As Object, docLineStats As Object
    Dim docColIdx As Long, descColIdx As Long, r As Long, dataRows As Long
    Dim dDoc As String, dDesc As String, segs As Variant, lineCount As Long, i As Long
    Dim folderInfo As String, folderFilesCount As Variant, missingCount As Long
    Dim status As String, totalDataRows As Long, docsCount As Long
    Dim tempDict As Object

    sheetName = ws.Name
    gCurrentAuditSheetName = sheetName
    isTk = IsTkSheet(sheetName)
    If isTk Then
        expected = TkHeaders()
        headerRow = 6: dataStart = 7
    Else
        expected = BoqHeaders()
        headerRow = 1: dataStart = 2
    End If
    beforeCrit = CLng(levelCounts("crit")): beforeWarn = CLng(levelCounts("warn"))

    lastRow = GetLastRow(ws): lastCol = GetLastCol(ws)
    If lastRow < dataStart Or lastCol < UBound(expected) - LBound(expected) + 1 Then
        IssueAdd issues, levelCounts, headerRow, True, "КРИТ", "Целостность", "", "", _
            "Лист пуст или содержит меньше " & (UBound(expected) - LBound(expected) + 1) & " столбцов", _
            "Строк: " & lastRow & ", столбцов: " & lastCol
        totalDataRows = 0
        sheetCrit = CLng(levelCounts("crit")) - beforeCrit
        sheetWarn = CLng(levelCounts("warn")) - beforeWarn
        AuditIntegritySingleSheet = Array(sheetName, "—", 0, "—", 0, sheetCrit, sheetWarn, "ОШИБКИ")
        Exit Function
    End If

    vals = GetRangeValues2D(ws, 1, 1, lastRow, UBound(expected) - LBound(expected) + 1)
    For h = 0 To UBound(expected) - LBound(expected)
        If TrimJS(CellText(vals(headerRow, h + 1))) <> CStr(expected(h)) Then
            IssueAdd issues, levelCounts, headerRow, True, "КРИТ", "Схема", "", "", _
                "Несовпадение заголовка в столбце " & (h + 1) & " (ожидалось: " & CStr(expected(h)) & ")", CellText(vals(headerRow, h + 1))
        End If
    Next h

    Set docsOnSheet = CreateObject("Scripting.Dictionary")
    docsOnSheet.CompareMode = 1
    Set docLineStats = CreateObject("Scripting.Dictionary")
    docLineStats.CompareMode = 1
    If isTk Then
        docColIdx = 8: descColIdx = 7
    Else
        docColIdx = 4: descColIdx = 3
    End If
    For r = dataStart To lastRow
        dDoc = TrimJS(CellText(vals(r, docColIdx)))
        dDesc = CellText(vals(r, descColIdx))
        If Len(dDoc) > 0 Then
            If Not docsOnSheet.Exists(dDoc) Then docsOnSheet(dDoc) = 0
            docsOnSheet(dDoc) = CLng(docsOnSheet(dDoc)) + 1
            If Not docLineStats.Exists(dDoc) Then
                Set tempDict = CreateObject("Scripting.Dictionary")
                tempDict("singleLine") = 0: tempDict("multiLine") = 0
                Set docLineStats(dDoc) = tempDict
            End If
            segs = SplitLines(dDesc)
            lineCount = 0
            For i = LBound(segs) To UBound(segs)
                If Len(TrimJS(CStr(segs(i)))) > 0 Then lineCount = lineCount + 1
            Next i
            Set tempDict = docLineStats(dDoc)
            If lineCount <= 1 Then tempDict("singleLine") = CLng(tempDict("singleLine")) + 1 Else tempDict("multiLine") = CLng(tempDict("multiLine")) + 1
        End If
    Next r

    folderFilesCount = "—": missingCount = 0
    If folderMap.Exists(sheetName) Then
        folderInfo = CStr(folderMap(sheetName))
        If Len(folderInfo) > 0 Then
            Call CheckFolderIntegritySimple(folderInfo, sheetName, isTk, docsOnSheet, issues, levelCounts, folderFilesCount, missingCount)
        End If
    End If

    For r = dataStart To lastRow
        If isTk Then
            AuditIntegrityTkRow vals, r, issues, levelCounts
        Else
            AuditIntegrityBoqRow ws, vals, r, r - 1, docLineStats, issues, levelCounts
        End If
    Next r

    totalDataRows = lastRow - headerRow
    sheetCrit = CLng(levelCounts("crit")) - beforeCrit
    sheetWarn = CLng(levelCounts("warn")) - beforeWarn
    If sheetCrit > 0 Then
        status = "КРИТ. ОШИБКИ"
    ElseIf sheetWarn > 0 Then
        status = "ПРЕДУПРЕЖДЕНИЯ"
    Else
        status = "OK"
    End If
    docsCount = docsOnSheet.Count
    AuditIntegritySingleSheet = Array(sheetName, folderFilesCount, docsCount, missingCount, totalDataRows, sheetCrit, sheetWarn, status)
End Function

Private Sub CheckFolderIntegritySimple(ByVal folderPath As String, ByVal sheetName As String, ByVal isTk As Boolean, ByVal docsOnSheet As Object, ByVal issues As Collection, ByVal levelCounts As Object, ByRef folderFilesCount As Variant, ByRef missingCount As Long)
    Dim files As New Collection, i As Long, filePath As String, fileName As String, baseDoc As String
    Dim docRevs As Object, list As Collection, names As String, key As Variant
    On Error GoTo FolderErr
    If Len(Dir$(folderPath, vbDirectory)) = 0 Then Exit Sub
    CollectXlsxFilesRecursive folderPath, files
    folderFilesCount = files.Count
    Set docRevs = CreateObject("Scripting.Dictionary")
    docRevs.CompareMode = 1
    For i = 1 To files.Count
        filePath = CStr(files(i))
        fileName = GetFileNameFromPath(filePath)
        baseDoc = ExtractDocCodeFromFileName(fileName)
        If Len(baseDoc) > 0 Then
            If Not docRevs.Exists(baseDoc) Then
                Set list = New Collection
                Set docRevs(baseDoc) = list
            End If
            docRevs(baseDoc).Add fileName
            If Not docsOnSheet.Exists(baseDoc) Then
                If (Not isTk) Or CONFIG_FILL_TK_TRACE_COLS Then
                    missingCount = missingCount + 1
                    IssueAdd issues, levelCounts, 0, False, "КРИТ", "Целостность", baseDoc, "", "Файл есть в папке, но не дал ни одной строки на листе", fileName
                End If
            End If
        End If
    Next i
    For Each key In docRevs.Keys
        Set list = docRevs(key)
        If list.Count > 1 Then
            names = ""
            For i = 1 To list.Count
                If i > 1 Then names = names & "; "
                names = names & CStr(list(i))
            Next i
            IssueAdd issues, levelCounts, 0, False, "ПРЕД", "Целостность", CStr(key), "", "В папке найдено несколько файлов с одним шифром (риск дублирования ревизий)", names
        End If
    Next key
    Exit Sub
FolderErr:
    IssueAdd issues, levelCounts, 0, False, "ПРЕД", "Целостность", "", "", "Не удалось проверить папку: " & Err.Description, sheetName
End Sub

Private Sub AuditIntegrityTkRow(ByVal vals As Variant, ByVal r As Long, ByVal issues As Collection, ByVal levelCounts As Object)
    Dim tkLine As String, tkTitle As String, tkSection As String, tkRate As String, tkElement As String
    Dim tkWeightRaw As Variant, tkWeightDisp As String, tkDoc As String, tkRev As String, tkUnit As String
    tkLine = TrimJS(CellText(vals(r, 1)))
    tkTitle = TrimJS(CellText(vals(r, 2)))
    tkSection = TrimJS(CellText(vals(r, 3)))
    tkRate = TrimJS(CellText(vals(r, 4)))
    tkElement = TrimJS(CellText(vals(r, 5)))
    tkWeightRaw = vals(r, 6)
    tkWeightDisp = CellText(vals(r, 6))
    tkDoc = TrimJS(CellText(vals(r, 8)))
    tkRev = TrimJS(CellText(vals(r, 9)))
    tkUnit = TrimJS(CellText(vals(r, 12)))

    If Len(tkLine) = 0 Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", tkDoc, tkRate, "Пустая Линия", ""
    If Len(tkRate) = 0 Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", tkDoc, "", "Пустой Код расценки", ""
    Else
        If InStr(1, tkRate, ",", vbBinaryCompare) > 0 Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", tkDoc, tkRate, "Код расценки содержит запятую", tkRate
        If ReMatch(tkRate, "[А-Яа-яЁё]", False) Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", tkDoc, tkRate, "Код расценки содержит кириллицу", tkRate
        If Not ReMatch(tkRate, "^\d{4}[A-Z0-9]*\.[A-Z0-9._-]+\*?$", True) And Not ReMatch(tkRate, "^\d{4}[A-Z0-9]$", True) Then
            IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", tkDoc, tkRate, "Нестандартный формат Кода расценки", tkRate
        End If
    End If
    If tkElement <> "Труба" And tkElement <> "Опоры" And tkElement <> "Арматура" Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", tkDoc, tkRate, "Недопустимое значение Элемент (ожидалось Труба/Опоры/Арматура)", tkElement
    If Len(tkWeightDisp) = 0 Or Not IsNumericRaw(tkWeightRaw) Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", tkDoc, tkRate, "Вес, кг пустой или не является числом", tkWeightDisp
    If Len(tkTitle) = 0 Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", tkDoc, tkRate, "Пустой Титул", ""
    If Len(tkSection) = 0 Or Not ReMatch(tkSection, "^\d{3}$", False) Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", tkDoc, tkRate, "Некорректная Секция", tkSection
    If Len(tkUnit) = 0 Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", tkDoc, tkRate, "Пустая Ед. изм.", ""
    If CONFIG_FILL_TK_TRACE_COLS And Len(tkDoc) = 0 Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", "", tkRate, "Пустой Шифр документа", ""
    If Len(tkRev) > 0 And Not ReMatch(tkRev, "^\d{2}$", False) Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", tkDoc, tkRate, "Ревизия не в 2-значном формате", tkRev
End Sub

Private Sub AuditIntegrityBoqRow(ByVal ws As Worksheet, ByVal vals As Variant, ByVal r As Long, ByVal expectedNum As Long, ByVal docLineStats As Object, ByVal issues As Collection, ByVal levelCounts As Object)
    Dim numRaw As Variant, numVal As Double, rateCode As String, desc As String, docCode As String
    Dim title As String, section As String, discipline As String, kitMark As String, rev As String, unit As String
    Dim qtyRaw As Variant, qtyDisp As String, dp As Variant, parts As Variant, i As Long
    Dim stats As Object, multiLine As Long, descIssues As Collection, it As CIssue

    numRaw = vals(r, 1)
    If IsNumericRaw(numRaw) Then numVal = CDbl(numRaw) Else numVal = Val(CellText(numRaw))
    rateCode = TrimJS(CellText(vals(r, 2)))
    desc = CellText(vals(r, 3))
    docCode = TrimJS(CellText(vals(r, 4)))
    title = TrimJS(CellText(vals(r, 5)))
    section = TrimJS(CellText(vals(r, 6)))
    discipline = TrimJS(CellText(vals(r, 7)))
    kitMark = TrimJS(CellText(vals(r, 8)))
    rev = TrimJS(CellText(vals(r, 9)))
    unit = TrimJS(CellText(vals(r, 10)))
    qtyRaw = vals(r, 11)
    qtyDisp = TrimJS(ws.Cells(r, 11).Text)

    If numVal <> expectedNum Then
        IssueAdd issues, levelCounts, r, True, "ПРЕД", "Схема", docCode, rateCode, "Сбой сквозной нумерации № п/п (ожидалось " & expectedNum & ")", CellText(vals(r, 1))
    End If
    If Len(rateCode) = 0 Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, "", "Пустой Код расценки", ""
    Else
        If InStr(1, rateCode, ",", vbBinaryCompare) > 0 Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Код расценки содержит запятую", rateCode
        If ReMatch(rateCode, "[А-Яа-яЁё]", False) Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Код расценки содержит кириллицу", rateCode
        If Not ReMatch(rateCode, "^\d{4}[A-Z0-9]*\.[A-Z0-9._-]+\*?$", True) And Not ReMatch(rateCode, "^\d{4}[A-Z0-9]$", True) Then
            IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Нестандартный формат Кода расценки", rateCode
        End If
    End If
    If Len(docCode) = 0 Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", "", rateCode, "Пустой Шифр документа", ""
    If Len(title) = 0 Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Пустой Титул", ""
    ElseIf Not ReMatch(title, "^\d{4}\.\d{2}(?:\.\d+)?$", False) Then
        IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", docCode, rateCode, "Некорректный формат Титула", title
    End If
    If Len(section) = 0 Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Пустая Секция", ""
    ElseIf Not ReMatch(section, "^\d{3}$", False) Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Секция не в 3-значном текстовом формате (вероятно, слетели ведущие нули)", section
    End If
    If Len(discipline) = 0 Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", docCode, rateCode, "Пустая Дисциплина", ""
    If Len(kitMark) = 0 Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", docCode, rateCode, "Пустая Марка комплекта", ""
    If Len(rev) = 0 Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Пустая Ревизия док.", ""
    ElseIf Not ReMatch(rev, "^\d{2}$", False) Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Ревизия не в 2-значном текстовом формате (например, ""2"" вместо ""02"")", rev
    End If
    If Len(unit) = 0 Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Пустая Ед. изм.", ""
    ElseIf unit <> NormalizeUnit(unit) Then
        IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", docCode, rateCode, "Неканоническая Ед. изм. (ожидалось """ & NormalizeUnit(unit) & """)", unit
    End If
    If Len(qtyDisp) = 0 Or Not IsNumericRaw(qtyRaw) Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Общее кол-во пустое или не является числом", qtyDisp
    ElseIf CDbl(qtyRaw) <= 0 Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Нулевое или отрицательное Общее кол-во", qtyDisp
    End If

    parts = Split(docCode, "-")
    If UBound(parts) + 1 >= 8 Then
        If parts(2) = "RD" Then
            If Len(title) > 0 And title <> parts(3) Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Согласованность", docCode, rateCode, "Титул (" & title & ") отличается от шифра (" & parts(3) & ")", docCode
            If Len(section) > 0 And parts(4) <> "000" And section <> parts(4) Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Согласованность", docCode, rateCode, "Секция (" & section & ") отличается от шифра (" & parts(4) & ")", docCode
        End If
    End If

    multiLine = 0
    If docLineStats.Exists(docCode) Then
        Set stats = docLineStats(docCode)
        multiLine = CLng(stats("multiLine"))
    End If
    Set descIssues = ValidateBoqDescription(desc, multiLine, docLineStats.Exists(docCode))
    For Each it In descIssues
        IssueAdd issues, levelCounts, r, True, it.Level, "Описание", docCode, rateCode, it.Message, Replace(desc, vbLf, " ↵ ")
    Next it
End Sub

Public Sub WriteAuditReportSheet(ByVal wb As Workbook, ByVal summaryRows As Collection, ByVal issues As Collection)
    Dim ws As Worksheet, sumHeaders As Variant, detHeaders As Variant
    Dim arr As Variant, i As Long, j As Long, detailStart As Long, it As CIssue
    Dim arrIssue() As Variant, st As String, bg As Long

    Set ws = GetOrCreateSheet(wb, AUDIT_REPORT_SHEET_NAME, 2)
    ws.Cells.Clear
    sumHeaders = Array("Лист (Раздел)", "Файлов в папке", "Документов на листе", "Потеряно файлов", "Строк выгружено", "КРИТ ошибок", "ПРЕД замечаний", "Статус")
    ws.Range(ws.Cells(1, 1), ws.Cells(1, 8)).Value = sumHeaders
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, 8))
        .Interior.Color = RGB(25, 107, 36)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
    End With
    If summaryRows.Count > 0 Then
        arr = CollectionRowsTo2D(summaryRows, 8)
        ws.Range(ws.Cells(2, 1), ws.Cells(1 + summaryRows.Count, 8)).Value = arr
        For i = 1 To summaryRows.Count
            st = CStr(arr(i, 8))
            If st = "OK" Then
                bg = RGB(230, 244, 234)
            ElseIf st = "КРИТ. ОШИБКИ" Then
                bg = RGB(252, 232, 230)
            Else
                bg = RGB(254, 247, 224)
            End If
            With ws.Cells(1 + i, 8)
                .Interior.Color = bg
                .Font.Bold = True
                .HorizontalAlignment = xlCenter
            End With
        Next i
    End If

    detailStart = summaryRows.Count + 4
    detHeaders = Array("Лист", "Строка", "Уровень", "Категория", "Шифр документа", "Код расценки", "Описание проблемы", "Значение / фрагмент")
    ws.Range(ws.Cells(detailStart, 1), ws.Cells(detailStart, 8)).Value = detHeaders
    With ws.Range(ws.Cells(detailStart, 1), ws.Cells(detailStart, 8))
        .Interior.Color = RGB(32, 33, 36)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
    End With
    If issues.Count > 0 Then
        ReDim arrIssue(1 To issues.Count, 1 To 8)
        i = 0
        For Each it In issues
            i = i + 1
            arrIssue(i, 1) = it.SheetName
            If it.HasRow Then arrIssue(i, 2) = it.RowNum Else arrIssue(i, 2) = "—"
            arrIssue(i, 3) = it.Level
            arrIssue(i, 4) = it.Category
            arrIssue(i, 5) = it.DocCode
            arrIssue(i, 6) = it.RateCode
            arrIssue(i, 7) = it.Message
            arrIssue(i, 8) = it.Sample
        Next it
        ws.Range(ws.Cells(detailStart + 1, 1), ws.Cells(detailStart + issues.Count, 8)).Value = arrIssue
        For i = 1 To issues.Count
            If arrIssue(i, 3) = "КРИТ" Then
                ws.Cells(detailStart + i, 3).Interior.Color = RGB(252, 232, 230)
            Else
                ws.Cells(detailStart + i, 3).Interior.Color = RGB(254, 247, 224)
            End If
        Next i
        With ws.Range(ws.Cells(detailStart + 1, 3), ws.Cells(detailStart + issues.Count, 3))
            .HorizontalAlignment = xlCenter
            .Font.Bold = True
        End With
        With ws.Range(ws.Cells(detailStart + 1, 7), ws.Cells(detailStart + issues.Count, 8))
            .WrapText = True
        End With
    Else
        ws.Cells(detailStart + 1, 1).Value = "Замечаний не обнаружено — выгрузка прошла чисто."
    End If
    ' заполняем лист в колонке A для деталей значением листа из summary? GAS оставляет пустым имя листа в issues (оно не передавалось в issues row? передавалось sheetName в write report? В GAS issues[0]=sheetName; исправим ниже)
    Dim widths As Variant
    widths = Array(120, 95, 110, 125, 290, 125, 340, 340)
    For i = 0 To UBound(widths)
        ws.Columns(i + 1).ColumnWidth = widths(i) / 7.5
    Next i
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    ws.Range("A1").Select
    On Error GoTo 0
End Sub

' ==================== ИНТЕРАКТИВНЫЙ АУДИТ И РЕКОМЕНДАЦИИ ====================

Public Function GetRecCatalog() As Variant
    GetRecCatalog = Array( _
        Array("fix_headers", "КРИТ", True, True, "Восстановить эталонную шапку (A1:K1)", "Приведёт названия всех 11 столбцов к стандарту 2026.11.19_BOQ.xlsx."), _
        Array("fix_rate_codes", "КРИТ", True, True, "Очистить коды расценок от кириллицы и запятых", "Заменит кириллические буквы-двойники на латиницу и запятые на точки."), _
        Array("fix_leading_zeros", "КРИТ", True, True, "Заполнить пустые столбцы метаданных и починить ведущие нули", "Восстановит пустые Титул, Секцию, Дисциплину и Марку комплекта из шифра документа или имени листа."), _
        Array("fix_units", "ПРЕД", True, True, "Нормализовать единицы измерения (м2 → м²)", "Приведёт написание ""м2"" / ""m2"" к каноническому виду ""м²""."), _
        Array("fix_numbers", "КРИТ", True, True, "Преобразовать «Общее кол-во» в числа", "Конвертирует строковые числа вида ""33,830.7"" и ""12,5"" в числовой формат Excel."), _
        Array("fix_number_format", "ПРЕД", True, True, "Привести формат чисел к виду 1332 / 1332,43", "Установит формат 0.#### к «Общему кол-ву» (или «Вес, кг» и F1 на листе TK)."), _
        Array("fix_desc_noise", "КРИТ", True, True, "Удалить служебный мусор из описаний", "Вычистит попавшие строки штампа/шапки (НЕФТЕХИМПРОЕКТ, КРУС-З, Формат А3, Итого и т.п.)."), _
        Array("fix_desc_clean", "ПРЕД", True, True, "Очистить артефакты переносов, пробелов и слэшей в описаниях", "Уберёт _x000D_, \r, неразрывные пробелы, двойные пробелы и висячие слэши."), _
        Array("fix_desc_dedup_lines", "ПРЕД", True, True, "Удалить дублирующиеся строки внутри описаний", "Оставит по одному экземпляру повторяющихся строк внутри ячейки Описание."), _
        Array("fix_desc_broken_lines", "ПРЕД", True, True, "Склеить разорванные предложения в описаниях", "Объединит через пробел строки, ошибочно перенесённые со строчной буквы."), _
        Array("fix_numbering", "ПРЕД", True, True, "Восстановить сквозную нумерацию № п/п", "Перенумерует столбец A строго от 1 до N без пропусков."), _
        Array("fix_desc_missing_group", "ПРЕД", True, False, "Восстановить потерянную группу работ (эвристика)", "Подставит заголовок группы из ближайшей многострочной позиции того же документа."), _
        Array("fix_formatting", "ПРЕД", True, True, "Применить эталонное оформление листа", "Arial Narrow 11, зелёная шапка #196B24, границы, перенос строк в Описание, автофильтр и закрепление шапки."), _
        Array("manual_missing_files", "КРИТ", False, False, "В папке есть невыгруженные файлы .xlsx", "Перезагрузите раздел или проверьте структуру этих файлов — парсер не нашёл в них строк расценок."), _
        Array("manual_empty_critical", "КРИТ", False, False, "Незаполненные обязательные поля (расценка / шифр / метаданные / ед. изм. / кол-во)", "Автоматически восстановить не удалось — проверьте строки вручную."), _
        Array("manual_dup_revs", "ПРЕД", False, False, "В папке лежат несколько ревизий одного документа", "Удалите устаревшую ревизию из папки, иначе объёмы могут задвоиться."), _
        Array("manual_desc_review", "ПРЕД", False, False, "Проверить длинные описания (>4 строк), кавычки или сплошной шум", "Проверьте строки вручную по списку замечаний.") _
    )
End Function

Public Function AuditSheetForSidebar(ByVal wb As Workbook, ByVal sheetName As String) As Object
    Dim ws As Worksheet, result As Object
    Dim isTk As Boolean, expected As Variant, headerRow As Long, dataStart As Long
    Dim lastRow As Long, lastCol As Long, r As Long, h As Long, i As Long
    Dim vals As Variant, issues As Collection, levelCounts As Object
    Dim recCounts As Object, recExamples As Object
    Dim docsOnSheet As Object, docLineStats As Object
    Dim folderMap As Object, folderPath As String, folderFilesCount As Variant, missingCount As Long
    Dim isRuLocale As Boolean, noisePats As Variant
    Dim docColIdx As Long, descColIdx As Long, qtyCol As Long, numFmt As String
    Dim recCatalog As Variant, rec As Variant, recs As Collection, ex As Object
    Dim qtyFmt As String, dDoc As String, dDesc As String, segs As Variant, lineCount As Long

    Set ws = GetSheet(wb, sheetName)
    If ws Is Nothing Then Err.Raise vbObjectError + 1010, "ВОР/УЗК", "Лист «" & sheetName & "» не найден."
    isTk = IsTkSheet(sheetName)
    gCurrentAuditSheetName = sheetName
    If isTk Then
        expected = TkHeaders()
        headerRow = 6: dataStart = 7
    Else
        expected = BoqHeaders()
        headerRow = 1: dataStart = 2
    End If
    Set issues = New Collection
    Set levelCounts = CreateObject("Scripting.Dictionary")
    levelCounts("crit") = 0: levelCounts("warn") = 0
    Set recCounts = CreateObject("Scripting.Dictionary")
    Set recExamples = CreateObject("Scripting.Dictionary")
    Call InitRecKeys(recCounts)
    isRuLocale = (Application.International(xlDecimalSeparator) = ",")

    lastRow = GetLastRow(ws): lastCol = GetLastCol(ws)
    If lastRow < dataStart Or lastCol < UBound(expected) - LBound(expected) + 1 Then
        IssueAdd issues, levelCounts, headerRow, True, "КРИТ", "Целостность", "", "", "Лист пуст или содержит меньше " & (UBound(expected) - LBound(expected) + 1) & " столбцов", "Строк: " & lastRow
        Set result = CreateObject("Scripting.Dictionary")
        result("sheetName") = sheetName
        result("totalRows") = 0
        result("docsCount") = 0
        result("folderFilesCount") = Null
        result("missingFilesCount") = 0
        result("critCount") = CLng(levelCounts("crit"))
        result("warnCount") = CLng(levelCounts("warn"))
        Set result("issues") = issues
        Set result("recs") = New Collection
        result("totalIssuesCount") = CLng(levelCounts("crit")) + CLng(levelCounts("warn"))
        Set result("levelCounts") = levelCounts
        Set AuditSheetForSidebar = result
        Exit Function
    End If

    vals = GetRangeValues2D(ws, 1, 1, lastRow, UBound(expected) - LBound(expected) + 1)
    If isTk Then
        qtyCol = 6
        If lastRow >= 6 Then
            If IsInvalidNumberFormatDisplay(ws.Range("F1").Value, ws.Range("F1").Text, CStr(ws.Range("F1").NumberFormat), isRuLocale) Then
                Call TrackMark(recCounts, recExamples, "fix_number_format", "Ячейка F1 (Итого): """ & ws.Range("F1").Text & """")
                IssueAdd issues, levelCounts, 1, True, "ПРЕД", "Формат чисел", "", "", "Формат числа в итоге F1 с разделителем, точкой или лишней запятой у целого (ожидается 1332 или 1332,43)", ws.Range("F1").Text
            End If
        End If
    Else
        qtyCol = 11
    End If

    AuditSidebarHeaderAndFormat ws, vals, expected, headerRow, isTk, recCounts, recExamples, issues, levelCounts
    CollectSidebarDocStats vals, dataStart, lastRow, isTk, docsOnSheet, docLineStats

    Set folderMap = GetSettingsFolderMap(wb)
    folderFilesCount = Null: missingCount = 0
    If folderMap.Exists(sheetName) Then
        folderPath = CStr(folderMap(sheetName))
        If Len(folderPath) > 0 Then
            Call CheckSidebarFolderIntegrity(folderPath, sheetName, isTk, docsOnSheet, folderFilesCount, missingCount, recCounts, recExamples, issues, levelCounts)
        End If
    End If

    noisePats = GetDescNoiseRegexList()
    For r = dataStart To lastRow
        qtyFmt = CStr(ws.Cells(r, qtyCol).NumberFormat)
        If isTk Then
            AuditSidebarTkRow ws, vals, r, isRuLocale, qtyFmt, recCounts, recExamples, issues, levelCounts
        Else
            AuditSidebarBoqFields ws, sheetName, vals, r, r - 1, isRuLocale, qtyFmt, recCounts, recExamples, issues, levelCounts
            AuditSidebarBoqDesc CellText(vals(r, 3)), TrimJS(CellText(vals(r, 4))), TrimJS(CellText(vals(r, 2))), r, docLineStats, noisePats, recCounts, recExamples, issues, levelCounts
        End If
    Next r

    Set recs = New Collection
    recCatalog = GetRecCatalog()
    For i = LBound(recCatalog) To UBound(recCatalog)
        rec = recCatalog(i)
        If CLng(recCounts(CStr(rec(0)))) > 0 Then
            Dim rd As Object
            Set rd = CreateObject("Scripting.Dictionary")
            rd("id") = CStr(rec(0))
            rd("level") = CStr(rec(1))
            rd("autoFixable") = CBool(rec(2))
            rd("defaultChecked") = CBool(rec(3))
            rd("title") = CStr(rec(4))
            rd("description") = CStr(rec(5))
            rd("count") = CLng(recCounts(CStr(rec(0))))
            If recExamples.Exists(CStr(rec(0))) Then
                Set ex = recExamples(CStr(rec(0)))
                rd("examples") = JoinCollection(ex, " | ")
            Else
                rd("examples") = ""
            End If
            recs.Add rd
        End If
    Next i

    Set result = CreateObject("Scripting.Dictionary")
    result("sheetName") = sheetName
    result("totalRows") = lastRow - headerRow
    result("docsCount") = docsOnSheet.Count
    result("folderFilesCount") = folderFilesCount
    result("missingFilesCount") = missingCount
    result("critCount") = CLng(levelCounts("crit"))
    result("warnCount") = CLng(levelCounts("warn"))
    Set result("issues") = issues
    Set result("recs") = recs
    result("totalIssuesCount") = CLng(levelCounts("crit")) + CLng(levelCounts("warn"))
    Set result("levelCounts") = levelCounts
    Set AuditSheetForSidebar = result
End Function

Private Sub InitRecKeys(ByVal recCounts As Object)
    Dim keys As Variant, i As Long
    keys = Array("fix_headers", "fix_numbering", "fix_leading_zeros", "fix_rate_codes", "fix_units", "fix_numbers", "fix_number_format", "fix_desc_clean", "fix_desc_noise", "fix_desc_dedup_lines", "fix_desc_broken_lines", "fix_desc_missing_group", "fix_formatting", "manual_missing_files", "manual_dup_revs", "manual_empty_critical", "manual_desc_review")
    For i = LBound(keys) To UBound(keys)
        recCounts(CStr(keys(i))) = 0
    Next i
End Sub

Public Function IsInvalidNumberFormatDisplay(ByVal rawVal As Variant, ByVal dispStr As String, ByVal numFmt As String, ByVal isRuLocale As Boolean) As Boolean
    Dim s As String
    s = TrimJS(dispStr)
    If Len(s) = 0 Then Exit Function
    If Not IsNumericRaw(rawVal) Then
        If ReMatch(s, "^-?\d{1,3}(?:[,\s" & ChrW(&HA0) & "]\d{3})+(?:\.\d+)?$", False) Then IsInvalidNumberFormatDisplay = True: Exit Function
        If ReMatch(s, "^-?\d+\.\d+$", False) Then IsInvalidNumberFormatDisplay = True: Exit Function
        If ReMatch(s, ",", False) Then
            ' Текстовое число с запятой — формат/число нужно исправить
            If Not IsNull(ParseBoqNumber(rawVal)) Then IsInvalidNumberFormatDisplay = True
        End If
        Exit Function
    End If
    If Not isRuLocale And ReMatch(s, ",\d{3}", False) Then IsInvalidNumberFormatDisplay = True: Exit Function
    If ReMatch(CStr(numFmt), "[#0][,\s" & ChrW(&HA0) & "][#0]{3}", False) Then IsInvalidNumberFormatDisplay = True: Exit Function
    If ReMatch(CStr(numFmt), "\.0+", False) Then IsInvalidNumberFormatDisplay = True: Exit Function
    If Int(CDbl(rawVal)) = CDbl(rawVal) And ReMatch(s, "[,.]", False) Then IsInvalidNumberFormatDisplay = True
End Function

Private Sub AuditSidebarHeaderAndFormat(ByVal ws As Worksheet, ByVal vals As Variant, ByVal expected As Variant, ByVal headerRow As Long, ByVal isTk As Boolean, ByVal recCounts As Object, ByVal recExamples As Object, ByVal issues As Collection, ByVal levelCounts As Object)
    Dim h As Long, i As Long
    For h = LBound(expected) To UBound(expected)
        If TrimJS(CellText(vals(headerRow, h + 1))) <> CStr(expected(h)) Then
            If Not isTk Then Call TrackMark(recCounts, recExamples, "fix_headers", "Ст." & (h + 1) & ": """ & CellText(vals(headerRow, h + 1)) & """ -> """ & CStr(expected(h)) & """")
            IssueAdd issues, levelCounts, headerRow, True, "КРИТ", "Схема", "", "", "Несовпадение заголовка в столбце " & (h + 1), CellText(vals(headerRow, h + 1))
        End If
    Next h
    If Not isTk Then
        If GetLastRow(ws) >= 1 Then
            Dim bg As Long, bodyFont As String, descWrap As Boolean
            bg = ws.Cells(1, 1).Interior.Color
            bodyFont = CStr(ws.Cells(2, 1).Font.Name)
            descWrap = CBool(ws.Cells(2, 3).WrapText)
            If bg <> RGB(25, 107, 36) Or bodyFont <> "Arial Narrow" Or Not descWrap Or Not ws.AutoFilterMode Then
                Call TrackMark(recCounts, recExamples, "fix_formatting", "Шрифт, шапка #196B24, перенос «Описание», фильтр и закрепление")
            End If
        End If
    End If
End Sub

Private Sub CollectSidebarDocStats(ByVal vals As Variant, ByVal dataStart As Long, ByVal lastRow As Long, ByVal isTk As Boolean, ByRef docsOnSheet As Object, ByRef docLineStats As Object)
    Dim docColIdx As Long, descColIdx As Long, r As Long, dDoc As String, dDesc As String
    Dim segs As Variant, lineCount As Long, i As Long, tempDict As Object
    Set docsOnSheet = CreateObject("Scripting.Dictionary"): docsOnSheet.CompareMode = 1
    Set docLineStats = CreateObject("Scripting.Dictionary"): docLineStats.CompareMode = 1
    If isTk Then
        docColIdx = 8: descColIdx = 7
    Else
        docColIdx = 4: descColIdx = 3
    End If
    For r = dataStart To lastRow
        dDoc = TrimJS(CellText(vals(r, docColIdx)))
        dDesc = CellText(vals(r, descColIdx))
        If Len(dDoc) > 0 Then
            If Not docsOnSheet.Exists(dDoc) Then docsOnSheet(dDoc) = 0
            docsOnSheet(dDoc) = CLng(docsOnSheet(dDoc)) + 1
            If Not docLineStats.Exists(dDoc) Then
                Set tempDict = CreateObject("Scripting.Dictionary")
                tempDict("singleLine") = 0: tempDict("multiLine") = 0
                Set docLineStats(dDoc) = tempDict
            End If
            segs = SplitLines(dDesc)
            lineCount = 0
            For i = LBound(segs) To UBound(segs)
                If Len(TrimJS(CStr(segs(i)))) > 0 Then lineCount = lineCount + 1
            Next i
            Set tempDict = docLineStats(dDoc)
            If lineCount <= 1 Then tempDict("singleLine") = CLng(tempDict("singleLine")) + 1 Else tempDict("multiLine") = CLng(tempDict("multiLine")) + 1
        End If
    Next r
End Sub

Private Sub CheckSidebarFolderIntegrity(ByVal folderPath As String, ByVal sheetName As String, ByVal isTk As Boolean, ByVal docsOnSheet As Object, ByRef driveFilesCount As Variant, ByRef missingFilesCount As Long, ByVal recCounts As Object, ByVal recExamples As Object, ByVal issues As Collection, ByVal levelCounts As Object)
    Dim files As New Collection, i As Long, fileName As String, baseDoc As String
    Dim docRevs As Object, list As Collection, names As String, key As Variant
    On Error GoTo FolderErr
    If Len(Dir$(folderPath, vbDirectory)) = 0 Then Exit Sub
    CollectXlsxFilesRecursive folderPath, files
    driveFilesCount = files.Count
    Set docRevs = CreateObject("Scripting.Dictionary")
    docRevs.CompareMode = 1
    For i = 1 To files.Count
        fileName = GetFileNameFromPath(CStr(files(i)))
        baseDoc = ExtractDocCodeFromFileName(fileName)
        If Len(baseDoc) > 0 Then
            If Not docRevs.Exists(baseDoc) Then
                Set list = New Collection
                Set docRevs(baseDoc) = list
            End If
            docRevs(baseDoc).Add fileName
            If Not docsOnSheet.Exists(baseDoc) Then
                If (Not isTk) Or CONFIG_FILL_TK_TRACE_COLS Then
                    missingFilesCount = missingFilesCount + 1
                    Call TrackMark(recCounts, recExamples, "manual_missing_files", fileName)
                    IssueAdd issues, levelCounts, 0, False, "КРИТ", "Целостность", baseDoc, "", "Файл из папки не дал ни одной строки на листе", fileName
                End If
            End If
        End If
    Next i
    For Each key In docRevs.Keys
        Set list = docRevs(key)
        If list.Count > 1 Then
            names = ""
            For i = 1 To list.Count
                If i > 1 Then names = names & " | "
                names = names & CStr(list(i))
            Next i
            Call TrackMark(recCounts, recExamples, "manual_dup_revs", names)
            IssueAdd issues, levelCounts, 0, False, "ПРЕД", "Целостность", CStr(key), "", "Несколько файлов с одним шифром в папке", names
        End If
    Next key
    Exit Sub
FolderErr:
    IssueAdd issues, levelCounts, 0, False, "ПРЕД", "Целостность", "", "", "Не удалось проверить папку: " & Err.Description, sheetName
End Sub

Private Sub AuditSidebarTkRow(ByVal ws As Worksheet, ByVal vals As Variant, ByVal r As Long, ByVal isRuLocale As Boolean, ByVal weightFmt As String, ByVal recCounts As Object, ByVal recExamples As Object, ByVal issues As Collection, ByVal levelCounts As Object)
    Dim tkLine As String, tkTitle As String, tkSection As String, tkRate As String, tkElem As String
    Dim tkWeightRaw As Variant, tkWeightDisp As String, tkDoc As String, tkRev As String, tkUnit As String
    tkLine = TrimJS(CellText(vals(r, 1)))
    tkTitle = TrimJS(CellText(vals(r, 2)))
    tkSection = TrimJS(CellText(vals(r, 3)))
    tkRate = TrimJS(CellText(vals(r, 4)))
    tkElem = TrimJS(CellText(vals(r, 5)))
    tkWeightRaw = vals(r, 6)
    tkWeightDisp = TrimJS(ws.Cells(r, 6).Text)
    tkDoc = TrimJS(CellText(vals(r, 8)))
    tkRev = TrimJS(CellText(vals(r, 9)))
    tkUnit = TrimJS(CellText(vals(r, 12)))

    If Len(tkLine) = 0 Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", tkDoc, tkRate, "Пустая Линия", ""
    If Len(tkRate) = 0 Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", tkDoc, "", "Пустой Код расценки", ""
    Else
        If InStr(1, tkRate, ",", vbBinaryCompare) > 0 Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", tkDoc, tkRate, "Код расценки содержит запятую", tkRate
        If ReMatch(tkRate, "[А-Яа-яЁё]", False) Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", tkDoc, tkRate, "Код расценки содержит кириллицу", tkRate
    End If
    If tkElem <> "Труба" And tkElem <> "Опоры" And tkElem <> "Арматура" Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", tkDoc, tkRate, "Некорректное значение Элемент", tkElem
    If Len(tkWeightDisp) = 0 Or Not IsNumericRaw(tkWeightRaw) Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", tkDoc, tkRate, "Вес, кг пустой или не является числом", tkWeightDisp
    If Len(tkWeightDisp) > 0 Then
        If IsInvalidNumberFormatDisplay(tkWeightRaw, tkWeightDisp, weightFmt, isRuLocale) Then
            Call TrackMark(recCounts, recExamples, "fix_number_format", "Стр. " & r & ": """ & tkWeightDisp & """")
            IssueAdd issues, levelCounts, r, True, "ПРЕД", "Формат чисел", tkDoc, tkRate, "Формат числа с разделителем, точкой или лишней запятой у целого (ожидается 1332 или 1332,43)", tkWeightDisp
        End If
    End If
    If Len(tkTitle) = 0 Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", tkDoc, tkRate, "Пустой Титул", ""
    If Len(tkSection) = 0 Or Not ReMatch(tkSection, "^\d{3}$", False) Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", tkDoc, tkRate, "Некорректная Секция", tkSection
    If Len(tkUnit) = 0 Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", tkDoc, tkRate, "Пустая Ед. изм.", ""
    If CONFIG_FILL_TK_TRACE_COLS And Len(tkDoc) = 0 Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", "", tkRate, "Пустой Шифр документа", ""
    If Len(tkRev) > 0 And Not ReMatch(tkRev, "^\d{2}$", False) Then IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", tkDoc, tkRate, "Ревизия не в 2-значном формате", tkRev
End Sub

Private Sub AuditSidebarBoqFields(ByVal ws As Worksheet, ByVal sheetName As String, ByVal vals As Variant, ByVal r As Long, ByVal expectedNum As Long, ByVal isRuLocale As Boolean, ByVal qtyFmt As String, ByVal recCounts As Object, ByVal recExamples As Object, ByVal issues As Collection, ByVal levelCounts As Object)
    Dim numRaw As Variant, numVal As Double, rateCode As String, docCode As String, title As String
    Dim section As String, discipline As String, kitMark As String, rev As String, unit As String
    Dim qtyRaw As Variant, qtyDisp As String, meta As BoqMeta, needsMetaFix As Boolean
    Dim hasComma As Boolean, hasCyr As Boolean, fixedRate As String, parsedNum As Variant
    Dim rawSection As Variant, rawRev As Variant

    numRaw = vals(r, 1)
    If IsNumericRaw(numRaw) Then numVal = CDbl(numRaw) Else numVal = Val(CellText(numRaw))
    rateCode = TrimJS(CellText(vals(r, 2)))
    docCode = TrimJS(CellText(vals(r, 4)))
    title = TrimJS(CellText(vals(r, 5)))
    rawSection = vals(r, 6)
    section = TrimJS(CellText(rawSection))
    discipline = TrimJS(CellText(vals(r, 7)))
    kitMark = TrimJS(CellText(vals(r, 8)))
    rawRev = vals(r, 9)
    rev = TrimJS(CellText(rawRev))
    unit = TrimJS(CellText(vals(r, 10)))
    qtyRaw = vals(r, 11)
    qtyDisp = TrimJS(ws.Cells(r, 11).Text)

    If numVal <> expectedNum Then
        Call TrackMark(recCounts, recExamples, "fix_numbering", "Стр. " & r & ": " & CellText(vals(r, 1)) & " -> " & expectedNum)
        IssueAdd issues, levelCounts, r, True, "ПРЕД", "Схема", docCode, rateCode, "Сбой № п/п (ожидалось " & expectedNum & ")", CellText(vals(r, 1))
    End If

    If Len(rateCode) > 0 Then
        hasComma = (InStr(1, rateCode, ",", vbBinaryCompare) > 0)
        hasCyr = ReMatch(rateCode, "[А-Яа-яЁё]", False)
        If hasComma Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Код расценки содержит запятую", rateCode
        If hasCyr Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Код расценки содержит кириллицу", rateCode
        If hasComma Or hasCyr Then
            fixedRate = NormalizeRateCode(rateCode)
            If InStr(1, fixedRate, ",", vbBinaryCompare) = 0 And Not ReMatch(fixedRate, "[А-Яа-яЁё]", False) Then
                Call TrackMark(recCounts, recExamples, "fix_rate_codes", "Стр. " & r & ": """ & rateCode & """ -> """ & fixedRate & """")
            Else
                Call TrackMark(recCounts, recExamples, "manual_empty_critical", "Стр. " & r & ": код """ & rateCode & """")
            End If
        End If
    End If

    If Len(unit) > 0 And unit <> NormalizeUnit(unit) Then
        Call TrackMark(recCounts, recExamples, "fix_units", "Стр. " & r & ": """ & unit & """ -> """ & NormalizeUnit(unit) & """")
        IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", docCode, rateCode, "Неканоническая Ед. изм. (ожидалось """ & NormalizeUnit(unit) & """)", unit
    End If

    meta = ExtractBoqMetaFromDocCode(docCode, sheetName)
    needsMetaFix = False
    If Len(title) = 0 Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Пустой Титул", ""
        If Len(meta.Title) > 0 Then needsMetaFix = True
    ElseIf Not ReMatch(title, "^\d{4}\.\d{2}(?:\.\d+)?$", False) Then
        IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", docCode, rateCode, "Некорректный формат Титула", title
    End If

    If Len(section) = 0 Then
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Пустая Секция", ""
        If Len(meta.Section) > 0 Then needsMetaFix = True
    ElseIf ReMatch(section, "^\d{1,2}$", False) Or IsNumericRaw(rawSection) Then
        needsMetaFix = True
        If ReMatch(section, "^\d{1,2}$", False) Then
            IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Слетели ведущие нули в Секции", section
        Else
            IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", docCode, rateCode, "Секция хранится как число вместо текста", section
        End If
    End If

    If Len(discipline) = 0 Then
        IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", docCode, rateCode, "Пустая Дисциплина", ""
        If Len(meta.Discipline) > 0 Then needsMetaFix = True
    End If
    If Len(kitMark) = 0 Then
        IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", docCode, rateCode, "Пустая Марка комплекта", ""
        If Len(meta.KitMark) > 0 Then needsMetaFix = True
    End If
    If Len(rev) > 0 And (ReMatch(rev, "^\d$", False) Or IsNumericRaw(rawRev)) Then
        needsMetaFix = True
        If ReMatch(rev, "^\d$", False) Then
            IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Слетел ведущий ноль в Ревизии", rev
        Else
            IssueAdd issues, levelCounts, r, True, "ПРЕД", "Поля", docCode, rateCode, "Ревизия хранится как число вместо текста", rev
        End If
    End If
    If needsMetaFix Then
        Call TrackMark(recCounts, recExamples, "fix_leading_zeros", "Стр. " & r & ": Тит=" & IIf(Len(title) > 0, title, meta.Title) & ", Секц=" & IIf(Len(section) > 0, section, meta.Section) & ", Дисц=" & IIf(Len(discipline) > 0, discipline, meta.Discipline) & ", Марка=" & IIf(Len(kitMark) > 0, kitMark, meta.KitMark))
    End If

    If Len(rateCode) = 0 Or Len(docCode) = 0 Or Len(unit) = 0 Or (Len(title) = 0 And Len(meta.Title) = 0) Or (Len(section) = 0 And Len(meta.Section) = 0) Or (Len(discipline) = 0 And Len(meta.Discipline) = 0) Or (Len(kitMark) = 0 And Len(meta.KitMark) = 0) Or Len(rev) = 0 Then
        Call TrackMark(recCounts, recExamples, "manual_empty_critical", "Стр. " & r & " (" & IIf(Len(docCode) > 0, docCode, "без шифра") & ")")
        If Len(rateCode) = 0 Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, "", "Пустой Код расценки", ""
        If Len(docCode) = 0 Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", "", rateCode, "Пустой Шифр документа", ""
        If Len(unit) = 0 Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Пустая Ед. изм.", ""
        If Len(rev) = 0 Then IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Пустая Ревизия док.", ""
    End If

    If Len(qtyDisp) = 0 Then
        Call TrackMark(recCounts, recExamples, "manual_empty_critical", "Стр. " & r & ": пустое Общее кол-во")
        IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Пустое Общее кол-во", ""
    Else
        If Not IsNumericRaw(qtyRaw) Then
            parsedNum = ParseBoqNumber(qtyRaw)
            If Not IsNull(parsedNum) Then
                Call TrackMark(recCounts, recExamples, "fix_numbers", "Стр. " & r & ": """ & qtyDisp & """ -> " & JsToStr(parsedNum))
                IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Общее кол-во записано текстом вместо числа", qtyDisp
            Else
                Call TrackMark(recCounts, recExamples, "manual_empty_critical", "Стр. " & r & ": """ & qtyDisp & """")
                IssueAdd issues, levelCounts, r, True, "КРИТ", "Поля", docCode, rateCode, "Общее кол-во не распознаётся как число", qtyDisp
            End If
        End If
        If IsInvalidNumberFormatDisplay(qtyRaw, qtyDisp, qtyFmt, isRuLocale) Then
            Call TrackMark(recCounts, recExamples, "fix_number_format", "Стр. " & r & ": """ & qtyDisp & """")
            IssueAdd issues, levelCounts, r, True, "ПРЕД", "Формат чисел", docCode, rateCode, "Формат числа с разделителем, точкой или лишней запятой у целого (ожидается 1332 или 1332,43)", qtyDisp
        End If
    End If
End Sub

Private Sub AuditSidebarBoqDesc(ByVal desc As String, ByVal docCode As String, ByVal rateCode As String, ByVal rowNum As Long, ByVal docLineStats As Object, ByVal noiseRegexList As Variant, ByVal recCounts As Object, ByVal recExamples As Object, ByVal issues As Collection, ByVal levelCounts As Object)
    Dim trimmed As String, flatSample As String, normalizedSlashes As String, lines As Variant
    Dim arrLines() As String, lineCount As Long, i As Long, ln As String
    Dim nonNoiseLines As Long, k As Long, seen As Object, norm As String
    Dim hasBroken As Boolean, hasDup As Boolean, hasNoise As Boolean
    Dim stats As Object, multiLine As Long

    trimmed = TrimJS(desc)
    If Len(trimmed) = 0 Then
        Call TrackMark(recCounts, recExamples, "manual_empty_critical", "Стр. " & rowNum & ": пустое Описание")
        IssueAdd issues, levelCounts, rowNum, True, "КРИТ", "Описание", docCode, rateCode, "Пустое Описание", ""
        Exit Sub
    End If
    flatSample = Replace(trimmed, vbLf, " ↵ ")
    normalizedSlashes = NormalizeDescSlashes(trimmed)
    If ReMatch(desc, "_x000D_", True) Or InStr(1, desc, vbCr, vbBinaryCompare) > 0 Or InStr(1, desc, ChrW(&HA0), vbBinaryCompare) > 0 Or ReMatch(desc, "[ \t]{2,}", False) Or ReMatch(trimmed, "^\s*/", False) Or ReMatch(trimmed, "/\s*$", False) Or normalizedSlashes <> trimmed Then
        Call TrackMark(recCounts, recExamples, "fix_desc_clean", "Стр. " & rowNum & ": " & flatSample)
        IssueAdd issues, levelCounts, rowNum, True, "ПРЕД", "Описание", docCode, rateCode, "Артефакты переноса/пробелов, слэшей или висячий слэш", flatSample
    End If

    lines = SplitLines(desc)
    lineCount = 0
    Dim lineCol As Collection
    Set lineCol = New Collection
    For i = LBound(lines) To UBound(lines)
        ln = TrimJS(ReReplace(ReReplace(CStr(lines(i)), "_x000D_", "", True), "\r", "", False))
        If Len(ln) > 0 Then
            lineCol.Add ln
            lineCount = lineCount + 1
        End If
    Next i
    If lineCount > 0 Then
        ReDim arrLines(0 To lineCount - 1)
        For i = 1 To lineCount
            arrLines(i - 1) = CStr(lineCol(i))
        Next i
    End If

    hasNoise = False
    nonNoiseLines = 0
    For i = 0 To lineCount - 1
        If IsDescLineNoise(arrLines(i)) Then hasNoise = True Else nonNoiseLines = nonNoiseLines + 1
    Next i
    If hasNoise Then
        If nonNoiseLines > 0 Then
            Call TrackMark(recCounts, recExamples, "fix_desc_noise", "Стр. " & rowNum & ": " & flatSample)
        Else
            Call TrackMark(recCounts, recExamples, "manual_desc_review", "Стр. " & rowNum & ": " & flatSample)
        End If
        IssueAdd issues, levelCounts, rowNum, True, "КРИТ", "Описание", docCode, rateCode, "В описание попал служебный текст из штампа/шапки", flatSample
    End If

    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = 1
    hasDup = False
    For i = 0 To lineCount - 1
        norm = LCase$(ReReplace(arrLines(i), "\s+", " "))
        If seen.Exists(norm) Then
            hasDup = True
            Exit For
        End If
        seen.Add norm, True
    Next i
    If hasDup Then
        Call TrackMark(recCounts, recExamples, "fix_desc_dedup_lines", "Стр. " & rowNum & ": " & arrLines(0))
        IssueAdd issues, levelCounts, rowNum, True, "ПРЕД", "Описание", docCode, rateCode, "Дублируются строки внутри одного описания", flatSample
    End If

    hasBroken = False
    For k = 1 To lineCount - 1
        If IsBrokenSentenceContinuation(arrLines(k)) Then hasBroken = True: Exit For
    Next k
    If hasBroken Then
        Call TrackMark(recCounts, recExamples, "fix_desc_broken_lines", "Стр. " & rowNum & ": " & Replace(JoinStrings(arrLines, " ↵ "), vbLf, " "))
        IssueAdd issues, levelCounts, rowNum, True, "ПРЕД", "Описание", docCode, rateCode, "Возможный лишний перенос строки внутри предложения", flatSample
    End If

    multiLine = 0
    If docLineStats.Exists(docCode) Then
        Set stats = docLineStats(docCode)
        multiLine = CLng(stats("multiLine"))
    End If
    If lineCount = 1 And multiLine >= 3 Then
        Call TrackMark(recCounts, recExamples, "fix_desc_missing_group", "Стр. " & rowNum & ": " & arrLines(0))
        IssueAdd issues, levelCounts, rowNum, True, "ПРЕД", "Описание", docCode, rateCode, "Только 1 уровень описания (возможно, потеряна группа работ)", arrLines(0)
    End If

    If lineCount > 4 Or HasUnbalancedQuotes(trimmed) Then
        Call TrackMark(recCounts, recExamples, "manual_desc_review", "Стр. " & rowNum & ": " & flatSample)
        If lineCount > 4 Then IssueAdd issues, levelCounts, rowNum, True, "ПРЕД", "Описание", docCode, rateCode, "Более 4 строк в описании (проверьте на залипание позиций)", flatSample
        If HasUnbalancedQuotes(trimmed) Then IssueAdd issues, levelCounts, rowNum, True, "ПРЕД", "Описание", docCode, rateCode, "Нечётное число или незакрытые кавычки (возможно, обрезана строка)", flatSample
    End If
End Sub

' ==================== АВТОИСПРАВЛЕНИЯ ====================

Public Function ApplyAuditRecommendations(ByVal ws As Worksheet, ByVal recIds As Collection) As Object
    Dim selected As Object, id As Variant, sheetName As String, isTk As Boolean
    Dim lastRow As Long, vals As Variant, outVals() As Variant
    Dim i As Long, r As Long, c As Long, changedRows As Long, headerChanged As Boolean
    Dim noisePats As Variant, docMultiCount As Object, firstGroupByDoc As Object, lastGroupByDoc As Object
    Dim docsCounts As Object, rawRow() As Variant, dispRow() As Variant
    Dim numFmt As String, formatted As Boolean, tkChanged As Long
    Dim newRow As Variant, colNum As Variant, rateCode As String, desc As String, docCode As String
    Dim title As String, section As String, discipline As String, kitMark As String, rev As String, unit As String
    Dim qty As Variant, meta As BoqMeta, normRate As String, normUnit As String, parsedQ As Variant
    Dim finalDesc As String, rawSection As Variant, rawRev As Variant
    Dim headers As Variant, j As Long, arrTmp() As Variant, tkVals As Variant
    Dim result As Object, auditRes As Object, expected As Variant

    sheetName = ws.Name
    isTk = IsTkSheet(sheetName)
    Set selected = CreateObject("Scripting.Dictionary")
    For Each id In recIds
        selected(CStr(id)) = True
    Next id
    Set result = CreateObject("Scripting.Dictionary")

    If isTk Then
        If Not selected.Exists("fix_number_format") Then
            Err.Raise vbObjectError + 1020, "ВОР/УЗК", "Автоисправление доступно только для стандартных листов ВОР (не TK)."
        End If
        lastRow = GetLastRow(ws)
        tkChanged = 0
        If lastRow >= 6 Then
            ws.Range("F1").HorizontalAlignment = xlRight
            ws.Range("F1").NumberFormat = "General"
        End If
        If lastRow >= 7 Then
            tkVals = GetRangeValues2D(ws, 7, 6, lastRow, 6)
            Dim tkNum() As Variant
            ReDim tkNum(1 To lastRow - 6, 1 To 1)
            For i = 1 To lastRow - 6
                If Not IsNumericRaw(tkVals(i, 1)) And Len(CellText(tkVals(i, 1))) > 0 Then
                    parsedQ = ParseBoqNumber(tkVals(i, 1))
                    If Not IsNull(parsedQ) Then tkNum(i, 1) = parsedQ Else tkNum(i, 1) = tkVals(i, 1)
                Else
                    tkNum(i, 1) = tkVals(i, 1)
                End If
            Next i
            ws.Range(ws.Cells(7, 6), ws.Cells(lastRow, 6)).Value = tkNum
            ws.Range(ws.Cells(7, 6), ws.Cells(lastRow, 6)).HorizontalAlignment = xlRight
            ws.Range(ws.Cells(7, 6), ws.Cells(lastRow, 6)).NumberFormat = "General"
            tkChanged = lastRow - 6
        End If
        result("appliedCount") = recIds.Count
        result("changedRows") = tkChanged
        result("headerChanged") = False
        result("formattingApplied") = True
        Set result("audit") = AuditSheetForSidebar(ws.Parent, sheetName)
        Set ApplyAuditRecommendations = result
        Exit Function
    End If

    lastRow = GetLastRow(ws)
    If lastRow < 1 Then Err.Raise vbObjectError + 1021, "ВОР/УЗК", "Лист пуст."
    vals = GetRangeValues2D(ws, 1, 1, lastRow, 11)
    headers = BoqHeaders()
    headerChanged = False
    ReDim outVals(1 To lastRow, 1 To 11)
    For c = 1 To 11
        outVals(1, c) = vals(1, c)
    Next c
    If selected.Exists("fix_headers") Then
        For c = 1 To 11
            If TrimJS(CellText(vals(1, c))) <> CStr(headers(c - 1)) Then
                headerChanged = True
                outVals(1, c) = CStr(headers(c - 1))
            End If
        Next c
    End If

    noisePats = GetDescNoiseRegexList()
    Set docMultiCount = CreateObject("Scripting.Dictionary"): docMultiCount.CompareMode = 1
    Set firstGroupByDoc = CreateObject("Scripting.Dictionary"): firstGroupByDoc.CompareMode = 1
    Set lastGroupByDoc = CreateObject("Scripting.Dictionary"): lastGroupByDoc.CompareMode = 1
    For r = 2 To lastRow
        docCode = TrimJS(CellText(vals(r, 4)))
        desc = CellText(vals(r, 3))
        If Len(docCode) > 0 Then
            Dim segs As Variant, segCount As Long, ln As String, firstSeg As String
            segs = SplitLines(desc)
            segCount = 0
            firstSeg = ""
            For j = LBound(segs) To UBound(segs)
                ln = TrimJS(CStr(segs(j)))
                If Len(ln) > 0 Then
                    If segCount = 0 Then firstSeg = ln
                    segCount = segCount + 1
                End If
            Next j
            If segCount >= 2 Then
                If Not docMultiCount.Exists(docCode) Then docMultiCount(docCode) = 0
                docMultiCount(docCode) = CLng(docMultiCount(docCode)) + 1
                If Not firstGroupByDoc.Exists(docCode) Then firstGroupByDoc(docCode) = firstSeg
            End If
        End If
    Next r

    For r = 2 To lastRow
        Dim rowChanged As Boolean
        rowChanged = False
        If selected.Exists("fix_numbering") Then
            colNum = r - 1
            If Not IsNumericRaw(vals(r, 1)) Or CDbl(vals(r, 1)) <> (r - 1) Then rowChanged = True
        Else
            colNum = vals(r, 1)
        End If
        rateCode = TrimJS(CellText(vals(r, 2)))
        desc = CellText(vals(r, 3))
        docCode = TrimJS(CellText(vals(r, 4)))
        title = TrimJS(CellText(vals(r, 5)))
        rawSection = vals(r, 6)
        section = TrimJS(CellText(rawSection))
        discipline = TrimJS(CellText(vals(r, 7)))
        kitMark = TrimJS(CellText(vals(r, 8)))
        rawRev = vals(r, 9)
        rev = TrimJS(CellText(rawRev))
        unit = TrimJS(CellText(vals(r, 10)))
        qty = vals(r, 11)

        If selected.Exists("fix_rate_codes") And Len(rateCode) > 0 Then
            normRate = NormalizeRateCode(rateCode)
            If normRate <> rateCode Then rateCode = normRate: rowChanged = True
        End If
        If selected.Exists("fix_units") And Len(unit) > 0 Then
            normUnit = NormalizeUnit(unit)
            If normUnit <> unit Then unit = normUnit: rowChanged = True
        End If
        If selected.Exists("fix_leading_zeros") Then
            meta = ExtractBoqMetaFromDocCode(docCode, sheetName)
            If Len(title) = 0 And Len(meta.Title) > 0 Then title = meta.Title: rowChanged = True
            If Len(section) = 0 And Len(meta.Section) > 0 Then section = meta.Section: rowChanged = True
            If Len(discipline) = 0 And Len(meta.Discipline) > 0 Then discipline = meta.Discipline: rowChanged = True
            If Len(kitMark) = 0 And Len(meta.KitMark) > 0 Then kitMark = meta.KitMark: rowChanged = True
            If Len(section) > 0 And ReMatch(section, "^\d{1,2}$", False) Then
                section = PadLeft(section, 3, "0"): rowChanged = True
            ElseIf Len(section) > 0 And IsNumericRaw(rawSection) Then
                If ReMatch(section, "^\d+$", False) And Len(section) < 3 Then section = PadLeft(section, 3, "0")
                rowChanged = True
            End If
            If Len(rev) > 0 And ReMatch(rev, "^\d$", False) Then
                rev = FormatRevision(rev): rowChanged = True
            ElseIf Len(rev) > 0 And IsNumericRaw(rawRev) Then
                rev = FormatRevision(rev): rowChanged = True
            End If
        End If
        If (selected.Exists("fix_numbers") Or selected.Exists("fix_number_format")) And Not IsNumericRaw(qty) Then
            parsedQ = ParseBoqNumber(qty)
            If Not IsNull(parsedQ) Then qty = parsedQ: rowChanged = True
        End If

        finalDesc = ApplyDescFixes(desc, docCode, selected, noisePats, docMultiCount, firstGroupByDoc, lastGroupByDoc)
        If finalDesc <> desc Then rowChanged = True

        If rowChanged Then changedRows = changedRows + 1
        outVals(r, 1) = colNum
        outVals(r, 2) = rateCode
        outVals(r, 3) = finalDesc
        outVals(r, 4) = docCode
        outVals(r, 5) = title
        outVals(r, 6) = section
        outVals(r, 7) = discipline
        outVals(r, 8) = kitMark
        outVals(r, 9) = rev
        outVals(r, 10) = unit
        outVals(r, 11) = qty
    Next r

    If changedRows > 0 Or headerChanged Then
        If lastRow > 1 Then
            SetTextFormats ws, 2, lastRow - 1, Array(2, 4, 5, 6, 9)
            ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 1)).NumberFormat = "0"
            ws.Range(ws.Cells(2, 11), ws.Cells(lastRow, 11)).NumberFormat = "General"
        End If
        ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, 11)).Value = outVals
    End If

    formatted = False
    If selected.Exists("fix_number_format") And lastRow > 1 Then
        ws.Range(ws.Cells(2, 11), ws.Cells(lastRow, 11)).HorizontalAlignment = xlRight
        ws.Range(ws.Cells(2, 11), ws.Cells(lastRow, 11)).NumberFormat = "General"
        formatted = True
        If changedRows = 0 Then changedRows = lastRow - 1
    End If
    If selected.Exists("fix_formatting") Or selected.Exists("fix_headers") Then
        FormatBoqSheet ws
        formatted = True
    End If

    result("appliedCount") = recIds.Count
    result("changedRows") = changedRows
    result("headerChanged") = headerChanged
    result("formattingApplied") = formatted
    Set result("audit") = AuditSheetForSidebar(ws.Parent, sheetName)
    Set ApplyAuditRecommendations = result
End Function

Public Sub SetTextFormats(ByVal ws As Worksheet, ByVal startRow As Long, ByVal numRows As Long, ByVal cols As Variant)
    Dim i As Long
    For i = LBound(cols) To UBound(cols)
        ws.Range(ws.Cells(startRow, CLng(cols(i))), ws.Cells(startRow + numRows - 1, CLng(cols(i)))).NumberFormat = "@"
    Next i
End Sub

Public Function ApplyDescFixes(ByVal desc As String, ByVal docCode As String, ByVal selected As Object, ByVal noiseRegexList As Variant, ByVal docMultiCount As Object, ByVal firstGroupByDoc As Object, ByVal lastGroupByDoc As Object) As String
    Dim newDesc As String, lines As Variant, cols As Collection, i As Long, ln As String
    Dim filtered As Collection, uniq As Collection, seen As Object, key As String
    Dim mergedCol As Collection, lastLine As String, fallbackGroup As String
    Dim lineCount As Long

    newDesc = desc
    If selected.Exists("fix_desc_clean") Then
        newDesc = NormalizeDescSlashes(CleanBoqText(newDesc))
        newDesc = ReReplace(newDesc, "^\s*/+\s*", "", False)
        newDesc = ReReplace(newDesc, "\s*/+\s*$", "", False)
        newDesc = TrimJS(newDesc)
    End If

    If selected.Exists("fix_desc_noise") Then
        newDesc = ReReplace(ReReplace(newDesc, "_x000D_", vbLf, True), vbCr, "", False)
    End If
    lines = SplitLines(newDesc)
    Set cols = New Collection
    For i = LBound(lines) To UBound(lines)
        ln = TrimJS(CStr(lines(i)))
        If Len(ln) > 0 Then cols.Add ln
    Next i

    If selected.Exists("fix_desc_noise") And cols.Count > 0 Then
        Set filtered = New Collection
        For i = 1 To cols.Count
            If Not IsDescLineNoise(CStr(cols(i))) Then filtered.Add CStr(cols(i))
        Next i
        If filtered.Count > 0 Then
            Set cols = New Collection
            For i = 1 To filtered.Count: cols.Add CStr(filtered(i)): Next i
        End If
    End If

    If selected.Exists("fix_desc_dedup_lines") And cols.Count > 1 Then
        Set uniq = New Collection
        Set seen = CreateObject("Scripting.Dictionary")
        seen.CompareMode = 1
        For i = 1 To cols.Count
            ln = CStr(cols(i))
            key = LCase$(ReReplace(ln, "\s+", " "))
            If Not seen.Exists(key) Then
                seen.Add key, True
                uniq.Add ln
            End If
        Next i
        Set cols = uniq
    End If

    If selected.Exists("fix_desc_broken_lines") And cols.Count > 1 Then
        Set mergedCol = New Collection
        mergedCol.Add CStr(cols(1))
        For i = 2 To cols.Count
            ln = CStr(cols(i))
            If IsBrokenSentenceContinuation(ln) Then
                lastLine = CStr(mergedCol(mergedCol.Count)) & " " & ln
                mergedCol.Remove mergedCol.Count
                mergedCol.Add lastLine
            Else
                mergedCol.Add ln
            End If
        Next i
        Set cols = mergedCol
    End If

    If Len(docCode) > 0 Then
        If lastGroupByDoc.Exists(docCode) Then fallbackGroup = CStr(lastGroupByDoc(docCode))
        If Len(fallbackGroup) = 0 And firstGroupByDoc.Exists(docCode) Then fallbackGroup = CStr(firstGroupByDoc(docCode))
    End If

    lineCount = cols.Count
    If lineCount >= 2 And Len(docCode) > 0 Then
        lastGroupByDoc(docCode) = CStr(cols(1))
    ElseIf selected.Exists("fix_desc_missing_group") And lineCount = 1 And Len(docCode) > 0 Then
        If docMultiCount.Exists(docCode) Then
            If CLng(docMultiCount(docCode)) >= 3 And Len(fallbackGroup) > 0 Then
                If LCase$(CStr(cols(1))) <> LCase$(fallbackGroup) Then
                    Dim newCols As Collection
                    Set newCols = New Collection
                    newCols.Add fallbackGroup
                    newCols.Add CStr(cols(1))
                    Set cols = newCols
                End If
            End If
        End If
    End If
    ApplyDescFixes = JoinCollection(cols, vbLf)
End Function

' ==================== МАССОВЫЕ ИСПРАВЛЕНИЯ ====================

Public Sub ApplyBulkUnitsAndRateCodesFixMacro()
    Dim wb As Workbook, dataSheets As Collection, ws As Worksheet
    Dim sheetsUpdated As Long, totalRate As Long, totalUnits As Long, i As Long, j As Long
    Dim isTk As Boolean, lastRow As Long, dataStart As Long, numRows As Long
    Dim rateCol As Long, unitCol As Long, rateVals As Variant, unitVals As Variant
    Dim oldRate As String, newRate As String, oldUnit As String, newUnit As String
    Dim rateChanged As Long, unitChanged As Long, msg As String

    Set wb = ActiveTargetWorkbook()
    Set dataSheets = GetDataSheetsCollection(wb)
    If dataSheets.Count = 0 Then UiMsg "Нет выгруженных листов ВОР для исправления.", vbInformation, "ВОР / УЗК": Exit Sub
    On Error GoTo EH
    Application.ScreenUpdating = False
    For Each ws In dataSheets
        isTk = IsTkSheet(ws.Name)
        dataStart = IIf(isTk, 7, 2)
        rateCol = IIf(isTk, 4, 2)
        unitCol = IIf(isTk, 12, 10)
        lastRow = GetLastRow(ws)
        If lastRow >= dataStart Then
            numRows = lastRow - dataStart + 1
            rateVals = GetRangeValues2D(ws, dataStart, rateCol, lastRow, rateCol)
            unitVals = GetRangeValues2D(ws, dataStart, unitCol, lastRow, unitCol)
            rateChanged = 0: unitChanged = 0
            For i = 1 To numRows
                oldRate = TrimJS(CellText(rateVals(i, 1)))
                If Len(oldRate) > 0 Then
                    newRate = NormalizeRateCode(oldRate)
                    If newRate <> oldRate Then rateChanged = rateChanged + 1
                    rateVals(i, 1) = newRate
                End If
                oldUnit = TrimJS(CellText(unitVals(i, 1)))
                If Len(oldUnit) > 0 Then
                    newUnit = NormalizeUnit(oldUnit)
                    If newUnit <> oldUnit Then unitChanged = unitChanged + 1
                    unitVals(i, 1) = newUnit
                End If
            Next i
            If rateChanged > 0 Then
                ws.Range(ws.Cells(dataStart, rateCol), ws.Cells(lastRow, rateCol)).NumberFormat = "@"
                ws.Range(ws.Cells(dataStart, rateCol), ws.Cells(lastRow, rateCol)).Value = rateVals
            End If
            If unitChanged > 0 Then
                ws.Range(ws.Cells(dataStart, unitCol), ws.Cells(lastRow, unitCol)).NumberFormat = "@"
                ws.Range(ws.Cells(dataStart, unitCol), ws.Cells(lastRow, unitCol)).Value = unitVals
            End If
            If rateChanged > 0 Or unitChanged > 0 Then
                sheetsUpdated = sheetsUpdated + 1
                totalRate = totalRate + rateChanged
                totalUnits = totalUnits + unitChanged
            End If
        End If
    Next ws
    Application.ScreenUpdating = True
    UiMsg "Массовое исправление завершено!" & vbCrLf & _
        "Проверено листов: " & dataSheets.Count & vbCrLf & _
        "Обновлено листов: " & sheetsUpdated & vbCrLf & _
        "Исправлено кодов расценок: " & totalRate & vbCrLf & _
        "Нормализовано ед. изм.: " & totalUnits, vbInformation, "ВОР / УЗК"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    UiMsg "Ошибка массового исправления: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub

Public Sub ApplyBulkNumberFormatFixMacro()
    Dim wb As Workbook, dataSheets As Collection, ws As Worksheet
    Dim sheetsUpdated As Long, cellsConverted As Long, i As Long
    Dim isTk As Boolean, lastRow As Long, numRows As Long, vals As Variant, arr() As Variant
    Dim parsed As Variant, changed As Boolean

    Set wb = ActiveTargetWorkbook()
    Set dataSheets = GetDataSheetsCollection(wb)
    If dataSheets.Count = 0 Then UiMsg "Нет выгруженных листов ВОР для исправления формата чисел.", vbInformation, "ВОР / УЗК": Exit Sub
    On Error GoTo EH
    Application.ScreenUpdating = False
    For Each ws In dataSheets
        isTk = IsTkSheet(ws.Name)
        lastRow = GetLastRow(ws)
        If isTk Then
            If lastRow >= 6 Then ws.Range("F1").NumberFormat = "General": ws.Range("F1").HorizontalAlignment = xlRight
            If lastRow >= 7 Then
                numRows = lastRow - 6
                vals = GetRangeValues2D(ws, 7, 6, lastRow, 6)
                ReDim arr(1 To numRows, 1 To 1)
                changed = False
                For i = 1 To numRows
                    arr(i, 1) = vals(i, 1)
                    If Not IsNumericRaw(vals(i, 1)) And Len(CellText(vals(i, 1))) > 0 Then
                        parsed = ParseBoqNumber(vals(i, 1))
                        If Not IsNull(parsed) Then arr(i, 1) = parsed: changed = True: cellsConverted = cellsConverted + 1
                    End If
                Next i
                If changed Then ws.Range(ws.Cells(7, 6), ws.Cells(lastRow, 6)).Value = arr
                ws.Range(ws.Cells(7, 6), ws.Cells(lastRow, 6)).HorizontalAlignment = xlRight
                ws.Range(ws.Cells(7, 6), ws.Cells(lastRow, 6)).NumberFormat = "General"
                sheetsUpdated = sheetsUpdated + 1
            End If
        ElseIf lastRow >= 2 And GetLastCol(ws) >= 11 Then
            numRows = lastRow - 1
            vals = GetRangeValues2D(ws, 2, 11, lastRow, 11)
            ReDim arr(1 To numRows, 1 To 1)
            changed = False
            For i = 1 To numRows
                arr(i, 1) = vals(i, 1)
                If Not IsNumericRaw(vals(i, 1)) And Len(CellText(vals(i, 1))) > 0 Then
                    parsed = ParseBoqNumber(vals(i, 1))
                    If Not IsNull(parsed) Then arr(i, 1) = parsed: changed = True: cellsConverted = cellsConverted + 1
                End If
            Next i
            If changed Then ws.Range(ws.Cells(2, 11), ws.Cells(lastRow, 11)).Value = arr
            ws.Range(ws.Cells(2, 11), ws.Cells(lastRow, 11)).HorizontalAlignment = xlRight
            ws.Range(ws.Cells(2, 11), ws.Cells(lastRow, 11)).NumberFormat = "General"
            sheetsUpdated = sheetsUpdated + 1
        End If
    Next ws
    Application.ScreenUpdating = True
    UiMsg "Формат чисел обновлён (1332 / 1332,43)!" & vbCrLf & _
        "Проверено листов: " & dataSheets.Count & vbCrLf & _
        "Обновлено листов: " & sheetsUpdated & vbCrLf & _
        "Преобразовано из текста: " & cellsConverted, vbInformation, "ВОР / УЗК"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    UiMsg "Ошибка формата чисел: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub

' ==================== ГЛУБОКАЯ СВЕРКА С ИСХОДНЫМИ .XLSX ====================

Public Sub RunDeepTotalsAuditActiveSheetMacro()
    Dim ws As Worksheet, wb As Workbook, sheetName As String
    Dim folderMap As Object, folderPath As String, res As Object
    Set wb = ActiveTargetWorkbook()
    Set ws = ActiveTargetSheet()
    sheetName = ws.Name
    If IsServiceSheetName(sheetName) Then
        UiMsg "Переключитесь на лист с выгруженным разделом ВОР (например, ACL, AOV, APT, KM, PT, TK).", vbInformation, "ВОР / УЗК"
        Exit Sub
    End If
    Set folderMap = GetSettingsFolderMap(wb)
    If Not folderMap.Exists(sheetName) Then
        UiMsg "Для листа «" & sheetName & "» не найдена папка на листе «" & CONFIG_SETTINGS_SHEET_NAME & "». Сначала обновите список папок.", vbExclamation, "ВОР / УЗК"
        Exit Sub
    End If
    folderPath = CStr(folderMap(sheetName))
    On Error GoTo EH
    Application.ScreenUpdating = False
    Set res = CompareSheetWithFolder(ws, sheetName, folderPath)
    WriteDeepTotalsSheet wb, res("reportRows")
    Application.ScreenUpdating = True
    ClearStatus
    UiMsg "Глубокая сверка листа «" & sheetName & "» завершена." & vbCrLf & _
        "Проверено файлов: " & res("filesCount") & vbCrLf & _
        "Расхождений по расценкам: " & res("mismatches") & vbCrLf & _
        "Отчёт на листе «" & AUDIT_DEEP_SHEET_NAME & "».", vbInformation, "ВОР / УЗК"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    ClearStatus
    UiMsg "Ошибка глубокой сверки: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub

Public Function CompareSheetWithFolder(ByVal ws As Worksheet, ByVal sheetName As String, ByVal folderPath As String) As Object
    Dim sheetAgg As Object, files As Collection, paths As Variant
    Dim reportRows As Collection, mismatches As Long, i As Long, fIdx As Long
    Dim filePath As String, fileName As String, docCode As String
    Dim src As Object, srcRates As Object, expDoc As Object, allRates As Object, rateKeys As Variant
    Dim rc As String, expItem As Object, srcItem As Object, expQty As Double, srcQty As Double
    Dim unit As String, diff As Double, status As String, fileExpSum As Double, itogoDiff As Double
    Dim res As Object, k As Variant

    Set sheetAgg = AggregateSheetTotalsByRate(ws, sheetName)
    Set files = New Collection
    CollectXlsxFilesRecursive folderPath, files
    paths = CollectionToArray(files)
    If files.Count > 0 Then paths = SortPathsByFileName(paths)
    Set reportRows = New Collection
    mismatches = 0

    For fIdx = LBound(paths) To UBound(paths)
        filePath = CStr(paths(fIdx))
        fileName = GetFileNameFromPath(filePath)
        docCode = ExtractDocCodeFromFileName(fileName)
        If Len(docCode) = 0 Then docCode = fileName
        SetStatus "Сверка: " & fileName
        On Error GoTo FileErr
        Set src = ExtractSourceTotalsFromExcel(filePath)
        Set srcRates = src("totalsByRate")
        If sheetAgg.Exists(docCode) Then Set expDoc = sheetAgg(docCode) Else Set expDoc = CreateObject("Scripting.Dictionary")
        Set allRates = CreateObject("Scripting.Dictionary")
        For Each k In srcRates.Keys: allRates(CStr(k)) = True: Next k
        For Each k In expDoc.Keys: allRates(CStr(k)) = True: Next k
        rateKeys = SortStrings(DictKeysArray(allRates))
        If allRates.Count = 0 Then
            reportRows.Add Array(sheetName, fileName, docCode, "—", "—", 0, 0, 0, 0, 0, "ПРЕД: Нет расценок")
            GoTo NextFile
        End If
        fileExpSum = 0
        For i = LBound(rateKeys) To UBound(rateKeys)
            rc = CStr(rateKeys(i))
            Set expItem = Nothing: Set srcItem = Nothing
            If expDoc.Exists(rc) Then Set expItem = expDoc(rc)
            If srcRates.Exists(rc) Then Set srcItem = srcRates(rc)
            If Not expItem Is Nothing Then expQty = CDbl(expItem("qty")) Else expQty = 0
            If Not srcItem Is Nothing Then srcQty = CDbl(srcItem("qty")) Else srcQty = 0
            unit = ""
            If Not expItem Is Nothing Then unit = CStr(expItem("unit"))
            If Len(unit) = 0 And Not srcItem Is Nothing Then unit = CStr(srcItem("unit"))
            diff = expQty - srcQty
            fileExpSum = fileExpSum + expQty
            status = "OK"
            If Abs(diff) > 0.01 Then status = "РАСХОЖДЕНИЕ": mismatches = mismatches + 1
            Dim expRows As Long, srcRows As Long
            If Not expItem Is Nothing Then expRows = CLng(expItem("rows")) Else expRows = 0
            If Not srcItem Is Nothing Then srcRows = CLng(srcItem("rows")) Else srcRows = 0
            reportRows.Add Array(sheetName, fileName, docCode, rc, unit, expRows, srcRows, Round4(expQty), Round4(srcQty), Round4(diff), status)
        Next i
        If CLng(src("itogoBlocks")) > 0 And Abs(fileExpSum - CDbl(src("itogoSum"))) > 0.01 Then
            itogoDiff = Round4(fileExpSum - CDbl(src("itogoSum")))
            reportRows.Add Array(sheetName, fileName, docCode, "ИТОГО (файл)", "—", 0, src("itogoBlocks"), Round4(fileExpSum), Round4(src("itogoSum")), itogoDiff, "ПРЕД: Сверка с «Итого»")
        End If
NextFile:
        On Error GoTo 0
        GoTo ContinueLoop
FileErr:
        mismatches = mismatches + 1
        reportRows.Add Array(sheetName, fileName, docCode, "—", "—", 0, 0, 0, 0, 0, "ОШИБКА: " & Err.Description)
        Resume ContinueLoop
ContinueLoop:
    Next fIdx

    Set res = CreateObject("Scripting.Dictionary")
    res("filesCount") = files.Count
    res("mismatches") = mismatches
    Set res("reportRows") = reportRows
    Set CompareSheetWithFolder = res
End Function

Public Function SortPathsByFileName(ByVal paths As Variant) As Variant
    Dim i As Long, j As Long, tmp As String, ni As String, nj As String
    For i = LBound(paths) To UBound(paths) - 1
        For j = i + 1 To UBound(paths)
            ni = GetFileNameFromPath(CStr(paths(i)))
            nj = GetFileNameFromPath(CStr(paths(j)))
            If StrComp(nj, ni, vbTextCompare) < 0 Then
                tmp = CStr(paths(i)): paths(i) = paths(j): paths(j) = tmp
            End If
        Next j
    Next i
    SortPathsByFileName = paths
End Function

Public Function AggregateSheetTotalsByRate(ByVal ws As Worksheet, ByVal sheetName As String) As Object
    Dim agg As Object, isTk As Boolean, startRow As Long, numCols As Long
    Dim rateCol As Long, docCol As Long, unitCol As Long, qtyCol As Long
    Dim lastRow As Long, vals As Variant, i As Long, r As Long
    Dim rate As String, doc As String, unit As String, qty As Double
    Dim docDict As Object, rateDict As Object, rawQty As Variant, parsed As Variant

    Set agg = CreateObject("Scripting.Dictionary")
    agg.CompareMode = 1
    isTk = IsTkSheet(sheetName)
    If isTk Then
        startRow = 7: numCols = 12: rateCol = 4: docCol = 8: unitCol = 12: qtyCol = 6
    Else
        startRow = 2: numCols = 11: rateCol = 2: docCol = 4: unitCol = 10: qtyCol = 11
    End If
    lastRow = GetLastRow(ws)
    If lastRow < startRow Then
        Set AggregateSheetTotalsByRate = agg
        Exit Function
    End If
    vals = GetRangeValues2D(ws, startRow, 1, lastRow, numCols)
    For i = 1 To lastRow - startRow + 1
        rate = TrimJS(CellText(vals(i, rateCol)))
        doc = TrimJS(CellText(vals(i, docCol)))
        unit = TrimJS(CellText(vals(i, unitCol)))
        rawQty = vals(i, qtyCol)
        If IsNumericRaw(rawQty) Then
            qty = CDbl(rawQty)
        Else
            parsed = ParseBoqNumber(rawQty)
            If Not IsNull(parsed) Then qty = CDbl(parsed) Else qty = 0
        End If
        If Not agg.Exists(doc) Then
            Set docDict = CreateObject("Scripting.Dictionary")
            docDict.CompareMode = 1
            Set agg(doc) = docDict
        End If
        Set docDict = agg(doc)
        If Not docDict.Exists(rate) Then
            Set rateDict = CreateObject("Scripting.Dictionary")
            rateDict("qty") = 0#: rateDict("rows") = 0: rateDict("unit") = unit
            Set docDict(rate) = rateDict
        End If
        Set rateDict = docDict(rate)
        rateDict("qty") = CDbl(rateDict("qty")) + qty
        rateDict("rows") = CLng(rateDict("rows")) + 1
        If Len(CStr(rateDict("unit"))) = 0 And Len(unit) > 0 Then rateDict("unit") = unit
    Next i
    Set AggregateSheetTotalsByRate = agg
End Function

Public Function ExtractSourceTotalsFromExcel(ByVal filePath As String) As Object
    Dim wb As Workbook, ws As Worksheet, state As Object, totals As Object
    Dim lastRow As Long, lastCol As Long, vals As Variant
    Set state = CreateObject("Scripting.Dictionary")
    Set totals = CreateObject("Scripting.Dictionary")
    totals.CompareMode = 1
    Set state("totalsByRate") = totals
    state("itogoSum") = 0#
    state("itogoBlocks") = 0

    Application.ScreenUpdating = False
    On Error GoTo EH
    Set wb = Application.Workbooks.Open(Filename:=filePath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False, IgnoreReadOnlyRecommended:=True)
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            lastRow = GetLastRow(ws): lastCol = GetLastCol(ws)
            If lastRow >= 1 And lastCol >= 1 Then
                vals = GetRangeValues2D(ws, 1, 1, lastRow, lastCol)
                ScanExcelSheetTotals vals, state
            End If
        End If
    Next ws
    wb.Close SaveChanges:=False
    Set ExtractSourceTotalsFromExcel = state
    Exit Function
EH:
    Dim msg As String
    msg = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise vbObjectError + 1030, "ВОР/УЗК", msg
End Function

Public Sub ScanExcelSheetTotals(ByVal rows As Variant, ByVal state As Object)
    Dim totals As Object, itogoSum As Double, itogoBlocks As Long
    Dim rateCol As Long, unitCol As Long, r As Long, c As Long, ubR As Long, ubC As Long
    Dim rowVals() As Variant, cells() As CellInfo, n As Long
    Dim joined As String, i As Long, rateItemIdx As Long, totalLabelIdx As Long
    Dim totalLabelCol As Long, totalVal As Variant, qty As Variant, unitText As String
    Dim rateCode As String, parsed As Variant, rateDict As Object, j As Long
    Dim foundRate As Boolean, cand As Variant, foundUnit As Boolean

    Set totals = state("totalsByRate")
    itogoSum = CDbl(state("itogoSum"))
    itogoBlocks = CLng(state("itogoBlocks"))
    rateCol = -1: unitCol = -1
    ubR = UBound(rows, 1): ubC = UBound(rows, 2)
    For r = 1 To ubR
        ReDim rowVals(0 To ubC - 1)
        For c = 1 To ubC
            rowVals(c - 1) = rows(r, c)
        Next c
        n = ExtractNonEmptyForScan(rowVals, cells)
        If n = 0 Then GoTo NextRow
        joined = ""
        For i = 0 To n - 1
            If i > 0 Then joined = joined & " "
            joined = joined & cells(i).Flat
        Next i
        If InStr(1, joined, "Код расценки прайс-листа", vbBinaryCompare) > 0 Or InStr(1, joined, "Код расценки прайс-листа", vbTextCompare) > 0 Then
            For i = 0 To n - 1
                If ReMatch(cells(i).Flat, "Код расценки", True) Then rateCol = cells(i).Col
                If ReMatch(cells(i).Flat, "ЕД\.?\s*ИЗМ", True) Then unitCol = cells(i).Col
            Next i
            GoTo NextRow
        End If
        totalLabelIdx = -1
        For i = 0 To n - 1
            If cells(i).Flat = "Итого" Then totalLabelIdx = i: Exit For
        Next i
        If totalLabelIdx >= 0 Then
            totalLabelCol = cells(totalLabelIdx).Col
            For i = n - 1 To 0 Step -1
                If cells(i).Col <= totalLabelCol Then Exit For
                parsed = ParseBoqNumber(cells(i).Val)
                If Not IsNull(parsed) Then
                    itogoSum = itogoSum + CDbl(parsed)
                    itogoBlocks = itogoBlocks + 1
                    Exit For
                End If
            Next i
            GoTo NextRow
        End If

        rateItemIdx = -1
        If rateCol <> -1 Then
            For i = 0 To n - 1
                If cells(i).Col = rateCol And IsSrcRateCode(cells(i).Flat) Then rateItemIdx = i: Exit For
            Next i
            If rateItemIdx = -1 Then
                For i = 0 To n - 1
                    If Abs(cells(i).Col - rateCol) <= 2 And IsSrcRateCode(cells(i).Flat) Then rateItemIdx = i: Exit For
                Next i
            End If
        End If
        If rateItemIdx = -1 Then
            For i = 0 To n - 1
                If IsSrcRateCode(cells(i).Flat) Then rateItemIdx = i: Exit For
            Next i
        End If
        If rateItemIdx = -1 Then GoTo NextRow

        qty = Null
        For i = n - 1 To 0 Step -1
            If cells(i).Col <= cells(rateItemIdx).Col Then Exit For
            parsed = ParseBoqNumber(cells(i).Val)
            If Not IsNull(parsed) Then qty = parsed: Exit For
        Next i
        If IsNull(qty) Then GoTo NextRow

        unitText = ""
        foundUnit = False
        If unitCol <> -1 Then
            For i = 0 To n - 1
                If cells(i).Col > cells(rateItemIdx).Col And Abs(cells(i).Col - unitCol) <= 2 And IsSrcUnit(cells(i).Flat) Then
                    unitText = cells(i).Flat: foundUnit = True: Exit For
                End If
            Next i
        End If
        If Not foundUnit Then
            For i = 0 To n - 1
                If cells(i).Col > cells(rateItemIdx).Col And IsSrcUnit(cells(i).Flat) Then unitText = cells(i).Flat: Exit For
            Next i
        End If

        rateCode = NormalizeRateCode(cells(rateItemIdx).Flat)
        If Not totals.Exists(rateCode) Then
            Set rateDict = CreateObject("Scripting.Dictionary")
            rateDict("qty") = 0#: rateDict("rows") = 0: rateDict("unit") = unitText
            Set totals(rateCode) = rateDict
        End If
        Set rateDict = totals(rateCode)
        rateDict("qty") = CDbl(rateDict("qty")) + CDbl(qty)
        rateDict("rows") = CLng(rateDict("rows")) + 1
        If Len(CStr(rateDict("unit"))) = 0 And Len(unitText) > 0 Then rateDict("unit") = unitText
NextRow:
    Next r
    state("itogoSum") = itogoSum
    state("itogoBlocks") = itogoBlocks
End Sub

Private Function ExtractNonEmptyForScan(ByRef rowVals() As Variant, ByRef outCells() As CellInfo) As Long
    Dim c As Long, ub As Long, cnt As Long, rawVal As Variant, cleaned As String
    ub = UBound(rowVals)
    ReDim outCells(0 To ub)
    cnt = 0
    For c = 0 To ub
        rawVal = rowVals(c)
        cleaned = CleanBoqText(rawVal)
        If Len(cleaned) > 0 Then
            outCells(cnt).Col = c
            outCells(cnt).Val = rawVal
            outCells(cnt).Str = cleaned
            outCells(cnt).Flat = TrimJS(Replace(cleaned, vbLf, " "))
            cnt = cnt + 1
        End If
    Next c
    If cnt > 0 Then ReDim Preserve outCells(0 To cnt - 1) Else Erase outCells
    ExtractNonEmptyForScan = cnt
End Function

Private Function IsSrcRateCode(ByVal txt As String) As Boolean
    If ReMatch(txt, "^4137\.", False) Then Exit Function
    If ReMatch(txt, "^\d{4}[A-ZА-Я0-9]*\.[A-ZА-Я0-9._-]+\*?$", True) Then IsSrcRateCode = True: Exit Function
    If ReMatch(txt, "^\d{4}[A-ZА-Я0-9]$", True) Then IsSrcRateCode = True
End Function

Private Function IsSrcUnit(ByVal txt As String) As Boolean
    IsSrcUnit = ReMatch(txt, "^(шт\.?|шт\s*/\s*pcs|м²|м2|м³|м3|м\s*3|м\.?\s*п\.?|п\.?\s*м\.?|м\s*/\s*m|м|компл\.?|тонн|т|кг|фиксированная цена)$", True)
End Function

Public Sub WriteDeepTotalsSheet(ByVal wb As Workbook, ByVal rows As Collection)
    Dim ws As Worksheet, headers As Variant, arr As Variant, i As Long, st As String, bg As Long
    Set ws = GetOrCreateSheet(wb, AUDIT_DEEP_SHEET_NAME, 3)
    ws.Cells.Clear
    headers = Array("Лист", "Файл .xlsx", "Шифр документа", "Код расценки", "Ед. изм.", "Строк на листе", "Строк в .xlsx", "Сумма на листе", "Сумма в .xlsx", "Разница", "Статус")
    ws.Range(ws.Cells(1, 1), ws.Cells(1, 11)).Value = headers
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, 11))
        .Interior.Color = RGB(25, 107, 36): .Font.Color = RGB(255, 255, 255): .Font.Bold = True: .HorizontalAlignment = xlCenter
    End With
    If rows.Count > 0 Then
        arr = CollectionRowsTo2D(rows, 11)
        ws.Range(ws.Cells(2, 1), ws.Cells(1 + rows.Count, 11)).Value = arr
        For i = 1 To rows.Count
            st = CStr(arr(i, 11))
            If st = "OK" Then
                bg = RGB(230, 244, 234)
            ElseIf Left$(st, 4) = "ПРЕД" Then
                bg = RGB(254, 247, 224)
            Else
                bg = RGB(252, 232, 230)
            End If
            With ws.Cells(1 + i, 11)
                .Interior.Color = bg: .Font.Bold = True: .HorizontalAlignment = xlCenter
            End With
        Next i
        ws.Range(ws.Cells(2, 8), ws.Cells(1 + rows.Count, 10)).NumberFormat = "General"
    End If
    Dim widths As Variant
    widths = Array(90, 270, 250, 125, 95, 105, 105, 125, 125, 105, 190)
    For i = 0 To UBound(widths)
        ws.Columns(i + 1).ColumnWidth = widths(i) / 7.5
    Next i
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    ws.Range("A1").Select
    On Error GoTo 0
End Sub
