Attribute VB_Name = "modImport"
Option Explicit

Public Sub RefreshFoldersSettingsMacro()
    Dim wb As Workbook, ws As Worksheet, fso As Object, rootFolder As Object
    Dim subFolder As Object, folderNames() As String, folderPaths() As String, count As Long
    Dim i As Long, j As Long, nm As String, pth As String, tmp As String
    Dim existingChecked As Object, existingMeta As Object
    Dim oldSheet As Worksheet, oldLast As Long, oldVals As Variant
    Dim savedPdfPath As String, savedRoot As String, rootPath As String
    Dim isExcluded As Boolean, files As Collection, filesCount As Long
    Dim existingSheet As Worksheet, headerRows As Long, dataRows As Long
    Dim status As String, rowsCount As Variant, updatedAt As Variant, checked As Boolean
    Dim rows As Collection, prev As Object, prevMeta As Object
    Dim headers As Variant, arr As Variant, widths As Variant

    On Error GoTo EH
    Set wb = ActiveTargetWorkbook()
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set oldSheet = GetSheet(wb, CONFIG_SETTINGS_SHEET_NAME)
    savedPdfPath = ""
    savedRoot = ""
    Set existingChecked = CreateObject("Scripting.Dictionary"): existingChecked.CompareMode = 1
    Set existingMeta = CreateObject("Scripting.Dictionary"): existingMeta.CompareMode = 1

    If Not oldSheet Is Nothing Then
        savedPdfPath = TrimJS(CStr(oldSheet.Range("J1").Value))
        savedRoot = TrimJS(CStr(oldSheet.Range("M1").Value))
        If Len(savedRoot) = 0 Then savedRoot = TrimJS(CStr(oldSheet.Range("C1").Value))
        oldLast = GetLastRow(oldSheet)
        If oldLast >= 2 Then
            If oldSheet.Cells(1, 3).Value = "ID папки" Then
                ' старый формат Google-таблицы: путь лежал в столбце C
            End If
            oldVals = GetRangeValues2D(oldSheet, 2, 1, oldLast, 7)
            For i = 1 To UBound(oldVals, 1)
                nm = TrimJS(CellText(oldVals(i, 2)))
                If Len(nm) > 0 Then
                    existingChecked(nm) = IsTruthyCell(oldVals(i, 1))
                    Set prevMeta = CreateObject("Scripting.Dictionary")
                    prevMeta("status") = TrimJS(CellText(oldVals(i, 5)))
                    prevMeta("updated") = oldVals(i, 7)
                    Set existingMeta(nm) = prevMeta
                End If
            Next i
        End If
    End If

    If Len(gTestRootOverride) > 0 Then
        rootPath = gTestRootOverride
    Else
        If Len(savedRoot) > 0 Then
            If fso.FolderExists(savedRoot) Then
                If UiMsg("Использовать сохранённую корневую папку?" & vbCrLf & savedRoot, vbYesNo + vbQuestion, "Список папок") = vbNo Then
                    savedRoot = ""
                End If
            Else
                savedRoot = ""
            End If
        End If
        If Len(savedRoot) = 0 Then
            rootPath = PickFolderDialog("Выберите корневую папку с разделами ВОР / УЗК", ThisWorkbook.Path)
            If Len(rootPath) = 0 Then Exit Sub
        Else
            rootPath = savedRoot
        End If
    End If
    If Not fso.FolderExists(rootPath) Then
        UiMsg "Папка не найдена: " & rootPath, vbExclamation, "ВОР / УЗК"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    SetStatus "Сканирование папок..."
    Set rootFolder = fso.GetFolder(rootPath)
    count = rootFolder.SubFolders.Count
    If count > 0 Then
        ReDim folderNames(0 To count - 1)
        ReDim folderPaths(0 To count - 1)
        i = 0
        For Each subFolder In rootFolder.SubFolders
            folderNames(i) = subFolder.Name
            folderPaths(i) = subFolder.path
            i = i + 1
        Next subFolder
        For i = 0 To count - 2
            For j = i + 1 To count - 1
                If StrComp(folderNames(j), folderNames(i), vbTextCompare) < 0 Then
                    tmp = folderNames(i): folderNames(i) = folderNames(j): folderNames(j) = tmp
                    tmp = folderPaths(i): folderPaths(i) = folderPaths(j): folderPaths(j) = tmp
                End If
            Next j
        Next i
    End If

    Set rows = New Collection
    For i = 0 To count - 1
        nm = folderNames(i)
        pth = folderPaths(i)
        isExcluded = IsExcludedFolder(nm)
        filesCount = 0
        If Not isExcluded Then
            Set files = New Collection
            CollectXlsxFilesRecursive pth, files
            filesCount = files.Count
        End If
        If existingChecked.Exists(nm) Then checked = CBool(existingChecked(nm)) Else checked = False
        If isExcluded Then checked = False
        status = IIf(isExcluded, "Пропущено", "Ожидает")
        rowsCount = "": updatedAt = ""
        If Not isExcluded Then
            Set existingSheet = GetSheet(wb, nm)
            If Not existingSheet Is Nothing Then
                headerRows = IIf(IsTkFolder(nm), 6, 1)
                dataRows = GetLastRow(existingSheet) - headerRows
                If dataRows < 0 Then dataRows = 0
                If dataRows > 0 Then
                    If existingMeta.Exists(nm) Then
                        Set prevMeta = existingMeta(nm)
                        status = CStr(prevMeta("status"))
                        If Left$(status, 6) <> "Готово" Then status = "Готово"
                        rowsCount = dataRows
                        updatedAt = prevMeta("updated")
                    Else
                        status = "Готово"
                        rowsCount = dataRows
                    End If
                End If
            End If
        End If
        rows.Add Array(checked, nm, pth, filesCount, status, rowsCount, updatedAt)
    Next i

    Set ws = GetOrCreateSheet(wb, CONFIG_SETTINGS_SHEET_NAME, 1)
    Call DeleteFolderCheckBoxesFromSheet(ws)
    ws.Cells.Clear
    headers = Array("Загрузить", "Папка (Лист)", "Путь к папке", "Файлов .xlsx", "Статус", "Строк", "Обновлено")
    ws.Range(ws.Cells(1, 1), ws.Cells(1, 7)).Value = headers
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, 7))
        .Interior.Color = RGB(25, 107, 36)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
    End With
    If rows.Count > 0 Then
        arr = CollectionRowsTo2D(rows, 7)
        ws.Range(ws.Cells(2, 1), ws.Cells(1 + rows.Count, 7)).Value = arr
    End If
    ws.Range("I1").Value = "Папка «Ревизии документов» (путь):"
    ws.Range("J1").Value = savedPdfPath
    ws.Range("L1").Value = "Корневая папка:"
    ws.Range("M1").Value = rootPath
    With ws.Range("I1")
        .Interior.Color = RGB(25, 107, 36): .Font.Color = RGB(255, 255, 255): .Font.Bold = True
    End With
    With ws.Range("L1")
        .Interior.Color = RGB(25, 107, 36): .Font.Color = RGB(255, 255, 255): .Font.Bold = True
    End With
    ws.Columns(9).ColumnWidth = 34
    ws.Columns(10).ColumnWidth = 45
    ws.Columns(12).ColumnWidth = 20
    ws.Columns(13).ColumnWidth = 45
    widths = Array(85, 130, 260, 105, 220, 80, 145)
    For i = LBound(widths) To UBound(widths)
        ws.Columns(i + 1).ColumnWidth = widths(i) / 7.5
    Next i
    If rows.Count > 0 Then
        Call AddFolderCheckBoxes(ws, rows.Count)
    End If
    On Error Resume Next
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = False
    ActiveWindow.FreezePanes = True
    On Error GoTo EH
    Application.ScreenUpdating = True
    ClearStatus
    UiMsg "Список папок обновлён: " & rows.Count & vbCrLf & "Корневая папка: " & rootPath, vbInformation, "ВОР / УЗК"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    ClearStatus
    UiMsg "Ошибка обновления списка папок: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub

Private Sub DeleteFolderCheckBoxesFromSheet(ByVal ws As Worksheet)
    Dim i As Long
    On Error Resume Next
    For i = ws.CheckBoxes.Count To 1 Step -1
        ws.CheckBoxes(i).Delete
    Next i
    On Error GoTo 0
End Sub

Private Sub AddFolderCheckBoxes(ByVal ws As Worksheet, ByVal rowCount As Long)
    Dim i As Long, r As Long, cb As Object, rng As Range
    Dim boxSize As Double, leftPos As Double, topPos As Double
    boxSize = 12
    For i = 0 To rowCount - 1
        r = i + 2
        Set rng = ws.Cells(r, 1)
        rng.NumberFormat = ";;;"
        rng.HorizontalAlignment = xlCenter
        leftPos = rng.Left + (rng.Width - boxSize) / 2
        topPos = rng.Top + (rng.Height - boxSize) / 2
        Set cb = ws.CheckBoxes.Add(leftPos, topPos, boxSize, boxSize)
        cb.Caption = ""
        cb.LinkedCell = "$A$" & r
        cb.Placement = xlMove
        cb.PrintObject = False
        On Error Resume Next
        If IsTruthyCell(rng.Value) Then
            cb.Value = xlOn
        Else
            cb.Value = xlOff
        End If
        On Error GoTo 0
    Next i
End Sub

Public Sub InitFolderSheet(ByVal wb As Workbook, ByVal folderName As String, ByVal settingsRow As Long)
    Dim ws As Worksheet, settingsWs As Worksheet, headers As Variant
    Set ws = GetOrCreateSheet(wb, folderName, 0)
    ws.Cells.Clear
    If IsTkFolder(folderName) Then
        ws.Range("E1").Value = "Итого вес, кг:"
        ws.Range("F1").Value = 0
        headers = TkHeaders()
        ws.Range(ws.Cells(6, 1), ws.Cells(6, 12)).Value = headers
    Else
        headers = BoqHeaders()
        ws.Range(ws.Cells(1, 1), ws.Cells(1, 11)).Value = headers
    End If
    Set settingsWs = GetSheet(wb, CONFIG_SETTINGS_SHEET_NAME)
    If Not settingsWs Is Nothing And settingsRow >= 2 Then
        settingsWs.Cells(settingsRow, 5).Value = "Загрузка..."
    End If
End Sub

Public Sub RunImportCheckedFoldersMacro()
    Dim wb As Workbook, settingsWs As Worksheet, lastSettings As Long, vals As Variant
    Dim i As Long, checked As Boolean, folderName As String, folderPath As String
    Dim tasks As Collection, task As Variant, totalFiles As Long, processedFiles As Long
    Dim ws As Worksheet, isTk As Boolean, files As Collection, paths As Variant
    Dim fIdx As Long, filePath As String, fileName As String, parsed As Collection
    Dim rowsAdded As Long, errorsCount As Long, errLines As Collection
    Dim settingsRow As Long, headerRows As Long, actualRows As Long, statusText As String

    On Error GoTo EH
    Set wb = ActiveTargetWorkbook()
    Set settingsWs = GetSheet(wb, CONFIG_SETTINGS_SHEET_NAME)
    If settingsWs Is Nothing Then
        UiMsg "Лист «" & CONFIG_SETTINGS_SHEET_NAME & "» не найден. Сначала выполните «Обновить список папок».", vbExclamation, "ВОР / УЗК"
        Exit Sub
    End If
    lastSettings = GetLastRow(settingsWs)
    If lastSettings < 2 Then
        UiMsg "Лист «" & CONFIG_SETTINGS_SHEET_NAME & "» пуст. Сначала выполните «Обновить список папок».", vbExclamation, "ВОР / УЗК"
        Exit Sub
    End If
    vals = GetRangeValues2D(settingsWs, 2, 1, lastSettings, 4)
    Set tasks = New Collection
    totalFiles = 0
    For i = 1 To UBound(vals, 1)
        checked = IsTruthyCell(vals(i, 1))
        folderName = TrimJS(CellText(vals(i, 2)))
        folderPath = TrimJS(CellText(vals(i, 3)))
        If checked And Len(folderName) > 0 And Len(folderPath) > 0 And Not IsExcludedFolder(folderName) Then
            tasks.Add Array(folderName, folderPath, i + 1)
            Set files = New Collection
            CollectXlsxFilesRecursive folderPath, files
            totalFiles = totalFiles + files.Count
        End If
    Next i
    If tasks.Count = 0 Then
        UiMsg "Нет отмеченных папок для загрузки. Отметьте папки в столбце «Загрузить» (ИСТИНА/TRUE) и повторите.", vbInformation, "ВОР / УЗК"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    processedFiles = 0
    For Each task In tasks
        folderName = CStr(task(0)): folderPath = CStr(task(1)): settingsRow = CLng(task(2))
        isTk = IsTkFolder(folderName)
        SetStatus "Инициализация листа " & folderName & "..."
        InitFolderSheet wb, folderName, settingsRow
        Set ws = GetSheet(wb, folderName)
        Set files = New Collection
        CollectXlsxFilesRecursive folderPath, files
        paths = CollectionToArray(files)
        If files.Count > 0 Then paths = SortPathsByFileName(paths)
        rowsAdded = 0: errorsCount = 0
        Set errLines = New Collection
        For fIdx = LBound(paths) To UBound(paths)
            filePath = CStr(paths(fIdx))
            fileName = GetFileNameFromPath(filePath)
            processedFiles = processedFiles + 1
            SetStatus "Загрузка " & processedFiles & " / " & totalFiles & ": " & folderName & " — " & fileName
            On Error GoTo FileErr
            Set parsed = ParseSingleExcelFile(filePath, fileName, isTk, folderName)
            On Error GoTo EH
            If parsed.Count > 0 Then
                Call AppendParsedRowsToSheet(ws, parsed, isTk)
                rowsAdded = rowsAdded + parsed.Count
            End If
            GoTo NextFile
FileErr:
            errorsCount = errorsCount + 1
            errLines.Add fileName & ": " & Err.Description
            Resume NextFile
NextFile:
            On Error GoTo EH
        Next fIdx
        On Error Resume Next
        If isTk Then
            FormatTkSheet ws
            headerRows = 6
        Else
            FormatBoqSheet ws
            headerRows = 1
        End If
        On Error GoTo EH
        actualRows = GetLastRow(ws) - headerRows
        If actualRows < 0 Then actualRows = 0
        If errorsCount > 0 Then
            statusText = "Готово (ошибок: " & errorsCount & ")"
        Else
            statusText = "Готово"
        End If
        settingsWs.Cells(settingsRow, 5).Value = statusText
        settingsWs.Cells(settingsRow, 6).Value = actualRows
        settingsWs.Cells(settingsRow, 7).Value = GetTimestampString()
        If errorsCount = 0 Then settingsWs.Cells(settingsRow, 1).Value = False
        If errLines.Count > 0 Then
            LogTest "Import folder " & folderName & " errors (" & errorsCount & "):"
            For i = 1 To errLines.Count
                If i <= 50 Then LogTest "  " & CStr(errLines(i))
            Next i
        End If
    Next task

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    ClearStatus
    UiMsg "Загрузка завершена!" & vbCrLf & "Обработано папок: " & tasks.Count & vbCrLf & "Обработано файлов: " & processedFiles, vbInformation, "ВОР / УЗК"
    Exit Sub
EH:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    ClearStatus
    UiMsg "Ошибка загрузки: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub

Public Sub AppendParsedRowsToSheet(ByVal ws As Worksheet, ByVal parsed As Collection, ByVal isTk As Boolean)
    Dim arr() As Variant, i As Long, j As Long, rowArr As Variant
    Dim startRow As Long, rowCount As Long, numCols As Long, startNum As Long
    Dim col As Variant
    On Error GoTo EH

    rowCount = parsed.Count
    If rowCount = 0 Then Exit Sub
    If isTk Then
        numCols = 12
        startRow = GetLastRow(ws) + 1
        If startRow < 7 Then startRow = 7
        ReDim arr(1 To rowCount, 1 To 12)
        For i = 1 To rowCount
            rowArr = parsed(i)
            For j = 0 To 11
                arr(i, j + 1) = rowArr(j)
            Next j
        Next i
        For Each col In Array(1, 2, 3, 4, 5, 7, 8, 9, 10, 11, 12)
            ws.Range(ws.Cells(startRow, CLng(col)), ws.Cells(startRow + rowCount - 1, CLng(col))).NumberFormat = "@"
        Next col
        ws.Range(ws.Cells(startRow, 6), ws.Cells(startRow + rowCount - 1, 6)).NumberFormat = "General"
        ws.Range(ws.Cells(startRow, 1), ws.Cells(startRow + rowCount - 1, 12)).Value = arr
    Else
        numCols = 11
        startRow = GetLastRow(ws) + 1
        If startRow < 2 Then startRow = 2
        startNum = startRow - 1
        ReDim arr(1 To rowCount, 1 To 11)
        For i = 1 To rowCount
            rowArr = parsed(i)
            arr(i, 1) = startNum + i - 1
            For j = 0 To 9
                arr(i, j + 2) = rowArr(j)
            Next j
        Next i
        For Each col In Array(2, 4, 5, 6, 9)
            ws.Range(ws.Cells(startRow, CLng(col)), ws.Cells(startRow + rowCount - 1, CLng(col))).NumberFormat = "@"
        Next col
        ws.Range(ws.Cells(startRow, 1), ws.Cells(startRow + rowCount - 1, 1)).NumberFormat = "0"
        ws.Range(ws.Cells(startRow, 11), ws.Cells(startRow + rowCount - 1, 11)).NumberFormat = "General"
        ws.Range(ws.Cells(startRow, 1), ws.Cells(startRow + rowCount - 1, 11)).Value = arr
    End If
    Exit Sub
EH:
    Err.Raise Err.Number, , gDebugStage
End Sub

Public Function ParseSingleExcelFile(ByVal filePath As String, ByVal fileName As String, ByVal isTk As Boolean, ByVal folderName As String) As Collection
    Dim srcWb As Workbook, ws As Worksheet, allRows As New Collection
    Dim lastRow As Long, lastCol As Long, vals As Variant, parsed As Collection, r As Long
    Dim oldAlerts As Boolean, oldScreen As Boolean, oldEvents As Boolean
    Dim errMsg As String

    Set ParseSingleExcelFile = allRows
    oldAlerts = Application.DisplayAlerts
    oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    On Error GoTo EH
    Set srcWb = Application.Workbooks.Open(Filename:=filePath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False, IgnoreReadOnlyRecommended:=True)
    For Each ws In srcWb.Worksheets
        If ws.Visible = xlSheetVisible Then
            lastRow = GetLastRow(ws): lastCol = GetLastCol(ws)
            If lastRow >= 1 And lastCol >= 1 Then
                vals = GetRangeValues2D(ws, 1, 1, lastRow, lastCol)
                If isTk Then
                    Set parsed = ParseTkData(vals, fileName, ws.Name)
                Else
                    Set parsed = ParseBoqData(vals, fileName, folderName)
                End If
                For r = 1 To parsed.Count
                    allRows.Add parsed(r)
                Next r
            End If
        End If
    Next ws
    srcWb.Close SaveChanges:=False
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    Exit Function
EH:
    errMsg = Err.Description
    On Error Resume Next
    If Not srcWb Is Nothing Then srcWb.Close SaveChanges:=False
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    On Error GoTo 0
    Err.Raise vbObjectError + 1050, "ВОР / УЗК", "Файл " & fileName & ": " & errMsg
End Function
