Attribute VB_Name = "modFormatExport"
Option Explicit

Public Function GetSavedSheetFont(ByVal wb As Workbook, ByVal sheetName As String) As String
    GetSavedSheetFont = TrimJS(GetCustomProp(wb, "BOQ_FONT_" & sheetName))
End Function

Public Function GetSavedSheetFontSize(ByVal wb As Workbook, ByVal sheetName As String) As Double
    Dim s As String
    s = TrimJS(GetCustomProp(wb, "BOQ_SIZE_" & sheetName))
    If Len(s) > 0 Then GetSavedSheetFontSize = Val(s)
End Function

Public Sub SaveSheetFont(ByVal wb As Workbook, ByVal sheetName As String, ByVal fontFamily As String, ByVal fontSize As Double)
    If Len(TrimJS(fontFamily)) > 0 Then SetCustomProp wb, "BOQ_FONT_" & sheetName, TrimJS(fontFamily)
    If fontSize > 0 Then SetCustomProp wb, "BOQ_SIZE_" & sheetName, JsToStr(fontSize)
End Sub

Public Function GetSavedTablePrefix(ByVal wb As Workbook) As String
    Dim s As String
    s = TrimJS(GetCustomProp(wb, "BOQ_TABLE_PREFIX"))
    If Len(s) = 0 Then s = DEFAULT_EXPORT_TABLE_PREFIX
    GetSavedTablePrefix = s
End Function

Public Sub SaveTablePrefix(ByVal wb As Workbook, ByVal prefix As String)
    SetCustomProp wb, "BOQ_TABLE_PREFIX", TrimJS(prefix)
End Sub

Public Function GetSavedExportFolder(ByVal wb As Workbook) As String
    GetSavedExportFolder = TrimJS(GetCustomProp(wb, "BOQ_EXPORT_FOLDER"))
End Function

Public Sub SaveExportFolder(ByVal wb As Workbook, ByVal folderPath As String)
    SetCustomProp wb, "BOQ_EXPORT_FOLDER", TrimJS(folderPath)
End Sub

Public Sub ApplyFontToSheet(ByVal ws As Worksheet, ByVal fontFamily As String, Optional ByVal fontSize As Double = 0)
    Dim lastRow As Long, lastCol As Long, rng As Range
    lastRow = GetLastRow(ws): lastCol = GetLastCol(ws)
    If lastRow < 1 Or lastCol < 1 Then Exit Sub
    Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
    If Len(fontFamily) > 0 Then rng.Font.Name = fontFamily
    If fontSize > 0 Then rng.Font.Size = fontSize
End Sub

Public Sub FormatActiveSheetAsBoqMacro()
    Dim ws As Worksheet, wb As Workbook, res As Object
    On Error GoTo EH
    Set ws = ActiveTargetSheet()
    Set wb = ActiveTargetWorkbook()
    If ws.Name = CONFIG_SETTINGS_SHEET_NAME Then
        UiMsg "Переключитесь на лист с выгруженным ВОР.", vbInformation, "ВОР / УЗК"
        Exit Sub
    End If
    Application.ScreenUpdating = False
    If IsTkSheet(ws.Name) Then
        FormatTkSheet ws
    Else
        FormatBoqSheet ws
    End If
    Application.ScreenUpdating = True
    UiMsg "Лист «" & ws.Name & "» оформлен.", vbInformation, "ВОР / УЗК"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    UiMsg "Ошибка оформления: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub

Public Sub FormatBoqSheet(ByVal ws As Worksheet, Optional ByVal fontFamily As String = "", Optional ByVal fontSize As Variant)
    Dim wb As Workbook, lastRow As Long, totalCols As Long
    Dim fontName As String, fSize As Double
    Dim fullRange As Range, headerRange As Range
    Dim widths As Variant, i As Long, c As Variant
    Dim bodyRows As Long

    Set wb = ws.Parent
    lastRow = GetLastRow(ws)
    totalCols = 11
    If lastRow < 1 Then Exit Sub
    fontName = fontFamily
    If Len(fontName) = 0 Then fontName = GetSavedSheetFont(wb, ws.Name)
    If Len(fontName) = 0 Then fontName = "Arial Narrow"
    If IsEmpty(fontSize) Or IsNull(fontSize) Then
        fSize = GetSavedSheetFontSize(wb, ws.Name)
    Else
        fSize = Val(JsToStr(fontSize))
    End If
    If fSize <= 0 Then fSize = 11

    Set fullRange = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, totalCols))
    Set headerRange = ws.Range(ws.Cells(1, 1), ws.Cells(1, totalCols))

    With fullRange
        .Font.Name = fontName
        .Font.Size = fSize
        .Font.Color = RGB(0, 0, 0)
        .VerticalAlignment = xlTop
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(217, 217, 217)
    End With
    With headerRange
        .Interior.Color = RGB(25, 107, 36)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    ws.Rows(1).RowHeight = 26

    If lastRow > 1 Then
        bodyRows = lastRow - 1
        For Each c In Array(1, 2, 5, 6, 7, 8, 9, 10)
            ws.Range(ws.Cells(2, CLng(c)), ws.Cells(lastRow, CLng(c))).HorizontalAlignment = xlCenter
        Next c
        ws.Range(ws.Cells(2, 3), ws.Cells(lastRow, 3)).HorizontalAlignment = xlLeft
        ws.Range(ws.Cells(2, 3), ws.Cells(lastRow, 3)).WrapText = True
        ws.Range(ws.Cells(2, 4), ws.Cells(lastRow, 4)).HorizontalAlignment = xlLeft
        ws.Range(ws.Cells(2, 11), ws.Cells(lastRow, 11)).HorizontalAlignment = xlRight
        On Error Resume Next
        ws.Range(ws.Cells(2, 11), ws.Cells(lastRow, 11)).NumberFormat = "General"
        On Error GoTo 0
    End If

    widths = Array(10, 18, 77, 45, 12, 13, 16, 21, 15, 19, 17)
    For i = LBound(widths) To UBound(widths)
        ws.Columns(i + 1).ColumnWidth = widths(i)
    Next i

    Call FreezeSheetAtRow(ws, 1)
    On Error Resume Next
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    fullRange.AutoFilter
    On Error GoTo 0
End Sub

Public Sub FormatTkSheet(ByVal ws As Worksheet, Optional ByVal fontFamily As String = "", Optional ByVal fontSize As Variant)
    Dim wb As Workbook, lastRow As Long, totalCols As Long
    Dim fontName As String, fSize As Double
    Dim fullRange As Range, headerRange As Range
    Dim widths As Variant, i As Long, c As Variant
    Dim tableRows As Long

    Set wb = ws.Parent
    lastRow = GetLastRow(ws)
    totalCols = 12
    If lastRow < 6 Then Exit Sub
    fontName = fontFamily
    If Len(fontName) = 0 Then fontName = GetSavedSheetFont(wb, ws.Name)
    If Len(fontName) = 0 Then fontName = "Arial Narrow"
    If IsEmpty(fontSize) Or IsNull(fontSize) Then
        fSize = GetSavedSheetFontSize(wb, ws.Name)
    Else
        fSize = Val(JsToStr(fontSize))
    End If
    If fSize <= 0 Then fSize = 11

    With ws.Range("E1")
        .Value = "Итого вес, кг:"
        .Font.Name = fontName
        .Font.Size = fSize
        .Font.Bold = True
        .HorizontalAlignment = xlRight
    End With
    With ws.Range("F1")
        If lastRow >= 7 Then
            .Formula = "=SUM(F7:F" & lastRow & ")"
        Else
            .Value = 0
        End If
        .Font.Name = fontName
        .Font.Size = fSize
        .Font.Bold = True
        .Interior.Color = RGB(230, 244, 234)
        .HorizontalAlignment = xlRight
        On Error Resume Next
        .NumberFormat = "General"
        On Error GoTo 0
    End With

    tableRows = lastRow - 5
    Set fullRange = ws.Range(ws.Cells(6, 1), ws.Cells(lastRow, totalCols))
    Set headerRange = ws.Range(ws.Cells(6, 1), ws.Cells(6, totalCols))
    With fullRange
        .Font.Name = fontName
        .Font.Size = fSize
        .Font.Color = RGB(0, 0, 0)
        .VerticalAlignment = xlTop
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(217, 217, 217)
    End With
    With headerRange
        .Interior.Color = RGB(25, 107, 36)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    ws.Rows(6).RowHeight = 26

    If lastRow >= 7 Then
        For Each c In Array(2, 3, 4, 5, 9, 12)
            ws.Range(ws.Cells(7, CLng(c)), ws.Cells(lastRow, CLng(c))).HorizontalAlignment = xlCenter
        Next c
        For Each c In Array(1, 8, 10, 11)
            ws.Range(ws.Cells(7, CLng(c)), ws.Cells(lastRow, CLng(c))).HorizontalAlignment = xlLeft
        Next c
        ws.Range(ws.Cells(7, 7), ws.Cells(lastRow, 7)).HorizontalAlignment = xlLeft
        ws.Range(ws.Cells(7, 7), ws.Cells(lastRow, 7)).WrapText = True
        ws.Range(ws.Cells(7, 6), ws.Cells(lastRow, 6)).HorizontalAlignment = xlRight
        On Error Resume Next
        ws.Range(ws.Cells(7, 6), ws.Cells(lastRow, 6)).NumberFormat = "General"
        On Error GoTo 0
    End If

    widths = Array(27, 12, 11, 17, 15, 16, 60, 41, 14, 19, 33, 12)
    For i = LBound(widths) To UBound(widths)
        ws.Columns(i + 1).ColumnWidth = widths(i)
    Next i

    Call FreezeSheetAtRow(ws, 6)
    On Error Resume Next
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    fullRange.AutoFilter
    On Error GoTo 0
End Sub

Public Sub FreezeSheetAtRow(ByVal ws As Worksheet, ByVal headerRows As Long)
    Dim oldSheet As Worksheet
    On Error Resume Next
    Set oldSheet = ActiveSheet
    Application.ScreenUpdating = False
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range(ws.Cells(headerRows + 1, 1), ws.Cells(headerRows + 1, 1)).Select
    ActiveWindow.FreezePanes = True
    Application.ScreenUpdating = True
    On Error GoTo 0
End Sub

Public Function ConvertSheetsToSmartTables(ByVal wb As Workbook, ByVal targetSheetNames As Collection, ByVal prefix As String) As Object
    Dim names As Collection, ws As Worksheet, created As Long
    Dim skipped As Collection, isTk As Boolean, headerRow As Long, minDataRow As Long, numCols As Long
    Dim lastRow As Long, lastCol As Long, rng As Range, headers As Variant
    Dim i As Long, j As Long, colName As String, baseName As String, tableName As String
    Dim usedNames As Object, lo As ListObject, suffix As Long, rawName As String
    Dim existing As ListObject, k As Long
    Dim result As Object, nm As Variant

    Set usedNames = CreateObject("Scripting.Dictionary")
    usedNames.CompareMode = 1
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If Len(lo.Name) > 0 Then usedNames(lo.Name) = True
        Next lo
    Next ws

    If targetSheetNames Is Nothing Then
        Set names = New Collection
        For Each ws In GetDataSheetsCollection(wb)
            names.Add ws.Name
        Next ws
    Else
        Set names = targetSheetNames
    End If
    Set skipped = New Collection

    For Each nm In names
        Set ws = GetSheet(wb, CStr(nm))
        If ws Is Nothing Then GoTo NextSheet
        isTk = IsTkSheet(ws.Name)
        headerRow = IIf(isTk, 6, 1)
        minDataRow = IIf(isTk, 7, 2)
        numCols = IIf(isTk, 12, 11)
        lastRow = GetLastRow(ws)
        If lastRow < minDataRow Then
            skipped.Add ws.Name & " (нет строк данных)"
            GoTo NextSheet
        End If
        On Error Resume Next
        If ws.AutoFilterMode Then ws.AutoFilterMode = False
        On Error GoTo 0
        If ws.ListObjects.Count > 0 Then
            For k = ws.ListObjects.Count To 1 Step -1
                ws.ListObjects(k).Delete
            Next k
        End If

        Set rng = ws.Range(ws.Cells(headerRow, 1), ws.Cells(lastRow, numCols))
        headers = GetRangeValues2D(ws, headerRow, 1, headerRow, numCols)
        Dim safeHeaders() As String
        ReDim safeHeaders(1 To numCols)
        Dim usedCols As Object
        Set usedCols = CreateObject("Scripting.Dictionary")
        usedCols.CompareMode = 1
        For j = 1 To numCols
            colName = TrimJS(CellText(headers(1, j)))
            If Len(colName) = 0 Then colName = "Колонка_" & j
            If usedCols.Exists(colName) Then colName = colName & "_" & j
            usedCols(colName) = True
            rng.Cells(1, j).Value = colName
        Next j

        rawName = prefix & ws.Name
        baseName = SanitizeTableName(rawName)
        tableName = baseName
        suffix = 1
        Do While usedNames.Exists(tableName)
            tableName = baseName & "_" & suffix
            suffix = suffix + 1
        Loop
        usedNames(tableName) = True
        On Error Resume Next
        Set lo = ws.ListObjects.Add(SourceType:=xlSrcRange, Source:=rng, XlListObjectHasHeaders:=xlYes)
        If Err.Number <> 0 Then
            skipped.Add ws.Name & " (" & Err.Description & ")"
            Err.Clear
        Else
            lo.Name = tableName
            created = created + 1
        End If
        On Error GoTo 0
NextSheet:
    Next nm

    Set result = CreateObject("Scripting.Dictionary")
    result("tablesCreated") = created
    Set result("skipped") = skipped
    Set ConvertSheetsToSmartTables = result
End Function

Private Function SanitizeTableName(ByVal s As String) As String
    Dim i As Long, ch As String, res As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "А" And ch <= "я") Or ch = "Ё" Or ch = "ё" Or (ch >= "0" And ch <= "9") Or ch = "_" Then
            res = res & ch
        Else
            res = res & "_"
        End If
    Next i
    If Len(res) = 0 Then res = "Таблица"
    If IsNumeric(Left$(res, 1)) Then res = "_" & res
    SanitizeTableName = Left$(res, 200)
End Function

Public Sub ConvertAllSheetsToSmartTablesMacro()
    Dim wb As Workbook, prefix As String, res As Object, skipped As Collection, i As Long, msg As String
    On Error GoTo EH
    Set wb = ActiveTargetWorkbook()
    prefix = GetSavedTablePrefix(wb)
    If Not gSilentMode Then
        prefix = InputBox("Префикс имён умных таблиц:", "ВОР / УЗК", prefix)
        If Len(prefix) = 0 Then Exit Sub
        SaveTablePrefix wb, prefix
    End If
    Application.ScreenUpdating = False
    Set res = ConvertSheetsToSmartTables(wb, Nothing, prefix)
    Application.ScreenUpdating = True
    msg = "Создано умных таблиц: " & res("tablesCreated")
    Set skipped = res("skipped")
    If skipped.Count > 0 Then
        msg = msg & vbCrLf & "Пропущено: " & skipped.Count
        For i = 1 To skipped.Count
            If i <= 10 Then msg = msg & vbCrLf & " - " & CStr(skipped(i))
        Next i
    End If
    UiMsg msg, vbInformation, "ВОР / УЗК"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    UiMsg "Ошибка преобразования в умные таблицы: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub

Public Function CreateCleanBoqExportFile(ByVal wb As Workbook, ByVal targetFolder As String) As String
    Dim dataSheets As Collection, ws As Worksheet, newWb As Workbook, defaultSheet As Worksheet
    Dim stamp As String, fileName As String, fullPath As String, i As Long
    Dim oldScreen As Boolean, oldAlerts As Boolean

    Set dataSheets = GetDataSheetsCollection(wb)
    If dataSheets.Count = 0 Then Err.Raise vbObjectError + 1040, "ВОР / УЗК", "Нет листов данных для экспорта."
    stamp = GetFileTimestampString()
    fileName = stamp & "_BOQ.xlsx"
    fullPath = FolderJoin(targetFolder, fileName)

    oldScreen = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error GoTo EH
    Set newWb = Application.Workbooks.Add
    Set defaultSheet = newWb.Worksheets(1)
    defaultSheet.Name = "__BOQ_EXPORT_TEMP__"
    For i = 1 To dataSheets.Count
        Set ws = dataSheets(i)
        ws.Copy After:=newWb.Sheets(newWb.Sheets.Count)
    Next i
    defaultSheet.Delete
    newWb.SaveAs Filename:=fullPath, FileFormat:=51
    newWb.Close SaveChanges:=False
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    CreateCleanBoqExportFile = fullPath
    Exit Function
EH:
    Dim msg As String: msg = Err.Description
    On Error Resume Next
    If Not newWb Is Nothing Then newWb.Close SaveChanges:=False
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    On Error GoTo 0
    Err.Raise vbObjectError + 1041, "ВОР / УЗК", msg
End Function

Public Sub ExportCleanBoqToXlsxMacro()
    Dim wb As Workbook, folderPath As String, savedFolder As String, outPath As String
    Dim applyFonts As Long, doTables As Long
    Dim res As Object, dataSheets As Collection, ws As Worksheet, font As String, fSize As Double
    On Error GoTo EH
    Set wb = ActiveTargetWorkbook()
    savedFolder = GetSavedExportFolder(wb)
    If Len(savedFolder) = 0 Then savedFolder = ThisWorkbook.Path
    If Len(gTestExportFolderOverride) > 0 Then
        folderPath = gTestExportFolderOverride
    Else
        folderPath = PickFolderDialog("Выберите папку для сохранения .xlsx", savedFolder)
    End If
    If Len(folderPath) = 0 Then Exit Sub
    SaveExportFolder wb, folderPath

    If gSilentMode Then
        applyFonts = vbNo
        doTables = vbNo
    Else
        applyFonts = UiMsg("Применить сохранённые шрифты листов перед экспортом?", vbYesNoCancel + vbQuestion, "Экспорт ВОР")
        If applyFonts = vbCancel Then Exit Sub
        doTables = UiMsg("Преобразовать листы в умные таблицы перед экспортом?", vbYesNo + vbQuestion, "Экспорт ВОР")
    End If

    Application.ScreenUpdating = False
    If applyFonts = vbYes Then
        Set dataSheets = GetDataSheetsCollection(wb)
        For Each ws In dataSheets
            font = GetSavedSheetFont(wb, ws.Name)
            fSize = GetSavedSheetFontSize(wb, ws.Name)
            If Len(font) > 0 Or fSize > 0 Then ApplyFontToSheet ws, font, fSize
        Next ws
    End If
    If doTables = vbYes Then
        Set res = ConvertSheetsToSmartTables(wb, Nothing, GetSavedTablePrefix(wb))
    End If
    outPath = CreateCleanBoqExportFile(wb, folderPath)
    Application.ScreenUpdating = True
    UiMsg "Файл сохранён:" & vbCrLf & outPath, vbInformation, "Экспорт ВОР"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    UiMsg "Ошибка экспорта: " & Err.Description, vbExclamation, "Экспорт ВОР"
End Sub

Public Sub ExportSettingsMacro()
    Dim wb As Workbook, ws As Worksheet, dataSheets As Collection
    Dim font As String, szStr As String, fSize As Double, msg As String, i As Long
    On Error GoTo EH
    Set wb = ActiveTargetWorkbook()
    Set dataSheets = GetDataSheetsCollection(wb)
    If dataSheets.Count = 0 Then UiMsg "Нет листов данных.", vbInformation, "ВОР / УЗК": Exit Sub
    If gSilentMode Then
        font = "Arial Narrow"
        fSize = 11
    Else
        font = InputBox("Шрифт для всех листов данных (например, Arial Narrow):", "Шрифты и размеры", "Arial Narrow")
        If Len(font) = 0 Then Exit Sub
        szStr = InputBox("Размер шрифта (например, 11):", "Шрифты и размеры", "11")
        If Len(szStr) = 0 Then Exit Sub
        fSize = Val(szStr)
    End If
    For Each ws In dataSheets
        SaveSheetFont wb, ws.Name, font, fSize
        ApplyFontToSheet ws, font, fSize
    Next ws
    UiMsg "Шрифт " & font & " " & JsToStr(fSize) & " применён к листам: " & dataSheets.Count, vbInformation, "ВОР / УЗК"
    Exit Sub
EH:
    UiMsg "Ошибка настройки шрифтов: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub
