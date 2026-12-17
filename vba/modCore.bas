Attribute VB_Name = "modCore"
Option Explicit

Public gDebugStage As String
Public gSilentMode As Boolean
Public gTestRootOverride As String
Public gTestExportFolderOverride As String
Public Const CONFIG_SETTINGS_SHEET_NAME As String = "Настройки"

Public Const CONFIG_FILL_TK_TRACE_COLS As Boolean = True
Public Const AUDIT_REPORT_SHEET_NAME As String = "Проверка_ВОР"
Public Const AUDIT_DEEP_SHEET_NAME As String = "Сверка_Итого"
Public Const PDF_RECONCILE_SHEET_NAME As String = "Сверка_PDF"
Public Const REV_REGISTRY_SHEET As String = "Реестр_Ревизий"
Public Const REV_ARCHIVE_SHEET As String = "Архив_Снимков"
Public Const REV_CHANGES_SHEET As String = "Аудит_Изменений"
Public Const DEFAULT_EXPORT_TABLE_PREFIX As String = "ВОР_"

Public Type CellInfo
    Col As Long
    Val As Variant
    Str As String
    Flat As String
End Type

Public Type BoqMeta
    Title As String
    Section As String
    Discipline As String
    KitMark As String
End Type

Public Type BoqDocInfo
    DocCode As String
    DocRevision As String
End Type

Public Type AuditIssue
    RowNum As Long
    HasRow As Boolean
    Level As String
    Category As String
    DocCode As String
    RateCode As String
    Message As String
    Sample As String
End Type

Public Function BoqHeaders() As Variant
    BoqHeaders = Array("№ п/п", "Код расценки", "Описание", "Шифр документа", "Титул", _
        "Секция", "Дисциплина", "Марка комплекта", "Ревизия док.", "Ед. изм.", "Общее кол-во")
End Function

Public Function TkHeaders() As Variant
    TkHeaders = Array("Линия", "Титул", "Секция", "Код расценки", "Элемент", _
        "Вес, кг", "Описание", "Шифр документа", "Ревизия док.", "Код линии", _
        "Изометрия (ISO)", "Ед. изм.")
End Function

Public Function NewRegExp(ByVal pattern As String, Optional ByVal ignoreCase As Boolean = True, Optional ByVal globalFlag As Boolean = False) As Object
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.pattern = pattern
    re.ignoreCase = ignoreCase
    re.Global = globalFlag
    Set NewRegExp = re
End Function

Public Function ReMatch(ByVal text As String, ByVal pattern As String, Optional ByVal ignoreCase As Boolean = True) As Boolean
    Dim re As Object
    Set re = NewRegExp(pattern, ignoreCase, False)
    ReMatch = re.Test(text)
End Function

Public Function ReFind(ByVal text As String, ByVal pattern As String, Optional ByVal ignoreCase As Boolean = True) As Object
    Dim re As Object, ms As Object
    Set re = NewRegExp(pattern, ignoreCase, False)
    Set ms = re.Execute(text)
    If ms.Count > 0 Then Set ReFind = ms.Item(0) Else Set ReFind = Nothing
End Function

Public Function ReReplace(ByVal text As String, ByVal pattern As String, ByVal replacement As String, Optional ByVal ignoreCase As Boolean = True) As String
    Dim re As Object
    Set re = NewRegExp(pattern, ignoreCase, True)
    ReReplace = re.Replace(text, replacement)
End Function

Public Function ReReplaceFirst(ByVal text As String, ByVal pattern As String, ByVal replacement As String, Optional ByVal ignoreCase As Boolean = True) As String
    Dim re As Object
    Set re = NewRegExp(pattern, ignoreCase, False)
    ReReplaceFirst = re.Replace(text, replacement)
End Function

Public Function JsToStr(ByVal v As Variant) As String
    Dim s As String
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsError(v) Then Exit Function
    Select Case VarType(v)
        Case vbBoolean
            If v Then JsToStr = "true" Else JsToStr = "false"
        Case 2, 3, 4, 5, 6, 14, 17, 20
            s = Trim$(Str$(v))
            If Left$(s, 1) = "." Then s = "0" & s
            If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
            JsToStr = s
        Case Else
            JsToStr = CStr(v)
    End Select
End Function

Public Function TrimJS(ByVal s As String) As String
    Dim startPos As Long, endPos As Long, ch As String
    startPos = 1
    endPos = Len(s)
    Do While startPos <= endPos
        ch = Mid$(s, startPos, 1)
        If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Or ch = ChrW(&HA0) Then
            startPos = startPos + 1
        Else
            Exit Do
        End If
    Loop
    Do While endPos >= startPos
        ch = Mid$(s, endPos, 1)
        If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Or ch = ChrW(&HA0) Then
            endPos = endPos - 1
        Else
            Exit Do
        End If
    Loop
    If endPos < startPos Then TrimJS = "" Else TrimJS = Mid$(s, startPos, endPos - startPos + 1)
End Function

Public Function PadLeft(ByVal s As String, ByVal totalLen As Long, ByVal padChar As String) As String
    If Len(s) >= totalLen Then
        PadLeft = s
    Else
        PadLeft = String$(totalLen - Len(s), padChar) & s
    End If
End Function

Public Function SplitLines(ByVal text As String) As Variant
    Dim s As String
    s = Replace(Replace(text, vbCrLf, vbLf), vbCr, vbLf)
    If Len(s) = 0 Then
        SplitLines = Array()
    Else
        SplitLines = Split(s, vbLf)
    End If
End Function

Public Function JoinStrings(ByVal arr As Variant, ByVal sep As String) As String
    Dim i As Long, res As String
    If Not IsArray(arr) Then Exit Function
    For i = LBound(arr) To UBound(arr)
        If i > LBound(arr) Then res = res & sep
        res = res & CStr(arr(i))
    Next i
    JoinStrings = res
End Function

Public Function CountOccurrences(ByVal s As String, ByVal subStr As String) As Long
    If Len(s) = 0 Or Len(subStr) = 0 Then Exit Function
    CountOccurrences = UBound(Split(s, subStr))
End Function

Public Function JoinCollection(ByVal coll As Collection, ByVal sep As String) As String
    Dim it As Variant, res As String, first As Boolean
    first = True
    For Each it In coll
        If Not first Then res = res & sep
        res = res & CStr(it)
        first = False
    Next it
    JoinCollection = res
End Function

Public Function CollectionToArray(ByVal coll As Collection) As Variant
    Dim arr() As String, i As Long, it As Variant
    If coll.Count = 0 Then
        CollectionToArray = Array()
        Exit Function
    End If
    ReDim arr(0 To coll.Count - 1)
    i = 0
    For Each it In coll
        arr(i) = CStr(it)
        i = i + 1
    Next it
    CollectionToArray = arr
End Function

Public Function UniqueCountFromCollection(ByVal coll As Collection) As Long
    On Error Resume Next
    Dim d As Object, it As Variant
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    For Each it In coll
        If Not d.Exists(CStr(it)) Then d.Add CStr(it), True
    Next it
    UniqueCountFromCollection = d.Count
End Function

Public Function DictKeysArray(ByVal d As Object) As Variant
    Dim arr() As Variant, i As Long, k As Variant
    If d.Count = 0 Then
        DictKeysArray = Array()
        Exit Function
    End If
    ReDim arr(0 To d.Count - 1)
    i = 0
    For Each k In d.Keys
        arr(i) = k
        i = i + 1
    Next k
    DictKeysArray = arr
End Function

Public Function SortStrings(ByVal arr As Variant) As Variant
    Dim i As Long, j As Long, tmp As String
    If Not IsArray(arr) Then Exit Function
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If StrComp(CStr(arr(j)), CStr(arr(i)), vbTextCompare) < 0 Then
                tmp = CStr(arr(i))
                arr(i) = CStr(arr(j))
                arr(j) = tmp
            End If
        Next j
    Next i
    SortStrings = arr
End Function

Public Function CleanBoqText(ByVal value As Variant) As String
    Dim s As String, lines As Variant, i As Long, ln As String
    Dim res As Collection, outArr() As String
    If IsNull(value) Or IsEmpty(value) Then Exit Function
    If IsError(value) Then Exit Function
    s = JsToStr(value)
    s = ReReplace(s, "_x000D_", vbLf, True)
    s = Replace(s, "\n", vbLf)
    s = Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf)
    s = Replace(s, ChrW(&HA0), " ")
    lines = Split(s, vbLf)
    Set res = New Collection
    For i = LBound(lines) To UBound(lines)
        ln = ReReplace(CStr(lines(i)), "[ \t]+", " ")
        ln = TrimJS(ln)
        If Len(ln) > 0 Then res.Add ln
    Next i
    If res.Count = 0 Then
        CleanBoqText = ""
    Else
        CleanBoqText = JoinCollection(res, vbLf)
    End If
End Function

Public Function ParseBoqNumber(ByVal rawVal As Variant) As Variant
    Dim vt As Long, s As String, m As Object
    On Error GoTo EH
    If IsNull(rawVal) Or IsEmpty(rawVal) Or IsError(rawVal) Then
        ParseBoqNumber = Null
        Exit Function
    End If
    gDebugStage = "PN1"
    vt = VarType(rawVal)
    If vt = 2 Or vt = 3 Or vt = 4 Or vt = 5 Or vt = 6 Or vt = 14 Or vt = 17 Or vt = 20 Then
        If IsNumeric(rawVal) Then
            ParseBoqNumber = CDbl(rawVal)
        Else
            ParseBoqNumber = Null
        End If
        Exit Function
    End If
    gDebugStage = "PN2"
    s = JsToStr(rawVal)
    s = Replace(s, ChrW(&HA0), " ")
    gDebugStage = "PN3"
    s = ReReplace(s, "[\s]+", "")
    gDebugStage = "PN4"
    s = TrimJS(s)
    If Len(s) = 0 Or s = "*" Or s = "-" Or s = "—" Then
        ParseBoqNumber = Null
        Exit Function
    End If
    gDebugStage = "PN5"
    If ReMatch(s, "^-?\d{1,3}(,\d{3})+\.\d+$", False) Then
        s = Replace(s, ",", "")
    ElseIf ReMatch(s, "^-?\d{1,3}(\.\d{3})+,\d+$", False) Then
        s = Replace(s, ".", "")
        s = Replace(s, ",", ".")
    Else
        s = Replace(s, ",", ".")
    End If
    gDebugStage = "PN6"
    Set m = ReFind(s, "^-?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?", False)
    gDebugStage = "PN7"
    If m Is Nothing Then
        ParseBoqNumber = Null
    Else
        gDebugStage = "PN8 " & m.Value
        ParseBoqNumber = Val(CStr(m.Value))
    End If
    Exit Function
EH:
    gDebugStage = gDebugStage & " PNErr:" & Err.Description
    ParseBoqNumber = Null
End Function

Public Function FormatRevision(ByVal rev As Variant) As String
    Dim s As String, m As Object, num As String
    If IsNull(rev) Or IsEmpty(rev) Then Exit Function
    s = TrimJS(JsToStr(rev))
    If Len(s) = 0 Then Exit Function
    Set m = ReFind(s, "^r?(\d+)$", True)
    If Not m Is Nothing Then
        num = TrimLeadingZeros(m.SubMatches(0))
        If Len(num) < 2 Then num = "0" & num
        FormatRevision = num
        Exit Function
    End If
    Set m = ReFind(s, "^r?([A-ZА-ЯЁ])$", True)
    If Not m Is Nothing Then
        FormatRevision = UCase$(m.SubMatches(0))
        Exit Function
    End If
    Set m = ReFind(s, "\d+", False)
    If Not m Is Nothing Then
        num = TrimLeadingZeros(m.Value)
        If Len(num) < 2 Then num = "0" & num
        FormatRevision = num
        Exit Function
    End If
    FormatRevision = s
End Function

Private Function TrimLeadingZeros(ByVal s As String) As String
    Dim i As Long
    Do While Len(s) > 1 And Left$(s, 1) = "0"
        s = Mid$(s, 2)
    Loop
    If s = "0" Then s = "0"
    TrimLeadingZeros = s
End Function

Public Function NormalizeUnit(ByVal unit As Variant) As String
    Dim s As String
    If IsNull(unit) Or IsEmpty(unit) Then Exit Function
    s = JsToStr(unit)
    s = Replace(s, ChrW(&HA0), " ")
    s = ReReplace(s, "\s+", " ")
    s = TrimJS(s)
    If Len(s) = 0 Then Exit Function
    If ReMatch(s, "^[мm]\s*2$", True) Or ReMatch(s, "^м²$", True) Then
        NormalizeUnit = "м²"
    ElseIf ReMatch(s, "^[мm]\s*3$", True) Or ReMatch(s, "^м³$", True) Then
        NormalizeUnit = "м³"
    Else
        NormalizeUnit = s
    End If
End Function

Public Function NormalizeRateCode(ByVal rateCode As Variant) As String
    Dim s As String
    If IsNull(rateCode) Or IsEmpty(rateCode) Then Exit Function
    s = TrimJS(JsToStr(rateCode))
    s = Replace(s, ",", ".")
    s = Replace(s, "А", "A"): s = Replace(s, "а", "a")
    s = Replace(s, "В", "B")
    s = Replace(s, "Е", "E"): s = Replace(s, "е", "e")
    s = Replace(s, "К", "K"): s = Replace(s, "к", "k")
    s = Replace(s, "М", "M")
    s = Replace(s, "Н", "H")
    s = Replace(s, "О", "O"): s = Replace(s, "о", "o")
    s = Replace(s, "Р", "P"): s = Replace(s, "р", "p")
    s = Replace(s, "С", "C"): s = Replace(s, "с", "c")
    s = Replace(s, "Т", "T")
    s = Replace(s, "Х", "X"): s = Replace(s, "х", "x")
    NormalizeRateCode = s
End Function

Public Function GetRateSectionFamily(ByVal rateCode As String) As String
    Dim m As Object, p As String
    Set m = ReFind(TrimJS(rateCode), "^(\d{2})", False)
    If m Is Nothing Then Exit Function
    p = m.SubMatches(0)
    Select Case p
        Case "13": GetRateSectionFamily = "PIPING"
        Case "15", "16": GetRateSectionFamily = "EI"
        Case "14", "17", "18": GetRateSectionFamily = "CIVIL"
        Case Else: GetRateSectionFamily = p
    End Select
End Function

Public Function IsLongSingleWorkLine(ByVal txt As String) As Boolean
    Dim flat As String
    flat = TrimJS(ReReplace(txt, "\s+", " "))
    If Len(flat) = 0 Then
        IsLongSingleWorkLine = True
        Exit Function
    End If
    If Len(flat) > 120 Then
        IsLongSingleWorkLine = True
        Exit Function
    End If
    If Len(flat) > 75 Then
        If ReMatch(flat, "(испытан|промывк|продувк|опрессовк|проверк|пусконалад|индивидуальн|комплексн|гидравлич|пневматич|наладк|калибровк|тестирован|прозвонк|измерен|дефектоскоп|освидетельствован|аттестац|прогрев|сушк|ревизи|опробован|паспортизац|сертификац|поставк|согласно\s+гост)", True) Then
            IsLongSingleWorkLine = True
        End If
    End If
End Function

Public Function IsTkSheet(ByVal sheetName As String) As Boolean
    Dim upper As String
    upper = UCase$(TrimJS(sheetName))
    IsTkSheet = (upper = "TK" Or Left$(upper, 3) = "TK " Or Left$(upper, 3) = "TK(")
End Function

Public Function IsTkFolder(ByVal folderName As String) As Boolean
    IsTkFolder = IsTkSheet(folderName)
End Function

Public Function IsExcludedFolder(ByVal folderName As String) As Boolean
    ' В исходном скрипте CONFIG.EXCLUDED_FOLDERS пуст; оставлено для совместимости.
    IsExcludedFolder = False
End Function

Public Function IsServiceSheetName(ByVal sheetName As String) As Boolean
    Select Case sheetName
        Case CONFIG_SETTINGS_SHEET_NAME, AUDIT_REPORT_SHEET_NAME, AUDIT_DEEP_SHEET_NAME, _
             REV_REGISTRY_SHEET, REV_ARCHIVE_SHEET, REV_CHANGES_SHEET, PDF_RECONCILE_SHEET_NAME
            IsServiceSheetName = True
    End Select
End Function

Public Function IsTruthyCell(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbBoolean Then
        IsTruthyCell = CBool(v)
        Exit Function
    End If
    If IsNumeric(v) Then
        IsTruthyCell = (CDbl(v) <> 0)
        Exit Function
    End If
    Dim s As String
    s = UCase$(TrimJS(CStr(v)))
    If s = "TRUE" Or s = "ИСТИНА" Or s = "1" Or s = "ДА" Or s = "X" Or s = "Х" Or s = "+" Or s = "V" Then IsTruthyCell = True
End Function

Public Function GetLastRow(ByVal ws As Worksheet) As Long
    Dim rng As Range
    On Error Resume Next
    Set rng = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
        SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    On Error GoTo 0
    If rng Is Nothing Then GetLastRow = 0 Else GetLastRow = rng.Row
End Function

Public Function GetLastCol(ByVal ws As Worksheet) As Long
    Dim rng As Range
    On Error Resume Next
    Set rng = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
        SearchOrder:=xlByColumns, SearchDirection:=xlPrevious, MatchCase:=False)
    On Error GoTo 0
    If rng Is Nothing Then GetLastCol = 0 Else GetLastCol = rng.Column
End Function

Public Function GetSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(sheetName)
    On Error GoTo 0
End Function

Public Function GetOrCreateSheet(ByVal wb As Workbook, ByVal sheetName As String, Optional ByVal position As Long = 0) As Worksheet
    Dim ws As Worksheet
    Set ws = GetSheet(wb, sheetName)
    If ws Is Nothing Then
        If position > 0 Then
            Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(position))
        Else
            Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        End If
        ws.Name = sheetName
    End If
    Set GetOrCreateSheet = ws
End Function

Public Function ActiveTargetWorkbook() As Workbook
    Dim wb As Workbook
    On Error Resume Next
    Set wb = ActiveWorkbook
    On Error GoTo 0
    If wb Is Nothing Then
        Err.Raise vbObjectError + 1001, "ВОР/УЗК", "Нет активной книги Excel."
    End If
    Set ActiveTargetWorkbook = wb
End Function

Public Function ActiveTargetSheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ActiveSheet
    On Error GoTo 0
    If ws Is Nothing Then
        Err.Raise vbObjectError + 1002, "ВОР/УЗК", "Нет активного листа Excel."
    End If
    Set ActiveTargetSheet = ws
End Function

Public Function GetRangeValues2D(ByVal ws As Worksheet, ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long) As Variant
    Dim v As Variant, arr() As Variant
    If r1 > r2 Or c1 > c2 Then
        GetRangeValues2D = Empty
        Exit Function
    End If
    v = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2)).Value
    If IsArray(v) Then
        GetRangeValues2D = v
    Else
        ReDim arr(1 To 1, 1 To 1)
        arr(1, 1) = v
        GetRangeValues2D = arr
    End If
End Function

Public Function CollectionRowsTo2D(ByVal rows As Collection, ByVal colCount As Long) As Variant
    Dim arr() As Variant, i As Long, j As Long, rowArr As Variant
    If rows.Count = 0 Then
        CollectionRowsTo2D = Empty
        Exit Function
    End If
    ReDim arr(1 To rows.Count, 1 To colCount)
    For i = 1 To rows.Count
        rowArr = rows(i)
        For j = 0 To colCount - 1
            If j <= UBound(rowArr) Then arr(i, j + 1) = rowArr(j)
        Next j
    Next i
    CollectionRowsTo2D = arr
End Function

Public Function WriteRowCollection(ByVal ws As Worksheet, ByVal startRow As Long, ByVal startCol As Long, ByVal rows As Collection, ByVal colCount As Long) As Long
    Dim arr As Variant
    If rows.Count = 0 Then Exit Function
    arr = CollectionRowsTo2D(rows, colCount)
    ws.Cells(startRow, startCol).Resize(rows.Count, colCount).Value = arr
    WriteRowCollection = rows.Count
End Function

Public Function FolderJoin(ByVal path As String, ByVal name As String) As String
    If Len(path) = 0 Then
        FolderJoin = name
    ElseIf Right$(path, 1) = "\" Then
        FolderJoin = path & name
    Else
        FolderJoin = path & "\" & name
    End If
End Function

Public Function PickFolderDialog(Optional ByVal title As String = "Выберите папку", Optional ByVal initialPath As String = "") As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.title = title
    If Len(initialPath) > 0 Then
        On Error Resume Next
        fd.InitialFileName = initialPath
        On Error GoTo 0
    End If
    If fd.Show = -1 Then
        PickFolderDialog = fd.SelectedItems(1)
        If Right$(PickFolderDialog, 1) = "\" And Len(PickFolderDialog) > 3 Then
            PickFolderDialog = Left$(PickFolderDialog, Len(PickFolderDialog) - 1)
        End If
    Else
        PickFolderDialog = ""
    End If
End Function

Public Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    FileExists = (Len(Dir$(path)) > 0)
    On Error GoTo 0
End Function

Public Function GetTimestampString() As String
    GetTimestampString = Format$(Now, "dd.mm.yyyy hh:nn")
End Function

Public Function GetFileTimestampString() As String
    GetFileTimestampString = Format$(Now, "yyyy.mm.dd_hh-nn")
End Function

Public Sub SetStatus(ByVal text As String)
    On Error Resume Next
    Application.StatusBar = text
    On Error GoTo 0
End Sub

Public Sub ClearStatus()
    On Error Resume Next
    Application.StatusBar = False
    On Error GoTo 0
End Sub

Public Function IsDataSheetName(ByVal wb As Workbook, ByVal sheetName As String, ByVal lastRow As Long) As Boolean
    If IsServiceSheetName(sheetName) Then Exit Function
    If lastRow <= 1 And ReMatch(sheetName, "^(?:Sheet|Лист)\d*$", True) Then Exit Function
    IsDataSheetName = True
End Function

Public Function GetDataSheetsCollection(ByVal wb As Workbook) As Collection
    Dim col As New Collection, ws As Worksheet
    For Each ws In wb.Worksheets
        If IsDataSheetName(wb, ws.Name, GetLastRow(ws)) Then col.Add ws
    Next ws
    Set GetDataSheetsCollection = col
End Function

Public Sub CollectXlsxFilesRecursive(ByVal folderPath As String, ByVal outPaths As Collection)
    Dim fso As Object, folder As Object, f As Object, subFolder As Object
    Dim name As String
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then Exit Sub
    Set folder = fso.GetFolder(folderPath)
    For Each f In folder.Files
        name = f.Name
        If Left$(name, 2) <> "~$" And Left$(name, 5) <> "TEMP_" And Not ReMatch(name, "_BOQ\.xlsx$", True) Then
            If ReMatch(name, "\.xlsx$", True) Then outPaths.Add f.path
        End If
    Next f
    For Each subFolder In folder.SubFolders
        CollectXlsxFilesRecursive subFolder.path, outPaths
    Next subFolder
    On Error GoTo 0
End Sub

Public Function GetFileNameFromPath(ByVal filePath As String) As String
    Dim p As Long
    p = InStrRev(filePath, "\")
    If p > 0 Then GetFileNameFromPath = Mid$(filePath, p + 1) Else GetFileNameFromPath = filePath
End Function

Public Function GetFolderFromPath(ByVal filePath As String) As String
    Dim p As Long
    p = InStrRev(filePath, "\")
    If p > 0 Then GetFolderFromPath = Left$(filePath, p - 1)
End Function

Public Function ExtractDocCodeFromFileName(ByVal fileName As String) As String
    Dim fname As String, m As Object, cleanName As String
    fname = ReReplace(fileName, "\.xlsx$", "", True)
    Set m = ReFind(fname, "^([A-Z0-9]+-[A-Z0-9]+-[A-Z0-9.-]+-BOQ-\d+)", True)
    If Not m Is Nothing Then
        ExtractDocCodeFromFileName = m.SubMatches(0)
        Exit Function
    End If
    cleanName = ReReplace(fname, "_r0*\d+$", "", True)
    Set m = ReFind(cleanName, "(?:MNPZ[A-Z0-9._-]+)", True)
    If Not m Is Nothing Then ExtractDocCodeFromFileName = m.Value
End Function

Public Function IsNumericRaw(ByVal v As Variant) As Boolean
    Dim vt As Long
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    vt = VarType(v)
    IsNumericRaw = (vt = 2 Or vt = 3 Or vt = 4 Or vt = 5 Or vt = 6 Or vt = 14 Or vt = 17 Or vt = 20)
End Function

Public Function CellText(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbString Then
        CellText = TrimJS(CStr(v))
    Else
        CellText = TrimJS(JsToStr(v))
    End If
End Function

Public Function Round4(ByVal n As Double) As Double
    Round4 = Int(n * 10000 + IIf(n >= 0, 0.5, -0.5)) / 10000
End Function

Public Function CellAddressInSheet(ByVal rowNum As Long, ByVal colNum As Long) As String
    CellAddressInSheet = Split(Replace(Application.ConvertFormula("=" & Cells(rowNum, colNum).Address, xlA1, xlA1, xlAbsolute), "$", ""), "=")(1)
End Function

Public Function GetCustomProp(ByVal wb As Workbook, ByVal propName As String) As String
    Dim p As Object
    On Error Resume Next
    For Each p In wb.CustomDocumentProperties
        If StrComp(p.Name, propName, vbTextCompare) = 0 Then
            GetCustomProp = CStr(p.Value)
            Exit Function
        End If
    Next p
    On Error GoTo 0
End Function

Public Sub SetCustomProp(ByVal wb As Workbook, ByVal propName As String, ByVal value As String)
    Dim p As Object, found As Boolean
    On Error Resume Next
    For Each p In wb.CustomDocumentProperties
        If StrComp(p.Name, propName, vbTextCompare) = 0 Then
            p.Value = value
            found = True
            Exit For
        End If
    Next p
    If Not found Then
        wb.CustomDocumentProperties.Add Name:=propName, LinkToContent:=False, Value:=value, Type:=msoPropertyTypeString
    End If
    On Error GoTo 0
End Sub

Public Sub TestNumbersDebug()
    Dim q As Variant
    On Error GoTo EH
    gDebugStage = "start"
    q = ParseBoqNumber("12,5")
    TestResult "q=" & CStr(q) & " stage=" & gDebugStage
    Exit Sub
EH:
    TestResult "ERR: " & Err.Description & " stage=" & gDebugStage
End Sub

Public Sub TestRegexDebug()
    Dim s As String, pat As String
    On Error GoTo EH
    pat = "\d+(?:[.,/]\d+)?\s*(?:""|″|”|'')"
    gDebugStage = "R1"
    s = ReReplace("abc 12,5"" def", pat, "", False)
    TestResult "OK:[" & s & "]"
    Exit Sub
EH:
    TestResult "ERR: " & Err.Description & " @" & gDebugStage & " pat=[" & pat & "]"
End Sub

Public Sub LogTest(ByVal s As String)
    On Error Resume Next
    Dim f As Integer
    f = FreeFile
    Open Environ$("TEMP") & "\boq-addin-test.log" For Append As #f
    Print #f, s
    Close #f
End Sub

Public Sub TestResult(ByVal s As String)
    On Error Resume Next
    LogTest "RESULT: " & s
    ActiveWorkbook.Worksheets(1).Range("ZZ100").Value = s
    Application.StatusBar = s
End Sub

Public Function UiMsg(ByVal prompt As String, Optional ByVal buttons As Long = 64, Optional ByVal title As String = "ВОР / УЗК") As Long
    If gSilentMode Then
        LogTest "UiMsg: " & prompt
        If (buttons And vbYesNo) = vbYesNo Then
            UiMsg = vbYes
        Else
            UiMsg = vbOK
        End If
    Else
        UiMsg = MsgBox(prompt, buttons, title)
    End If
End Function
