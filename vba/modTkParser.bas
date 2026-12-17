Attribute VB_Name = "modTkParser"
Option Explicit

Private Type TkColMap
    Rate As Long
    Title As Long
    Section As Long
    Desc As Long
    LineCode As Long
    Iso As Long
    Unit As Long
    Weight As Long
End Type

Private Type TkDocInfo
    DocCode As String
    DocRevision As String
    FallbackTitle As String
    FallbackSection As String
End Type

Private Type TkRowFields
    Title As String
    Section As String
    Iso As String
    LineCode As String
    Unit As String
    Desc As String
End Type

Public Function ParseTkData(ByVal rows As Variant, ByVal fileName As String, ByVal sheetTabName As String) As Collection
    Dim docInfo As TkDocInfo
    Dim colMap As TkColMap
    Dim result As New Collection
    Dim r As Long, c As Long, n As Long, i As Long
    Dim ubR As Long, ubC As Long
    Dim cells() As CellInfo, rowVals() As Variant
    Dim joined As String, onlySmallSeq As Boolean, hasTotal As Boolean
    Dim parsedRow As Variant

    Set ParseTkData = result
    If Not IsArray(rows) Then Exit Function

    docInfo = ExtractTkDocInfo(fileName)
    colMap.Rate = -1: colMap.Title = -1: colMap.Section = -1: colMap.Desc = -1
    colMap.LineCode = -1: colMap.Iso = -1: colMap.Unit = -1: colMap.Weight = -1

    ubR = UBound(rows, 1): ubC = UBound(rows, 2)
    For r = 1 To ubR
        If ubC >= 1 Then
            ReDim rowVals(0 To ubC - 1)
            For c = 1 To ubC
                rowVals(c - 1) = rows(r, c)
            Next c
        End If
        n = TkExtractNonEmptyCells(rowVals, cells)
        If n = 0 Then GoTo NextRow

        joined = ""
        For i = 0 To n - 1
            If i > 0 Then joined = joined & " "
            joined = joined & cells(i).Flat
        Next i
        If IsTkHeaderRow(joined) Then
            UpdateTkColMap cells, n, colMap
            GoTo NextRow
        End If

        If n >= 5 Then
            onlySmallSeq = True
            For i = 0 To n - 1
                If Val(cells(i).Flat) <> i + 1 Then onlySmallSeq = False: Exit For
            Next i
            If onlySmallSeq Then GoTo NextRow
        End If

        hasTotal = False
        For i = 0 To n - 1
            If ReMatch(cells(i).Flat, "^(итого|всего)$", True) Then hasTotal = True
        Next i
        If hasTotal Then GoTo NextRow

        parsedRow = ParseTkRow(cells, n, colMap, docInfo, sheetTabName)
        If Not IsEmpty(parsedRow) Then result.Add parsedRow
NextRow:
    Next r
End Function

Private Function ExtractTkDocInfo(ByVal fileName As String) As TkDocInfo
    Dim info As TkDocInfo
    Dim fname As String, m As Object, docCode As String, docRevision As String
    Dim docParts() As String
    fname = ReReplace(fileName, "\.xlsx$", "", True)
    Set m = ReFind(fname, "_r0*(\d+)", True)
    If Not m Is Nothing Then docRevision = FormatRevision(m.SubMatches(0))
    Set m = ReFind(fname, "^([A-Z0-9]+-[A-Z0-9]+-[A-Z0-9.-]+-BOQ-\d+)", True)
    If Not m Is Nothing Then docCode = m.SubMatches(0)

    info.DocCode = docCode
    info.DocRevision = docRevision
    info.FallbackTitle = ""
    info.FallbackSection = ""
    docParts = Split(docCode, "-")
    If UBound(docParts) + 1 >= 8 Then
        If docParts(2) = "RD" Then
            info.FallbackTitle = docParts(3)
            info.FallbackSection = docParts(4)
        End If
    End If
    ExtractTkDocInfo = info
End Function

Private Function TkExtractNonEmptyCells(ByRef rowVals() As Variant, ByRef outCells() As CellInfo) As Long
    Dim c As Long, ub As Long, cnt As Long
    Dim rawVal As Variant, cleaned As String
    If Not IsArray(rowVals) Then Exit Function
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
    TkExtractNonEmptyCells = cnt
End Function

Private Function IsTkHeaderRow(ByVal joined As String) As Boolean
    If ReMatch(joined, "расценк", True) Then
        If ReMatch(joined, "описан|наименован", True) Or ReMatch(joined, "лини", True) Or ReMatch(joined, "вес|масс", True) Then
            IsTkHeaderRow = True
            Exit Function
        End If
    End If
    If ReMatch(joined, "титул", True) And ReMatch(joined, "секц", True) Then IsTkHeaderRow = True
End Function

Private Sub UpdateTkColMap(ByRef cells() As CellInfo, ByVal n As Long, ByRef colMap As TkColMap)
    Dim i As Long, f As String
    For i = 0 To n - 1
        f = cells(i).Flat
        If ReMatch(f, "расценк", True) Then
            colMap.Rate = cells(i).Col
        ElseIf ReMatch(f, "^титул$", True) Then
            colMap.Title = cells(i).Col
        ElseIf ReMatch(f, "^секц", True) Then
            colMap.Section = cells(i).Col
        ElseIf ReMatch(f, "описан|наименован", True) Then
            colMap.Desc = cells(i).Col
        ElseIf ReMatch(f, "код\s*лини|линия", True) Then
            colMap.LineCode = cells(i).Col
        ElseIf ReMatch(f, "iso|изометр", True) Then
            colMap.Iso = cells(i).Col
        ElseIf ReMatch(f, "ед\.?\s*изм", True) Then
            colMap.Unit = cells(i).Col
        ElseIf ReMatch(f, "вес|масс|кол-во", True) Then
            colMap.Weight = cells(i).Col
        End If
    Next i
End Sub

Private Function ParseTkRow(ByRef cells() As CellInfo, ByVal n As Long, ByRef colMap As TkColMap, ByRef docInfo As TkDocInfo, ByVal sheetTabName As String) As Variant
    Dim rateIdx As Long, i As Long, rateItem As CellInfo
    Dim weight As Variant, rateCode As String, fields As TkRowFields
    Dim lineFull As String, element As String, descOut As String, docOut As String, revOut As String

    rateIdx = -1
    If colMap.Rate <> -1 Then
        For i = 0 To n - 1
            If cells(i).Col = colMap.Rate And IsTkRateCode(cells(i).Flat) Then
                rateIdx = i
                Exit For
            End If
        Next i
    End If
    If rateIdx = -1 Then
        For i = 0 To n - 1
            If IsTkRateCode(cells(i).Flat) Then
                rateIdx = i
                Exit For
            End If
        Next i
    End If
    If rateIdx = -1 Then Exit Function
    rateItem = cells(rateIdx)

    weight = ExtractTkRowWeight(cells, n, rateItem, colMap)
    If IsNull(weight) Then Exit Function

    rateCode = NormalizeRateCode(rateItem.Flat)
    fields = ExtractTkRowFields(cells, n, rateItem, colMap, docInfo)
    lineFull = fields.Title
    If Len(fields.Section) > 0 Then
        If Len(lineFull) > 0 Then lineFull = lineFull & "-"
        lineFull = lineFull & fields.Section
    End If
    If Len(fields.LineCode) > 0 Then
        If Len(lineFull) > 0 Then lineFull = lineFull & "-"
        lineFull = lineFull & fields.LineCode
    End If
    element = ClassifyTkElement(rateCode, fields.Desc, sheetTabName)
    If CONFIG_FILL_TK_TRACE_COLS Then
        descOut = fields.Desc
        docOut = docInfo.DocCode
        revOut = docInfo.DocRevision
    Else
        descOut = ""
        docOut = ""
        revOut = ""
    End If
    ParseTkRow = Array(lineFull, fields.Title, fields.Section, rateCode, element, weight, descOut, docOut, revOut, fields.LineCode, fields.Iso, NormalizeUnit(fields.Unit))
End Function

Private Function ExtractTkRowWeight(ByRef cells() As CellInfo, ByVal n As Long, ByRef rateItem As CellInfo, ByRef colMap As TkColMap) As Variant
    Dim i As Long, directW As Variant, parsedW As Variant
    If colMap.Weight <> -1 Then
        For i = 0 To n - 1
            If cells(i).Col = colMap.Weight Then
                directW = ParseBoqNumber(cells(i).Val)
                If Not IsNull(directW) Then
                    ExtractTkRowWeight = directW
                    Exit Function
                End If
                Exit For
            End If
        Next i
    End If
    For i = n - 1 To 0 Step -1
        If cells(i).Col <= rateItem.Col Then Exit For
        parsedW = ParseBoqNumber(cells(i).Val)
        If Not IsNull(parsedW) Then
            ExtractTkRowWeight = parsedW
            Exit Function
        End If
    Next i
    ExtractTkRowWeight = Null
End Function

Private Function ExtractTkRowFields(ByRef cells() As CellInfo, ByVal n As Long, ByRef rateItem As CellInfo, ByRef colMap As TkColMap, ByRef docInfo As TkDocInfo) As TkRowFields
    Dim fields As TkRowFields
    Dim i As Long, title As String, section As String, iso As String, lineCode As String, unit As String, desc As String
    Dim found As Boolean, m As Object
    Dim bestLen As Long, candIdx As Long, candDesc As String, isOther As Boolean
    Dim parsed As Variant

    title = ""
    If colMap.Title <> -1 Then
        For i = 0 To n - 1
            If cells(i).Col = colMap.Title And IsTkTitle(cells(i).Flat) Then
                title = cells(i).Flat
                Exit For
            End If
        Next i
    End If
    If Len(title) = 0 Then
        For i = 0 To n - 1
            If IsTkTitle(cells(i).Flat) Then
                title = cells(i).Flat
                Exit For
            End If
        Next i
        If Len(title) = 0 Then title = docInfo.FallbackTitle
    End If

    section = ""
    If colMap.Section <> -1 Then
        For i = 0 To n - 1
            If cells(i).Col = colMap.Section And ReMatch(cells(i).Flat, "^\d{1,3}$", False) Then
                section = PadLeft(cells(i).Flat, 3, "0")
                Exit For
            End If
        Next i
    End If
    If Len(section) = 0 Then
        found = False
        For i = 0 To n - 1
            If cells(i).Col > rateItem.Col And ReMatch(cells(i).Flat, "^\d{3}$", False) Then
                section = cells(i).Flat
                found = True
                Exit For
            End If
        Next i
        If Not found Then section = docInfo.FallbackSection
    End If

    iso = ""
    If colMap.Iso <> -1 Then
        For i = 0 To n - 1
            If cells(i).Col = colMap.Iso Then iso = cells(i).Flat: Exit For
        Next i
    End If
    If Len(iso) = 0 Then
        For i = 0 To n - 1
            If ReMatch(cells(i).Flat, "ISO-", True) Then iso = cells(i).Flat: Exit For
        Next i
    End If

    lineCode = ""
    If colMap.LineCode <> -1 Then
        For i = 0 To n - 1
            If cells(i).Col = colMap.LineCode Then lineCode = cells(i).Flat: Exit For
        Next i
    End If
    If Len(lineCode) = 0 And Len(iso) > 0 Then
        Set m = ReFind(iso, "ISO-([A-Z0-9-]+\s*\d*)", True)
        If Not m Is Nothing Then lineCode = TrimJS(m.SubMatches(0))
    End If

    unit = "кг"
    If colMap.Unit <> -1 Then
        For i = 0 To n - 1
            If cells(i).Col = colMap.Unit Then unit = cells(i).Flat: Exit For
        Next i
    Else
        For i = 0 To n - 1
            If cells(i).Col > rateItem.Col And IsTkUnit(cells(i).Flat) Then unit = cells(i).Flat: Exit For
        Next i
    End If

    desc = ""
    If colMap.Desc <> -1 Then
        For i = 0 To n - 1
            If cells(i).Col = colMap.Desc Then desc = cells(i).Str: Exit For
        Next i
    End If
    If Len(desc) = 0 Then
        bestLen = -1
        candIdx = -1
        For i = 0 To n - 1
            isOther = False
            If cells(i).Flat = rateItem.Flat Or cells(i).Flat = title Or cells(i).Flat = section Or cells(i).Flat = iso Or cells(i).Flat = lineCode Or cells(i).Flat = unit Then isOther = True
            parsed = ParseBoqNumber(cells(i).Val)
            If Not isOther And IsNull(parsed) Then
                If Len(cells(i).Str) > bestLen Then
                    bestLen = Len(cells(i).Str)
                    candIdx = i
                    candDesc = cells(i).Str
                End If
            End If
        Next i
        If candIdx >= 0 Then desc = candDesc
    End If

    fields.Title = title
    fields.Section = section
    fields.Iso = iso
    fields.LineCode = lineCode
    fields.Unit = unit
    fields.Desc = desc
    ExtractTkRowFields = fields
End Function

Private Function IsTkRateCode(ByVal txt As String) As Boolean
    If ReMatch(txt, "^4137\.", False) Then Exit Function
    If ReMatch(txt, "^\d{4}[A-ZА-Я0-9]*\.[A-ZА-Я0-9._-]+\*?$", True) Then IsTkRateCode = True: Exit Function
    If ReMatch(txt, "^\d{4}[A-ZА-Я0-9]$", True) Then IsTkRateCode = True
End Function

Private Function IsTkTitle(ByVal txt As String) As Boolean
    IsTkTitle = ReMatch(txt, "^\d{4}\.\d{2}(?:\.\d+)?$", False)
End Function

Private Function IsTkUnit(ByVal txt As String) As Boolean
    IsTkUnit = ReMatch(txt, "^(кг|т|тонн|м|м\.?\s*п\.?|п\.?\s*м\.?|шт\.?|компл\.?)$", True)
End Function

Private Function ClassifyTkElement(ByVal rateCode As String, ByVal desc As String, ByVal tabName As String) As String
    Dim rc As String, text As String
    rc = TrimJS(rateCode)
    text = LCase$(desc & " " & tabName)
    If ReMatch(rc, "^1815\.01E", True) Or ReMatch(text, "(конструкц|опор)", False) Then
        ClassifyTkElement = "Опоры"
    ElseIf ReMatch(rc, "^1321[1H]$", True) Or ReMatch(text, "(арматур|клапан|задвиж|кран)", False) Then
        ClassifyTkElement = "Арматура"
    Else
        ClassifyTkElement = "Труба"
    End If
End Function

Public Sub TestParseTkDataFromGas()
    On Error GoTo TestFail
    Dim rows(1 To 5, 1 To 8) As Variant
    rows(1, 1) = "Титул": rows(1, 2) = "Секция": rows(1, 3) = "Код расценки": rows(1, 4) = "Описание": rows(1, 5) = "Код линии": rows(1, 6) = "ISO": rows(1, 7) = "Ед. изм.": rows(1, 8) = "Вес, кг"
    rows(2, 1) = "4137.14": rows(2, 2) = "1": rows(2, 3) = "1320.01.S01": rows(2, 4) = "Труба бесшовная DN50": rows(2, 5) = "P-101": rows(2, 6) = "ISO-P-101": rows(2, 7) = "кг": rows(2, 8) = "125,5"
    rows(3, 1) = "4137.14": rows(3, 2) = "001": rows(3, 3) = "1815.01E": rows(3, 4) = "Опора скользящая": rows(3, 5) = "P-101": rows(3, 6) = "ISO-P-101": rows(3, 7) = "кг": rows(3, 8) = 42
    rows(4, 1) = "4137.14": rows(4, 2) = "001": rows(4, 3) = "13211": rows(4, 4) = "Задвижка клиновая DN100": rows(4, 5) = "P-101": rows(4, 6) = "ISO-P-101": rows(4, 7) = "кг": rows(4, 8) = 80
    rows(5, 4) = "Итого": rows(5, 8) = 247.5
    Dim parsed As Collection
    Set parsed = ParseTkData(rows, "MNPZ-DCU-RD-4137.14-001-TK-TK-BOQ-001_r03.xlsx", "Трубопроводы")
    If parsed.Count <> 3 Then Err.Raise vbObjectError + 2002, , "TestParseTkData: expected 3 rows, got " & parsed.Count
    Dim first As Variant, second As Variant, third As Variant
    first = parsed(1): second = parsed(2): third = parsed(3)
    AssertEqual first(0), "4137.14-001-P-101", "line"
    AssertEqual first(2), "001", "section"
    AssertEqual first(4), "Труба", "element1"
    AssertEqual first(5), "125.5", "weight"
    AssertEqual first(8), "03", "rev"
    AssertEqual second(4), "Опоры", "element2"
    AssertEqual third(4), "Арматура", "element3"
    TestResult "OK: TestParseTkDataFromGas"
    Exit Sub
TestFail:
    TestResult "ERR: " & Err.Description & " @ " & gDebugStage
End Sub
