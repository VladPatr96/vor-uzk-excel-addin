Attribute VB_Name = "modBoqParser"
Option Explicit

Private Type BoqColMap
    Rate As Long
    Title As Long
    Section As Long
    SubDesc As Long
    Rd As Long
    Unit As Long
    TotalQty As Long
End Type

Private Type BoqRowFields
    Title As String
    Section As String
    RowSubDesc As String
    Unit As String
    TotalQty As Variant
End Type

Public Function ParseBoqData(ByVal rows As Variant, ByVal fileName As String, ByVal folderName As String) As Collection
    Dim docInfo As BoqDocInfo, meta As BoqMeta
    Dim colMap As BoqColMap
    Dim state As New CBoqState
    Dim result As New Collection
    Dim r As Long, c As Long, n As Long, ubR As Long, ubC As Long
    Dim cells() As CellInfo
    Dim rowJoined As String, i As Long, allSmall As Boolean
    Dim rateIdx As Long, rateItem As CellInfo
    Dim rowVals() As Variant

    Set ParseBoqData = result
    If Not IsArray(rows) Then Exit Function
    On Error GoTo EH

    docInfo = ExtractBoqDocInfo(rows, fileName)
    meta = ExtractBoqMetaFromDocCode(docInfo.DocCode, folderName)

    state.IsPzIfKit = ReMatch(TrimJS(folderName), "^(?:PZ|IF)$", True) _
        Or ReMatch(TrimJS(meta.KitMark), "^(?:PZ|IF)$", True) _
        Or ReMatch(TrimJS(meta.Discipline), "^(?:PZ|IF)$", True)
    colMap.Rate = -1: colMap.Title = -1: colMap.Section = -1: colMap.SubDesc = -1
    colMap.Rd = -1: colMap.Unit = -1: colMap.TotalQty = -1

    ubR = UBound(rows, 1): ubC = UBound(rows, 2)
    For r = 1 To ubR
        If ubC >= 1 Then
            ReDim rowVals(0 To ubC - 1)
            For c = 1 To ubC
                rowVals(c - 1) = rows(r, c)
            Next c
        End If
        n = BoqExtractNonEmptyCells(rowVals, cells)
        If n = 0 Then GoTo NextRow

        rowJoined = ""
        For i = 0 To n - 1
            If i > 0 Then rowJoined = rowJoined & " "
            rowJoined = rowJoined & cells(i).Flat
        Next i

        If UpdateBoqColMapFromHeader(rowJoined, cells, n, colMap, state) Then GoTo NextRow

        If IsBoqStampStopRow(rowJoined) Then
            state.InTableBody = False
            state.ResetItem
            GoTo NextRow
        End If
        If Not state.InTableBody Then GoTo NextRow
        If rowJoined = "Перечень работ" Or rowJoined = "Согласовано" Then GoTo NextRow

        Dim hasItogo As Boolean
        hasItogo = False
        For i = 0 To n - 1
            If cells(i).Flat = "Итого" Then hasItogo = True
        Next i
        If hasItogo Then
            state.ResetItem
            GoTo NextRow
        End If

        If n >= 3 Then
            allSmall = True
            For i = 0 To n - 1
                If Not ReMatch(cells(i).Flat, "^\d{1,2}$", False) Then allSmall = False: Exit For
            Next i
            If allSmall Then GoTo NextRow
        End If

        rateIdx = FindBoqRateItem(cells, n, colMap)
        If rateIdx >= 0 Then
            HandleBoqRateRow cells, n, cells(rateIdx), r, state, docInfo, meta, fileName, colMap, result
        Else
            HandleBoqNonRateRow cells, n, colMap, state
        End If
NextRow:
    Next r
    Exit Function
EH:
    Err.Raise Err.Number, , gDebugStage
End Function

Private Function ExtractBoqDocInfo(ByVal rows As Variant, ByVal fileName As String) As BoqDocInfo
    Dim docCode As String, docRevision As String, fname As String
    Dim m As Object, r0 As Long, c0 As Long, v0 As String, rowLine As String
    Dim ubR As Long, ubC As Long, cleanFname As String
    fname = ReReplace(fileName, "\.xlsx$", "", True)
    Set m = ReFind(fname, "_r0*(\d+)", True)
    If Not m Is Nothing Then docRevision = FormatRevision(m.SubMatches(0))
    Set m = ReFind(fname, "^([A-Z0-9]+-[A-Z0-9]+-[A-Z0-9.-]+-BOQ-\d+)", True)
    If Not m Is Nothing Then docCode = m.SubMatches(0)

    If Len(docCode) = 0 Or Len(docRevision) = 0 Then
        ubR = UBound(rows, 1): ubC = UBound(rows, 2)
        For r0 = 1 To ubR
            For c0 = 1 To ubC
                v0 = TrimJS(Replace(CleanBoqText(rows(r0, c0)), vbLf, " "))
                If Len(v0) = 0 Then GoTo NextCell
                If Len(docCode) = 0 Then
                    If ReMatch(v0, "^([A-Z0-9]+-[A-Z0-9]+-[A-Z0-9.-]+-BOQ-\d+)$", True) Then docCode = v0
                End If
                If Len(docRevision) = 0 And ReMatch(v0, "^\d{1,2}$", False) Then
                    rowLine = ""
                    Dim cc As Long
                    For cc = 1 To ubC
                        If cc > 1 Then rowLine = rowLine & "|"
                        rowLine = rowLine & CleanBoqText(rows(r0, cc))
                    Next cc
                    If InStr(1, rowLine, "Зам.", vbBinaryCompare) > 0 Or InStr(1, rowLine, "Нов.", vbBinaryCompare) > 0 Then
                        docRevision = FormatRevision(v0)
                    End If
                End If
NextCell:
            Next c0
        Next r0
    End If

    If Len(docCode) = 0 Then
        cleanFname = ReReplace(fname, "_r0*\d+$", "", True)
        Set m = ReFind(cleanFname, "(?:MNPZ[A-Z0-9._-]+)", True)
        If Not m Is Nothing Then docCode = m.Value
    End If
    ExtractBoqDocInfo.DocCode = docCode
    ExtractBoqDocInfo.DocRevision = docRevision
End Function

Private Function BoqExtractNonEmptyCells(ByRef rowVals() As Variant, ByRef outCells() As CellInfo) As Long
    Dim c As Long, ub As Long, cnt As Long
    Dim rawVal As Variant, cleaned As String, flatCell As String
    If Not IsArray(rowVals) Then
        BoqExtractNonEmptyCells = 0
        Exit Function
    End If
    ub = UBound(rowVals)
    ReDim outCells(0 To ub)
    cnt = 0
    For c = 0 To ub
        rawVal = rowVals(c)
        cleaned = CleanBoqText(rawVal)
        If Len(cleaned) > 0 Then
            flatCell = TrimJS(Replace(cleaned, vbLf, " "))
            If Not IsBoqLeftMarginStamp(flatCell, c) Then
                outCells(cnt).Col = c
                outCells(cnt).Val = rawVal
                outCells(cnt).Str = cleaned
                outCells(cnt).Flat = flatCell
                cnt = cnt + 1
            End If
        End If
    Next c
    If cnt > 0 Then ReDim Preserve outCells(0 To cnt - 1) Else Erase outCells
    BoqExtractNonEmptyCells = cnt
End Function

Private Function UpdateBoqColMapFromHeader(ByVal rowJoined As String, ByRef cells() As CellInfo, ByVal n As Long, ByRef colMap As BoqColMap, ByVal state As CBoqState) As Boolean
    Dim i As Long, item As CellInfo, f As String
    Dim hasPriceListHeader As Boolean, hasGenericRateHeader As Boolean
    If ReMatch(rowJoined, "ОБЩЕЕ\s+КОЛ-ВО", True) Then
        For i = 0 To n - 1
            If ReMatch(cells(i).Flat, "ОБЩЕЕ\s+КОЛ-ВО", True) Then colMap.TotalQty = cells(i).Col
        Next i
        UpdateBoqColMapFromHeader = True
        Exit Function
    End If
    hasPriceListHeader = ReMatch(rowJoined, "Код\s+расценки\s+прайс[-\s]*листа", True)
    hasGenericRateHeader = ReMatch(rowJoined, "Код\s+расценки", True) And ReMatch(rowJoined, "(?:ЕД\.?\s*ИЗМ|Титул|Секция|Описание|Наименование)", True)
    If hasPriceListHeader Or hasGenericRateHeader Then
        For i = 0 To n - 1
            f = cells(i).Flat
            If ReMatch(f, "Код\s+расценки", True) Then
                colMap.Rate = cells(i).Col
            ElseIf ReMatch(f, "титул", True) Then
                colMap.Title = cells(i).Col
            ElseIf ReMatch(f, "секция", True) Then
                colMap.Section = cells(i).Col
            ElseIf ReMatch(f, "^(?:Описание|Наименование(?:\s+работ)?)$", True) Then
                colMap.SubDesc = cells(i).Col
            ElseIf ReMatch(f, "^РД$", True) Then
                colMap.Rd = cells(i).Col
            ElseIf ReMatch(f, "ЕД\.?\s*ИЗМ", True) Then
                colMap.Unit = cells(i).Col
            End If
        Next i
        state.ResetItem
        state.InTableBody = True
        UpdateBoqColMapFromHeader = True
    End If
End Function

Private Function IsBoqStampStopRow(ByVal rowJoined As String) As Boolean
    If ReMatch(rowJoined, "Формат\s+[АA]\d", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "Этот документ является собственностью", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "Компания\s*[«""]?КРУС-З[»""]?", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "НЕФТЕХИМПРОЕКТ", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "АО\s*[«""]?Газпромнефть-МНПЗ[»""]?", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "Комплекс глубокой переработки нефти", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "Установка замедленного коксования", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "Зам\.\s*\d{3,5}-\d{2}", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "(?:Подп\.|Подпись)\s*.*\s*Дата|Дата\s*.*\s*(?:Подп\.|Подпись)", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "Кол\.?\s*уч\.?", True) And ReMatch(rowJoined, "№\s*док\.?", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "Изм\.?", True) And ReMatch(rowJoined, "Лист", True) And ReMatch(rowJoined, "Подп\.?", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "Инв\.\s*№\s*подл\.?", True) Or ReMatch(rowJoined, "Взам\.\s*инв\.\s*№", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "Стадия", True) And ReMatch(rowJoined, "Лист", True) And ReMatch(rowJoined, "Листов", True) Then IsBoqStampStopRow = True: Exit Function
    If ReMatch(rowJoined, "(Разраб\.|Проверил|Т\.?\s*контр\.|Нач\.\s*отд\.|Н\.\s*контр\.|ГИП|Утв\.)", True) Then IsBoqStampStopRow = True: Exit Function
End Function

Private Function IsBoqRateCode(ByVal txt As String) As Boolean
    If ReMatch(txt, "^\d{4}[A-ZА-Я0-9]*[.,]\d{2}[-.][A-ZА-Я0-9._-]+\*?$", True) Then IsBoqRateCode = True: Exit Function
    If ReMatch(txt, "^\d{4}[A-ZА-Я0-9]*\.[A-ZА-Я0-9._-]+\*?$", True) Then IsBoqRateCode = True: Exit Function
    If ReMatch(txt, "^\d{4}[A-ZА-Я0-9]*-\d{2}(?:[-.]\d+)*\*?$", True) Then IsBoqRateCode = True: Exit Function
    If ReMatch(txt, "^\d{4}[A-ZА-Я0-9]$", True) Then IsBoqRateCode = True: Exit Function
End Function

Private Function IsBoqTitle(ByVal txt As String) As Boolean
    IsBoqTitle = ReMatch(txt, "^\d{4}\.\d{2}(?:\.\d+)?$", False)
End Function

Private Function IsBoqUnit(ByVal txt As String) As Boolean
    IsBoqUnit = ReMatch(txt, "^(шт\.?|шт\s*/\s*pcs|м²|м2|м³|м3|м\s*3|м\.?\s*п\.?|п\.?\s*м\.?|м\s*/\s*m|м|компл\.?|тонн|т|кг|фиксированная цена)$", True)
End Function

Private Function FindBoqRateItem(ByRef cells() As CellInfo, ByVal n As Long, ByRef colMap As BoqColMap) As Long
    Dim i As Long
    FindBoqRateItem = -1
    If colMap.Rate <> -1 Then
        For i = 0 To n - 1
            If Abs(cells(i).Col - colMap.Rate) <= 2 And IsBoqRateCode(cells(i).Flat) Then
                FindBoqRateItem = i
                Exit Function
            End If
        Next i
    End If
    For i = 0 To n - 1
        If IsBoqRateCode(cells(i).Flat) And Not IsBoqTitle(cells(i).Flat) Then
            FindBoqRateItem = i
            Exit Function
        End If
    Next i
End Function

Private Function GetBoqRateChapter(ByVal rateCode As String) As String
    Dim m As Object
    Set m = ReFind(TrimJS(rateCode), "^(\d+)(?:[A-Z]*[.,-]|$)", True)
    If Not m Is Nothing Then GetBoqRateChapter = m.SubMatches(0)
End Function

Private Function GetBoqRateGroup(ByVal rateCode As String) As String
    Dim s As String, m As Object
    s = TrimJS(rateCode)
    If Len(s) = 0 Then Exit Function
    Set m = ReFind(s, "^(\d{4}[A-Z]*\.\d{2})(?:[-.]|$)", True)
    If Not m Is Nothing Then
        GetBoqRateGroup = UCase$(m.SubMatches(0))
        Exit Function
    End If
    Set m = ReFind(s, "^(\d{4}[A-Z0-9]+)(?:\.|$)", True)
    If Not m Is Nothing Then
        GetBoqRateGroup = UCase$(m.SubMatches(0))
        Exit Function
    End If
    GetBoqRateGroup = UCase$(Replace(Split(s, "-")(0), "*", ""))
End Function

Private Sub UpdateBoqRateSectionTracking(ByVal rateCode As String, ByVal state As CBoqState)
    Dim rateFamily As String, ratePrefix As String, rateChapter As String, rateGroup As String, m As Object
    rateFamily = GetRateSectionFamily(rateCode)
    Set m = ReFind(rateCode, "^(\d{2})", False)
    If Not m Is Nothing Then ratePrefix = m.SubMatches(0)
    rateChapter = GetBoqRateChapter(rateCode)
    rateGroup = GetBoqRateGroup(rateCode)

    If Len(state.LastRateChapter) > 0 And Len(rateChapter) > 0 And rateChapter <> state.LastRateChapter Then
        state.LastPosTitle = ""
    End If

    If state.GroupUsed Then
        If (Len(state.LastRateFamily) > 0 And Len(rateFamily) > 0 And rateFamily <> state.LastRateFamily) _
           Or (Len(state.LastRatePrefix) > 0 And Len(ratePrefix) > 0 And ratePrefix <> state.LastRatePrefix) _
           Or (Len(state.LastRateChapter) > 0 And Len(rateChapter) > 0 And rateChapter <> state.LastRateChapter) _
           Or (Len(state.LastRateGroup) > 0 And Len(rateGroup) > 0 And rateGroup <> state.LastRateGroup) Then
            state.CurrentGroup = ""
            state.CurrentSubGroup = ""
            state.LastPosTitle = ""
            state.GroupUsed = False
        End If
    End If
    If Len(rateFamily) > 0 Then state.LastRateFamily = rateFamily
    If Len(ratePrefix) > 0 Then state.LastRatePrefix = ratePrefix
    If Len(rateChapter) > 0 Then state.LastRateChapter = rateChapter
    If Len(rateGroup) > 0 Then state.LastRateGroup = rateGroup
End Sub

Private Function ExtractBoqRowFields(ByRef cells() As CellInfo, ByVal n As Long, ByRef rateItem As CellInfo, ByRef colMap As BoqColMap, ByRef meta As BoqMeta) As BoqRowFields
    Dim fields As BoqRowFields
    Dim i As Long, rdItemIdx As Long, rdCol As Long, secCol As Long, unitCol As Long
    Dim title As String, section As String, unit As String, rowSubDesc As String
    Dim tCell As CellInfo, found As Boolean, sCell As CellInfo, uCell As CellInfo
    Dim totalQty As Variant, minQtyCol As Long, parsedRight As Variant, afterSec As Boolean, beforeRd As Boolean
    Dim lines As Collection
    On Error GoTo EH

    rdItemIdx = -1
    If colMap.Rd <> -1 Then
        For i = 0 To n - 1
            If cells(i).Col = colMap.Rd Then rdItemIdx = i: Exit For
        Next i
        If rdItemIdx = -1 Then
            For i = 0 To n - 1
                If Abs(cells(i).Col - colMap.Rd) <= 2 And InStr(1, cells(i).Flat, "MNPZ-", vbBinaryCompare) > 0 Then rdItemIdx = i: Exit For
            Next i
        End If
    End If
    If rdItemIdx = -1 Then
        For i = 0 To n - 1
            If InStr(1, cells(i).Flat, "MNPZ-", vbBinaryCompare) > 0 Then rdItemIdx = i: Exit For
        Next i
    End If
    If rdItemIdx >= 0 Then rdCol = cells(rdItemIdx).Col Else rdCol = colMap.Rd

    title = ""
    If colMap.Title <> -1 Then
        For i = 0 To n - 1
            If cells(i).Col = colMap.Title Then
                If IsBoqTitle(cells(i).Flat) Then title = cells(i).Flat
                Exit For
            End If
        Next i
    End If
    If Len(title) = 0 Then
        For i = 0 To n - 1
            If cells(i).Col > rateItem.Col And IsBoqTitle(cells(i).Flat) Then
                title = cells(i).Flat
                Exit For
            End If
        Next i
        If Len(title) = 0 Then title = meta.Title
    End If

    section = ""
    secCol = colMap.Section
    If colMap.Section <> -1 Then
        For i = 0 To n - 1
            If cells(i).Col = colMap.Section Then
                If ReMatch(cells(i).Flat, "^\d{1,3}$", False) Then
                    section = PadLeft(cells(i).Flat, 3, "0")
                    secCol = cells(i).Col
                End If
                Exit For
            End If
        Next i
    End If
    If Len(section) = 0 Then
        found = False
        For i = 0 To n - 1
            If cells(i).Col > rateItem.Col And (rdCol = -1 Or cells(i).Col < rdCol) And ReMatch(cells(i).Flat, "^\d{3}$", False) Then
                section = cells(i).Flat
                secCol = cells(i).Col
                found = True
                Exit For
            End If
        Next i
        If Not found Then section = meta.Section
    End If

    Set lines = New Collection
    For i = 0 To n - 1
        afterSec = IIf(secCol <> -1, cells(i).Col > secCol, cells(i).Col > rateItem.Col)
        beforeRd = (rdCol = -1 Or cells(i).Col < rdCol)
        If afterSec And beforeRd And Not IsBoqTitle(cells(i).Flat) And Not ReMatch(cells(i).Flat, "^\d{3}$", False) Then
            Dim txtLine As String
            txtLine = CleanBoqCellLines(cells(i).Str)
            If Len(txtLine) > 0 Then lines.Add txtLine
        End If
    Next i
    rowSubDesc = ""
    Dim lit As Variant
    For Each lit In lines
        If Len(rowSubDesc) > 0 Then rowSubDesc = rowSubDesc & vbLf
        rowSubDesc = rowSubDesc & CStr(lit)
    Next lit

    unit = ""
    unitCol = colMap.Unit
    If colMap.Unit <> -1 Then
        For i = 0 To n - 1
            If cells(i).Col = colMap.Unit Then
                unit = cells(i).Flat
                unitCol = cells(i).Col
                Exit For
            End If
        Next i
    End If
    If Len(unit) = 0 Then
        For i = 0 To n - 1
            If (IIf(rdCol = -1, cells(i).Col > rateItem.Col, cells(i).Col > rdCol)) And IsBoqUnit(cells(i).Flat) Then
                unit = cells(i).Flat
                unitCol = cells(i).Col
                Exit For
            End If
        Next i
    End If

    totalQty = ""
    minQtyCol = rateItem.Col
    If rdCol > minQtyCol Then minQtyCol = rdCol
    If unitCol > minQtyCol Then minQtyCol = unitCol
    For i = n - 1 To 0 Step -1
        If cells(i).Col <= minQtyCol Then Exit For
        parsedRight = ParseBoqNumber(cells(i).Val)
        If Not IsNull(parsedRight) Then
            totalQty = parsedRight
            Exit For
        End If
    Next i

    fields.Title = title
    fields.Section = section
    fields.RowSubDesc = rowSubDesc
    fields.Unit = unit
    fields.TotalQty = totalQty
    ExtractBoqRowFields = fields
    Exit Function
EH:
    Err.Raise Err.Number, , gDebugStage
End Function

Private Sub HandleBoqRateRow(ByRef cells() As CellInfo, ByVal n As Long, ByRef rateItem As CellInfo, ByVal rowIndex As Long, ByVal state As CBoqState, ByRef docInfo As BoqDocInfo, ByRef meta As BoqMeta, ByVal fileName As String, ByRef colMap As BoqColMap, ByVal result As Collection)
    Dim firstBeforeRate As CellInfo, startsNewItemOnRateRow As Boolean
    Dim preRateText As String, i As Long, parts As Collection, part As String
    Dim rateCode As String, fields As BoqRowFields, finalDesc As String
    Dim row As Variant
    On Error GoTo EH

    startsNewItemOnRateRow = False
    If n > 0 Then
        firstBeforeRate = cells(0)
        If firstBeforeRate.Col < rateItem.Col And ReMatch(firstBeforeRate.Flat, "^\d+\.?$", False) Then startsNewItemOnRateRow = True
    End If

    Set parts = New Collection
    For i = 0 To n - 1
        If cells(i).Col < rateItem.Col Then
            If Not (startsNewItemOnRateRow And i = 0) Then
                part = CleanBoqCellLines(cells(i).Str)
                If Len(part) > 0 Then parts.Add part
            End If
        End If
    Next i
    preRateText = JoinCollection(parts, " ")

    If startsNewItemOnRateRow Or state.SeenRateInItem Or (Len(preRateText) > 0 And Not state.InItem) Then
        state.InItem = True
        state.SeenRateInItem = False
        Set state.CurrentItemLines = New Collection
    ElseIf state.InItem And Not state.SeenRateInItem And Len(preRateText) > 0 Then
        If IsBoqCompleteWorkItemStart(state.CurrentItemLines, preRateText) Then
            Set state.CurrentItemLines = New Collection
        End If
    End If
    If state.InItem And Not state.SeenRateInItem And Len(preRateText) > 0 Then
        state.CurrentItemLines.Add preRateText
    End If

    rateCode = NormalizeRateCode(rateItem.Flat)
    UpdateBoqRateSectionTracking rateCode, state
    If Len(state.LastRateCode) > 0 And rateCode <> state.LastRateCode Then
        state.LastPosTitle = ""
    End If

    fields = ExtractBoqRowFields(cells, n, rateItem, colMap, meta)
    finalDesc = BuildBoqFinalDescription(state, rateCode, fields.RowSubDesc, startsNewItemOnRateRow)

    If IsNull(fields.TotalQty) Or Len(JsToStr(fields.TotalQty)) = 0 Then
        ' Пропуск строки с пустым объёмом (аналог console.warn в исходнике)
    Else
        row = Array(rateCode, finalDesc, docInfo.DocCode, fields.Title, fields.Section, meta.Discipline, meta.KitMark, docInfo.DocRevision, NormalizeUnit(fields.Unit), fields.TotalQty)
        result.Add row
    End If

    state.LastRateCode = rateCode
    state.SeenRateInItem = True
    Set state.CurrentItemLines = New Collection
    state.GroupUsed = True
    Exit Sub
EH:
    Err.Raise Err.Number, , gDebugStage
End Sub

Private Function BuildBoqFinalDescription(ByVal state As CBoqState, ByVal rateCode As String, ByVal rowSubDesc As String, ByVal startsNewItemOnRateRow As Boolean) As String
    Dim rawLines As Collection, mergedItem As Collection, tmpArr As Variant
    Dim lines As Variant, i As Long, ln As String, dLine As String, dKey As String
    Dim descParts As Collection, seen As Object, res As String, isSingleSubtype As Boolean
    Dim totalItemText As String

    Set rawLines = New Collection
    If Len(state.CurrentGroup) > 0 Then
        lines = SplitLines(state.CurrentGroup)
        For i = LBound(lines) To UBound(lines)
            If Len(CStr(lines(i))) > 0 Then rawLines.Add CStr(lines(i))
        Next i
    End If
    If Len(state.CurrentSubGroup) > 0 Then
        lines = SplitLines(state.CurrentSubGroup)
        For i = LBound(lines) To UBound(lines)
            If Len(CStr(lines(i))) > 0 Then rawLines.Add CStr(lines(i))
        Next i
    End If

    Set mergedItem = New Collection
    If state.CurrentItemLines.Count > 0 Then
        totalItemText = JoinCollection(state.CurrentItemLines, " ")
        totalItemText = TrimJS(ReReplace(totalItemText, "[ \t]+", " "))
        tmpArr = SplitLines(totalItemText)
        Set mergedItem = MergeBoqContinuationLines(tmpArr)
    End If

    If mergedItem.Count > 0 Then
        isSingleSubtype = False
        If mergedItem.Count = 1 Then isSingleSubtype = IsBoqSubtypeLine(CStr(mergedItem(1)))
        If isSingleSubtype And Len(state.LastPosTitle) > 0 Then
            lines = SplitLines(state.LastPosTitle)
            For i = LBound(lines) To UBound(lines)
                If Len(CStr(lines(i))) > 0 Then rawLines.Add CStr(lines(i))
            Next i
            For i = 1 To mergedItem.Count
                rawLines.Add CStr(mergedItem(i))
            Next i
        Else
            For i = 1 To mergedItem.Count
                rawLines.Add CStr(mergedItem(i))
            Next i
            If Not isSingleSubtype Then state.LastPosTitle = JoinCollection(mergedItem, vbLf)
        End If
    ElseIf rateCode = state.LastRateCode And Len(state.LastPosTitle) > 0 Then
        lines = SplitLines(state.LastPosTitle)
        For i = LBound(lines) To UBound(lines)
            If Len(CStr(lines(i))) > 0 Then rawLines.Add CStr(lines(i))
        Next i
    ElseIf startsNewItemOnRateRow And Len(rowSubDesc) = 0 Then
        state.LastPosTitle = ""
    End If

    If Len(rowSubDesc) > 0 Then
        tmpArr = SplitLines(rowSubDesc)
        Dim contMerged As Collection
        Set contMerged = MergeBoqContinuationLines(tmpArr)
        For i = 1 To contMerged.Count
            rawLines.Add CStr(contMerged(i))
        Next i
    End If

    Dim mergedDescArr As Variant, mergedDesc As Collection
    mergedDescArr = CollectionToArray(rawLines)
    Set mergedDesc = MergeBoqContinuationLines(mergedDescArr)

    Set descParts = New Collection
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = 1
    For i = 1 To mergedDesc.Count
        dLine = CleanBoqDescText(CStr(mergedDesc(i)))
        If Len(dLine) > 0 Then
            If Not IsBoqNoiseLine(dLine) Then
                dKey = LCase$(ReReplace(dLine, "\s+", " "))
                If Not seen.Exists(dKey) Then
                    seen.Add dKey, True
                    descParts.Add dLine
                End If
            End If
        End If
    Next i

    res = JoinCollection(descParts, vbLf)
    Dim wordPat As String
    wordPat = "(?:арматура\s+и\s+фланцевые\s+соединения|трубы|отводы|аппараты)(?=[ \t]*(?:" & vbLf & "|$))"
    res = ReReplace(res, "([^\n\s])[ \t]+(" & wordPat & ")", "$1" & vbLf & "$2", True)
    res = ReReplace(res, "([)""»\]])(" & wordPat & ")", "$1" & vbLf & "$2", True)
    res = ReReplace(res, "^\s*/+\s*", "", True)
    res = ReReplace(res, "\s*/+\s*$", "", True)
    BuildBoqFinalDescription = TrimJS(res)
End Function

Private Function FilterBoqGroupHeaderLines(ByVal text As String) As String
    Dim lines As Variant, i As Long, ln As String, res As Collection
    lines = SplitLines(text)
    Set res = New Collection
    For i = LBound(lines) To UBound(lines)
        ln = TrimJS(CStr(lines(i)))
        If Len(ln) > 0 And Not IsBoqNoiseLine(ln) Then
            If Not ReMatch(ln, "^(?:Для\b|Примечани[ея]\b)", True) Then
                If Not ReMatch(ln, "(?:^|\s)\d{4}[A-ZА-Я0-9]*[.,]\d{2}(?:[-.]\d+)*(?:\*|\s|$)", True) Then
                    If Not ReMatch(ln, "(?:^|\s)4137\.\d{2}(?:\.\d+)?(?:\s|$)", False) And Not IsBoqTitle(ln) And Not IsBoqStampStopRow(ln) Then
                        res.Add ln
                    End If
                End If
            End If
        End If
    Next i
    FilterBoqGroupHeaderLines = JoinCollection(res, vbLf)
End Function

Private Function IsBoqSectionHeadingText(ByVal txt As String, ByVal isPzIfKit As Boolean) As Boolean
    Dim s As String
    s = TrimJS(ReReplace(txt, "\s+", " "))
    If Len(s) = 0 Then Exit Function
    If IsBoqAllCapsHeading(s) Then IsBoqSectionHeadingText = True: Exit Function
    If ReMatch(s, "^(?:раздел|подраздел|глава|часть)\s+(?:[IVXLCDM]+|\d+(?:\.\d+)*)\b", True) Then IsBoqSectionHeadingText = True: Exit Function
    If isPzIfKit And ReMatch(s, "^(?:комплект|система|сооружение|здание|участок|блок|объект)\b", True) Then IsBoqSectionHeadingText = True
End Function

Private Function IsBoqAllCapsHeading(ByVal txt As String) As Boolean
    Dim s As String
    s = TrimJS(ReReplace(txt, "\s+", " "))
    If Len(s) < 10 Then Exit Function
    If Not ReMatch(s, "\s", False) Then Exit Function
    If ReMatch(s, "[А-ЯЁA-Z]{3,}", False) And Not ReMatch(s, "[а-яёa-z]", False) Then IsBoqAllCapsHeading = True
End Function

Private Function IsBoqCompleteWorkItemStart(ByVal prevLines As Collection, ByVal nextText As String) As Boolean
    Dim prevText As String, flatNext As String
    If prevLines Is Nothing Then Exit Function
    If prevLines.Count = 0 Or Len(nextText) = 0 Then Exit Function
    prevText = TrimJS(ReReplace(JoinCollection(prevLines, " "), "\s+", " "))
    If Len(prevText) = 0 Then Exit Function
    If ReMatch(prevText, "[,;:\-/(]$", False) Then Exit Function
    If ReMatch(nextText, "^[а-яё]", False) Or ReMatch(nextText, "^[,;:)]", False) Or IsBoqSubtypeLine(nextText) Then Exit Function
    If HasBoqUnclosedQuote(prevText) Then
        IsBoqCompleteWorkItemStart = IsLongSingleWorkLine(nextText) And ReMatch(nextText, "^[А-ЯЁA-Z]", False) And Not ReMatch(nextText, "[""″»]", False)
        Exit Function
    End If
    IsBoqCompleteWorkItemStart = IsLongSingleWorkLine(nextText) Or IsLongSingleWorkLine(prevText)
End Function

Private Sub HandleBoqNonRateRow(ByRef cells() As CellInfo, ByVal n As Long, ByRef colMap As BoqColMap, ByVal state As CBoqState)
    Dim first As CellInfo, isItemNumCol As Boolean, i As Long
    Dim itemFirstText As String, parts As Collection, part As String
    Dim contText As String, rawGroupText As String, groupText As String
    Dim subLinesCount As Long, startFreshGroup As Boolean

    If n = 0 Then Exit Sub
    first = cells(0)
    If colMap.Rate <> -1 Then isItemNumCol = (first.Col < colMap.Rate) Else isItemNumCol = (n >= 2)
    If ReMatch(first.Flat, "^\d+\.?$", False) And isItemNumCol And (n >= 2 Or (colMap.Rate <> -1 And first.Col < colMap.Rate)) Then
        Set parts = New Collection
        For i = 1 To n - 1
            part = CleanBoqCellLines(cells(i).Str)
            If Len(part) > 0 Then parts.Add part
        Next i
        itemFirstText = JoinCollection(parts, " ")
        state.InItem = True
        state.SeenRateInItem = False
        Set state.CurrentItemLines = New Collection
        If Len(itemFirstText) > 0 Then state.CurrentItemLines.Add itemFirstText
        Exit Sub
    End If

    If state.InItem And Not state.SeenRateInItem Then
        Set parts = New Collection
        For i = 0 To n - 1
            part = CleanBoqCellLines(cells(i).Str)
            If Len(part) > 0 Then parts.Add part
        Next i
        contText = JoinCollection(parts, " ")
        If Len(contText) > 0 Then
            If IsBoqSectionHeadingText(contText, state.IsPzIfKit) Then
                state.ResetItem
            ElseIf IsBoqCompleteWorkItemStart(state.CurrentItemLines, contText) Then
                Set state.CurrentItemLines = New Collection
                state.CurrentItemLines.Add contText
                Exit Sub
            Else
                state.CurrentItemLines.Add contText
                Exit Sub
            End If
        Else
            Exit Sub
        End If
    End If

    Set parts = New Collection
    For i = 0 To n - 1
        part = CleanBoqCellLines(cells(i).Str)
        If Len(part) > 0 Then parts.Add part
    Next i
    rawGroupText = JoinCollection(parts, vbLf)
    groupText = FilterBoqGroupHeaderLines(rawGroupText)

    If Len(groupText) > 0 Then
        If IsLongSingleWorkLine(groupText) And Not IsBoqSectionHeadingText(groupText, state.IsPzIfKit) Then
            state.InItem = True
            state.SeenRateInItem = False
            Set state.CurrentItemLines = New Collection
            state.CurrentItemLines.Add groupText
            Exit Sub
        End If
        state.ResetItem
        If groupText = state.CurrentGroup Or groupText = state.CurrentSubGroup Then Exit Sub
        If Len(state.CurrentSubGroup) > 0 Then subLinesCount = UBound(Split(state.CurrentSubGroup, vbLf)) + 1 Else subLinesCount = 0
        startFreshGroup = state.GroupUsed Or Len(state.CurrentGroup) = 0 Or subLinesCount >= 2 _
            Or (IsBoqSectionHeadingText(groupText, state.IsPzIfKit) And Not IsBoqSectionHeadingText(state.CurrentGroup, state.IsPzIfKit))
        If Not startFreshGroup Then
            If Len(state.CurrentSubGroup) > 0 Then
                state.CurrentSubGroup = state.CurrentSubGroup & vbLf & groupText
            Else
                state.CurrentSubGroup = groupText
            End If
        Else
            state.CurrentGroup = groupText
            state.CurrentSubGroup = ""
            state.LastPosTitle = ""
            state.GroupUsed = False
        End If
    ElseIf state.SeenRateInItem Then
        state.ResetItem
    End If
End Sub

Public Function IsBoqNoiseLine(ByVal txt As String) As Boolean
    Dim s As String
    s = TrimJS(txt)
    If Len(s) = 0 Then
        IsBoqNoiseLine = True
        Exit Function
    End If
    If IsBoqIgnoreExact(s) Then
        IsBoqNoiseLine = True
        Exit Function
    End If
    If ReMatch(s, "^\d{4}[A-ZА-Я0-9]*[.,]\d{2}(?:[-.]\d+)*\*?$", True) Then IsBoqNoiseLine = True: Exit Function
    If IsBoqTitle(s) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "^(?:шт\.?|м[²2]|м[³3]|м|т|кг)$", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "^\d{1,4}(?:[\s" & vbLf & "]+" & "\d{1,4})*$", False) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "^\d{2}[./-]\d{2}(?:[./-]\d{2,4})?$", False) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "^[A-ZА-ЯЁ]$", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "^(?:Стр\.?|Страница)\s*\d+(?:\s*(?::|из|/)\s*\d+)?$", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "^(?:№\s*п/п|Код\s+расценки(?:\s+прайс-листа)?|Наименование(?:\s+работ)?|Ед\.?\s*изм\.?|Примечание|Титул|Секция)$", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "^(?:Изм\.?|Кол\.?\s*уч\.?|№\s*док\.?|Подп\.?|Дата|Копировал)$", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "(?:Разраб\.|Проверил|Т\.?\s*контр\.|Нач\.\s*отд\.|Н\.\s*контр\.|ГИП|Утв\.)", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "^\s*\*", True) Or ReMatch(s, "^PS[\s-]?\d+", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "^Формат\s+[АA]\d", True) Or ReMatch(s, "^[АA]\d$", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "Этот документ является собственностью|Компания\s*[«""]?КРУС-З[»""]?", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "Взам\.\s*инв\.\s*№|НЕФТЕХИМПРОЕКТ|^MNPZ-DCU-|^л\.\s*\d+", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "^(?:Лист(?:ов)?|Стадия)(?:\s*№?\s*\d+(?:\s*(?:из|/)\s*\d+)?)?$", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "^Инв\.\s*№|^Подп\.\s*и\s*дата", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "АО\s*[«""]?Газпромнефть-МНПЗ[»""]?|Комплекс глубокой переработки нефти|Установка замедленного коксования", True) Then IsBoqNoiseLine = True: Exit Function
    If ReMatch(s, "Зам\.\s*\d{3,5}-\d{2}", True) Then IsBoqNoiseLine = True: Exit Function
End Function

Private Function IsBoqIgnoreExact(ByVal s As String) As Boolean
    Select Case s
        Case "Описание", "Перечень работ", "Итого", "Согласовано", "Ведомость объемов работ", "ВОР", "№", "№ п/п", _
             "Код расценки", "Код расценки прайс-листа", "Наименование", "Наименование работ", "Титул", "Секция", _
             "Код категории", "Размер", "РД", "Рев.", "ЕД. ИЗМ.", "Ед. изм.", "Примечание", "Кол-во", "Длина", _
             "Ширина / Диаметр", "Высота / Вес", "ОБЩЕЕ КОЛ-ВО"
            IsBoqIgnoreExact = True
    End Select
End Function

Public Function CleanBoqDescText(ByVal txt As String) As String
    Dim s As String, lines As Variant, i As Long, ln As String, res As Collection
    s = ReReplace(txt, "_x000D_", vbLf, True)
    s = Replace(s, "\n", vbLf)
    s = Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf)
    s = Replace(s, ChrW(&HA0), " ")
    s = ReReplace(s, "[ \t]+", " ")
    s = ReReplace(s, "[ \t]+([,.;:])", "$1", False)
    s = ReReplace(s, "/{2,}", "/", False)
    s = ReReplace(s, "(\d)\s+/\s+(?=[^\d/\s])", "$1 / ", False)
    s = ReReplace(s, "([^\d/\s])\s+/\s+(?=\d)", "$1 / ", False)
    lines = Split(s, vbLf)
    Set res = New Collection
    For i = LBound(lines) To UBound(lines)
        ln = TrimJS(Replace(CStr(lines(i)), vbTab, " "))
        ln = ReReplace(CStr(lines(i)), "^\s*/+\s*", "", False)
        ln = ReReplace(ln, "\s*/+\s*$", "", False)
        ln = TrimJS(ln)
        If Len(ln) > 0 Then res.Add ln
    Next i
    CleanBoqDescText = JoinCollection(res, vbLf)
End Function

Public Function CleanBoqCellLines(ByVal s As String) As String
    Dim raw As String, lines As Variant, i As Long, ln As String, res As Collection
    raw = TrimJS(s)
    If Len(raw) = 0 Then Exit Function
    If IsBoqNoiseLine(raw) Then Exit Function
    lines = SplitLines(raw)
    Set res = New Collection
    For i = LBound(lines) To UBound(lines)
        ln = CleanBoqDescText(CStr(lines(i)))
        If Len(ln) > 0 And Not IsBoqNoiseLine(ln) Then res.Add ln
    Next i
    CleanBoqCellLines = JoinCollection(res, vbLf)
End Function

Private Function HasBoqUnclosedQuote(ByVal txt As String) As Boolean
    Dim noInch As String, dq As Long, lt As Long, gt As Long
    noInch = ReReplace(txt, "\d+(?:[.,/]\d+)?\s*(?:""|″|”|'')", "", False)
    noInch = ReReplace(noInch, "[¼½¾⅓⅔⅛⅜⅝⅞]\s*(?:""|″|”|'')", "", False)
    dq = CountOccurrences(noInch, """") + CountOccurrences(noInch, "″")
    If dq Mod 2 <> 0 Then HasBoqUnclosedQuote = True: Exit Function
    lt = CountOccurrences(noInch, "«")
    gt = CountOccurrences(noInch, "»")
    If lt > gt Then HasBoqUnclosedQuote = True
End Function

Private Function MergeBoqContinuationLines(ByVal lines As Variant) As Collection
    Dim out() As String, outCount As Long, i As Long, ln As String
    Dim merged As Collection
    On Error GoTo EH
    ReDim out(0 To UBound(lines) - LBound(lines))
    outCount = 0
    For i = LBound(lines) To UBound(lines)
        ln = TrimJS(CStr(lines(i)))
        If Len(ln) > 0 And Not IsBoqNoiseLine(ln) Then
            If outCount > 0 Then
                If ReMatch(ln, "^[,;:)]+$", False) Or ReMatch(ln, "^[,;:]", False) Then
                    out(outCount - 1) = out(outCount - 1) & ln
                    GoTo NextLine
                End If
                If HasBoqUnclosedQuote(out(outCount - 1)) Or _
                   (ReMatch(ln, "^[а-яё]", False) And Not ReMatch(ln, "^(поз\.|оси|ось|л\.|кабел|лоток|труб|жирн|для\s|с\s|в\s)", True)) Then
                    out(outCount - 1) = out(outCount - 1) & " " & ln
                    GoTo NextLine
                End If
            End If
            out(outCount) = ln
            outCount = outCount + 1
        End If
NextLine:
    Next i
    Set merged = New Collection
    For i = 0 To outCount - 1
        merged.Add out(i)
    Next i
    Set MergeBoqContinuationLines = merged
    Exit Function
EH:
    Err.Raise Err.Number, , gDebugStage
End Function

Private Function IsBoqLeftMarginStamp(ByVal txt As String, ByVal colIdx As Long) As Boolean
    If colIdx <= 3 Then
        If ReMatch(txt, "(Взам\.\s*инв\.\s*№|Инв\.\s*№\s*подл\.|Подп\.\s*и\s*дата|^Согласовано$)", True) Then IsBoqLeftMarginStamp = True
    End If
End Function

Private Function IsBoqSubtypeLine(ByVal txt As String) As Boolean
    Dim s As String
    s = TrimJS(ReReplace(txt, "\s+", " "))
    IsBoqSubtypeLine = ReMatch(s, "^(?:тип|подтип|вариант|исполнение|модификация)\s*[№#]?\s*[a-zа-яё0-9._-]+$", True)
End Function

' Тесты, перенесённые из Audit.gs (запускаются из редактора VBA или макросом)
Public Sub TestParseBoqDataFromGas()
    On Error GoTo TestFail
    Dim rows(1 To 6, 1 To 8) As Variant
    rows(1, 8) = "ОБЩЕЕ КОЛ-ВО"
    rows(2, 1) = "№ п/п": rows(2, 2) = "Код расценки прайс-листа": rows(2, 3) = "Титул": rows(2, 4) = "Секция": rows(2, 5) = "Описание": rows(2, 6) = "РД": rows(2, 7) = "Ед. изм."
    rows(3, 2) = "ТРУБОПРОВОДЫ (окраска)"
    rows(4, 1) = "1": rows(4, 2) = "Массовый расходомер"
    rows(5, 2) = "1535А.01-11": rows(5, 3) = "4137.14": rows(5, 4) = "5": rows(5, 5) = "DSH-101": rows(5, 6) = "MNPZ-DCU-RD-4137.14-005-IN-ATX-BOQ-001": rows(5, 7) = "м2": rows(5, 8) = "12,5"
    rows(6, 1) = "Формат А3"
    Dim parsed As Collection
    Set parsed = ParseBoqData(rows, "MNPZ-DCU-RD-4137.14-000-IN-ATX-BOQ-001_r02.xlsx", "ATX")
    If parsed.Count <> 1 Then Err.Raise vbObjectError + 2001, , "TestParseBoqData: expected 1 row, got " & parsed.Count
    Dim r As Variant
    r = parsed(1)
    AssertEqual r(0), "1535A.01-11", "rate"
    AssertEqual r(1), "ТРУБОПРОВОДЫ (окраска)" & vbLf & "Массовый расходомер" & vbLf & "DSH-101", "desc"
    AssertEqual r(2), "MNPZ-DCU-RD-4137.14-000-IN-ATX-BOQ-001", "docCode"
    AssertEqual r(3), "4137.14", "title"
    AssertEqual r(4), "005", "section"
    AssertEqual r(5), "IN", "discipline"
    AssertEqual r(6), "ATX", "kit"
    AssertEqual r(7), "02", "rev"
    AssertEqual r(8), "м²", "unit"
    AssertEqual r(9), "12.5", "qty"
    TestResult "OK: TestParseBoqDataFromGas"
    Exit Sub
TestFail:
    TestResult "ERR: " & Err.Description & " @ " & gDebugStage
End Sub

Public Sub AssertEqual(ByVal actual As Variant, ByVal expected As Variant, ByVal label As String)
    If JsToStr(actual) <> JsToStr(expected) Then
        Err.Raise vbObjectError + 2099, , "Assert failed [" & label & "]: expected [" & JsToStr(expected) & "], got [" & JsToStr(actual) & "]"
    End If
End Sub
