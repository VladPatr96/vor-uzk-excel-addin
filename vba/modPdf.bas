Attribute VB_Name = "modPdf"
Option Explicit

Public Function GetPdfRevisionsFolderPath(ByVal wb As Workbook) As String
    Dim ws As Worksheet, s As String
    Set ws = GetSheet(wb, CONFIG_SETTINGS_SHEET_NAME)
    If Not ws Is Nothing Then
        s = TrimJS(CellText(ws.Range("J1").Value))
        If Len(s) > 0 Then
            GetPdfRevisionsFolderPath = s
            Exit Function
        End If
    End If
    GetPdfRevisionsFolderPath = TrimJS(GetCustomProp(wb, "PDF_REVISIONS_FOLDER"))
End Function

Public Sub SavePdfRevisionsFolderPath(ByVal wb As Workbook, ByVal folderPath As String)
    Dim ws As Worksheet
    SetCustomProp wb, "PDF_REVISIONS_FOLDER", TrimJS(folderPath)
    Set ws = GetOrCreateSheet(wb, CONFIG_SETTINGS_SHEET_NAME, 1)
    With ws.Range("I1")
        .Value = "Папка «Ревизии документов» (путь):"
        .Interior.Color = RGB(25, 107, 36)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With
    ws.Range("J1").Value = TrimJS(folderPath)
    ws.Columns(9).ColumnWidth = 34
    ws.Columns(10).ColumnWidth = 45
End Sub

Public Sub ConfigurePdfRevisionsFolderMacro()
    Dim wb As Workbook, current As String, newPath As String
    On Error GoTo EH
    Set wb = ActiveTargetWorkbook()
    current = GetPdfRevisionsFolderPath(wb)
    newPath = PickFolderDialog("Выберите папку «Ревизии документов» (внутри подпапки по шифрам документов)", current)
    If Len(newPath) = 0 Then Exit Sub
    SavePdfRevisionsFolderPath wb, newPath
    UiMsg "Папка «Ревизии документов» сохранена:" & vbCrLf & newPath, vbInformation, "ВОР / УЗК"
    Exit Sub
EH:
    UiMsg "Ошибка настройки папки PDF: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub

Public Function ExtractRevisionFromFileName(ByVal fileName As String) As String
    Dim fname As String, m As Object
    fname = ReReplace(fileName, "\.[^.]+$", "", True)
    fname = ReReplace(fname, "_(?:RU|EN)$", "", True)
    fname = TrimJS(fname)
    Set m = ReFind(fname, "(?:_|-|\s)r(\d+|[A-ZА-ЯЁ])(?=_|-|\s|$)", True)
    If Not m Is Nothing Then
        ExtractRevisionFromFileName = FormatRevision(m.SubMatches(0))
        Exit Function
    End If
    Set m = ReFind(fname, "(?:_|-|\s)rev\.?\s*(\d+|[A-ZА-ЯЁ])(?=_|-|\s|$)", True)
    If Not m Is Nothing Then
        ExtractRevisionFromFileName = FormatRevision(m.SubMatches(0))
    End If
End Function

Public Function CompareRevisionsDesc(ByVal a As String, ByVal b As String) As Long
    Dim sa As String, sb As String, isNumA As Boolean, isNumB As Boolean
    sa = FormatRevision(a)
    sb = FormatRevision(b)
    If sa = sb Then CompareRevisionsDesc = 0: Exit Function
    isNumA = ReMatch(sa, "^\d+$", False)
    isNumB = ReMatch(sb, "^\d+$", False)
    If isNumA And Not isNumB Then CompareRevisionsDesc = -1: Exit Function
    If Not isNumA And isNumB Then CompareRevisionsDesc = 1: Exit Function
    If isNumA And isNumB Then CompareRevisionsDesc = Val(sb) - Val(sa): Exit Function
    CompareRevisionsDesc = StrComp(sb, sa, vbBinaryCompare)
End Function

Public Function NormalizeDescForUid(ByVal desc As String) As String
    Dim s As String
    s = LCase$(desc)
    s = Replace(s, ChrW(&HA0), " ")
    s = ReReplace(s, "\s+", " ")
    NormalizeDescForUid = TrimJS(s)
End Function

Public Function FindLatestPdfForDocCode(ByVal rootPath As String, ByVal docCode As String) As Object
    Dim fso As Object, subFolder As Object, f As Object
    Dim bestPath As String, bestName As String, bestRev As String, bestDate As Date
    Dim rev As String, found As Boolean, decision As Long
    Dim res As Object

    Set res = CreateObject("Scripting.Dictionary")
    res("found") = False: res("name") = "": res("path") = "": res("rev") = ""
    On Error GoTo Done
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set subFolder = Nothing
    If fso.FolderExists(rootPath) Then
        If fso.FolderExists(FolderJoin(rootPath, docCode)) Then
            Set subFolder = fso.GetFolder(FolderJoin(rootPath, docCode))
        Else
            ' Иногда подпапка может отличаться регистром/именем — попробуем поиск по имени
            Dim parent As Object, sf As Object
            Set parent = fso.GetFolder(rootPath)
            For Each sf In parent.SubFolders
                If StrComp(sf.Name, docCode, vbTextCompare) = 0 Then Set subFolder = sf: Exit For
            Next sf
        End If
    End If
    If subFolder Is Nothing Then GoTo Done
    found = False
    For Each f In subFolder.Files
        If ReMatch(f.Name, "\.pdf$", True) Then
            rev = ExtractRevisionFromFileName(f.Name)
            If Not found Then
                bestName = f.Name: bestPath = f.path: bestRev = rev: bestDate = f.DateLastModified: found = True
            Else
                If Len(rev) > 0 And Len(bestRev) > 0 Then
                    decision = CompareRevisionsDesc(rev, bestRev)
                    If decision < 0 Or (decision = 0 And f.DateLastModified > bestDate) Then
                        bestName = f.Name: bestPath = f.path: bestRev = rev: bestDate = f.DateLastModified
                    End If
                ElseIf f.DateLastModified > bestDate Then
                    bestName = f.Name: bestPath = f.path: bestRev = rev: bestDate = f.DateLastModified
                End If
            End If
        End If
    Next f
    If found Then
        res("found") = True: res("name") = bestName: res("path") = bestPath: res("rev") = bestRev
    End If
Done:
    On Error GoTo 0
    Set FindLatestPdfForDocCode = res
End Function

Public Function ExtractPdfTextOcr(ByVal pdfPath As String) As String
    Dim fso As Object, ts As Object, scriptPath As String, outPath As String
    Dim sh As Object, cmd As String, exitCode As Long, text As String
    scriptPath = FolderJoin(Environ$("TEMP"), "boq_pdf_ocr.ps1")
    outPath = FolderJoin(Environ$("TEMP"), "boq_pdf_ocr_out.txt")
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    If fso.FileExists(outPath) Then fso.DeleteFile outPath, True
    On Error GoTo 0
    Set ts = fso.CreateTextFile(scriptPath, True, False)
    ts.Write GetPdfOcrScriptText()
    ts.Close
    cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & scriptPath & """ -PdfPath """ & pdfPath & """ -OutPath """ & outPath & """"
    Set sh = CreateObject("WScript.Shell")
    exitCode = sh.Run(cmd, 0, True)
    If exitCode <> 0 Then
        Err.Raise vbObjectError + 1060, "ВОР/УЗК", "Ошибка OCR PDF (код " & exitCode & "): " & GetFileNameFromPath(pdfPath)
    End If
    If Not fso.FileExists(outPath) Then
        Err.Raise vbObjectError + 1061, "ВОР/УЗК", "OCR не создал результат для " & GetFileNameFromPath(pdfPath)
    End If
    ExtractPdfTextOcr = ReadUtf8File(outPath)
End Function

Public Function ReadUtf8File(ByVal filePath As String) As String
    Dim stream As Object, text As String
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    text = stream.ReadText
    stream.Close
    ReadUtf8File = text
End Function

Private Function IsPdfRateToken(ByVal token As String) As Boolean
    Dim norm As String
    norm = NormalizeRateCode(token)
    If ReMatch(norm, "^\d{4}[A-Z0-9]*\.[0-9]{2}[-.][A-Z0-9._-]+\*?$", True) Then IsPdfRateToken = True: Exit Function
    If ReMatch(norm, "^\d{4}[A-Z0-9]*\.[A-Z0-9._-]+\*?$", True) Then IsPdfRateToken = True: Exit Function
    If ReMatch(norm, "^\d{4}[A-Z0-9]$", True) Then IsPdfRateToken = True
End Function

Private Function IsPdfUnitToken(ByVal token As String) As Boolean
    Dim t As String
    t = TrimJS(Replace(token, ".", ""))
    If ReMatch(t, "^(шт|м2|м²|м3|м³|м|т|кг|тонн|компл|пм|мп|м/м|pc|pcs)$", True) Then IsPdfUnitToken = True: Exit Function
    If ReMatch(TrimJS(token), "^(шт\.?|шт\s*/\s*pcs|м²|м2|м³|м3|м\s*3|м\.?\s*п\.?|п\.?\s*м\.?|м\s*/\s*m|м|компл\.?|тонн|т|кг)$", True) Then IsPdfUnitToken = True
End Function

Public Function ParsePdfLinesToItems(ByVal text As String) As Collection
    Dim items As New Collection, lines As Variant, li As Long, line As String
    Dim tokens As Variant, nTok As Long, i As Long, tok As String
    Dim rateIdx() As Long, rateCount As Long, k As Long, codeIdx As Long, nextIdx As Long
    Dim rateNorm As String, posNumber As String, nameText As String, unitText As String
    Dim qty As Variant, qtyIdx As Long, unitIdx As Long, j As Long, t As String
    Dim item As Object, foundQty As Boolean, foundUnit As Boolean, parsedNum As Variant

    Set ParsePdfLinesToItems = items
    lines = SplitLines(text)
    For li = LBound(lines) To UBound(lines)
        line = TrimJS(CStr(lines(li)))
        If Len(line) > 0 Then
            line = Replace(line, ChrW(&HA0), " ")
            line = ReReplace(line, "[ \t]+", " ")
            tokens = Split(line, " ")
            nTok = UBound(tokens) - LBound(tokens) + 1
            rateCount = 0
            ReDim rateIdx(0 To nTok)
            For i = 0 To nTok - 1
                tok = CStr(tokens(i))
                If Len(tok) > 0 Then
                    ' убираем окружающие знаки препинания
                    tok = TrimJS(Replace(Replace(Replace(tok, ",", ","), ";", ""), ":", ""))
                    If IsPdfRateToken(tok) Then
                        rateIdx(rateCount) = i
                        rateCount = rateCount + 1
                    End If
                End If
            Next i
            If rateCount = 0 Then GoTo NextLine
            For k = 0 To rateCount - 1
                codeIdx = rateIdx(k)
                If k + 1 < rateCount Then nextIdx = rateIdx(k + 1) - 1 Else nextIdx = nTok - 1
                rateNorm = NormalizeRateCode(CStr(tokens(codeIdx)))
                posNumber = ""
                For i = 0 To codeIdx - 1
                    tok = TrimJS(CStr(tokens(i)))
                    If ReMatch(tok, "^\d+[.)]?$", False) Then posNumber = Replace(Replace(tok, ")", ""), ".", ""): Exit For
                Next i
                qtyIdx = -1
                qty = Null
                unitIdx = -1
                foundUnit = False
                For i = nextIdx To codeIdx + 1 Step -1
                    tok = TrimJS(CStr(tokens(i)))
                    parsedNum = ParseBoqNumber(tok)
                    If Not IsNull(parsedNum) Then
                        qtyIdx = i
                        qty = parsedNum
                        Exit For
                    End If
                Next i
                For i = codeIdx + 1 To nextIdx
                    tok = TrimJS(CStr(tokens(i)))
                    If IsPdfUnitToken(tok) Then
                        unitIdx = i
                        unitText = tok
                        foundUnit = True
                        Exit For
                    End If
                Next i
                If Not foundUnit Then unitText = ""
                Dim nameStart As Long, nameEnd As Long
                nameStart = codeIdx + 1
                If foundUnit Then
                    nameEnd = unitIdx - 1
                ElseIf qtyIdx >= 0 Then
                    nameEnd = qtyIdx - 1
                Else
                    nameEnd = nextIdx
                End If
                If nameEnd < nameStart Then nameEnd = nameStart - 1
                nameText = ""
                For i = nameStart To nameEnd
                    tok = TrimJS(CStr(tokens(i)))
                    If Len(tok) > 0 Then
                        If Len(nameText) > 0 Then nameText = nameText & " "
                        nameText = nameText & tok
                    End If
                Next i
                If Len(nameText) = 0 Then
                    ' fallback: всё после кода до количества
                    For i = codeIdx + 1 To nextIdx
                        If i <> qtyIdx And i <> unitIdx Then
                            tok = TrimJS(CStr(tokens(i)))
                            If Len(tok) > 0 Then
                                If Len(nameText) > 0 Then nameText = nameText & " "
                                nameText = nameText & tok
                            End If
                        End If
                    Next i
                End If
                If IsNull(qty) Then qty = 0#
                Set item = CreateObject("Scripting.Dictionary")
                item("pos_number") = posNumber
                item("code") = rateNorm
                item("name") = nameText
                item("unit") = unitText
                item("quantity") = qty
                items.Add item
            Next k
        End If
NextLine:
    Next li
End Function

Public Function FindBestPdfMatchIndex(ByVal rateCode As String, ByVal desc As String, ByVal unit As String, ByVal pdfItems As Collection, ByVal usedMap As Object) As Long
    Dim normRate As String, normUnit As String, normDesc As String
    Dim i As Long, pRate As String, pUnit As String, pName As String, item As Object
    FindBestPdfMatchIndex = -1
    normRate = NormalizeRateCode(rateCode)
    normUnit = NormalizeUnit(unit)
    normDesc = NormalizeDescForUid(desc)
    For i = 1 To pdfItems.Count
        If Not usedMap.Exists(CStr(i)) Then
            Set item = pdfItems(i)
            pRate = NormalizeRateCode(CStr(item("code")))
            pUnit = NormalizeUnit(CStr(item("unit")))
            If Len(normRate) > 0 And pRate = normRate And (Len(normUnit) = 0 Or Len(pUnit) = 0 Or pUnit = normUnit) Then
                FindBestPdfMatchIndex = i
                Exit Function
            End If
        End If
    Next i
    For i = 1 To pdfItems.Count
        If Not usedMap.Exists(CStr(i)) Then
            Set item = pdfItems(i)
            pName = NormalizeDescForUid(CStr(item("name")))
            If Len(pName) > 0 And Len(normDesc) > 0 Then
                If InStr(1, normDesc, Left$(pName, 25), vbBinaryCompare) > 0 Or InStr(1, pName, Left$(normDesc, 25), vbBinaryCompare) > 0 Then
                    FindBestPdfMatchIndex = i
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Public Sub RunPdfReconcileActiveSheetMacro()
    Dim wb As Workbook, ws As Worksheet, folderPath As String, res As Object
    On Error GoTo EH
    Set wb = ActiveTargetWorkbook()
    Set ws = ActiveTargetSheet()
    If IsTkSheet(ws.Name) Or IsServiceSheetName(ws.Name) Then
        UiMsg "Выберите лист марки ВОР (не TK и не служебный).", vbInformation, "ВОР / УЗК"
        Exit Sub
    End If
    folderPath = GetPdfRevisionsFolderPath(wb)
    If Len(folderPath) = 0 Then
        UiMsg "Не задана папка «Ревизии документов». Настройте её на листе «" & CONFIG_SETTINGS_SHEET_NAME & "» (ячейка J1) или через панель.", vbExclamation, "ВОР / УЗК"
        Exit Sub
    End If
    Application.ScreenUpdating = False
    SetStatus "Сверка с PDF..."
    Set res = ReconcileSheetWithPdf(ws, folderPath)
    Application.ScreenUpdating = True
    ClearStatus
    UiMsg "Сверка с PDF завершена для листа «" & ws.Name & "»." & vbCrLf & _
        "Проверено строк: " & res("checkedRows") & vbCrLf & _
        "ОК: " & res("okCount") & ", Расхождений: " & res("mismatchCount") & ", Нет в PDF: " & res("missingInPdfCount") & ", Нет файла: " & res("noFileCount") & vbCrLf & _
        "Лишних позиций (Только в PDF): " & res("onlyInPdfCount"), vbInformation, "ВОР / УЗК"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    ClearStatus
    UiMsg "Ошибка сверки с PDF: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub

Public Function ReconcileSheetWithPdf(ByVal ws As Worksheet, ByVal rootFolderPath As String) As Object
    Dim wb As Workbook, lastRow As Long, bodyRows As Long, i As Long, r As Long, rowNum As Long
    Dim vals As Variant, docCodes As Object, docCode As String, key As Variant
    Dim pdfCache As Object, docPdf As Object, found As Object, txt As String
    Dim items As Collection, justFound As Object
    Dim matchedUsed As Object, usedMap As Object
    Dim rateCode As String, desc As String, unit As String, qty As Double
    Dim matchedIdx As Long, pdfQty As Double, parsedQty As Variant, diff As Double
    Dim stats As Object, checkDate As String, noteText As String
    Dim outM() As Variant, outO() As Variant, formulas() As Variant
    Dim outBg() As Variant, outNotes() As Variant
    Dim onlyRows As Collection, pIt As Object, onlyQty As Double, parsedOnly As Variant
    Dim okCount As Long, mismatchCount As Long, missingInPdfCount As Long, noFileCount As Long, onlyInPdfCount As Long
    Dim idx As Long, p As Long

    Set wb = ws.Parent
    lastRow = GetLastRow(ws)
    If lastRow < 2 Then Err.Raise vbObjectError + 1070, "ВОР/УЗК", "На листе «" & ws.Name & "» нет строк данных."
    bodyRows = lastRow - 1
    vals = GetRangeValues2D(ws, 2, 1, lastRow, 11)
    checkDate = GetTimestampString()

    Set docCodes = CreateObject("Scripting.Dictionary")
    docCodes.CompareMode = 1
    For i = 1 To bodyRows
        docCode = TrimJS(CellText(vals(i, 4)))
        If Len(docCode) > 0 Then docCodes(docCode) = True
    Next i

    Set pdfCache = CreateObject("Scripting.Dictionary")
    pdfCache.CompareMode = 1
    For Each key In docCodes.Keys
        docCode = CStr(key)
        SetStatus "Поиск PDF: " & docCode
        Set found = FindLatestPdfForDocCode(rootFolderPath, docCode)
        Set docPdf = CreateObject("Scripting.Dictionary")
        If CBool(found("found")) Then
            txt = ExtractPdfTextOcr(CStr(found("path")))
            Set items = ParsePdfLinesToItems(txt)
            docPdf("found") = True
            docPdf("fileName") = CStr(found("name"))
            Set docPdf("items") = items
        Else
            docPdf("found") = False
            docPdf("fileName") = ""
            Set docPdf("items") = New Collection
        End If
        Set pdfCache(docCode) = docPdf
    Next key

    Set matchedUsed = CreateObject("Scripting.Dictionary")
    matchedUsed.CompareMode = 1
    ReDim outM(1 To bodyRows, 1 To 1)
    ReDim outO(1 To bodyRows, 1 To 1)
    ReDim formulas(1 To bodyRows, 1 To 1)
    ReDim outBg(1 To bodyRows, 1 To 1)
    ReDim outNotes(1 To bodyRows, 1 To 1)
    okCount = 0: mismatchCount = 0: missingInPdfCount = 0: noFileCount = 0: onlyInPdfCount = 0

    For r = 1 To bodyRows
        rowNum = r + 1
        rateCode = TrimJS(CellText(vals(r, 2)))
        desc = CellText(vals(r, 3))
        docCode = TrimJS(CellText(vals(r, 4)))
        unit = TrimJS(CellText(vals(r, 10)))
        If IsNumericRaw(vals(r, 11)) Then
            qty = CDbl(vals(r, 11))
        Else
            parsedQty = ParseBoqNumber(vals(r, 11))
            If Not IsNull(parsedQty) Then qty = CDbl(parsedQty) Else qty = 0
        End If
        outM(r, 1) = ""
        formulas(r, 1) = "=IF(ISNUMBER(M" & rowNum & "),K" & rowNum & "-M" & rowNum & ","""")"
        If Not pdfCache.Exists(docCode) Then
            noFileCount = noFileCount + 1
            outO(r, 1) = "Нет файла"
            outBg(r, 1) = RGB(241, 243, 244)
            outNotes(r, 1) = ""
            GoTo NextRow
        End If
        Set docPdf = pdfCache(docCode)
        If Not CBool(docPdf("found")) Then
            noFileCount = noFileCount + 1
            outO(r, 1) = "Нет файла"
            outBg(r, 1) = RGB(241, 243, 244)
            outNotes(r, 1) = ""
            GoTo NextRow
        End If
        If Not matchedUsed.Exists(docCode) Then
            Set usedMap = CreateObject("Scripting.Dictionary")
            Set matchedUsed(docCode) = usedMap
        End If
        Set usedMap = matchedUsed(docCode)
        Set items = docPdf("items")
        matchedIdx = FindBestPdfMatchIndex(rateCode, desc, unit, items, usedMap)
        noteText = "PDF: " & CStr(docPdf("fileName")) & vbLf & "Проверено: " & checkDate
        If matchedIdx = -1 Then
            missingInPdfCount = missingInPdfCount + 1
            outO(r, 1) = "Нет в PDF"
            outBg(r, 1) = RGB(254, 247, 224)
            outNotes(r, 1) = noteText
        Else
            usedMap(CStr(matchedIdx)) = True
            Set pIt = items(matchedIdx)
            parsedQty = ParseBoqNumber(pIt("quantity"))
            If Not IsNull(parsedQty) Then pdfQty = CDbl(parsedQty) Else pdfQty = 0
            diff = Round4(qty - pdfQty)
            outM(r, 1) = pdfQty
            If Abs(diff) <= 0.0001 Then
                okCount = okCount + 1
                outO(r, 1) = "ОК"
                outBg(r, 1) = RGB(230, 244, 234)
            Else
                mismatchCount = mismatchCount + 1
                outO(r, 1) = "Расхождение"
                outBg(r, 1) = RGB(252, 232, 230)
            End If
            outNotes(r, 1) = CStr(noteText)
        End If
NextRow:
    Next r

    ws.Cells(1, 13).Value = "Объем PDF"
    ws.Cells(1, 14).Value = "Δ PDF"
    ws.Cells(1, 15).Value = "Статус PDF"
    ws.Range(ws.Cells(2, 13), ws.Cells(lastRow, 14)).NumberFormat = "General"
    ws.Range(ws.Cells(2, 13), ws.Cells(lastRow, 13)).Value = outM
    ws.Range(ws.Cells(2, 14), ws.Cells(lastRow, 14)).Formula = formulas
    ws.Range(ws.Cells(2, 15), ws.Cells(lastRow, 15)).Value = outO
    For r = 1 To bodyRows
        ws.Cells(r + 1, 15).Interior.Color = CLng(outBg(r, 1))
    Next r
    On Error Resume Next
    ws.Range(ws.Cells(2, 15), ws.Cells(lastRow, 15)).ClearComments
    If bodyRows <= 1500 Then
        For r = 1 To bodyRows
            If Len(CStr(outNotes(r, 1))) > 0 Then
                ws.Cells(r + 1, 15).AddComment CStr(outNotes(r, 1))
            End If
        Next r
    End If
    On Error GoTo 0

    Set onlyRows = New Collection
    For Each key In pdfCache.Keys
        docCode = CStr(key)
        Set docPdf = pdfCache(docCode)
        If CBool(docPdf("found")) Then
            Set items = docPdf("items")
            If matchedUsed.Exists(docCode) Then Set usedMap = matchedUsed(docCode) Else Set usedMap = CreateObject("Scripting.Dictionary")
            For i = 1 To items.Count
                If Not usedMap.Exists(CStr(i)) Then
                    Set pIt = items(i)
                    parsedOnly = ParseBoqNumber(pIt("quantity"))
                    If Not IsNull(parsedOnly) Then onlyQty = CDbl(parsedOnly) Else onlyQty = 0
                    onlyInPdfCount = onlyInPdfCount + 1
                    onlyRows.Add Array(ws.Name, "Только в PDF", docCode, "—", _
                        IIf(Len(CStr(pIt("pos_number"))) > 0, "[" & CStr(pIt("pos_number")) & "] ", "") & CStr(pIt("code")) & " — " & CStr(pIt("name")), _
                        CStr(pIt("unit")), 0, onlyQty, Round4(-onlyQty))
                End If
            Next i
        End If
    Next key
    WritePdfOnlySheet wb, ws.Name, onlyRows

    Set stats = CreateObject("Scripting.Dictionary")
    stats("checkedRows") = bodyRows
    stats("okCount") = okCount
    stats("mismatchCount") = mismatchCount
    stats("missingInPdfCount") = missingInPdfCount
    stats("noFileCount") = noFileCount
    stats("onlyInPdfCount") = onlyInPdfCount
    Set ReconcileSheetWithPdf = stats
End Function

Public Sub WritePdfOnlySheet(ByVal wb As Workbook, ByVal sheetName As String, ByVal newRows As Collection)
    Dim ws As Worksheet, headers As Variant, oldVals As Variant, i As Long, lastRow As Long
    Dim kept As Collection, rowArr() As Variant, c As Long, arr As Variant, col As Long
    Dim widths As Variant

    headers = Array("Марка", "Статус", "Шифр документа", "Код/Позиция BOQ", "Позиция PDF", "Ед. изм.", "Объем BOQ", "Объем PDF", "Δ (BOQ - PDF)")
    Set kept = New Collection
    Set ws = GetSheet(wb, PDF_RECONCILE_SHEET_NAME)
    If Not ws Is Nothing Then
        lastRow = GetLastRow(ws)
        If lastRow >= 2 Then
            oldVals = GetRangeValues2D(ws, 2, 1, lastRow, 9)
            For i = 1 To UBound(oldVals, 1)
                If TrimJS(CellText(oldVals(i, 1))) <> sheetName Then
                    ReDim rowArr(0 To 8)
                    For c = 1 To 9
                        rowArr(c - 1) = oldVals(i, c)
                    Next c
                    kept.Add rowArr
                End If
            Next i
        End If
    End If
    Set ws = GetOrCreateSheet(wb, PDF_RECONCILE_SHEET_NAME, 0)
    ws.Cells.Clear
    ws.Range(ws.Cells(1, 1), ws.Cells(1, 9)).Value = headers
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, 9))
        .Interior.Color = RGB(25, 107, 36): .Font.Color = RGB(255, 255, 255): .Font.Bold = True: .HorizontalAlignment = xlCenter
    End With
    For i = 1 To newRows.Count
        kept.Add newRows(i)
    Next i
    If kept.Count > 0 Then
        arr = CollectionRowsTo2D(kept, 9)
        ws.Range(ws.Cells(1 + 1, 1), ws.Cells(1 + kept.Count, 9)).Value = arr
        ws.Range(ws.Cells(2, 7), ws.Cells(1 + kept.Count, 9)).NumberFormat = "General"
        ws.Range(ws.Cells(2, 2), ws.Cells(1 + kept.Count, 2)).Interior.Color = RGB(241, 243, 244)
        ws.Range(ws.Cells(2, 2), ws.Cells(1 + kept.Count, 2)).HorizontalAlignment = xlCenter
    End If
    widths = Array(90, 120, 260, 130, 380, 80, 100, 100, 110)
    For i = LBound(widths) To UBound(widths)
        ws.Columns(i + 1).ColumnWidth = widths(i) / 7.5
    Next i
End Sub

Public Function GetPdfOcrScriptTextForTest() As String
    GetPdfOcrScriptTextForTest = GetPdfOcrScriptText()
End Function
