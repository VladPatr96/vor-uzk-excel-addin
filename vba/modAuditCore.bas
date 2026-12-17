Attribute VB_Name = "modAuditCore"
Option Explicit

Public Function ExtractBoqMetaFromDocCode(ByVal docCode As String, ByVal folderName As String) As BoqMeta
    Dim meta As BoqMeta
    Dim code As String, folderUpper As String, docParts() As String, partCount As Long
    Dim boqIdx As Long, titleIdx As Long, secIdx As Long, markStart As Long, markEnd As Long
    Dim pi As Long, mi As Long, seg As String
    Dim markTokens As Collection, tokenCount As Long
    Dim title As String, section As String, discipline As String, kitMark As String

    code = TrimJS(docCode)
    folderUpper = UCase$(TrimJS(folderName))
    If Len(code) = 0 Then
        If Len(folderUpper) > 0 And Not IsTkSheet(folderUpper) Then meta.KitMark = folderUpper
        ExtractBoqMetaFromDocCode = meta
        Exit Function
    End If

    docParts = Split(code, "-")
    partCount = UBound(docParts) + 1
    If partCount >= 8 Then
        If docParts(2) = "RD" Then
            meta.Title = docParts(3)
            meta.Section = docParts(4)
            meta.Discipline = docParts(5)
            meta.KitMark = docParts(6)
            ExtractBoqMetaFromDocCode = meta
            Exit Function
        End If
    End If

    If folderUpper = "SEO" Or (partCount >= 3 And docParts(2) = "PR" And ReMatch(code, "KRUS-SPEC", True)) Then
        meta.Discipline = "EL"
        If Len(folderUpper) > 0 Then meta.KitMark = folderUpper Else meta.KitMark = "SEO"
        meta.Section = "000"
        If ReMatch(code, "SPEC\.\d+\.1(?:-|$)", True) Then
            meta.Title = "4137.14.1"
        ElseIf ReMatch(code, "SPEC\.\d+(?:-|$)", True) Then
            meta.Title = "4137.14"
        End If
        ExtractBoqMetaFromDocCode = meta
        Exit Function
    End If

    boqIdx = -1
    For pi = 0 To partCount - 1
        If docParts(pi) = "BOQ" Then boqIdx = pi: Exit For
    Next pi

    titleIdx = -1
    For pi = 0 To partCount - 1
        If ReMatch(docParts(pi), "^\d{4}\.\d{2}(?:\.\d+)?$", False) Then
            titleIdx = pi
            title = docParts(pi)
            Exit For
        End If
    Next pi

    secIdx = -1
    If titleIdx <> -1 And titleIdx + 1 < partCount Then
        If ReMatch(docParts(titleIdx + 1), "^\d{3}$", False) Then
            secIdx = titleIdx + 1
            section = docParts(secIdx)
        End If
    ElseIf partCount > 4 Then
        If docParts(2) = "RD" And ReMatch(docParts(4), "^\d{3}$", False) Then
            secIdx = 4
            section = docParts(secIdx)
        End If
    End If

    If secIdx <> -1 Then
        markStart = secIdx + 1
    ElseIf titleIdx <> -1 Then
        markStart = titleIdx + 1
    Else
        markStart = 0
    End If
    If boqIdx <> -1 Then markEnd = boqIdx Else markEnd = partCount

    Set markTokens = New Collection
    For mi = markStart To markEnd - 1
        seg = TrimJS(docParts(mi))
        If Len(seg) > 0 Then
            If Not ReMatch(seg, "^(?:MNPZ|DCU|RD|PR|BOQ)$", True) Then
                If Not ReMatch(seg, "^\d+$", False) And Not ReMatch(seg, "^r\d+$", True) Then
                    If ReMatch(seg, "^[A-Z0-9]{1,10}$", True) Then markTokens.Add seg
                End If
            End If
        End If
    Next mi
    tokenCount = markTokens.Count
    If tokenCount >= 2 Then
        discipline = CStr(markTokens(1))
        kitMark = CStr(markTokens(2))
    ElseIf tokenCount = 1 Then
        discipline = CStr(markTokens(1))
        kitMark = CStr(markTokens(1))
    ElseIf boqIdx >= 2 Then
        discipline = docParts(boqIdx - 1)
        kitMark = docParts(boqIdx - 1)
    End If

    If Len(kitMark) = 0 And Len(folderUpper) > 0 Then kitMark = folderUpper
    If Len(discipline) = 0 And Len(kitMark) > 0 Then discipline = kitMark

    meta.Title = title
    meta.Section = section
    meta.Discipline = discipline
    meta.KitMark = kitMark
    ExtractBoqMetaFromDocCode = meta
End Function

Public Function StripInchDesignations(ByVal text As String) As String
    Dim s As String
    s = ReReplace(text, "\d+(?:[.,/]\d+)?\s*(?:""|″|”|'')", "", False)
    s = ReReplace(s, "[¼½¾⅓⅔⅛⅜⅝⅞]\s*(?:""|″|″|”|'')", "", False)
    StripInchDesignations = s
End Function

Public Function HasUnbalancedQuotes(ByVal text As String) As Boolean
    Dim s As String, withoutInches As String
    Dim dq As Long, lt As Long, gt As Long, openCurly As Long, closeCurly As Long, lowQuote As Long
    s = text
    withoutInches = StripInchDesignations(s)
    dq = CountOccurrences(withoutInches, """") + CountOccurrences(withoutInches, "″")
    If dq Mod 2 <> 0 Then HasUnbalancedQuotes = True: Exit Function
    lt = CountOccurrences(s, "«")
    gt = CountOccurrences(s, "»")
    If lt <> gt Then HasUnbalancedQuotes = True: Exit Function
    openCurly = CountOccurrences(withoutInches, "“")
    closeCurly = CountOccurrences(withoutInches, "”")
    lowQuote = CountOccurrences(withoutInches, "„")
    If openCurly <> closeCurly And lowQuote = 0 Then HasUnbalancedQuotes = True
End Function

Public Function GetDescNoiseRegexList() As Variant
    Dim lf As String
    lf = vbLf
    GetDescNoiseRegexList = Array( _
        "^\d{1,3}$", _
        "^\d{2}\.\d{2}(?:\.\d{2,4})?$", _
        "^[A-ZА-ЯЁ]$", _
        "^(?:шт\.?|м[²2]|м[³3]|м|т|кг)$", _
        "^\d{1,4}[\s" & lf & "]+\d{1,4}$", _
        "НЕФТЕХИМПРОЕКТ", _
        "Этот документ является собственностью|Компания\s*[«""]?КРУС-З[»""]?", _
        "^Формат\s+А\d", _
        "Взам\.\s*инв\.\s*№|Инв\.\s*№\s*подл\.", _
        "Код расценки прайс-листа|ОБЩЕЕ КОЛ-ВО|^Перечень работ$", _
        "^Итого$", _
        "^Согласовано$", _
        "^PS[\s-]?\d{3,4}", _
        "^MNPZ-DCU-(RD|PR)-", _
        "^(?:Лист(?:ов)?|Стадия)(?:\s*№?\s*\d+)?$", _
        "^\s*\*" _
    )
End Function

Public Function IsDescLineNoise(ByVal lineText As String) As Boolean
    Dim pats As Variant, i As Long
    pats = GetDescNoiseRegexList()
    For i = LBound(pats) To UBound(pats)
        If ReMatch(lineText, CStr(pats(i)), True) Then
            IsDescLineNoise = True
            Exit Function
        End If
    Next i
End Function

Public Function NormalizeDescSlashes(ByVal text As String) As String
    Dim lines As Variant, i As Long, ln As String, res As Collection
    lines = SplitLines(text)
    Set res = New Collection
    For i = LBound(lines) To UBound(lines)
        ln = CStr(lines(i))
        ln = ReReplace(ln, "^\s*/+\s*", "", False)
        ln = ReReplace(ln, "\s*/+\s*$", "", False)
        ln = ReReplace(ln, "[ \t]*/{2,}[ \t]*", " / ", False)
        ln = ReReplace(ln, "[ \t]+/[ \t]+", " / ", False)
        ln = ReReplace(ln, "[ \t]+", " ", False)
        ln = ReReplace(ln, "[ \t]+([,.;:])", "$1", False)
        ln = ReReplace(ln, "^\s*/+\s*", "", False)
        ln = ReReplace(ln, "\s*/+\s*$", "", False)
        ln = TrimJS(ln)
        res.Add ln
    Next i
    NormalizeDescSlashes = JoinCollection(res, vbLf)
End Function

Public Function IsBrokenSentenceContinuation(ByVal lineText As String) As Boolean
    Dim a As Boolean, b As Boolean
    a = ReMatch(lineText, "^[а-яё]", False)
    b = ReMatch(lineText, "^(поз\.|оси|ось|л\.|кабел|лоток|труб|жирн|для\s|с\s|в\s)", True)
    If a And Not b Then
        IsBrokenSentenceContinuation = True
    End If
End Function

Public Function ValidateBoqDescription(ByVal desc As String, ByVal docStatsMultiLine As Long, Optional ByVal hasDocStats As Boolean = False) As Collection
    Dim list As New Collection
    Dim trimmed As String, issues As Collection
    Dim noisePatterns As Variant, labels As Variant, i As Long
    Dim lf As String, lines As Variant, lineCount As Long, arrLines() As String
    Dim seen As Object, k As Long, norm As String, ln As String, hasSlash As Boolean
    Dim issue As CIssue

    trimmed = TrimJS(desc)
    If Len(trimmed) = 0 Then
        AddAuditIssue list, 0, False, "КРИТ", "Пустое описание"
        Set ValidateBoqDescription = list
        Exit Function
    End If

    If ReMatch(desc, "_x000D_", True) Or InStr(1, desc, vbCr, vbBinaryCompare) > 0 Then
        AddAuditIssue list, 0, False, "ПРЕД", "Неочищенные маркеры переноса (_x000D_ или \r)"
    End If
    If InStr(1, desc, ChrW(&HA0), vbBinaryCompare) > 0 Then
        AddAuditIssue list, 0, False, "ПРЕД", "Содержит неразрывный пробел (NBSP)"
    End If

    lf = vbLf
    noisePatterns = Array( _
        "(^|" & lf & ")\s*\d{1,3}\s*(?=" & lf & "|$)", _
        "(^|" & lf & ")\s*\d{2}\.\d{2}(?:\.\d{2,4})?\s*(?=" & lf & "|$)", _
        "(^|" & lf & ")\s*[A-ZА-ЯЁ]\s*(?=" & lf & "|$)", _
        "(^|" & lf & ")\s*(?:шт\.?|м[²2]|м[³3]|м|т|кг)\s*($|" & lf & ")", _
        "(^|" & lf & ")\s*\d{1,4}[\r\n\s]+\d{1,4}\s*(?=" & lf & "|$)", _
        "НЕФТЕХИМПРОЕКТ", _
        "Этот документ является собственностью|Компания\s*[«""]?КРУС-З[»""]?", _
        "Формат\s+А\d", _
        "Взам\.\s*инв\.\s*№|Инв\.\s*№\s*подл\.", _
        "Код расценки прайс-листа|ОБЩЕЕ КОЛ-ВО|Перечень работ", _
        "(^|" & lf & ")\s*Итого\s*($|" & lf & ")", _
        "(^|" & lf & ")\s*Согласовано\s*($|" & lf & ")", _
        "(^|" & lf & ")\s*PS[\s-]?\d{3,4}", _
        "MNPZ-DCU-(RD|PR)-", _
        "(^|" & lf & ")\s*(?:Лист(?:ов)?|Стадия)(?:\s*№?\s*\d+)?\s*($|" & lf & ")", _
        "(^|" & lf & ")\s*\*" _
    )
    labels = Array( _
        "изолированный номер листа / штампа (1–3 цифры)", _
        "изолированная дата штампа", _
        "одиночная буква ревизии штампа", _
        "изолированная единица измерения", _
        "блок служебных номеров листов штампа", _
        "штамп НЕФТЕХИМПРОЕКТ", _
        "штамп поставщика КРУС-З", _
        "Формат А3/А4", _
        "штамп инв. №", _
        "заголовок таблицы", _
        "строка «Итого»", _
        "штамп «Согласовано»", _
        "код раздела PS-XXXX", _
        "шифр РД/документа внутри описания", _
        "штамп «Лист / Стадия»", _
        "сноска / примечание со знаком *" _
    )
    For i = LBound(noisePatterns) To UBound(noisePatterns)
        If ReMatch(trimmed, CStr(noisePatterns(i)), True) Then
            AddAuditIssue list, 0, False, "КРИТ", "В описание попал служебный текст (" & CStr(labels(i)) & ")"
        End If
    Next i

    lines = SplitLines(trimmed)
    lineCount = 0
    Set issues = New Collection
    For i = LBound(lines) To UBound(lines)
        ln = TrimJS(CStr(lines(i)))
        If Len(ln) > 0 Then
            issues.Add ln
            lineCount = lineCount + 1
        End If
    Next i
    If lineCount > 0 Then
        ReDim arrLines(0 To lineCount - 1)
        For i = 1 To lineCount
            arrLines(i - 1) = CStr(issues(i))
        Next i
    End If

    If Len(trimmed) < 5 Then AddAuditIssue list, 0, False, "ПРЕД", "Подозрительно короткое описание (< 5 символов)"
    If lineCount = 1 And hasDocStats And docStatsMultiLine >= 3 Then
        AddAuditIssue list, 0, False, "ПРЕД", "Только 1 строка описания, хотя в этом документе обычно 2–3 уровня (возможно, потеряна группа работ)"
    End If
    If lineCount > 4 Then AddAuditIssue list, 0, False, "ПРЕД", "Слишком много уровней (" & lineCount & " строк) — проверьте, не залипли ли соседние позиции"

    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = 1
    For i = 0 To lineCount - 1
        norm = LCase$(ReReplace(arrLines(i), "\s+", " "))
        If seen.Exists(norm) Then
            AddAuditIssue list, 0, False, "ПРЕД", "Дублируется строка внутри описания: """ & Left$(arrLines(i), 60) & """"
            Exit For
        End If
        seen.Add norm, True
    Next i

    hasSlash = False
    For i = 0 To lineCount - 1
        ln = arrLines(i)
        If ReMatch(ln, "^\s*/", False) Or ReMatch(ln, "/\s*$", False) Or ReMatch(ln, "/{2,}", False) Or ReMatch(ln, "[ \t]+/[ \t]+", False) Then
            hasSlash = True
            Exit For
        End If
    Next i
    If hasSlash Then AddAuditIssue list, 0, False, "ПРЕД", "Описание содержит висячий слэш ""/"" в начале/конце строки, сдвоенный слэш ""//"" или изолированный разделитель "" / """
    If HasUnbalancedQuotes(trimmed) Then AddAuditIssue list, 0, False, "ПРЕД", "Нечётное число или незакрытые кавычки (возможно, обрезана перенесённая строка)"

    For i = 1 To lineCount - 1
        If IsBrokenSentenceContinuation(arrLines(i)) Then
            AddAuditIssue list, 0, False, "ПРЕД", "Возможный лишний перенос строки внутри одного предложения: """ & Left$(arrLines(i), 50) & """"
            Exit For
        End If
    Next i
    Set ValidateBoqDescription = list
End Function

Private Sub AddAuditIssue(ByVal coll As Collection, ByVal rowNum As Long, ByVal hasRow As Boolean, ByVal level As String, ByVal message As String)
    Dim it As CIssue
    Set it = New CIssue
    it.RowNum = rowNum
    it.HasRow = hasRow
    it.Level = level
    it.Message = message
    coll.Add it
End Sub

Public Sub TestAuditCoreFromGas()
    On Error GoTo TestFail
    Dim meta As BoqMeta, cases As Variant, i As Long, tc As Variant
    meta = ExtractBoqMetaFromDocCode("MNPZ-DCU-RD-4137.14-001-CA-AZO1-BOQ-001", "AZO")
    AssertEqual meta.Title, "4137.14", "meta title"
    AssertEqual meta.Section, "001", "meta section"
    AssertEqual meta.Discipline, "CA", "meta disc"
    AssertEqual meta.KitMark, "AZO1", "meta kit"
    meta = ExtractBoqMetaFromDocCode("MNPZ-DCU-RD-4137.14.1-000-IN-ATX-BOQ-001", "ATX")
    AssertEqual meta.Title, "4137.14.1", "meta title2"
    AssertEqual meta.KitMark, "ATX", "meta kit2"
    meta = ExtractBoqMetaFromDocCode("MNPZ-DCU-PR-KRUS-SPEC.1-001", "SEO")
    AssertEqual meta.Title, "4137.14", "meta seo title"
    AssertEqual meta.Discipline, "EL", "meta seo disc"
    meta = ExtractBoqMetaFromDocCode("MNPZ-4137.14-002-KM-KMD-001", "KM")
    AssertEqual meta.Discipline, "KM", "meta short disc"
    AssertEqual meta.KitMark, "KMD", "meta short kit"
    meta = ExtractBoqMetaFromDocCode("MNPZ-4137.14-KM-001", "KM")
    AssertEqual meta.Section, "", "meta no sec"
    AssertEqual meta.Discipline, "KM", "meta single"
    meta = ExtractBoqMetaFromDocCode("", "KM")
    AssertEqual meta.KitMark, "KM", "meta empty fallback"

    AssertEqual NormalizeDescSlashes("Окраска//грунтовка"), "Окраска / грунтовка", "slash 1"
    AssertEqual NormalizeDescSlashes("SM-4FC/UPC-ССД и ШКОН-Р/1-4FC-4FC"), "SM-4FC/UPC-ССД и ШКОН-Р/1-4FC-4FC", "slash 2"
    AssertEqual NormalizeDescSlashes("Труба 1/2"" ,  DN50 ;  сталь :  оцинк ."), "Труба 1/2"", DN50; сталь: оцинк.", "slash 3"
    AssertEqual NormalizeDescSlashes("/  Начало   строки //  конец  /"), "Начало строки / конец", "slash 4"
    AssertEqual NormalizeDescSlashes("Строка 1 /  продолжение" & vbLf & "  параметр ,   значение  "), "Строка 1 / продолжение" & vbLf & "параметр, значение", "slash 5"
    AssertEqual NormalizeDescSlashes(""), "", "slash 6"

    Dim issues As Collection
    Set issues = ValidateBoqDescription("Надземные трубопроводы" & vbLf & "Трубки <ДУ50 (<2"") нержавеющая сталь" & vbLf & "TNTA-12-1-S", 5, True)
    AssertEqual issues.Count, 0, "valid desc quotes"
    Set issues = ValidateBoqDescription("Монтаж оптического кросса" & vbLf & "ШКОН-Р/1 с разъёмами FC/UPC", 5, True)
    AssertEqual issues.Count, 0, "valid desc slash"
    Set issues = ValidateBoqDescription("   ", 0, False)
    AssertEqual issues(1).Level, "КРИТ", "empty desc level"
    Set issues = ValidateBoqDescription("Трубопроводы" & vbLf & "НЕФТЕХИМПРОЕКТ" & vbLf & "Формат А3", 0, False)
    Dim foundNoise As Boolean, j As Long
    foundNoise = False
    For j = 1 To issues.Count
        If InStr(1, issues(j).Message, "штамп НЕФТЕХИМПРОЕКТ", vbBinaryCompare) > 0 Then foundNoise = True
    Next j
    If Not foundNoise Then Err.Raise vbObjectError + 2003, , "Test validate: noise stamp not detected"
    TestResult "OK: TestAuditCoreFromGas"
    Exit Sub
TestFail:
    TestResult "ERR: " & Err.Description & " @ " & gDebugStage
End Sub
