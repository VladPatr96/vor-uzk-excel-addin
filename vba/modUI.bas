Attribute VB_Name = "modUI"
Option Explicit

Public gFixRecs As Collection
Public gLastAuditSheetName As String
Public gLastAuditSummary As String

Public Sub OpenPanelMacro()
    On Error Resume Next
    frmPanel.Show vbModeless
End Sub

Public Sub AuditActiveSheetInteractiveMacro()
    Dim wb As Workbook, ws As Worksheet, res As Object, recs As Collection
    Dim summaryRows As Collection, issues As Collection, counts As Object
    Dim folderFiles As Variant, missing As Long, status As String, i As Long, crit As Long, warn As Long
    Dim msg As String, rec As Object, k As Long, rowArr As Variant

    On Error GoTo EH
    Set wb = ActiveTargetWorkbook()
    Set ws = ActiveTargetSheet()
    If IsServiceSheetName(ws.Name) Or (ws.Name = "Sheet1" And GetLastRow(ws) <= 1) Then
        UiMsg "Выберите лист данных (ВОР или TK).", vbInformation, "ВОР / УЗК"
        Exit Sub
    End If
    Application.ScreenUpdating = False
    SetStatus "Аудит листа " & ws.Name & "..."
    Set res = AuditSheetForSidebar(wb, ws.Name)
    Application.ScreenUpdating = True
    ClearStatus
    Set gLastAuditResult = res
    gLastAuditSheetName = ws.Name
    Set gFixRecs = res("recs")

    crit = CLng(res("critCount")): warn = CLng(res("warnCount"))
    folderFiles = res("folderFilesCount")
    If IsNull(folderFiles) Then folderFiles = "—"
    missing = CLng(res("missingFilesCount"))
    If crit > 0 Then
        status = "КРИТ. ОШИБКИ"
    ElseIf warn > 0 Then
        status = "ЕСТЬ ПРЕДУПРЕЖДЕНИЯ"
    Else
        status = "OK"
    End If
    Set summaryRows = New Collection
    summaryRows.Add Array(ws.Name, folderFiles, res("docsCount"), missing, res("totalRows"), crit, warn, status)
    Set issues = res("issues")
    WriteAuditReportSheet wb, summaryRows, issues

    gLastAuditSummary = "Лист: " & ws.Name & vbCrLf & _
        "Строк: " & res("totalRows") & ", документов: " & res("docsCount") & vbCrLf & _
        "КРИТ: " & crit & ", ПРЕД: " & warn & vbCrLf & _
        "Автоисправимых рекомендаций: " & gFixRecs.Count

    If gFixRecs.Count = 0 And crit = 0 And warn = 0 Then
        UiMsg "Замечаний не обнаружено. Лист «" & ws.Name & "» в порядке.", vbInformation, "ВОР / УЗК"
        Exit Sub
    End If
    If gFixRecs.Count = 0 Then
        UiMsg gLastAuditSummary & vbCrLf & "Автоисправимых рекомендаций нет — подробности на листе «" & AUDIT_REPORT_SHEET_NAME & "».", vbInformation, "ВОР / УЗК"
        Exit Sub
    End If
    If Not gSilentMode Then frmFixes.Show vbModal
    Exit Sub
EH:
    Application.ScreenUpdating = True
    ClearStatus
    UiMsg "Ошибка аудита: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub

Public Sub RunFixesFromForm(ByVal ids As Collection)
    Dim wb As Workbook, ws As Worksheet, res As Object, audit As Object
    Dim summaryRows As Collection, counts As Object
    Dim folderFiles As Variant, missing As Long, status As String, crit As Long, warn As Long
    On Error GoTo EH
    Set wb = ActiveTargetWorkbook()
    Set ws = GetSheet(wb, gLastAuditSheetName)
    If ws Is Nothing Then Err.Raise vbObjectError + 1080, "ВОР/УЗК", "Лист «" & gLastAuditSheetName & "» не найден."
    Application.ScreenUpdating = False
    SetStatus "Применение исправлений..."
    Set res = ApplyAuditRecommendations(ws, ids)
    Set audit = res("audit")
    Set gLastAuditResult = audit
    Set gFixRecs = audit("recs")
    Application.ScreenUpdating = True
    ClearStatus

    crit = CLng(audit("critCount")): warn = CLng(audit("warnCount"))
    folderFiles = audit("folderFilesCount")
    If IsNull(folderFiles) Then folderFiles = "—"
    missing = CLng(audit("missingFilesCount"))
    If crit > 0 Then
        status = "КРИТ. ОШИБКИ"
    ElseIf warn > 0 Then
        status = "ЕСТЬ ПРЕДУПРЕЖДЕНИЯ"
    Else
        status = "OK"
    End If
    Set summaryRows = New Collection
    summaryRows.Add Array(ws.Name, folderFiles, audit("docsCount"), missing, audit("totalRows"), crit, warn, status)
    WriteAuditReportSheet wb, summaryRows, audit("issues")

    UiMsg "Исправления применены!" & vbCrLf & _
        "Рекомендаций выбрано: " & res("appliedCount") & vbCrLf & _
        "Изменено строк: " & res("changedRows") & vbCrLf & _
        "Оформление применено: " & IIf(CBool(res("formattingApplied")), "да", "нет") & vbCrLf & vbCrLf & _
        "Осталось замечаний — КРИТ: " & crit & ", ПРЕД: " & warn & vbCrLf & _
        "Подробности на листе «" & AUDIT_REPORT_SHEET_NAME & "».", vbInformation, "ВОР / УЗК"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    ClearStatus
    UiMsg "Ошибка применения исправлений: " & Err.Description, vbExclamation, "ВОР / УЗК"
End Sub
