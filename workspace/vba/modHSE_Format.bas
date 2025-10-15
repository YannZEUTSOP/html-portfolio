Attribute VB_Name = "modHSE_Format"
Option Explicit

Public Sub BuildFormattedAnalysis(ByVal sourceSheetName As String, ByVal wb As Workbook)
    Dim wsSrc As Worksheet
    On Error Resume Next
    Set wsSrc = wb.Worksheets(sourceSheetName)
    On Error GoTo 0
    If wsSrc Is Nothing Then Exit Sub

    Dim analysisName As String
    analysisName = "Outil d'analyse - " & sourceSheetName

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(analysisName)
    On Error GoTo 0
    If ws Is Nothing Then Set ws = EnsureSheet(wb, analysisName) Else ws.Cells.Clear

    ' Title row
    With ws.Range("A1")
        .Value = "Outil d'analyse service HSE"
        .Font.Bold = True
        .Font.Size = 16
    End With

    ' Collaborator group header rows 3 to 5, A:G merged with label
    ws.Range("A3:G5").Merge
    With ws.Range("A3")
        .Value = "Informations Collaborateurs"
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Font.Bold = True
        .Interior.Color = RGB(226, 239, 218)
    End With

    ' Row 6 column labels A:G
    Dim labels As Variant
    labels = Array("ID Utilisateur", "Nom du collaborateur", "Mail du collaborateur", "Service du collaborateur", _
                   "Nom du manager", "Service Parent Associés", "Utilisateur - Centre de coûts")
    Dim i As Long
    For i = 0 To UBound(labels)
        ws.Cells(6, i + 1).Value = labels(i)
        ws.Cells(6, i + 1).Font.Bold = True
        ws.Cells(6, i + 1).Interior.Color = RGB(242, 242, 242)
    Next i

    ' Map source columns
    Dim colID As Long: colID = FindColumnByHeader(wsSrc, "Utilisateur - ID d'utilisateur"): If colID = 0 Then colID = FindColumnByHeader(wsSrc, "User - User ID")
    Dim colName As Long: colName = FindColumnByHeader(wsSrc, "Utilisateur - Nom complet de l'utilisateur"): If colName = 0 Then colName = FindColumnByHeader(wsSrc, "User - User Full Name")
    Dim colMail As Long: colMail = FindColumnByHeader(wsSrc, "Utilisateur - E-mail de l'utilisateur"): If colMail = 0 Then colMail = FindColumnByHeader(wsSrc, "User - User Email")
    Dim colSvc As Long: colSvc = FindColumnByHeader(wsSrc, "Utilisateur – Service"): If colSvc = 0 Then colSvc = FindColumnByHeader(wsSrc, "Utilisateur - Service"): If colSvc = 0 Then colSvc = FindColumnByHeader(wsSrc, "User - Supervisory Org")
    Dim colMgr As Long: colMgr = FindColumnByHeader(wsSrc, "Utilisateur - Manager - Nom complet de l'utilisateur"): If colMgr = 0 Then colMgr = FindColumnByHeader(wsSrc, "User - Manager - User Full Name")
    Dim colSvcP As Long: colSvcP = FindColumnByHeader(wsSrc, "Utilisateur - Service Parent"): If colSvcP = 0 Then colSvcP = FindColumnByHeader(wsSrc, "User - Supervisory Org Parent")
    Dim colCost As Long: colCost = FindColumnByHeader(wsSrc, "Utilisateur - Centre de coûts"): If colCost = 0 Then colCost = FindColumnByHeader(wsSrc, "User - Cost Center")
    Dim colTheme As Long: colTheme = FindColumnByHeader(wsSrc, "Thème")
    Dim colTrain As Long: colTrain = FindColumnByHeader(wsSrc, "Formation - Titre de la formation"): If colTrain = 0 Then colTrain = FindColumnByHeader(wsSrc, "Training - Training Title")
    Dim colStatus As Long: colStatus = FindColumnByHeader(wsSrc, "Récapitulatif - Statut du récapitulatif"): If colStatus = 0 Then colStatus = FindColumnByHeader(wsSrc, "Transcript - Transcript Status")

    If colID * colName * colMail * colSvc * colMgr * colSvcP * colCost * colTheme * colTrain * colStatus = 0 Then
        MsgBox "Colonnes requises introuvables dans " & wsSrc.Name, vbExclamation
        Exit Sub
    End If

    ' Build theme -> formations mapping (unique)
    Dim lastRow As Long: lastRow = wsSrc.Cells(wsSrc.Rows.Count, 1).End(xlUp).Row
    Dim themeToForms As Object: Set themeToForms = CreateObject("Scripting.Dictionary")
    Dim r As Long
    For r = 2 To lastRow
        Dim th As String: th = CStr(wsSrc.Cells(r, colTheme).Value)
        Dim tr As String: tr = CStr(wsSrc.Cells(r, colTrain).Value)
        If Len(Trim$(th)) > 0 And Len(Trim$(tr)) > 0 Then
            If Not themeToForms.Exists(th) Then themeToForms.Add th, CreateObject("Scripting.Dictionary")
            If Not themeToForms(th).Exists(tr) Then themeToForms(th).Add tr, True
        End If
    Next r

    ' Place themes and formations headers starting at H3..: theme spans rows 3-5 over its number of formations; row 6 list formations
    Dim curCol As Long: curCol = 8 ' H
    Dim theme
    For Each theme In themeToForms.Keys
        Dim forms As Object: Set forms = themeToForms(theme)
        Dim span As Long: span = Application.Max(1, forms.Count)
        With ws.Range(ws.Cells(3, curCol), ws.Cells(5, curCol + span - 1))
            .Merge
            .Value = CStr(theme)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Bold = True
            .Interior.Color = RGB(221, 235, 247)
        End With
        Dim k
        Dim c As Long: c = 0
        For Each k In forms.Keys
            ws.Cells(6, curCol + c).Value = CStr(k)
            ws.Cells(6, curCol + c).Font.Bold = True
            ws.Cells(6, curCol + c).Interior.Color = RGB(242, 242, 242)
            c = c + 1
        Next k
        curCol = curCol + span
    Next theme

    ' Fill collaborator info from row 7
    Dim lastSrcRow As Long: lastSrcRow = lastRow
    Dim outRow As Long: outRow = 7
    For r = 2 To lastSrcRow
        ws.Cells(outRow, 1).Value = wsSrc.Cells(r, colID).Value
        ws.Cells(outRow, 2).Value = wsSrc.Cells(r, colName).Value
        ws.Cells(outRow, 3).Value = wsSrc.Cells(r, colMail).Value
        ws.Cells(outRow, 4).Value = wsSrc.Cells(r, colSvc).Value
        ws.Cells(outRow, 5).Value = wsSrc.Cells(r, colMgr).Value
        ws.Cells(outRow, 6).Value = wsSrc.Cells(r, colSvcP).Value
        ws.Cells(outRow, 7).Value = wsSrc.Cells(r, colCost).Value
        outRow = outRow + 1
    Next r

    ' Add thick separator after column G for entire used rows
    AddThickSeparatorAfterG ws, outRow

    ' Map quick lookup: (id,name,theme,formation) -> status
    Dim lookup As Object: Set lookup = CreateObject("Scripting.Dictionary")
    For r = 2 To lastSrcRow
        Dim key As String
        key = NormalizeText(CStr(wsSrc.Cells(r, colID).Value)) & "|" & _
              NormalizeText(CStr(wsSrc.Cells(r, colName).Value)) & "|" & _
              NormalizeText(CStr(wsSrc.Cells(r, colTheme).Value)) & "|" & _
              NormalizeText(CStr(wsSrc.Cells(r, colTrain).Value))
        Dim st As String: st = CStr(wsSrc.Cells(r, colStatus).Value)
        ' Prefer completed if multiple entries
        If lookup.Exists(key) Then
            If IsCompleted(st) Then lookup(key) = st
        Else
            lookup.Add key, st
        End If
    Next r

    ' Fill statuses cells; colorize: green if Terminé (remove text), red otherwise keep text
    Dim lastOutRow As Long: lastOutRow = outRow - 1
    Dim idv As String, namev As String
    Dim rowIdx As Long

    Dim themeIdx As Long: themeIdx = 8
    Dim ccol As Long: ccol = themeIdx

    ' Build ordered array of theme-formations columns placed
    Dim colMap As Object: Set colMap = CreateObject("Scripting.Dictionary")
    curCol = 8
    For Each theme In themeToForms.Keys
        Dim forms2 As Object: Set forms2 = themeToForms(theme)
        Dim kk
        For Each kk In forms2.Keys
            colMap(NormalizeText(CStr(theme)) & "|" & NormalizeText(CStr(kk))) = curCol
            curCol = curCol + 1
        Next kk
    Next theme

    For rowIdx = 7 To lastOutRow
        idv = NormalizeText(CStr(ws.Cells(rowIdx, 1).Value))
        namev = NormalizeText(CStr(ws.Cells(rowIdx, 2).Value))
        ' For each theme+formation
        Dim tf
        For Each tf In colMap.Keys
            Dim k As String
            k = idv & "|" & namev & "|" & tf ' tf already built as theme|formation normalized
            Dim colNo As Long: colNo = CLng(colMap(tf))
            Dim status As String
            status = ""
            Dim parts() As String: parts = Split(tf, "|")
            Dim composite As String
            composite = idv & "|" & namev & "|" & parts(0) & "|" & parts(1)
            If lookup.Exists(composite) Then status = CStr(lookup(composite))
            If IsCompleted(status) Then
                With ws.Cells(rowIdx, colNo)
                    .Interior.Color = RGB(198, 239, 206) ' green
                    .ClearContents
                End With
            ElseIf Len(Trim$(status)) > 0 Then
                With ws.Cells(rowIdx, colNo)
                    .Interior.Color = RGB(255, 199, 206) ' red
                    .Value = status
                End With
            End If
        Next tf
    Next rowIdx

    AutoFitAll ws
End Sub

Private Function IsCompleted(ByVal status As String) As Boolean
    Dim n As String: n = NormalizeText(status)
    IsCompleted = (InStr(1, n, NormalizeText("Terminé")) > 0 Or InStr(1, n, NormalizeText("Completed")) > 0)
End Function
