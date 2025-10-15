Attribute VB_Name = "modHSE_Stats"
Option Explicit

Public Sub UpdateStats(ByVal wsStats As Worksheet, ByVal wsSanofi As Worksheet, ByVal extractionDate As Date)
    ' Insert new date column just before VAR (or at B if first time), compute per-theme % and Global, then update VAR
    Dim varCol As Long
    varCol = FindOrCreateVAR(wsStats)

    ' Insert new column before VAR
    wsStats.Columns(varCol).Insert Shift:=xlToRight
    wsStats.Cells(4, varCol).Value = Format(extractionDate, "dd/mm/yyyy hh:mm")

    ' Ensure themes listed
    Dim themeList As Variant
    themeList = ReadThemeList(wsStats)

    Dim results() As Double
    ReDim results(1 To UBound(themeList))

    Dim i As Long
    For i = 1 To UBound(themeList)
        results(i) = ComputeThemeCompletion(wsSanofi, CStr(themeList(i)))
        wsStats.Cells(i + 5, varCol).Value = results(i)
        wsStats.Cells(i + 5, varCol).NumberFormat = "0.0%"
    Next i

    ' Global average
    Dim sumV As Double, cnt As Long
    For i = LBound(results) To UBound(results)
        If results(i) >= 0 Then sumV = sumV + results(i): cnt = cnt + 1
    Next i
    If cnt > 0 Then
        wsStats.Cells(5, varCol).Value = sumV / cnt
        wsStats.Cells(5, varCol).NumberFormat = "0.0%"
    End If

    ' Update VAR differences
    UpdateVAR wsStats

    AutoFitAll wsStats
End Sub

Private Function FindOrCreateVAR(ByVal ws As Worksheet) As Long
    Dim lastCol As Long: lastCol = ws.Cells(4, ws.Columns.Count).End(xlToLeft).Column
    Dim c As Long
    For c = 2 To lastCol
        If NormalizeText(CStr(ws.Cells(4, c).Value)) = NormalizeText("VAR") Then
            FindOrCreateVAR = c
            Exit Function
        End If
    Next c
    ' Not found, place at B4
    ws.Cells(4, 2).Value = "VAR"
    FindOrCreateVAR = 2
End Function

Private Sub UpdateVAR(ByVal ws As Worksheet)
    Dim lastCol As Long: lastCol = ws.Cells(4, ws.Columns.Count).End(xlToLeft).Column
    If lastCol < 3 Then Exit Sub ' need at least one date + VAR
    Dim varCol As Long: varCol = FindOrCreateVAR(ws)
    Dim prevCol As Long: prevCol = varCol - 1
    If prevCol < 2 Then Exit Sub

    Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim r As Long
    For r = 5 To lastRow
        Dim curV As Variant, prevV As Variant
        curV = ws.Cells(r, prevCol).Value
        prevV = IIf(prevCol - 1 >= 2, ws.Cells(r, prevCol - 1).Value, Empty)
        If IsNumeric(curV) And IsNumeric(prevV) Then
            ws.Cells(r, varCol).Value = curV - prevV
            ws.Cells(r, varCol).NumberFormat = "+0.0%;-0.0%;0.0%"
        Else
            ws.Cells(r, varCol).ClearContents
        End If
    Next r
End Sub

Private Function ReadThemeList(ByVal ws As Worksheet) As Variant
    Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim listArr() As Variant
    Dim r As Long, n As Long
    n = 0
    For r = 6 To lastRow
        If Len(Trim$(CStr(ws.Cells(r, 1).Value))) > 0 Then n = n + 1
    Next r
    ReDim listArr(1 To n)
    n = 0
    For r = 6 To lastRow
        If Len(Trim$(CStr(ws.Cells(r, 1).Value))) > 0 Then
            n = n + 1
            listArr(n) = ws.Cells(r, 1).Value
        End If
    Next r
    ReadThemeList = listArr
End Function

Private Function ComputeThemeCompletion(ByVal wsSanofi As Worksheet, ByVal theme As String) As Double
    ' Returns fraction [0..1], or -1 if not computable
    Dim colTheme As Long: colTheme = FindColumnByHeader(wsSanofi, "Thème")
    Dim colTrain As Long: colTrain = FindColumnByHeader(wsSanofi, "Formation - Titre de la formation")
    If colTrain = 0 Then colTrain = FindColumnByHeader(wsSanofi, "Training - Training Title")
    Dim colStatus As Long: colStatus = FindColumnByHeader(wsSanofi, "Récapitulatif - Statut du récapitulatif")
    If colStatus = 0 Then colStatus = FindColumnByHeader(wsSanofi, "Transcript - Transcript Status")
    Dim colID As Long: colID = FindColumnByHeader(wsSanofi, "Utilisateur - ID d'utilisateur")
    If colID = 0 Then colID = FindColumnByHeader(wsSanofi, "User - User ID")

    If colTheme = 0 Or colTrain = 0 Or colStatus = 0 Or colID = 0 Then
        ComputeThemeCompletion = -1
        Exit Function
    End If

    Dim lastRow As Long: lastRow = wsSanofi.Cells(wsSanofi.Rows.Count, 1).End(xlUp).Row

    Dim trainings As Object: Set trainings = CreateObject("Scripting.Dictionary")
    Dim r As Long

    For r = 2 To lastRow
        If NormalizeText(CStr(wsSanofi.Cells(r, colTheme).Value)) = NormalizeText(theme) Then
            Dim tr As String: tr = CStr(wsSanofi.Cells(r, colTrain).Value)
            If Len(Trim$(tr)) > 0 Then
                If Not trainings.Exists(tr) Then trainings.Add tr, CreateObject("Scripting.Dictionary")
                Dim users As Object: Set users = trainings(tr)
                Dim uid As String: uid = CStr(wsSanofi.Cells(r, colID).Value)
                Dim st As String: st = CStr(wsSanofi.Cells(r, colStatus).Value)
                If Not users.Exists(uid) Then users.Add uid, NormalizeText(st) Else
                    ' upgrade to terminé if any record is terminé
                    If InStr(1, NormalizeText(st), NormalizeText("Terminé")) > 0 Or _
                       InStr(1, NormalizeText(st), NormalizeText("Completed")) > 0 Then
                        users(uid) = NormalizeText("Terminé")
                    End If
                End If
            End If
        End If
    Next r

    If trainings.Count = 0 Then
        ComputeThemeCompletion = -1
        Exit Function
    End If

    Dim sumFrac As Double: sumFrac = 0
    Dim key
    For Each key In trainings.Keys
        Dim users2 As Object: Set users2 = trainings(key)
        Dim total As Long: total = users2.Count
        If total = 0 Then
            sumFrac = sumFrac + 0
        Else
            Dim completed As Long: completed = 0
            Dim k
            For Each k In users2.Keys
                If InStr(1, users2(k), NormalizeText("Terminé")) > 0 Or _
                   InStr(1, users2(k), NormalizeText("Completed")) > 0 Then completed = completed + 1
            Next k
            sumFrac = sumFrac + (completed / total)
        End If
    Next key

    ComputeThemeCompletion = sumFrac / trainings.Count
End Function
