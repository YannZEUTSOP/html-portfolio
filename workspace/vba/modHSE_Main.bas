Attribute VB_Name = "modHSE_Main"
Option Explicit

' Entry point to build/update the final workbook base (Part I setup, excluding the button-only actions)
Public Sub HSE_Run()
    On Error GoTo EH
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    Dim host As Workbook: Set host = ThisWorkbook
    Dim basePath As String: basePath = WorkbookFolder(host)

    ' Locate input files
    Dim f1Path As String, reportPath As String
    f1Path = FirstExistingWorkbookPath(basePath, "Fichier_1_HSE")
    reportPath = FirstExistingWorkbookPath(basePath, "Report_HSE-Digital_-_Suivi_des_formations_-Externals_-Internals_20251002_04_29_42_PM")

    If f1Path = "" Then Err.Raise vbObjectError + 5001, , "Fichier_1_HSE not found in folder: " & basePath
    If reportPath = "" Then Err.Raise vbObjectError + 5002, , "Report_HSE... file not found in folder: " & basePath

    ' Ensure/Create final workbook
    Dim finalWb As Workbook
    Set finalWb = EnsureWorkbook(basePath, "Fichier_Final_HSE", True)

    ' Ensure base sheets
    Dim wsSanofi As Worksheet: Set wsSanofi = EnsureSheet(finalWb, "Suivi SANOFI")
    Dim wsManual As Worksheet: Set wsManual = EnsureSheet(finalWb, "Remplissage Manuel")
    Dim wsStats As Worksheet: Set wsStats = EnsureSheet(finalWb, "Statistiques de Formations")
    Dim wsRecy As Worksheet: Set wsRecy = EnsureSheet(finalWb, "Suivi des Recyclages")

    ' Reset Suivi SANOFI (structure rebuilt each run)
    wsSanofi.Cells.Clear

    ' Build SANOFI table from inputs
    BuildSuiviSanofi wsSanofi, f1Path, reportPath

    ' Ensure manual sheet structure (preserve existing data rows >= 4)
    EnsureRemplissageManuel wsManual, wsSanofi

    ' Ensure stats skeleton (Date d’extraction, GLOBAL, list of unique themes)
    EnsureStatsSkeleton wsStats, wsSanofi

    ' Save final workbook
    finalWb.Save

FIN:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic
    Exit Sub
EH:
    MsgBox "HSE_Run error: " & Err.Description, vbCritical
    Resume FIN
End Sub

Private Sub BuildSuiviSanofi(ByVal wsOut As Worksheet, ByVal f1Path As String, ByVal reportPath As String)
    Dim wbF1 As Workbook, wsF1 As Worksheet
    Dim wbRep As Workbook, wsRep As Worksheet

    Set wbF1 = GetWorkbookByPath(f1Path)
    Set wsF1 = wbF1.Worksheets(1)

    Set wbRep = GetWorkbookByPath(reportPath)
    Set wsRep = wbRep.Worksheets(1)

    Dim headerRow As Long: headerRow = 9
    Dim hm As HSEHeaderMap
    hm = BuildReportHeaderMap(wsRep, headerRow)

    If hm.ID = 0 Or hm.TrainingTitle = 0 Or hm.Location = 0 Or hm.TrainingType = 0 Then
        Err.Raise vbObjectError + 5100, , "Report headers not found or incomplete."
    End If

    Dim lang As HSELanguage
    lang = DetectReportLanguage(wsRep, headerRow)

    ' Output headers (from report, keep source labels + Thème)
    Dim headers(1 To 13) As String
    headers(1) = wsRep.Cells(headerRow, hm.ID).Value
    headers(2) = wsRep.Cells(headerRow, hm.FullName).Value
    headers(3) = wsRep.Cells(headerRow, hm.Email).Value
    headers(4) = wsRep.Cells(headerRow, hm.ManagerName).Value
    headers(5) = wsRep.Cells(headerRow, hm.TrainingTitle).Value
    headers(6) = wsRep.Cells(headerRow, hm.TrainingType).Value
    headers(7) = wsRep.Cells(headerRow, hm.Status).Value
    headers(8) = wsRep.Cells(headerRow, hm.Service).Value
    headers(9) = wsRep.Cells(headerRow, hm.ServiceParent).Value
    headers(10) = wsRep.Cells(headerRow, hm.CostCenter).Value
    headers(11) = wsRep.Cells(headerRow, hm.Location).Value
    headers(12) = wsRep.Cells(headerRow, hm.EmployeeType).Value
    headers(13) = "Thème"

    Dim c As Long
    For c = 1 To UBound(headers)
        wsOut.Cells(1, c).Value = headers(c)
        wsOut.Cells(1, c).Font.Bold = True
        wsOut.Cells(1, c).Interior.Color = RGB(222, 235, 247)
    Next c

    ' Preload report data into arrays for performance
    Dim lastRepRow As Long
    lastRepRow = LastRowInColumn(wsRep, hm.ID, headerRow)
    Dim repData As Variant
    repData = wsRep.Range(wsRep.Cells(headerRow + 1, 1), wsRep.Cells(lastRepRow, wsRep.Cells(headerRow, wsRep.Columns.Count).End(xlToLeft).Column)).Value

    ' Build index of relevant columns
    Dim idxID As Long: idxID = hm.ID
    Dim idxFull As Long: idxFull = hm.FullName
    Dim idxEmail As Long: idxEmail = hm.Email
    Dim idxMgr As Long: idxMgr = hm.ManagerName
    Dim idxTitle As Long: idxTitle = hm.TrainingTitle
    Dim idxType As Long: idxType = hm.TrainingType
    Dim idxStatus As Long: idxStatus = hm.Status
    Dim idxSvc As Long: idxSvc = hm.Service
    Dim idxSvcP As Long: idxSvcP = hm.ServiceParent
    Dim idxCost As Long: idxCost = hm.CostCenter
    Dim idxLoc As Long: idxLoc = hm.Location
    Dim idxEmp As Long: idxEmp = hm.EmployeeType

    Dim lastF1Row As Long
    lastF1Row = wsF1.Cells(wsF1.Rows.Count, 1).End(xlUp).Row

    Dim writeRow As Long: writeRow = 2

    Dim r As Long
    For r = 2 To lastF1Row
        Dim site As String, theme As String, formationRaw As String, formation As String, typeFormation As String
        site = CStr(wsF1.Cells(r, 1).Value)
        theme = CStr(wsF1.Cells(r, 2).Value)
        formationRaw = CStr(wsF1.Cells(r, 3).Value)
        typeFormation = CStr(wsF1.Cells(r, 4).Value)

        formation = ResolveFormationByLanguage(formationRaw, lang)

        If Len(Trim$(site)) > 0 And Len(Trim$(formation)) > 0 And Len(Trim$(typeFormation)) > 0 Then
            ' Scan report rows for matches
            Dim rr As Long
            For rr = 1 To UBound(repData, 1)
                ' columns are absolute; repData col idx equals absolute column in sheet
                If NormalizeText(CStr(repData(rr, idxLoc))) = NormalizeText(site) _
                   And NormalizeText(CStr(repData(rr, idxTitle))) = NormalizeText(formation) _
                   And NormalizeText(CStr(repData(rr, idxType))) = NormalizeText(typeFormation) Then
                    ' Write row
                    wsOut.Cells(writeRow, 1).Value = repData(rr, idxID)
                    wsOut.Cells(writeRow, 2).Value = repData(rr, idxFull)
                    wsOut.Cells(writeRow, 3).Value = repData(rr, idxEmail)
                    wsOut.Cells(writeRow, 4).Value = repData(rr, idxMgr)
                    wsOut.Cells(writeRow, 5).Value = repData(rr, idxTitle)
                    wsOut.Cells(writeRow, 6).Value = repData(rr, idxType)
                    wsOut.Cells(writeRow, 7).Value = repData(rr, idxStatus)
                    wsOut.Cells(writeRow, 8).Value = repData(rr, idxSvc)
                    wsOut.Cells(writeRow, 9).Value = repData(rr, idxSvcP)
                    wsOut.Cells(writeRow, 10).Value = repData(rr, idxCost)
                    wsOut.Cells(writeRow, 11).Value = repData(rr, idxLoc)
                    wsOut.Cells(writeRow, 12).Value = repData(rr, idxEmp)
                    wsOut.Cells(writeRow, 13).Value = theme
                    writeRow = writeRow + 1
                End If
            Next rr
        End If
    Next r

    AutoFitAll wsOut
End Sub

Private Function ResolveFormationByLanguage(ByVal raw As String, ByVal lang As HSELanguage) As String
    Dim parts() As String
    parts = Split(raw, "/")
    If UBound(parts) < 0 Then
        ResolveFormationByLanguage = Trim$(raw)
        Exit Function
    End If
    Dim leftFR As String, rightEN As String
    leftFR = Trim$(parts(0))
    If UBound(parts) >= 1 Then rightEN = Trim$(parts(1)) Else rightEN = leftFR
    If lang = HSE_FR Then
        ResolveFormationByLanguage = leftFR
    Else
        ResolveFormationByLanguage = IIf(Len(rightEN) > 0, rightEN, leftFR)
    End If
End Function

Private Sub EnsureRemplissageManuel(ByVal ws As Worksheet, ByVal wsSanofi As Worksheet)
    ' Title row (1)
    Dim title As String
    title = "Remplissage Manuel des Collaborateurs ne figurants pas sur le rapport ILEARN"
    With ws.Range("A1")
        .Value = title
        .Font.Bold = True
        .Font.Size = 14
    End With
    ws.Rows(1).RowHeight = 24

    ' Header row (3)
    Dim headers As Variant
    headers = Array( _
        GetHeaderLabel(wsSanofi, 1), _
        GetHeaderLabel(wsSanofi, 2), _
        GetHeaderLabel(wsSanofi, 3), _
        GetHeaderLabel(wsSanofi, 8), _
        GetHeaderLabel(wsSanofi, 4), _
        GetHeaderLabel(wsSanofi, 9), _
        GetHeaderLabel(wsSanofi, 10), _
        GetHeaderLabel(wsSanofi, 11), _
        GetHeaderLabel(wsSanofi, 5), _
        GetHeaderLabel(wsSanofi, 6), _
        GetHeaderLabel(wsSanofi, 7), _
        GetHeaderLabel(wsSanofi, 12) _
    )
    ' The requested order in description: ID, Nom, Mail, Service, Manager, Service Parent, Cost Center, Site, Title, Type, Status, Employee Type
    Dim order As Variant
    order = Array(0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11)

    Dim i As Long
    For i = LBound(order) To UBound(order)
        ws.Cells(3, i + 1).Value = headers(order(i))
        ws.Cells(3, i + 1).Font.Bold = True
        ws.Cells(3, i + 1).Interior.Color = RGB(242, 242, 242)
    Next i

    ' Buttons on row 2 spanning header width
    PlaceOrUpdateButtons ws, UBound(order) + 1

    AutoFitAll ws
End Sub

Private Function GetHeaderLabel(ByVal ws As Worksheet, ByVal colIndex As Long) As String
    GetHeaderLabel = CStr(ws.Cells(1, colIndex).Value)
End Function

Private Sub PlaceOrUpdateButtons(ByVal ws As Worksheet, ByVal headerCols As Long)
    Dim startCell As Range: Set startCell = ws.Range("A2")
    Dim endCell As Range: Set endCell = ws.Cells(2, headerCols)
    Dim leftPos As Double, topPos As Double, totalWidth As Double, height As Double
    leftPos = startCell.Left
    topPos = startCell.Top
    totalWidth = endCell.Left + endCell.Width - leftPos
    height = ws.Rows(2).Height

    Dim btn1 As Shape, btn2 As Shape
    On Error Resume Next
    Set btn1 = ws.Shapes("btnNormalisation")
    Set btn2 = ws.Shapes("btnSuppression")
    On Error GoTo 0

    Dim bw As Double: bw = (totalWidth - 12) / 2
    Dim spacing As Double: spacing = 12

    If btn1 Is Nothing Then
        Set btn1 = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos, topPos, bw, height)
        btn1.Name = "btnNormalisation"
    Else
        btn1.Left = leftPos: btn1.Top = topPos: btn1.Width = bw: btn1.Height = height
    End If
    StyleButton btn1, "Normalisation et Finalisation", RGB(0, 120, 215)
    btn1.OnAction = "HSE_NormalisationEtFinalisation"

    If btn2 Is Nothing Then
        Set btn2 = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos + bw + spacing, topPos, bw, height)
        btn2.Name = "btnSuppression"
    Else
        btn2.Left = leftPos + bw + spacing: btn2.Top = topPos: btn2.Width = bw: btn2.Height = height
    End If
    StyleButton btn2, "Suppression d’indésirable", RGB(217, 83, 79)
    btn2.OnAction = "HSE_SuppressionIndesirable"
End Sub

Private Sub StyleButton(ByVal shp As Shape, ByVal text As String, ByVal colorRGB As Long)
    With shp
        .TextFrame2.TextRange.Text = text
        .Fill.ForeColor.RGB = colorRGB
        .Fill.Transparency = 0.1
        .Line.ForeColor.RGB = RGB(0, 0, 0)
        .Line.Weight = 0.75
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.TextRange.Font.Bold = msoTrue
    End With
End Sub

Private Sub EnsureStatsSkeleton(ByVal wsStats As Worksheet, ByVal wsSanofi As Worksheet)
    ' Headers
    wsStats.Cells.Clear
    wsStats.Range("A4").Value = "Date d’extraction"
    wsStats.Range("A5").Value = "GLOBAL"
    wsStats.Range("B4").Value = "VAR"
    wsStats.Range("A4:A5").Font.Bold = True

    ' List unique themes from Suivi SANOFI col "Thème"
    Dim themeCol As Long
    themeCol = FindColumnByHeader(wsSanofi, "Thème")
    If themeCol = 0 Then Exit Sub

    Dim lastRow As Long: lastRow = wsSanofi.Cells(wsSanofi.Rows.Count, themeCol).End(xlUp).Row
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    Dim r As Long
    For r = 2 To lastRow
        Dim th As String: th = Trim$(CStr(wsSanofi.Cells(r, themeCol).Value))
        If Len(th) > 0 Then
            If Not dict.Exists(NormalizeText(th)) Then dict.Add NormalizeText(th), th
        End If
    Next r

    Dim i As Long, outRow As Long: outRow = 6
    Dim key
    For Each key In dict.Keys
        wsStats.Cells(outRow, 1).Value = dict(key)
        outRow = outRow + 1
    Next key

    AutoFitAll wsStats
End Sub

Private Function FindColumnByHeader(ByVal ws As Worksheet, ByVal headerText As String) As Long
    Dim lastCol As Long: lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Dim c As Long
    For c = 1 To lastCol
        If NormalizeText(CStr(ws.Cells(1, c).Value)) = NormalizeText(headerText) Then
            FindColumnByHeader = c
            Exit Function
        End If
    Next c
    FindColumnByHeader = 0
End Function

' Button macro: delete selected undesired rows interactively
Public Sub HSE_SuppressionIndesirable()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If NormalizeText(ws.Name) <> NormalizeText("Remplissage Manuel") Then
        MsgBox "Veuillez exécuter ce bouton sur la feuille 'Remplissage Manuel'.", vbInformation
        Exit Sub
    End If

    Dim rng As Range
RETRY:
    On Error Resume Next
    Set rng = Application.InputBox("Sélectionnez une ou plusieurs lignes à supprimer (hors lignes 1 à 3):", Type:=8)
    On Error GoTo 0
    If rng Is Nothing Then Exit Sub

    Dim delRows As Range, a As Range
    For Each a In rng.Rows
        If a.Row <= 3 Then
            MsgBox "Les lignes 1 à 3 ne peuvent pas être supprimées.", vbExclamation
        Else
            If delRows Is Nothing Then Set delRows = a.EntireRow Else Set delRows = Union(delRows, a.EntireRow)
        End If
    Next a

    If Not delRows Is Nothing Then
        delRows.Interior.Color = RGB(255, 230, 153) ' highlight
        If MsgBox("Confirmer la suppression des lignes sélectionnées?", vbYesNo + vbQuestion) = vbYes Then
            delRows.Delete
        Else
            delRows.Interior.Pattern = xlNone
        End If
    End If

    If MsgBox("Supprimer d'autres lignes?", vbYesNo + vbQuestion) = vbYes Then GoTo RETRY
End Sub

' Button macro: normalize + finalize workflow
Public Sub HSE_NormalisationEtFinalisation()
    On Error GoTo EH
    Application.ScreenUpdating = False

    Dim finalWb As Workbook: Set finalWb = ActiveWorkbook
    Dim wsSanofi As Worksheet
    On Error Resume Next
    Set wsSanofi = finalWb.Worksheets("Suivi SANOFI")
    On Error GoTo 0
    If wsSanofi Is Nothing Then
        MsgBox "La feuille 'Suivi SANOFI' est introuvable.", vbCritical
        Exit Sub
    End If

    ' Append manual rows
    AppendManualRows wsSanofi, finalWb.Worksheets("Remplissage Manuel")

    ' Purge blacklisted cost centers
    PurgeCostCenterBlacklisted wsSanofi

    ' Update statistics for current report date if report is available in same folder
    Dim basePath As String: basePath = WorkbookFolder(finalWb)
    Dim reportPath As String
    reportPath = FirstExistingWorkbookPath(basePath, "Report_HSE-Digital_-_Suivi_des_formations_-Externals_-Internals_20251002_04_29_42_PM")
    If reportPath <> "" Then
        Dim wbRep As Workbook, wsRep As Worksheet
        Set wbRep = GetWorkbookByPath(reportPath)
        Set wsRep = wbRep.Worksheets(1)
        Dim dstr As String: dstr = ReportTimestampString(wsRep)
        Dim dt As Date: dt = ParseAnyDateStringToDate(dstr)
        UpdateStats finalWb.Worksheets("Statistiques de Formations"), wsSanofi, dt
    End If

    ' Split Intern vs Contingent Worker, remove Employee Type from both outputs
    SplitInternAndContingent wsSanofi, finalWb

    Application.ScreenUpdating = True
    MsgBox "Normalisation et finalisation terminées.", vbInformation
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "Erreur Normalisation: " & Err.Description, vbCritical
End Sub

Private Sub AppendManualRows(ByVal wsSanofi As Worksheet, ByVal wsManual As Worksheet)
    Dim lastManualRow As Long: lastManualRow = wsManual.Cells(wsManual.Rows.Count, 1).End(xlUp).Row
    If lastManualRow < 4 Then Exit Sub ' no data

    Dim idColS As Long: idColS = 1 ' in SANOFI
    Dim nameColS As Long: nameColS = 2

    ' Build existing key set from SANOFI: ID|Name
    Dim lastS As Long: lastS = wsSanofi.Cells(wsSanofi.Rows.Count, 1).End(xlUp).Row
    Dim existing As Object: Set existing = CreateObject("Scripting.Dictionary")
    Dim r As Long
    For r = 2 To lastS
        Dim key As String
        key = NormalizeText(CStr(wsSanofi.Cells(r, idColS).Value)) & "|" & NormalizeText(CStr(wsSanofi.Cells(r, nameColS).Value))
        If Len(Replace(key, "|", "")) > 0 Then existing(key) = True
    Next r

    ' Map manual columns: follow headers on row 3
    Dim manualMap As Object: Set manualMap = CreateObject("Scripting.Dictionary")
    Dim lastManCol As Long: lastManCol = wsManual.Cells(3, wsManual.Columns.Count).End(xlToLeft).Column
    Dim c As Long
    For c = 1 To lastManCol
        manualMap(NormalizeText(CStr(wsManual.Cells(3, c).Value))) = c
    Next c

    ' Determine target columns in SANOFI by header names
    Dim sanofiMap As Object: Set sanofiMap = CreateObject("Scripting.Dictionary")
    Dim lastSanCol As Long: lastSanCol = wsSanofi.Cells(1, wsSanofi.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastSanCol
        sanofiMap(NormalizeText(CStr(wsSanofi.Cells(1, c).Value))) = c
    Next c

    Dim writeRow As Long: writeRow = wsSanofi.Cells(wsSanofi.Rows.Count, 1).End(xlUp).Row + 1

    For r = 4 To lastManualRow
        Dim idv As String: idv = CStr(wsManual.Cells(r, 1).Value)
        Dim namev As String: namev = CStr(wsManual.Cells(r, 2).Value)
        Dim k As String: k = NormalizeText(idv) & "|" & NormalizeText(namev)
        If Len(Replace(k, "|", "")) > 0 Then
            If Not existing.Exists(k) Then
                ' Copy all known headers from manual into SANOFI columns
                For c = 1 To lastManCol
                    Dim h As String: h = NormalizeText(CStr(wsManual.Cells(3, c).Value))
                    If sanofiMap.Exists(h) Then
                        wsSanofi.Cells(writeRow, CLng(sanofiMap(h))).Value = wsManual.Cells(r, c).Value
                    End If
                Next c
                ' Color entire row yellow
                wsSanofi.Rows(writeRow).Interior.Color = RGB(255, 255, 153)
                writeRow = writeRow + 1
            End If
        End If
    Next r

    AutoFitAll wsSanofi
End Sub

Private Sub PurgeCostCenterBlacklisted(ByVal wsSanofi As Worksheet)
    Dim ccCol As Long
    ccCol = FindColumnByHeader(wsSanofi, "Utilisateur - Centre de coûts")
    If ccCol = 0 Then ccCol = FindColumnByHeader(wsSanofi, "User - Cost Center")
    If ccCol = 0 Then Exit Sub

    Dim patterns As Variant
    patterns = Array( _
        "gepp", _
        "(0122) fr sanofi winthrop industrie fr50c0061 hcri-personnel en dispo", _
        "(0122) fr sanofi winthrop industrie fr50c0128 di-person en dispo pd", _
        "(0122) fr sanofi winthrop industrie fr50c0064 cri- cet", _
        "(0122) fr sanofi winthrop industrie fr5002811 gepp", _
        "(0122) fr sanofi winthrop industrie fr5003498 gepp", _
        "(0122) fr sanofi winthrop industrie fr50c0103 hcri-penibilite 2021-2023")

    Dim lastRow As Long: lastRow = wsSanofi.Cells(wsSanofi.Rows.Count, ccCol).End(xlUp).Row
    Dim del As Range, r As Long
    For r = 2 To lastRow
        Dim v As String: v = NormalizeText(CStr(wsSanofi.Cells(r, ccCol).Value))
        If Len(v) > 0 Then
            Dim i As Long
            For i = LBound(patterns) To UBound(patterns)
                If InStr(1, v, CStr(patterns(i)), vbTextCompare) > 0 Then
                    If del Is Nothing Then Set del = wsSanofi.Rows(r) Else Set del = Union(del, wsSanofi.Rows(r))
                    Exit For
                End If
            Next i
        End If
    Next r
    If Not del Is Nothing Then del.Delete
End Sub

Private Sub SplitInternAndContingent(ByVal wsSanofi As Worksheet, ByVal wb As Workbook)
    Dim etCol As Long
    etCol = FindColumnByHeader(wsSanofi, "User - Employee Type")
    If etCol = 0 Then etCol = FindColumnByHeader(wsSanofi, "Utilisateur - Employee Type")
    If etCol = 0 Then Exit Sub

    Dim lastRow As Long: lastRow = wsSanofi.Cells(wsSanofi.Rows.Count, etCol).End(xlUp).Row
    Dim r As Long

    Dim internRows As Range

    For r = 2 To lastRow
        Dim v As String: v = NormalizeText(CStr(wsSanofi.Cells(r, etCol).Value))
        If InStr(1, v, NormalizeText("Employee - Regular")) > 0 _
           Or InStr(1, v, NormalizeText("Employee - Apprentice (Fixed term)")) > 0 _
           Or InStr(1, v, NormalizeText("Employee - Intern (Fixed Term)")) > 0 Then
           If internRows Is Nothing Then Set internRows = wsSanofi.Rows(r) Else Set internRows = Union(internRows, wsSanofi.Rows(r))
        End If
    Next r

    ' Create Intern sheet and copy rows (excluding Employee Type col)
    Dim wsIntern As Worksheet
    On Error Resume Next
    Set wsIntern = wb.Worksheets("Suivi SANOFI Intern")
    On Error GoTo 0
    If wsIntern Is Nothing Then Set wsIntern = EnsureSheet(wb, "Suivi SANOFI Intern") Else wsIntern.Cells.Clear

    If Not internRows Is Nothing Then
        ' Write headers excluding Employee Type
        Dim lastCol As Long: lastCol = wsSanofi.Cells(1, wsSanofi.Columns.Count).End(xlToLeft).Column
        Dim c As Long, wcol As Long: wcol = 1
        For c = 1 To lastCol
            If c <> etCol Then
                wsIntern.Cells(1, wcol).Value = wsSanofi.Cells(1, c).Value
                wcol = wcol + 1
            End If
        Next c
        ' Copy data
        Dim arr As Variant
        arr = internRows.Value
        Dim rr As Long, cc As Long
        Dim outRow As Long: outRow = 2
        For rr = 1 To UBound(arr, 1)
            wcol = 1
            For c = 1 To lastCol
                If c <> etCol Then
                    wsIntern.Cells(outRow, wcol).Value = arr(rr, c)
                    wcol = wcol + 1
                End If
            Next c
            outRow = outRow + 1
        Next rr
        AutoFitAll wsIntern
        ' Delete from SANOFI
        internRows.Delete
        lastRow = wsSanofi.Cells(wsSanofi.Rows.Count, etCol).End(xlUp).Row ' refresh
    End If

    ' Remove Employee Type column from remaining and rename sheet
    wsSanofi.Columns(etCol).Delete
    On Error Resume Next
    wsSanofi.Name = "Suivi SANOFI Contigent Worker"
    On Error GoTo 0

    ' Immediately build formatted analysis sheets for both outputs
    BuildFormattedAnalysis wsIntern.Name, wb
    BuildFormattedAnalysis wsSanofi.Name, wb
End Sub

