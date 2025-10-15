Attribute VB_Name = "modHSE_Utils"
Option Explicit

Public Enum HSELanguage
    HSE_FR = 1
    HSE_EN = 2
End Enum

Public Type HSEHeaderMap
    ID As Long
    FullName As Long
    Email As Long
    ManagerName As Long
    TrainingTitle As Long
    TrainingType As Long
    Status As Long
    Service As Long
    ServiceParent As Long
    CostCenter As Long
    Location As Long
    EmployeeType As Long
End Type

Public Function NormalizeText(ByVal s As String) As String
    Dim t As String
    t = s
    t = Replace(t, vbCr, " ")
    t = Replace(t, vbLf, " ")
    t = Trim$(t)
    ' Normalize dashes/hyphens and quotes
    t = Replace(t, ChrW$(8211), "-") ' en dash
    t = Replace(t, ChrW$(8212), "-") ' em dash
    t = Replace(t, ChrW$(8722), "-") ' minus sign
    t = Replace(t, ChrW$(160), " ")  ' non-breaking space
    t = Replace(t, "–", "-")
    t = Replace(t, "—", "-")
    t = Replace(t, "’", "'")
    t = Replace(t, "“", '"')
    t = Replace(t, "”", '"')
    t = LCase$(RemoveDiacritics(t))
    NormalizeText = t
End Function

Public Function RemoveDiacritics(ByVal s As String) As String
    Dim i As Long
    Dim c As String
    Dim o As String
    o = ""
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        Select Case AscW(c)
            Case 192 To 197, 224 To 229: c = "a"
            Case 200 To 203, 232 To 235: c = "e"
            Case 204 To 207, 236 To 239: c = "i"
            Case 210 To 214, 242 To 246: c = "o"
            Case 217 To 220, 249 To 252: c = "u"
            Case 199, 231: c = "c"
            Case 209, 241: c = "n"
            Case 221, 253, 255: c = "y"
        End Select
        o = o & c
    Next i
    RemoveDiacritics = o
End Function

Public Function FirstExistingWorkbookPath(ByVal basePath As String, ByVal baseName As String) As String
    Dim ext
    For Each ext In Array(".xlsm", ".xlsx", ".xls")
        If Len(Dir$(basePath & baseName & ext)) > 0 Then
            FirstExistingWorkbookPath = basePath & baseName & ext
            Exit Function
        End If
    Next
    FirstExistingWorkbookPath = "" ' not found
End Function

Public Function EnsureWorkbook(ByVal baseFolder As String, ByVal fileNameNoExt As String, Optional ByVal macroEnabled As Boolean = True) As Workbook
    Dim existing As String
    existing = FirstExistingWorkbookPath(baseFolder, fileNameNoExt)
    If existing <> "" Then
        Set EnsureWorkbook = GetWorkbookByPath(existing)
    Else
        Dim newPath As String
        newPath = baseFolder & fileNameNoExt & IIf(macroEnabled, ".xlsm", ".xlsx")
        Dim wb As Workbook
        Set wb = Workbooks.Add(xlWBATWorksheet)
        Application.DisplayAlerts = False
        wb.SaveAs Filename:=newPath, FileFormat:=IIf(macroEnabled, xlOpenXMLWorkbookMacroEnabled, xlOpenXMLWorkbook)
        Application.DisplayAlerts = True
        Set EnsureWorkbook = wb
    End If
End Function

Public Function GetWorkbookByPath(ByVal fullPath As String) As Workbook
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, fullPath, vbTextCompare) = 0 Then
            Set GetWorkbookByPath = wb
            Exit Function
        End If
    Next wb
    Set GetWorkbookByPath = Workbooks.Open(fullPath)
End Function

Public Function EnsureSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetName
    End If
    Set EnsureSheet = ws
End Function

Public Sub ClearSheetKeepShapes(ByVal ws As Worksheet)
    Dim shp As Shape
    Dim names As Variant
    Dim i As Long
    If ws.Shapes.Count > 0 Then
        ReDim names(1 To ws.Shapes.Count)
        For i = 1 To ws.Shapes.Count
            names(i) = ws.Shapes(i).Name
        Next i
    End If
    ws.Cells.Clear
    If Not IsEmpty(names) Then
        For i = LBound(names) To UBound(names)
            On Error Resume Next
            ws.Shapes(names(i)).Top = ws.Rows(2).Top ' keep on row 2 area
            On Error GoTo 0
        Next i
    End If
End Sub

Public Function DetectReportLanguage(ByVal reportWs As Worksheet, ByVal headerRow As Long) As HSELanguage
    Dim a As String
    a = NormalizeText(CStr(reportWs.Cells(headerRow, 1).Value2))
    If InStr(1, a, NormalizeText("Utilisateur"), vbTextCompare) > 0 Or _
       InStr(1, NormalizeText(Join(Application.Transpose(Application.Index(reportWs.Rows(headerRow).Value2, 1, 0)), "|")), NormalizeText("Utilisateur"), vbTextCompare) > 0 Then
        DetectReportLanguage = HSE_FR
    Else
        DetectReportLanguage = HSE_EN
    End If
End Function

Public Function GetHeaderColumn(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal candidates As Variant) As Long
    Dim lastCol As Long
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
    Dim c As Long, label As String
    Dim target As String
    For c = 1 To lastCol
        label = NormalizeText(CStr(ws.Cells(headerRow, c).Value2))
        Dim i As Long
        For i = LBound(candidates) To UBound(candidates)
            target = NormalizeText(CStr(candidates(i)))
            If label = target Then
                GetHeaderColumn = c
                Exit Function
            End If
        Next i
    Next c
    ' fallback: partial contains
    For c = 1 To lastCol
        label = NormalizeText(CStr(ws.Cells(headerRow, c).Value2))
        Dim j As Long
        For j = LBound(candidates) To UBound(candidates)
            target = NormalizeText(CStr(candidates(j)))
            If label Like "*" & target & "*" Then
                GetHeaderColumn = c
                Exit Function
            End If
        Next j
    Next c
    GetHeaderColumn = 0
End Function

Public Function BuildReportHeaderMap(ByVal ws As Worksheet, ByVal headerRow As Long) As HSEHeaderMap
    Dim lang As HSELanguage
    lang = DetectReportLanguage(ws, headerRow)

    Dim hm As HSEHeaderMap
    hm.ID = GetHeaderColumn(ws, headerRow, Array("Utilisateur - ID d'utilisateur", "User - User ID"))
    hm.FullName = GetHeaderColumn(ws, headerRow, Array("Utilisateur - Nom complet de l'utilisateur", "User - User Full Name"))
    hm.Email = GetHeaderColumn(ws, headerRow, Array("Utilisateur - E-mail de l'utilisateur", "User - User Email"))
    hm.ManagerName = GetHeaderColumn(ws, headerRow, Array("Utilisateur - Manager - Nom complet de l'utilisateur", "User - Manager - User Full Name"))
    hm.TrainingTitle = GetHeaderColumn(ws, headerRow, Array("Formation - Titre de la formation", "Training - Training Title"))
    hm.TrainingType = GetHeaderColumn(ws, headerRow, Array("Formation - Type de formation", "Training - Training Type"))
    hm.Status = GetHeaderColumn(ws, headerRow, Array("Récapitulatif - Statut du récapitulatif", "Transcript - Transcript Status"))
    hm.Service = GetHeaderColumn(ws, headerRow, Array("Utilisateur – Service", "Utilisateur - Service", "User - Supervisory Org"))
    hm.ServiceParent = GetHeaderColumn(ws, headerRow, Array("Utilisateur - Service Parent", "User - Supervisory Org Parent"))
    hm.CostCenter = GetHeaderColumn(ws, headerRow, Array("Utilisateur - Centre de coûts", "User - Cost Center"))
    hm.Location = GetHeaderColumn(ws, headerRow, Array("Utilisateur – Site", "Utilisateur - Site", "User - Location", "User – Location"))
    hm.EmployeeType = GetHeaderColumn(ws, headerRow, Array("User - Employee Type", "Utilisateur - Employee Type"))

    BuildReportHeaderMap = hm
End Function

Public Function LastRowInColumn(ByVal ws As Worksheet, ByVal col As Long, Optional ByVal startRow As Long = 1) As Long
    Dim r As Long
    r = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
    If r < startRow Then r = startRow
    LastRowInColumn = r
End Function

Public Function WorkbookFolder(ByVal wb As Workbook) As String
    WorkbookFolder = Left$(wb.FullName, InStrRev(wb.FullName, Application.PathSeparator))
End Function

Public Function ReportTimestampString(ByVal reportWs As Worksheet) As String
    ' Cell B4 is expected to hold the export timestamp string
    ReportTimestampString = CStr(reportWs.Cells(4, 2).Value)
End Function

Public Function ParseAnyDateStringToDate(ByVal s As String) As Date
    Dim t As String
    t = Trim$(s)
    If Len(t) = 0 Then
        ParseAnyDateStringToDate = Now
        Exit Function
    End If
    Dim d As Date
    On Error Resume Next
    d = CDate(t)
    On Error GoTo 0
    If d <> 0 Then
        ParseAnyDateStringToDate = d
        Exit Function
    End If
    ' Try custom parse: mm/dd/yyyy hh:mm AM/PM or dd/mm/yyyy hh:mm
    Dim parts() As String
    parts = Split(t, " ")
    Dim datePart As String, timePart As String, ampm As String
    datePart = parts(0)
    If UBound(parts) >= 1 Then timePart = parts(1)
    If UBound(parts) >= 2 Then ampm = parts(2)
    Dim dparts() As String
    dparts = Split(Replace(datePart, "-", "/"), "/")
    If UBound(dparts) = 2 Then
        Dim a As Integer, b As Integer, c As Integer
        a = Val(dparts(0)): b = Val(dparts(1)): c = Val(dparts(2))
        ' decide if dd/mm or mm/dd using >12 heuristic
        Dim day As Integer, month As Integer, year As Integer
        If a > 12 Then day = a: month = b Else month = a: day = b
        year = c
        Dim h As Integer, m As Integer
        h = 0: m = 0
        If Len(timePart) > 0 Then
            Dim tparts() As String
            tparts = Split(timePart, ":")
            If UBound(tparts) >= 0 Then h = Val(tparts(0))
            If UBound(tparts) >= 1 Then m = Val(tparts(1))
            If LCase$(ampm) = "pm" And h < 12 Then h = h + 12
            If LCase$(ampm) = "am" And h = 12 Then h = 0
        End If
        ParseAnyDateStringToDate = DateSerial(year, month, day) + TimeSerial(h, m, 0)
        Exit Function
    End If
    ' Fallback: now
    ParseAnyDateStringToDate = Now
End Function

Public Sub AutoFitAll(ByVal ws As Worksheet)
    ws.Cells.EntireColumn.AutoFit
    ws.Cells.EntireRow.AutoFit
End Sub

Public Sub AddThickSeparatorAfterG(ByVal ws As Worksheet, ByVal lastRow As Long)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(1, 8), ws.Cells(lastRow, 8)) ' column H
    With rng.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .Weight = xlThick
        .Color = RGB(0, 0, 0)
    End With
End Sub

' Find a column by exact header match on row 1 (normalized)
Public Function FindColumnByHeader(ByVal ws As Worksheet, ByVal headerText As String) As Long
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
