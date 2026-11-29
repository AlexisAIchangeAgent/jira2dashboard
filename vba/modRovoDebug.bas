Attribute VB_Name = "modRovoDebug"
Option Explicit
' The button Figures for Rovo (AL, 2026-11-29: the code of the workbook made a file of about 505 000 characters, too big for Rovo; "the simplest:
' give every table of computed metrics the charts are made from"). ONE text file with every table of FIGURE_TABLES (the tables the charts read,
' then the tables that count each metric again and the controls): a section per table, its header, then one line per row, cells joined by " | ".
' The file figures.txt goes into the folder rovo-debug next to the workbook, UTF-8 without BOM (WriteUtf8File: plain VBA, no ADODB.Stream), lines
' ended by LF. It replaces vba-code.txt of the button VBA code for Rovo (v0.21.0), deleted at each click. The log gets counts only, no path.
' A cell is written the same in every language of Windows (FigureCell: never CStr, which gives a comma on a French PC).
' Twin: rovo_figures.file_text (the Excel scenario compares the file with it, character by character).

Public Const ROVO_DEBUG_FOLDER As String = "rovo-debug"
Public Const FIGURES_FILE As String = "figures.txt"
Private Const OLD_CODE_FILE As String = "vba-code.txt"
Public Const FIGURE_TABLES As String = "Metrics,PIMetrics,IterationFeatures,PIStatusTime,DailyLoad,VelocityCheck,FlowTimeCheck,FlowEfficiencyCheck,FlowLoadCheck,FlowDistCheck,Reconciliation"
Private Const TITLE As String = "# jira2dashboard - the figures of the workbook, for Rovo"
Private Const INTRO As String = "This file holds every table the charts are drawn from, one section per table: its header, then one line per row, cells separated by " & _
    "' | '. Charts: Velocity, Flow Time (median, 85th percentile), Flow Load, Flow Efficiency, Flow Distribution and Flow Predictability read " & _
    "Metrics (one row per iteration and team); Feature Predictability reads PIMetrics; Cycle time by status reads PIStatusTime; the daily Flow " & _
    "Load reads DailyLoad; the charts of the sheet IterationCharts_from_excel read IterationFeatures. VelocityCheck, FlowTimeCheck, FlowEfficiencyCheck, " & _
    "FlowLoadCheck and FlowDistCheck count each metric again and say why a point is not computable; Reconciliation holds the controls. " & _
    "Numbers have a dot and at most 6 decimals, dates are UTC. The names of the teams, PIs, iterations and statuses come from Jira; no ticket and " & _
    "no setting is here. Explain a figure from these rows; quote the table and the row."

Public Function RovoDebugFolder(ByVal workbookPath As String, ByVal localAppData As String, ByVal temp As String) As String
    ' rovo-debug next to the workbook; under the folder of the user when the workbook has no folder of its own (never saved, or opened from
    ' SharePoint: an http path), as modLog.LogFolderFrom.
    Cov "RVD01"
    If Len(workbookPath) > 0 And LCase$(Left$(workbookPath, 4)) <> "http" Then RovoDebugFolder = workbookPath & "\" & ROVO_DEBUG_FOLDER: Exit Function
    Cov "RVD02"
    If Len(localAppData) = 0 Then localAppData = temp
    RovoDebugFolder = localAppData & "\jira2dashboard\" & ROVO_DEBUG_FOLDER
End Function

Public Function WriteFigures(ByVal wb As Object, ByVal folder As String, Optional ByVal tables As String = FIGURE_TABLES) As String
    ' Writes figures.txt into `folder` (vba-code.txt of the earlier button deleted) and returns "tables|rows|characters". Error 712 (J2D-FLOW-007)
    ' before anything is written when a table is missing: 2. Compute the metrics makes them.
    Cov "RVD03"
    Dim names As Variant, i As Long, lo As Object, lines As New Collection, total As Long, text As String, out() As String, k As Long, item As Variant
    names = Split(tables, ",")
    For i = 0 To UBound(names)
        If FigureTable(wb, CStr(names(i))) Is Nothing Then
            Cov "RVD04"
            Err.Raise vbObjectError + 712, "WriteFigures", "The table " & names(i) & " is not in the sheet " & SheetName(CStr(names(i))) & _
                                                           ": click 2. Compute the metrics first."
        End If
    Next i
    lines.Add TITLE
    lines.Add "Version: " & WorkbookVersion(wb)
    lines.Add INTRO
    For i = 0 To UBound(names)
        total = total + AddTable(lines, FigureTable(wb, CStr(names(i))), SheetName(CStr(names(i))))
    Next i
    ReDim out(1 To lines.Count)                                         ' the lines in an array, joined once: a long text made by & costs minutes
    For Each item In lines
        k = k + 1
        out(k) = item
    Next item
    text = Join(out, vbLf) & vbLf
    MakeFolder folder
    On Error Resume Next
    Kill folder & "\" & OLD_CODE_FILE                                   ' the code of v0.21.0: no figure, and 500 000 characters
    Err.Clear
    On Error GoTo 0
    WriteUtf8File folder & "\" & FIGURES_FILE, text
    WriteFigures = (UBound(names) + 1) & "|" & total & "|" & Len(text)
End Function

Private Function FigureTable(ByVal wb As Object, ByVal name As String) As Object
    ' The Excel table `name` on its sheet, Nothing when the sheet or the table is missing.
    If Not SheetExists(wb, name) Then Exit Function
    On Error Resume Next
    Set FigureTable = wb.Worksheets(SheetName(name)).ListObjects(name)
    Err.Clear
End Function

Private Function AddTable(ByVal lines As Collection, ByVal lo As Object, ByVal heading As String) As Long
    ' The section of one table: a blank line, "===== <sheet> (n rows) =====", the header, one line per row that is not blank (an empty Excel table
    ' keeps one blank row). Returns n.
    Dim head As Variant, body As Variant, r As Long, c As Long, cells() As String, rows As New Collection, row As Variant, blank As Boolean, vals() As String
    head = lo.HeaderRowRange.Value
    ReDim cells(1 To UBound(head, 2))
    For c = 1 To UBound(head, 2)
        cells(c) = FigureCell(head(1, c))
    Next c
    If Not lo.DataBodyRange Is Nothing Then
        body = lo.DataBodyRange.Value                                   ' every table here has several columns: always an array
        For r = 1 To UBound(body, 1)
            ReDim vals(1 To UBound(body, 2))
            blank = True
            For c = 1 To UBound(body, 2)
                vals(c) = FigureCell(body(r, c))
                If Len(vals(c)) > 0 Then blank = False
            Next c
            If Not blank Then rows.Add Join(vals, " | ")
        Next r
    End If
    lines.Add ""
    lines.Add "===== " & heading & " (" & rows.Count & " rows) ====="
    lines.Add Join(cells, " | ")
    For Each row In rows
        lines.Add row
    Next row
    AddTable = rows.Count
End Function

Public Function FigureCell(ByVal v As Variant) As String
    ' One cell as rovo_figures.cell_text writes it, in every language of Windows: "" empty, True / False, a number with a dot rounded to 6 decimals,
    ' a date yyyy-mm-dd (with hh:mm:ss when it has a time, to the nearest second), an error as Excel shows it, a text with its line breaks as spaces.
    Dim d As Double, codes As Variant, labels As Variant, i As Long
    If IsError(v) Then
        Cov "RVD07"
        codes = Array(2000, 2007, 2015, 2023, 2029, 2036, 2042)
        labels = Array("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A")
        FigureCell = "#ERROR"
        For i = 0 To UBound(codes)
            If v = CVErr(codes(i)) Then FigureCell = labels(i)
        Next i
        Exit Function
    End If
    Select Case VarType(v)
        Case vbEmpty, vbNull
            FigureCell = ""
        Case vbBoolean
            Cov "RVD08"
            FigureCell = IIf(v, "True", "False")
        Case vbDate
            Cov "RVD09"
            d = Int(CDbl(v) * 86400# + 0.5) / 86400#
            If d = Int(d) Then FigureCell = Format$(CDate(d), "yyyy\-mm\-dd") Else FigureCell = Format$(CDate(d), "yyyy\-mm\-dd hh\:nn\:ss")
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            Cov "RVD10"
            FigureCell = NumberText(CDbl(v))
        Case Else
            Cov "RVD11"
            FigureCell = Replace(Replace(Replace(CStr(v), vbCrLf, " "), vbLf, " "), vbCr, " ")
    End Select
End Function

Private Function NumberText(ByVal d As Double) As String
    ' rovo_figures.number_text: whole numbers in full, else 6 decimals at most, a dot and a 0 before it (Str$ always writes a dot).
    Dim s As String
    d = Round(d, 6)
    If d = Int(d) Then NumberText = Format$(d, "0"): Exit Function
    s = Trim$(Str$(d))
    If Left$(s, 1) = "." Then s = "0" & s
    If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    NumberText = s
End Function

Public Sub WriteUtf8File(ByVal path As String, ByVal text As String)
    ' The text as UTF-8 without BOM (modText.Utf8Encode: plain VBA, no ADODB.Stream). An older file is deleted first: Put into a Binary file never
    ' makes it shorter, the end of a longer older file would stay.
    Cov "RVD05"
    Dim f As Integer, bytes() As Byte, num As Long, desc As String
    On Error Resume Next
    Kill path
    Err.Clear
    On Error GoTo Failed
    f = FreeFile
    Open path For Binary Access Write As #f
    If Len(text) > 0 Then bytes = Utf8Encode(text): Put #f, , bytes
    Close #f
    Exit Sub
Failed:
    Cov "RVD06"
    num = Err.Number: desc = Err.Description                            ' first: Close may clear Err
    On Error Resume Next
    Close #f                                                            ' a file left open would refuse the next click
    On Error GoTo 0
    Err.Raise num, "WriteUtf8File", desc
End Sub

Private Sub MakeFolder(ByVal folder As String)
    ' Each missing folder of the path (MkDir fails harmlessly on one that exists).
    Dim parts() As String, i As Long, path As String
    On Error Resume Next
    parts = Split(folder, "\")
    path = parts(0)
    For i = 1 To UBound(parts)
        path = path & "\" & parts(i)
        MkDir path
    Next i
    Err.Clear
End Sub
