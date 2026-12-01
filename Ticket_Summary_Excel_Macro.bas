Attribute VB_Name = "TicketSummary"
Option Explicit

' ============================================================
'  TICKET SUMMARY MACRO
'  Creates a "Summary" sheet with:
'    1) Tickets by Client and Issue Type (with totals)
'    2) Tickets by Ticket Owner (table + chart)
'    3) Tickets by Issue Type (chart)
'  Works on any month's export: it finds the columns by header
'  name, so it does not matter how many rows the report has.
'  Run:  Alt+F8 > CreateTicketSummary > Run
' ============================================================

Private Const SUMMARY_NAME As String = "Summary"
Private Const MAX_HEADER_SEARCH_ROWS As Long = 30

Public Sub CreateTicketSummary()
    Dim wb As Workbook, ws As Worksheet, src As Worksheet, sh As Worksheet
    Dim cats As Variant
    Dim hdr As Long, lastCol As Long, lastRow As Long
    Dim cTicket As Long, cOwner As Long, cClient As Long, cReason As Long, cCreated As Long
    Dim data As Variant
    Dim i As Long, j As Long, k As Long, n As Long
    Dim tid As String, cl As String, ow As String, ir As String
    Dim clients() As String, nC As Long, counts() As Long
    Dim owners() As String, nO As Long, ownCnt() As Long
    Dim cap As Long, found As Boolean, totalTickets As Long
    Dim minD As Date, maxD As Date, haveDate As Boolean, v As Variant, dt As Date
    Dim missing As String

    On Error GoTo EH
    Set wb = ActiveWorkbook
    cats = Array("Bank Config Bug", "Batch Status", "Feature Bug", "File Rejection", _
                 "NSF/OD", "Others", "Product Question", "User Access")

    ' ---------- 1. find the sheet that holds the ticket data ----------
    For Each ws In wb.Worksheets
        If ws.Name <> SUMMARY_NAME Then
            If FindHeaderRow(ws, hdr, lastCol) Then
                Set src = ws
                Exit For
            End If
        End If
    Next ws
    If src Is Nothing Then
        MsgBox "Could not find a sheet with a 'Ticket Id' column header." & vbCrLf & _
               "Open the report workbook and run the macro again.", vbExclamation, "Ticket Summary"
        Exit Sub
    End If

    cTicket = GetCol(src, hdr, lastCol, "Ticket Id")
    cOwner = GetCol(src, hdr, lastCol, "Ticket Owner")
    cClient = GetCol(src, hdr, lastCol, "Client Name")
    cReason = GetCol(src, hdr, lastCol, "Issue Reason")
    cCreated = GetCol(src, hdr, lastCol, "Created Time (Ticket)")

    If cOwner = 0 Then missing = missing & "  - Ticket Owner" & vbCrLf
    If cClient = 0 Then missing = missing & "  - Client Name" & vbCrLf
    If cReason = 0 Then missing = missing & "  - Issue Reason" & vbCrLf
    If Len(missing) > 0 Then
        MsgBox "These column headers were not found on sheet '" & src.Name & "':" & vbCrLf & _
               missing & vbCrLf & "Check the header names and try again.", vbExclamation, "Ticket Summary"
        Exit Sub
    End If

    lastRow = src.Cells(src.Rows.Count, cTicket).End(xlUp).Row
    If lastRow <= hdr Then
        MsgBox "No ticket rows found below the header on sheet '" & src.Name & "'.", vbExclamation, "Ticket Summary"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' ---------- 2. read data and count ----------
    data = src.Range(src.Cells(hdr + 1, 1), src.Cells(lastRow, lastCol)).Value
    n = UBound(data, 1)
    cap = n
    ReDim clients(1 To cap)
    ReDim counts(0 To 7, 1 To cap)
    ReDim owners(1 To cap)
    ReDim ownCnt(1 To cap)

    For i = 1 To n
        tid = Clean(data(i, cTicket))
        If tid <> "" And tid <> "-" Then
            totalTickets = totalTickets + 1

            cl = Clean(data(i, cClient))
            If cl = "" Or cl = "-" Then cl = "(Blank)"
            ow = Clean(data(i, cOwner))
            If ow = "" Or ow = "-" Then ow = "(Blank)"
            ir = LCase$(Clean(data(i, cReason)))

            k = 5   ' default = Others
            For j = 0 To 7
                If LCase$(cats(j)) = ir Then k = j: Exit For
            Next j

            found = False
            For j = 1 To nC
                If UCase$(clients(j)) = UCase$(cl) Then found = True: Exit For
            Next j
            If Not found Then nC = nC + 1: clients(nC) = cl: j = nC
            counts(k, j) = counts(k, j) + 1

            found = False
            For j = 1 To nO
                If UCase$(owners(j)) = UCase$(ow) Then found = True: Exit For
            Next j
            If Not found Then nO = nO + 1: owners(nO) = ow: j = nO
            ownCnt(j) = ownCnt(j) + 1

            If cCreated > 0 Then
                v = data(i, cCreated)
                If Not IsError(v) Then
                    If IsDate(v) Then
                        dt = CDate(v)
                        If Not haveDate Then
                            minD = dt: maxD = dt: haveDate = True
                        Else
                            If dt < minD Then minD = dt
                            If dt > maxD Then maxD = dt
                        End If
                    End If
                End If
            End If
        End If
    Next i

    If totalTickets = 0 Then
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        MsgBox "No tickets with a Ticket Id were found.", vbExclamation, "Ticket Summary"
        Exit Sub
    End If

    ' ---------- 3. sort clients (most tickets first) and owners ----------
    Dim cTot() As Long, cIdx() As Long, oIdx() As Long
    ReDim cTot(1 To nC)
    ReDim cIdx(1 To nC)
    For j = 1 To nC
        cIdx(j) = j
        For k = 0 To 7
            cTot(j) = cTot(j) + counts(k, j)
        Next k
    Next j
    SortIdx cIdx, nC, cTot, clients

    ReDim oIdx(1 To nO)
    For j = 1 To nO: oIdx(j) = j: Next j
    SortIdx oIdx, nO, ownCnt, owners

    ' ---------- 4. create fresh Summary sheet ----------
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets(SUMMARY_NAME).Delete
    On Error GoTo EH
    Application.DisplayAlerts = True

    Set sh = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    sh.Name = SUMMARY_NAME
    sh.Cells.Font.Name = "Arial"
    sh.Cells.Font.Size = 10
    sh.Activate
    ActiveWindow.DisplayGridlines = False

    ' titles
    sh.Range("A1").Value = "Ticket Summary"
    sh.Range("A1").Font.Size = 16
    sh.Range("A1").Font.Bold = True
    sh.Range("A1").Font.Color = RGB(31, 78, 120)
    If haveDate Then
        sh.Range("A2").Value = "Tickets " & Format$(minD, "dd mmm yyyy") & " to " & Format$(maxD, "dd mmm yyyy") & _
                               "   |   Total tickets: " & totalTickets
    Else
        sh.Range("A2").Value = "Total tickets: " & totalTickets
    End If
    sh.Range("A2").Font.Color = RGB(89, 89, 89)

    ' ----- table 1: client x issue type -----
    Const HR As Long = 5
    sh.Range("A4").Value = "Tickets by Client and Issue Type"
    sh.Range("A4").Font.Bold = True
    sh.Range("A4").Font.Size = 11

    sh.Cells(HR, 1).Value = "Client"
    For k = 0 To 7
        sh.Cells(HR, 2 + k).Value = cats(k)
    Next k
    sh.Cells(HR, 10).Value = "Total"

    Dim r As Long
    For i = 1 To nC
        j = cIdx(i)
        r = HR + i
        sh.Cells(r, 1).Value = clients(j)
        For k = 0 To 7
            If counts(k, j) > 0 Then sh.Cells(r, 2 + k).Value = counts(k, j)
        Next k
        sh.Cells(r, 10).Formula = "=SUM(B" & r & ":I" & r & ")"
    Next i

    Dim gtRow As Long: gtRow = HR + nC + 1
    sh.Cells(gtRow, 1).Value = "Grand Total"
    For k = 2 To 10
        sh.Cells(gtRow, k).Formula = "=SUM(" & sh.Cells(HR + 1, k).Address(False, False) & ":" & _
                                      sh.Cells(gtRow - 1, k).Address(False, False) & ")"
    Next k

    ' formatting table 1
    With sh.Range(sh.Cells(HR, 1), sh.Cells(HR, 10))
        .Interior.Color = RGB(31, 78, 120)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    sh.Cells(HR, 1).HorizontalAlignment = xlLeft
    sh.Rows(HR).RowHeight = 30
    With sh.Range(sh.Cells(HR + 1, 2), sh.Cells(gtRow, 10))
        .HorizontalAlignment = xlCenter
    End With
    Dim body As Range
    Set body = sh.Range(sh.Cells(HR + 1, 2), sh.Cells(gtRow - 1, 9))
    Dim fc As FormatCondition
    Set fc = body.FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, Formula1:="=0")
    fc.Interior.Color = RGB(252, 228, 214)
    sh.Range(sh.Cells(HR + 1, 10), sh.Cells(gtRow - 1, 10)).Interior.Color = RGB(221, 235, 247)
    sh.Range(sh.Cells(HR + 1, 10), sh.Cells(gtRow - 1, 10)).Font.Bold = True
    With sh.Range(sh.Cells(gtRow, 1), sh.Cells(gtRow, 10))
        .Interior.Color = RGB(189, 215, 238)
        .Font.Bold = True
    End With
    StyleBorders sh.Range(sh.Cells(HR, 1), sh.Cells(gtRow, 10))

    ' ----- table 2: owners -----
    sh.Range("L4").Value = "Tickets by Ticket Owner"
    sh.Range("L4").Font.Bold = True
    sh.Range("L4").Font.Size = 11
    sh.Cells(HR, 12).Value = "Ticket Owner"
    sh.Cells(HR, 13).Value = "Tickets"
    For i = 1 To nO
        j = oIdx(i)
        sh.Cells(HR + i, 12).Value = owners(j)
        sh.Cells(HR + i, 13).Value = ownCnt(j)
    Next i
    Dim ogRow As Long: ogRow = HR + nO + 1
    sh.Cells(ogRow, 12).Value = "Grand Total"
    sh.Cells(ogRow, 13).Formula = "=SUM(M" & (HR + 1) & ":M" & (ogRow - 1) & ")"
    With sh.Range(sh.Cells(HR, 12), sh.Cells(HR, 13))
        .Interior.Color = RGB(31, 78, 120)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
    End With
    sh.Range(sh.Cells(HR + 1, 13), sh.Cells(ogRow, 13)).HorizontalAlignment = xlCenter
    With sh.Range(sh.Cells(ogRow, 12), sh.Cells(ogRow, 13))
        .Interior.Color = RGB(189, 215, 238)
        .Font.Bold = True
    End With
    StyleBorders sh.Range(sh.Cells(HR, 12), sh.Cells(ogRow, 13))

    ' column widths
    sh.Columns(1).ColumnWidth = 26
    sh.Range("B:J").ColumnWidth = 12
    sh.Columns(10).ColumnWidth = 9
    sh.Columns(11).ColumnWidth = 4
    sh.Columns(12).ColumnWidth = 28
    sh.Columns(13).ColumnWidth = 11

    ' ----- charts -----
    Dim co As ChartObject
    Set co = sh.ChartObjects.Add(sh.Cells(ogRow + 2, 12).Left, sh.Cells(ogRow + 2, 12).Top, 400, 230)
    co.Name = "chtOwner"
    With co.Chart
        .ChartType = xlColumnClustered
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        With .SeriesCollection.NewSeries
            .Name = "Tickets"
            .Values = sh.Range(sh.Cells(HR + 1, 13), sh.Cells(ogRow - 1, 13))
            .XValues = sh.Range(sh.Cells(HR + 1, 12), sh.Cells(ogRow - 1, 12))
            .Format.Fill.ForeColor.RGB = RGB(84, 130, 53)
            .HasDataLabels = True
        End With
        .HasLegend = False
        .HasTitle = True
        .ChartTitle.Text = "Tickets by Owner"
    End With

    Dim co2 As ChartObject
    Set co2 = sh.ChartObjects.Add(co.Left, co.Top + co.Height + 15, 400, 290)
    co2.Name = "chtIssue"
    With co2.Chart
        .ChartType = xlBarClustered
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        With .SeriesCollection.NewSeries
            .Name = "Tickets"
            .Values = sh.Range(sh.Cells(gtRow, 2), sh.Cells(gtRow, 9))
            .XValues = sh.Range(sh.Cells(HR, 2), sh.Cells(HR, 9))
            .Format.Fill.ForeColor.RGB = RGB(46, 117, 182)
            .HasDataLabels = True
        End With
        .HasLegend = False
        .HasTitle = True
        .ChartTitle.Text = "Tickets by Issue Type"
        .Axes(xlCategory).ReversePlotOrder = True
    End With

    sh.Range("A1").Select
    Application.ScreenUpdating = True
    Application.EnableEvents = True

    MsgBox "Summary created." & vbCrLf & vbCrLf & _
           "Tickets counted: " & totalTickets & vbCrLf & _
           "Clients: " & nC & vbCrLf & "Ticket owners: " & nO, vbInformation, "Ticket Summary"
    Exit Sub

EH:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    MsgBox "Something went wrong:" & vbCrLf & Err.Description & " (error " & Err.Number & ")", _
           vbCritical, "Ticket Summary"
End Sub

' ---------- helpers ----------

' Looks in the first rows of a sheet for the cell "Ticket Id" and returns its row
Private Function FindHeaderRow(ws As Worksheet, ByRef hdr As Long, ByRef lastCol As Long) As Boolean
    Dim r As Long, c As Long, maxR As Long, maxC As Long
    Dim ur As Range
    Set ur = ws.UsedRange
    If ur Is Nothing Then Exit Function
    maxR = ur.Row + ur.Rows.Count - 1
    maxC = ur.Column + ur.Columns.Count - 1
    If maxR > MAX_HEADER_SEARCH_ROWS Then maxR = MAX_HEADER_SEARCH_ROWS
    For r = 1 To maxR
        For c = 1 To maxC
            If LCase$(Clean(ws.Cells(r, c).Value)) = "ticket id" Then
                hdr = r
                lastCol = ur.Column + ur.Columns.Count - 1
                FindHeaderRow = True
                Exit Function
            End If
        Next c
    Next r
End Function

Private Function GetCol(ws As Worksheet, hdr As Long, lastCol As Long, nm As String) As Long
    Dim c As Long
    For c = 1 To lastCol
        If LCase$(Clean(ws.Cells(hdr, c).Value)) = LCase$(nm) Then
            GetCol = c
            Exit Function
        End If
    Next c
End Function

' Trims spaces (including non-breaking spaces) and turns errors/empties into ""
Private Function Clean(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    Clean = Application.WorksheetFunction.Trim(Replace(CStr(v), Chr(160), " "))
End Function

' Insertion sort of an index list: biggest count first, then name A-Z
Private Sub SortIdx(idx() As Long, n As Long, cnt() As Long, nm() As String)
    Dim i As Long, j As Long, key As Long
    For i = 2 To n
        key = idx(i)
        j = i - 1
        Do While j >= 1
            If cnt(idx(j)) < cnt(key) Or _
               (cnt(idx(j)) = cnt(key) And UCase$(nm(idx(j))) > UCase$(nm(key))) Then
                idx(j + 1) = idx(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        idx(j + 1) = key
    Next i
End Sub

Private Sub StyleBorders(rng As Range)
    Dim b As Variant
    For Each b In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
        With rng.Borders(b)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(191, 191, 191)
        End With
    Next b
End Sub
