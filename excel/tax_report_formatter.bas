Attribute VB_Name = "Module1"

Sub FormatTaxReport()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim status As String

    Set ws = ActiveSheet

    lastRow = ws.Cells(ws.Rows.Count, "E").End(xlUp).Row

    ' Format column headers
    With ws.Range("A1:E1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With

    ' Format tax amounts
    ws.Range("B2:D" & lastRow).NumberFormat = "#,##0.00;[Red](#,##0.00)"


    ' Highlight reconciliation statuses
    For i = 2 To lastRow

        status = Trim(CStr(ws.Cells(i, "E").Value))

        Select Case status

            Case "Matched"
                ws.Cells(i, "E").Interior.Color = RGB(226, 239, 218)

            Case "Exception"
                ws.Range("A" & i & ":E" & i).Interior.Color = RGB(255, 230, 230)

            Case Else
                If InStr(1, status, "Missing", vbTextCompare) > 0 Then
                    ws.Range("A" & i & ":E" & i).Interior.Color = RGB(255, 242, 204)
                End If

        End Select

    Next i


    ' Adjust column widths
    ' Set column widths for readability
    
    ws.Columns("A").ColumnWidth = 18
    ws.Columns("B").ColumnWidth = 16
    ws.Columns("C").ColumnWidth = 18
    ws.Columns("D").ColumnWidth = 16
    ws.Columns("E").ColumnWidth = 24

    ' Apply filters
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range("A1:E" & lastRow).AutoFilter

End Sub


Sub FormatReconciliationSummary()

    Dim ws As Worksheet

    ' Locate the summary worksheet
    Set ws = ThisWorkbook.Worksheets("Reconciliation Summary")

    ' Set column widths
    ws.Columns("A").ColumnWidth = 30
    ws.Columns("B").ColumnWidth = 18
    ws.Columns("C").ColumnWidth = 15

    ' Format report title
    With ws.Range("A1:C1")
        .Merge
        .Value = "INDIRECT TAX RECONCILIATION SUMMARY"
        .Font.Name = "Aptos"
        .Font.Size = 15
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .RowHeight = 35
    End With

    ' Format metric labels
    With ws.Range("A3:A7")
        .Font.Name = "Aptos"
        .Font.Size = 11
        .Font.Bold = True
        .Interior.Color = RGB(221, 235, 247)
    End With

    ' Format metric values
    With ws.Range("B3:B7")
        .Font.Name = "Aptos"
        .Font.Size = 12
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .NumberFormat = "0"
    End With

    ' Highlight the match rate
    With ws.Range("A7:B7")
        .Interior.Color = RGB(226, 239, 218)
        .Font.Color = RGB(0, 97, 0)
        .Font.Bold = True
    End With

    ' Display match rate as a percentage
    ' MatchRate is stored as 60, not 0.60
    ws.Range("B7").NumberFormat = "0""%"""

    ' Add borders around summary metrics
    With ws.Range("A3:B7").Borders
        .LineStyle = xlContinuous
        .Color = RGB(200, 200, 200)
        .Weight = xlThin
    End With

    ' Adjust row heights
    ws.Rows("3:7").RowHeight = 25

End Sub

