Private Sub FitHeaderRTL()
    Dim wide As Long, tall As Long, edge As Long, rowTop As Long
    Dim index As Long, itemWidth As Long, itemName As String
    Dim fields As Variant, labels As Variant, widths As Variant, commands As Variant
    If resizingHeader Then Exit Sub
    wide = Me.InsideWidth
    tall = Me.InsideHeight
    If wide <= 0 Or tall <= 0 Then Exit Sub
    If wide = lastHeaderWidth And tall = lastHeaderHeight Then Exit Sub
    resizingHeader = True
    On Error GoTo Finished
    If wide < 7200 Then wide = 7200
    If wide > 31000 Then wide = 31000
    Me.banner.Move 0, 0, wide, 900
    Me.lblTitle.Move 2880, 30, wide - 3060, 470
    Me.lblSubtitle.Move 2880, 530, wide - 3060, 330
    Me.cmdAdd.Move 150, 225, 2400, 450
    Me.Text56.Visible = (wide >= 12800)
    Me.Label57.Visible = Me.Text56.Visible
    If Me.Text56.Visible Then
        Me.Text56.Move 3830, 320, 1500, 345
        Me.Label57.Move 2800, 320, 990, 345
        Me.lblTitle.Move 5500, 30, wide - 5680, 470
        Me.lblSubtitle.Move 5500, 530, wide - 5680, 330
    End If
    Me.lblSort.Move 240, 990, 3070, 280
    Me.cboSort.Move 240, 1275, 3070, 390
    Me.cmdAscending.Move 240, 1740, 1470, 440
    Me.cmdDescending.Move 1780, 1740, 1530, 440
    fields = Array("txtSearch","cboDepartment","txtFrom","txtTo","cboPriority","cboActionList","txtProgressFilter")
    labels = Array("lblSearch","lblDepartment","lblFrom","lblTo","lblPriority","lblActionList","lblProgress")
    widths = Array(2700,1850,1560,1560,1450,1320,1320)
    edge = wide - 150
    rowTop = 990
    For index = 0 To UBound(fields)
        itemWidth = widths(index)
        If edge - itemWidth < 3590 Then
            edge = wide - 150
            rowTop = rowTop + 750
        End If
        Me.Controls(labels(index)).Move edge - itemWidth, rowTop, itemWidth, 280
        Me.Controls(fields(index)).Move edge - itemWidth, rowTop + 285, itemWidth, 390
        edge = edge - itemWidth - 90
    Next
    commands = Array("cmdFilter","cmdClear","cmdToday","cmdLastTwo","cmdLastSeven")
    widths = Array(1580,1520,1250,1620,1690)
    rowTop = rowTop + 750
    edge = wide - 150
    For index = 0 To UBound(commands)
        PlaceTool CStr(commands(index)), CLng(widths(index)), wide, edge, rowTop, 3590
    Next
    rowTop = rowTop + 510
    edge = wide - 150
    commands = Array("lblRows","cboPageSize","lblCount","cmdFirst","cmdPrevious","lblPage","cmdNext","cmdLast","cmdRefresh","cmdPrintReports","cmdExportExcel")
    widths = Array(1550,900,2250,1490,1750,1160,1480,1480,1380,1580,1580)
    For index = 0 To UBound(commands)
        PlaceTool CStr(commands(index)), CLng(widths(index)), wide, edge, rowTop
    Next
    rowTop = rowTop + 510
    Dim gridHeight As Long
    gridHeight = tall - rowTop - 150
    If gridHeight < 1200 Then gridHeight = 1200
    Me.Section(acHeader).Height = rowTop
    Me.subReports.Move 150, 0, wide - 300, gridHeight
    Me.Width = wide
    Me.Section(acDetail).Height = gridHeight
    lastHeaderWidth = Me.InsideWidth
    lastHeaderHeight = Me.InsideHeight
Finished:
    resizingHeader = False
End Sub

Private Sub PlaceTool(ByVal controlName As String, ByVal itemWidth As Long, ByVal wide As Long, ByRef edge As Long, ByRef rowTop As Long, Optional ByVal margin As Long = 150)
    If edge - itemWidth < margin Then
        edge = wide - 150
        rowTop = rowTop + 495
    End If
    Me.Controls(controlName).Move edge - itemWidth, rowTop, itemWidth, 440
    edge = edge - itemWidth - 75
End Sub
