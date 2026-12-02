Option Compare Database
Option Explicit

Public Function VerifyRowHeights() As String
    Dim parent As Object, grid As Object, cell As Control, initialID As Variant
    Set parent = Forms("Reports")
    Set grid = parent.subReports.Form
    grid.RecordSource = "SELECT TOP 1 ReportID, String(180,'A') & Chr(13) & Chr(10) & String(180,'B') AS Description FROM qryDailyReportGrid"
    initialID = grid!colReportID
    If IsNull(initialID) Or Len(grid!colDescription) <> 362 Then Err.Raise 520
    grid.cmdRowHeight_Click
    If grid.Section(acDetail).Height <> 2040 Or grid!colDescription.Height <> 1920 Then Err.Raise 521
    If grid!colDescription.ScrollBars <> 2 Or grid!colReportID <> initialID Then Err.Raise 522
    For Each cell In grid.Section(acDetail).Controls
        If cell.Visible And cell.Top + cell.Height > grid.Section(acDetail).Height Then Err.Raise 523
    Next
    grid.cmdRowHeight_Click
    If grid.Section(acDetail).Height <> 760 Or grid!cmdRowHeight.Caption <> "Expand rows" Then Err.Raise 524
    grid.Filter = "ReportID Is Null"
    grid.FilterOn = True
    If Not grid.RecordsetClone.EOF Then Err.Raise 525
    grid.cmdRowHeight_Click
    grid.cmdRowHeight_Click
    grid.FilterOn = False
    grid.Filter = ""
    parent.FirstPage
    VerifyRowHeights = "PASS"
End Function
