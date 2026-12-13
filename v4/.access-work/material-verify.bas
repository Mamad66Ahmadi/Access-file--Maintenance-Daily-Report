Option Compare Database
Option Explicit

Public Function VerifyMaterial() As String
    On Error GoTo Failed
    Dim entry As Object, reports As Object, database As DAO.Database
    Dim rows As DAO.Recordset, tag As Long, department As Long, firstID As Long, secondID As Long
    Dim sample As String, result As String
    Set database = CurrentDb
    tag = DMin("LocationTagID", "LocationTags")
    department = DMin("DepartmentID", "Departments")
    sample = "Fixture pump's gasket M1983"

    DoCmd.OpenForm "Reports"
    Set reports = Forms("Reports")
    DoCmd.OpenForm "Report Entry"
    Set entry = Forms("Report Entry")
    Check entry!chkNeedsMaterial.Value, "Checked by default"
    entry.PrefillCopy Array(Null, Null, Null, tag, department, Null, Null, "Material verification", 1, Null, False, True, Null)
    entry!txtDate = Date
    entry!txtMaterial = "   "
    Check Not entry.SaveEntry(False), "Reject required whitespace"
    Check InStr(entry!lblStatus.Caption, "Enter the material") > 0, "Missing-material prompt"
    entry!txtMaterial = sample
    Check entry.SaveEntry(False), "Save with material"
    Check entry!chkNeedsMaterial.Value And IsNull(entry!txtMaterial.Value), "Reset for next report"
    firstID = DMax("ReportID", "DailyReports")
    Set rows = database.OpenRecordset("SELECT Material, NeedsMaterial FROM DailyReports WHERE ReportID=" & firstID)
    Check rows!NeedsMaterial And rows!Material = sample, "Stored material"
    rows.Close
    DoCmd.Close acForm, "Report Entry"
    DoCmd.OpenForm "Report Entry", , , , , , CStr(firstID)
    Set entry = Forms("Report Entry")
    Check entry!chkNeedsMaterial.Value And entry!txtMaterial.Value = sample, "Reload material"
    entry!chkNeedsMaterial = False
    entry!txtMaterial = Null
    Check entry.SaveEntry(True), "Edit with no material"
    DoCmd.OpenForm "Report Entry"
    Set entry = Forms("Report Entry")
    entry.PrefillCopy Array(Null, Null, Null, tag, department, Null, Null, "Material verification", 1, Null, False, True, sample)
    entry!txtDate = Date
    Check entry.SaveEntry(True), "Save copy with material"
    secondID = DMax("ReportID", "DailyReports")
    Set rows = database.OpenRecordset("SELECT Material, NeedsMaterial FROM DailyReports WHERE ReportID=" & firstID)
    Check Not rows!NeedsMaterial And IsNull(rows!Material), "Stored unchecked with blank material"
    rows.Close

    reports!cboNeedsMaterial = -1
    reports!txtSearch = "pump's gasket M1983"
    Check reports.ApplyFilters(), "Apply material text and Yes filters"
    Set rows = database.OpenRecordset(reports.PrintReportSql())
    Check Not rows.EOF, "Material text matched"
    Check rows!ReportID = secondID And rows!Material = sample And rows!NeedsMaterial, "Matched correct report"
    rows.MoveNext
    Check rows.EOF, "Found only the matching report"
    rows.Close
    Check reports!subReports.Form!colMaterial.ControlSource = "Material", "Material grid column"
    Check reports!subReports.Form!colNeedsMaterial.ControlSource = "NeedsMaterial", "Needs material grid column"
    DoCmd.OpenReport "Daily Reports Print", acViewReport
    Check ReportsCollectionMaterial(), "Print material columns"
    DoCmd.Close acReport, "Daily Reports Print"
    result = CurrentProject.Path & "\material-verified.xlsx"
    If Len(Dir$(result)) > 0 Then Kill result
    reports.ExportFilteredExcel result
    Check Len(Dir$(result)) > 0, "Excel export"
    reports!cboNeedsMaterial = 1
    reports!txtSearch = "Material verification"
    Check reports.ApplyFilters(), "Apply No filter"
    Set rows = database.OpenRecordset(reports.PrintReportSql())
    Check Not rows.EOF, "No matched"
    Check rows!ReportID = firstID And Not rows!NeedsMaterial, "No matched correct report"
    rows.MoveNext
    Check rows.EOF, "No excluded the checked row"
    rows.Close
    reports.ClearFilters
    Check reports!cboNeedsMaterial.Value = 0 And IsNull(reports!txtSearch.Value), "Clear material filters"
    DoCmd.Close acForm, "Reports"
    VerifyMaterial = "OK: saves, edits, copy prefill, validation, grid, filters, print, Excel export"
    Exit Function
Failed:
    VerifyMaterial = "FAILED " & Err.Number & ": " & Err.Description
End Function

Private Function ReportsCollectionMaterial() As Boolean
    With Application.Reports("Daily Reports Print")
        ReportsCollectionMaterial = (.Controls("printMaterial").Value = "Fixture pump's gasket M1983" And _
            .Controls("printNeedsMaterial").Value = "Yes")
    End With
End Function

Private Sub Check(ByVal condition As Boolean, ByVal message As String)
    If Not condition Then Err.Raise 513, , message
End Sub
