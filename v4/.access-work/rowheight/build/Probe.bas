Option Compare Database
Option Explicit

Public Sub GridProbeRun()
    Dim f As Form, log As String
    Set f = Forms("Reports").subReports.Form
    log = ""
    On Error Resume Next
    f.Width = f.InsideWidth
    log = log & "setWidth err=" & Err.Number & "(" & Err.Description & "); "
    Err.Clear
    log = log & "Width=" & f.Width & " InsideW=" & f.InsideWidth & "; "
    f.Section(0).Width = f.InsideWidth
    log = log & "setSectionW err=" & Err.Number & "; "
    Err.Clear
    log = log & "secW=" & f.Section(0).Width & "; "
    log = log & "ScrollBars=" & f.ScrollBars & "; "
    TempVars.Add "probe", log
End Sub
