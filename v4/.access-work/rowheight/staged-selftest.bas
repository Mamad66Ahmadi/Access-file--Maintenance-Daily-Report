Option Compare Database
Option Explicit

Public Sub GridSelfTest()
    Dim f As Integer
    Dim g As Form
    Dim c As control
    Dim path As String

    On Error GoTo Failed
    path = "C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight\gridstate.txt"
    DoCmd.OpenForm "Reports", acNormal
    DoEvents
    DoEvents
    Set g = Forms("Report Grid Centered")
    f = FreeFile
    Open path For Output As #f
    Print #f, "insideW=" & g.InsideWidth & " insideH=" & g.InsideHeight & " formW=" & g.width
    Print #f, "headerH=" & g.Section(1).height & " detailH=" & g.Section(0).height
    Print #f, "scrollbars=" & g.ScrollBars & " recsel=" & g.RecordSelectors
    For Each c In g.Controls
        Print #f, c.Name & "|sec=" & c.Section & "|t=" & c.ControlType & "|L=" & c.left & "|T=" & c.top & "|W=" & c.width & "|H=" & c.height & "|vis=" & c.Visible
    Next c
    Close #f
    DoCmd.Close acForm, "Reports"
    Exit Sub
Failed:
    If f > 0 Then Close #f
    MsgBox "self test failed " & Err.Number & ": " & Err.Description
End Sub