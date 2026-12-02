Attribute VB_Name = "GridSelfTest"
Option Compare Database
Option Explicit

Public Sub SelfTestDump()
    Dim f As Integer
    Dim g As Form
    Dim c As control
    Dim path As String
    Dim lineOut As String

    On Error Resume Next
    path = "C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight\gridstate.txt"
    f = FreeFile
    Open path For Output As #f
    If Err.Number <> 0 Then Exit Sub
    Err.Clear

    Set g = Forms("Report Grid Centered")
    Print #f, "form " & Err.Number & " " & Err.Description
    Err.Clear
    Print #f, "insideW=" & g.InsideWidth & " insideH=" & g.InsideHeight & " formW=" & g.Width
    Print #f, "headerH=" & g.Section(1).Height & " detailH=" & g.Section(0).Height
    Print #f, "scrollbars=" & g.ScrollBars & " recsel=" & g.RecordSelectors
    Print #f, "recordcount=" & g.RecordsetClone.RecordCount
    For Each c In g.Controls
        lineOut = c.Name & "|sec=" & c.Section & "|t=" & c.ControlType
        lineOut = lineOut & "|L=" & c.Left & "|T=" & c.Top & "|W=" & c.Width & "|H=" & c.Height
        lineOut = lineOut & "|vis=" & c.Visible
        If c.ControlType = acLabel Or c.ControlType = acTextBox Then
            lineOut = lineOut & "|font=" & c.FontName & "/" & c.FontSize & "|algn=" & c.TextAlign
        End If
        Print #f, lineOut
    Next c
    Close #f
End Sub
