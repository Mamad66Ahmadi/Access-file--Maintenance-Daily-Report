CodeBehindForm
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Private Sub EditCurrent()
    On Error GoTo Failed
    Dim copyValues As Variant
    If IsNull(Me.colReportID) Then Exit Sub

    DoCmd.OpenForm "Report Entry", , , , , acDialog, CStr(Me.colReportID)
    ' The copy button hides the dialog so the caller can retrieve the draft.
    If Not CurrentProject.AllForms("Report Entry").IsLoaded Then Exit Sub
    copyValues = Forms("Report Entry").TakeCopyValues()
    If IsEmpty(copyValues) Then Exit Sub

    DoCmd.Close acForm, "Report Entry"
    DoCmd.OpenForm "Report Entry", , , , , acWindowNormal, "NEW"
    Forms("Report Entry").PrefillCopy copyValues
    Exit Sub

Failed:
    Dim message As String
    message = Err.Description
    On Error Resume Next
    If CurrentProject.AllForms("Report Entry").IsLoaded Then Forms("Report Entry").Visible = True
    MsgBox "Could not open the report: " & message, vbExclamation, "Daily report"
End Sub
Private Sub colReportID_DblClick(Cancel As Integer)
EditCurrent
End Sub
Private Sub colReportDate_DblClick(Cancel As Integer)
EditCurrent
End Sub
Private Sub colWorkOrderNumber_DblClick(Cancel As Integer)
EditCurrent
End Sub
Private Sub colPermitNumber_DblClick(Cancel As Integer)
EditCurrent
End Sub
Private Sub colLocationTag_DblClick(Cancel As Integer)
EditCurrent
End Sub
Private Sub colDepartmentName_DblClick(Cancel As Integer)
EditCurrent
End Sub
Private Sub colProjectName_DblClick(Cancel As Integer)
EditCurrent
End Sub
Private Sub colActualStart_DblClick(Cancel As Integer)
EditCurrent
End Sub
Private Sub colDescription_DblClick(Cancel As Integer)
EditCurrent
End Sub
Private Sub colDepartmentID_DblClick(Cancel As Integer)
EditCurrent
End Sub
Private Sub colDescriptionSort_DblClick(Cancel As Integer)
EditCurrent
End Sub

Private Sub colJalaliDate_DblClick(Cancel As Integer)
    EditCurrent
End Sub

Private Sub colPriority_DblClick(Cancel As Integer)
    EditCurrent
End Sub

Private Sub colProgress_DblClick(Cancel As Integer)
    EditCurrent
End Sub

Private Sub colActionList_DblClick(Cancel As Integer)
    EditCurrent
End Sub
Public Sub cmdRowHeight_Click()
    Dim rowHeight As Long
    If Me.Section(acDetail).Height < 1500 Then
        rowHeight = 2040
        Me.cmdRowHeight.Caption = "Compact rows"
    Else
        rowHeight = 760
        Me.cmdRowHeight.Caption = "Expand rows"
    End If
    If rowHeight > Me.Section(acDetail).Height Then Me.Section(acDetail).Height = rowHeight
    Me.colDescription.Height = rowHeight - 120
    Dim cell As control
    For Each cell In Me.Section(acDetail).Controls
        If cell.Visible And cell.Name <> "colDescription" Then
            If cell.ControlType = acTextBox Or cell.ControlType = acCheckBox Then cell.top = (rowHeight - cell.Height) \ 2
        End If
    Next
    Me.Section(acDetail).Height = rowHeight
End Sub