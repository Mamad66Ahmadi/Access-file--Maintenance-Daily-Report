CodeBehindForm
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Type GridScrollInfo
    cbSize As Long
    mask As Long
    minimum As Long
    maximum As Long
    page As Long
    position As Long
    trackPosition As Long
End Type

Private Type GridWindowRect
    left As Long
    top As Long
    right As Long
    bottom As Long
End Type

Private Declare PtrSafe Function GetWindow Lib "user32" (ByVal window As LongPtr, ByVal relation As Long) As LongPtr
Private Declare PtrSafe Function GetClassName Lib "user32" Alias "GetClassNameW" (ByVal window As LongPtr, ByVal buffer As LongPtr, ByVal capacity As Long) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal window As LongPtr, ByRef area As GridWindowRect) As Long
Private Declare PtrSafe Function GetScrollInfo Lib "user32" (ByVal window As LongPtr, ByVal bar As Long, ByRef info As GridScrollInfo) As Long
Private Declare PtrSafe Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal window As LongPtr, ByVal message As Long, ByVal command As LongPtr, ByVal source As LongPtr) As LongPtr

Private Const FirstChild As Long = 5
Private Const NextSibling As Long = 2
Private Const ScrollBarControl As Long = 2
Private Const ScrollRangePagePosition As Long = 7
Private Const HorizontalScroll As Long = &H114
Private Const ThumbPosition As Long = 4

Private activeCriteria As String
Private headerCriteria As String
Private activeSort As String
Private sortDescending As Boolean
Private currentPage As Long
Private matchingRows As Long
Private rowsPerPage As Long
Private pageFirstValue As Variant
Private pageLastValue As Variant
Private pageFirstID As Long
Private pageLastID As Long
Private loadingPage As Boolean
Private headerLayout As Collection
Private headerDesignWidth As Long
Private resizingHeader As Boolean
Private lastHeaderWidth As Long
Private lastHeaderHeight As Long



Private Sub Form_Load()
    Me.cboActionList = 0
    Me.cboSort = "ReportDate"
    Me.cboPageSize = 50
    activeSort = "ReportDate"
    sortDescending = True
    rowsPerPage = 50

    RecentDays 30
    DoCmd.Maximize
    FitHeaderRTL
    PositionGridAtRight
End Sub

Private Sub Form_Resize()
    FitHeaderRTL
End Sub

Public Function ApplyFilters() As Boolean
    On Error GoTo Failed
    Dim criteria As String, searchValue As String, textCriteria As String
    Dim fieldName As Variant, progressValue As Variant
    If Len(Nz(Me.txtFrom, "")) > 0 And Not IsDate(Me.txtFrom) Then
        MsgBox "ÊÇÑíÎ ÔÑæÚ ãÚÊÈÑ äíÓÊ.", vbExclamation, "ÈÑÑÓí ÊÇÑíÎ"
        Me.txtFrom.SetFocus
        Exit Function
    End If
    If Len(Nz(Me.txtTo, "")) > 0 And Not IsDate(Me.txtTo) Then
        MsgBox "ÊÇÑíÎ ÇíÇä ãÚÊÈÑ äíÓÊ.", vbExclamation, "ÈÑÑÓí ÊÇÑíÎ"
        Me.txtTo.SetFocus
        Exit Function
    End If
    If IsDate(Me.txtFrom) And IsDate(Me.txtTo) Then
        If dateValue(Me.txtFrom) > dateValue(Me.txtTo) Then
            MsgBox "ÊÇÑíÎ ÔÑæÚ ÈÇíÏ ÞÈá ÇÒ ÊÇÑíÎ ÇíÇä ÈÇÔÏ.", vbExclamation, "ÈÑÑÓí ÈÇÒå"
            Exit Function
        End If
    End If
    If IsDate(Me.txtFrom) Then criteria = "[ReportDate]>=#" & Format(dateValue(Me.txtFrom), "mm\/dd\/yyyy") & "#"
    If IsDate(Me.txtTo) Then AppendCriterion criteria, "[ReportDate]<#" & Format(DateAdd("d", 1, dateValue(Me.txtTo)), "mm\/dd\/yyyy") & "#"
    If Not IsNull(Me.cboDepartment) Then AppendCriterion criteria, "[DepartmentID]=" & CLng(Me.cboDepartment)
    If Not IsNull(Me.cboPriority) Then AppendCriterion criteria, "[PriorityID]=" & CLng(Me.cboPriority)
    If Not TryProgressPercent(Me.txtProgressFilter, progressValue) Then
        MsgBox "ÏÑÕÏ íÔÑÝÊ ÈÇíÏ ÚÏÏí ÕÍíÍ Èíä ? ÊÇ ??? ÈÇÔÏ.", vbExclamation, "ÈÑÑÓí ÝíáÊÑ"
        Me.txtProgressFilter.SetFocus
        Exit Function
    End If
    If Not IsNull(progressValue) Then AppendCriterion criteria, "[Progress]=" & Trim$(Str$(CDbl(progressValue) / 100))
    Select Case CLng(Nz(Me.cboActionList, 0))
        Case -1: AppendCriterion criteria, "[ActionList]=True"
        Case 1: AppendCriterion criteria, "[ActionList]=False"
    End Select
    searchValue = Trim(Nz(Me.txtSearch, ""))
    If Len(searchValue) > 0 Then
        searchValue = Replace(searchValue, "'", "''")
        For Each fieldName In Array("Description", "WorkOrderNumber", "PermitNumber", "LocationTag", "DepartmentName", "ProjectName", "PriorityName")
            If Len(textCriteria) > 0 Then textCriteria = textCriteria & " OR "
            textCriteria = textCriteria & "InStr(1,Nz([" & fieldName & "],''),'" & searchValue & "',1)>0"
        Next fieldName
        AppendCriterion criteria, "(" & textCriteria & ")"
    End If
    activeCriteria = criteria
    RefreshGrid
    ApplyFilters = True
    Exit Function
Failed:
    MsgBox Err.Description, vbExclamation, "Filter"
End Function

Private Sub AppendCriterion(ByRef criteria As String, ByVal newCriterion As String)
    If Len(criteria) > 0 Then criteria = criteria & " AND "
    criteria = criteria & newCriterion
End Sub

Public Sub ClearFilters()
    Me.txtFrom = Null
    Me.txtTo = Null
    Me.txtSearch = Null
    Me.cboDepartment = Null
    Me.cboPriority = Null
    Me.txtProgressFilter = Null
    Me.cboActionList = 0
    activeCriteria = ""
    headerCriteria = ""
    RefreshGrid
End Sub

Public Sub RecentDays(ByVal numberOfDays As Long)
    If numberOfDays < 1 Then Exit Sub
    Me.txtFrom = DateAdd("d", 1 - numberOfDays, Date)
    Me.txtTo = Date
    ApplyFilters
End Sub

Public Sub SortGrid(ByVal descending As Boolean)
    Dim requestedField As String
    requestedField = Nz(Me.cboSort, "ReportDate")
    If requestedField = "JalaliDate" Then requestedField = "ReportDate"
    Select Case requestedField
        Case "ReportDate", "WorkOrderNumber", "PermitNumber", "LocationTag", "DepartmentName", "ProjectName", "ActualStart", "PriorityID", "Progress", "DescriptionSort", "ReportID"
        Case Else
            Exit Sub
    End Select
    activeSort = requestedField
    sortDescending = descending
    RefreshGrid
End Sub

Private Function SortClause(Optional ByVal reverse As Boolean = False) As String
    Dim descending As Boolean
    descending = sortDescending Xor reverse
    SortClause = "[" & activeSort & "]" & IIf(descending, " DESC", " ASC")
    If activeSort <> "ReportID" Then SortClause = SortClause & ", [ReportID]" & IIf(reverse, " ASC", " DESC")
End Function

Private Function WhereClause(Optional ByVal extraCriteria As String = "") As String
    Dim criteria As String
    criteria = activeCriteria
    If Len(headerCriteria) > 0 Then AppendCriterion criteria, "(" & headerCriteria & ")"
    If Len(extraCriteria) > 0 Then AppendCriterion criteria, "(" & extraCriteria & ")"
    If Len(criteria) > 0 Then WhereClause = " WHERE " & criteria
End Function

Private Function SqlLiteral(ByVal value As Variant) As String
    Select Case activeSort
        Case "Progress"
            SqlLiteral = Trim$(Str$(CDbl(value)))
        Case "ReportID", "PriorityID"
            SqlLiteral = CStr(CLng(value))
        Case "ReportDate", "ActualStart"
            SqlLiteral = "#" & Format(CDate(value), "mm\/dd\/yyyy hh\:nn\:ss") & "#"
        Case Else
            SqlLiteral = "'" & Replace(CStr(value), "'", "''") & "'"
    End Select
End Function

Private Function BoundaryCriteria(ByVal forward As Boolean) As String
    Dim value As Variant, ReportID As Long, fieldExpression As String
    Dim valueComparison As String, idComparison As String, equalGroup As String
    If forward Then
        value = pageLastValue
        ReportID = pageLastID
        idComparison = "<"
    Else
        value = pageFirstValue
        ReportID = pageFirstID
        idComparison = ">"
    End If
    fieldExpression = "[" & activeSort & "]"
    If activeSort = "ReportID" Then
        If sortDescending Xor Not forward Then valueComparison = "<" Else valueComparison = ">"
        BoundaryCriteria = "[ReportID]" & valueComparison & ReportID
        Exit Function
    End If
    If IsNull(value) Then
        equalGroup = fieldExpression & " Is Null AND [ReportID]" & idComparison & ReportID
        If sortDescending Xor forward Then
            BoundaryCriteria = fieldExpression & " Is Not Null OR (" & equalGroup & ")"
        Else
            BoundaryCriteria = equalGroup
        End If
    Else
        If sortDescending Xor Not forward Then valueComparison = "<" Else valueComparison = ">"
        equalGroup = fieldExpression & "=" & SqlLiteral(value) & " AND [ReportID]" & idComparison & ReportID
        BoundaryCriteria = fieldExpression & valueComparison & SqlLiteral(value) & " OR (" & equalGroup & ")"
        If sortDescending Xor Not forward Then BoundaryCriteria = BoundaryCriteria & " OR " & fieldExpression & " Is Null"
    End If
End Function

Private Sub CountMatchingRows()
    Dim records As DAO.Recordset
    Set records = CurrentDb.OpenRecordset("SELECT Count(*) AS Total FROM qryDailyReportGrid" & WhereClause(), dbOpenSnapshot)
    matchingRows = records!Total
    records.Close
End Sub

Private Sub LoadPage(ByVal sql As String)
    On Error GoTo Failed
    Dim records As DAO.Recordset
    loadingPage = True
    With Me.subReports.Form
        .FilterOn = False
        .Filter = headerCriteria
        .OrderByOn = False
        .OrderBy = ""
        CurrentDb.QueryDefs("qryDailyReportPage").sql = sql
        .RecordSource = "qryDailyReportPage"
        .FilterOn = (Len(headerCriteria) > 0)
        Set records = .RecordsetClone
        If Not (records.BOF And records.EOF) Then
            records.MoveFirst
            pageFirstID = records!ReportID
            pageFirstValue = records.Fields(activeSort).value
            records.MoveLast
            pageLastID = records!ReportID
            pageLastValue = records.Fields(activeSort).value
        Else
            pageFirstID = 0
            pageLastID = 0
        End If
        records.Close
    End With
    Me.subReports.SetFocus
    UpdateCount
    loadingPage = False
    Exit Sub
Failed:
    loadingPage = False
    Err.Raise Err.Number, "LoadPage", Err.Description
End Sub

Public Sub FirstPage()
    currentPage = 1
    LoadPage "SELECT TOP " & rowsPerPage & " * FROM qryDailyReportGrid" & WhereClause() & " ORDER BY " & SortClause()
End Sub

Public Sub NextPage()
    If currentPage >= PageCount() Then Exit Sub
    Dim boundary As String
    boundary = BoundaryCriteria(True)
    currentPage = currentPage + 1
    LoadPage "SELECT TOP " & rowsPerPage & " * FROM qryDailyReportGrid" & WhereClause(boundary) & " ORDER BY " & SortClause()
End Sub

Public Sub PreviousPage()
    If currentPage <= 1 Then Exit Sub
    Dim boundary As String
    boundary = BoundaryCriteria(False)
    currentPage = currentPage - 1
    LoadPage "SELECT * FROM (SELECT TOP " & rowsPerPage & " * FROM qryDailyReportGrid" & WhereClause(boundary) & " ORDER BY " & SortClause(True) & ") AS PreviousRows ORDER BY " & SortClause()
End Sub

Public Sub LastPage()
    Dim lastPageSize As Long
    currentPage = PageCount()
    lastPageSize = matchingRows Mod rowsPerPage
    If lastPageSize = 0 Then lastPageSize = rowsPerPage
    LoadPage "SELECT * FROM (SELECT TOP " & lastPageSize & " * FROM qryDailyReportGrid" & WhereClause() & " ORDER BY " & SortClause(True) & ") AS LastRows ORDER BY " & SortClause()
End Sub

Public Function PageCount() As Long
    PageCount = (matchingRows + rowsPerPage - 1) \ rowsPerPage
    If PageCount < 1 Then PageCount = 1
End Function

Public Property Get TotalRows() As Long
    TotalRows = matchingRows
End Property

Public Property Get PageNumber() As Long
    PageNumber = currentPage
End Property

Public Sub SetPageSize(ByVal newSize As Long)
    If newSize <> 50 And newSize <> 100 And newSize <> 200 Then Exit Sub
    rowsPerPage = newSize
    Me.cboPageSize = newSize
    RefreshGrid
End Sub

Public Sub RefreshGrid(Optional ByVal savedID As Long = 0)
    Dim records As DAO.Recordset
    CountMatchingRows
    FirstPage
    Me.cboDepartment.Requery
    If savedID > 0 And matchingRows > 0 Then
        Set records = Me.subReports.Form.RecordsetClone
        records.FindFirst "[ReportID]=" & savedID
        If Not records.NoMatch Then Me.subReports.Form.Bookmark = records.Bookmark
        records.Close
    End If
End Sub

Public Sub UpdateCount()
    Dim firstRow As Long, lastRow As Long
    If matchingRows > 0 Then firstRow = (currentPage - 1) * rowsPerPage + 1
    lastRow = currentPage * rowsPerPage
    If lastRow > matchingRows Then lastRow = matchingRows
    Me.lblCount.Caption = firstRow & " - " & lastRow & " / " & matchingRows & " reports"
    Me.lblPage.Caption = "Page " & currentPage & " / " & PageCount()
    Me.cmdFirst.Enabled = currentPage > 1
    Me.cmdPrevious.Enabled = currentPage > 1
    Me.cmdNext.Enabled = currentPage < PageCount()
    Me.cmdLast.Enabled = currentPage < PageCount()
End Sub

Private Sub Form_Timer()
    SyncGridActions
End Sub

Public Sub SyncGridActions()
    On Error GoTo Finished
    Dim requestedOrder As String, fieldName As String, parts As Variant
    If loadingPage Or Len(activeSort) = 0 Then Exit Sub
    Dim requestedFilter As String
    If Me.subReports.Form.FilterOn Then requestedFilter = NormalizeHeaderFilter(Nz(Me.subReports.Form.Filter, ""))
    If requestedFilter <> headerCriteria Then
        headerCriteria = requestedFilter
        RefreshGrid
        Exit Sub
    End If
    If Not Me.subReports.Form.OrderByOn Then Exit Sub
    requestedOrder = Me.subReports.Form.OrderBy
    fieldName = Trim(Split(requestedOrder, ",")(0))
    fieldName = Replace(Replace(fieldName, "[", ""), "]", "")
    fieldName = Replace(Replace(fieldName, " DESC", "", , , vbTextCompare), " ASC", "", , , vbTextCompare)
    parts = Split(fieldName, ".")
    fieldName = parts(UBound(parts))
    If left(fieldName, 3) = "col" Then fieldName = Mid(fieldName, 4)
    If fieldName = "Description" Then fieldName = "DescriptionSort"
    If fieldName = "PriorityName" Then fieldName = "PriorityID"
    If fieldName = "JalaliDate" Then fieldName = "ReportDate"
    Select Case fieldName
        Case "ReportDate", "WorkOrderNumber", "PermitNumber", "LocationTag", "DepartmentName", "ProjectName", "ActualStart", "PriorityID", "Progress", "DescriptionSort", "ReportID"
            Me.cboSort = fieldName
            SortGrid (InStr(1, requestedOrder, "DESC", vbTextCompare) > 0)
        Case Else
            Me.subReports.Form.OrderByOn = False
    End Select
Finished:
End Sub

Private Sub cmdAdd_Click()
    DoCmd.OpenForm "Report Entry", , , , , acDialog, "NEW"
End Sub
Private Sub cmdFilter_Click()
    ApplyFilters
End Sub
Private Sub cmdClear_Click()
    ClearFilters
End Sub
Private Sub cmdToday_Click()
    RecentDays 1
End Sub
Private Sub cmdLastTwo_Click()
    RecentDays 2
End Sub
Private Sub cmdLastSeven_Click()
    RecentDays 7
End Sub
Private Sub cmdAscending_Click()
    SortGrid False
End Sub
Private Sub cmdDescending_Click()
    SortGrid True
End Sub
Private Sub cmdRefresh_Click()
    RefreshGrid
End Sub
Private Sub cmdFirst_Click()
    FirstPage
End Sub
Private Sub cmdPrevious_Click()
    PreviousPage
End Sub
Private Sub cmdNext_Click()
    NextPage
End Sub
Private Sub cmdLast_Click()
    LastPage
End Sub
Private Sub cboPageSize_AfterUpdate()
    SetPageSize CLng(Me.cboPageSize)
End Sub
Private Sub cmdDepartments_Click()
    DoCmd.OpenForm "Departments", , , , , acDialog
    RefreshGrid
End Sub
Private Sub cmdProjects_Click()
    DoCmd.OpenForm "Projects", , , , , acDialog
    RefreshGrid
End Sub
Private Sub cmdHelp_Click()
    MsgBox "ÈÑÇí ËÈÊ ÒÇÑÔ¡ Add new report ÑÇ ÈÒäíÏ. ÈÑÇí æíÑÇíÔ Ñæí ÑÏíÝ ÏæÈÇÑ ˜áí˜ ˜äíÏ." & vbCrLf & _
        "ÊÇÑíÎ æ ÌÓÊæÌæ ÑÇ æÇÑÏ ˜äíÏ æ Apply filters ÑÇ ÈÒäíÏ. Today ÝÞØ ÇãÑæÒ ÇÓÊº Last two days ÇãÑæÒ æ ÏíÑæÒ æ Last seven days ÇãÑæÒ æ ÔÔ ÑæÒ ÞÈá ÑÇ äÔÇä ãíÏåÏ." & vbCrLf & _
        "ÈÑÇí ãÑÊÈÓÇÒí åãå äÊÇíÌ¡ ÓÊæä ÑÇ ÏÑ Sort by ÇäÊÎÇÈ ˜äíÏ æ Ascending íÇ Descending ÑÇ ÈÒäíÏ." & vbCrLf & _
        "ÈÇ First¡ Previous¡ Next æ Last Èíä ÕÝÍååÇ ÈÑæíÏ. ÊÚÏÇÏ ÑÏíÝ åÑ ÕÝÍå ??¡ ??? íÇ ??? ÇÓÊ." & vbCrLf & _
        "Jalali Date ÈåÕæÑÊ ÎæÏ˜ÇÑ ÇÒ ÊÇÑíÎ ÒÇÑÔ ãÍÇÓÈå ãíÔæÏ." & vbCrLf & _
        "Save & close: ÐÎíÑå æ ÈÓÊä. Save & add another: ÐÎíÑå æ ÂãÇÏåÓÇÒí ÒÇÑÔ ÈÚÏí." & vbCrLf & _
        "Refresh ÊÛííÑÇÊ åã˜ÇÑÇä ÑÇ ãíÎæÇäÏ æ Èå ÕÝÍå Çæá ÈÇÒãíÑÏÏ. ÇØáÇÚÇÊ ËÈÊ˜ääÏå æ ÂÎÑíä æíÑÇíÔ ÏÑ ÇíÇå ÏÇÏå äåÏÇÑí ãíÔæÏ.", vbInformation, "ÑÇåäãÇí ÒÇÑÔ ÑæÒÇäå"
End Sub



Private Sub FitHeaderRTL()
    On Error GoTo Finished
    Dim control As control, item As Variant, availableWidth As Long
    Dim headerScale As Double, rightEdge As Long, newLeft As Long
    If resizingHeader Then Exit Sub
    If Me.InsideWidth = lastHeaderWidth And Me.InsideHeight = lastHeaderHeight Then Exit Sub
    resizingHeader = True
    If headerLayout Is Nothing Then
        Set headerLayout = New Collection
        For Each control In Me.Controls
            If control.Name <> "subReports" And control.Name <> "banner" Then
                headerLayout.Add Array(control.Name, CLng(control.left), CLng(control.Width))
                rightEdge = control.left + control.Width
                If rightEdge > headerDesignWidth Then headerDesignWidth = rightEdge
            End If
        Next control
    End If
    availableWidth = Me.InsideWidth - 480
    If availableWidth < 9000 Or headerDesignWidth <= 480 Then GoTo Finished
    lastHeaderWidth = Me.InsideWidth
    lastHeaderHeight = Me.InsideHeight
    headerScale = availableWidth / (headerDesignWidth - 480)
    If headerScale > 1 Then headerScale = 1
    For Each item In headerLayout
        Set control = Me.Controls(CStr(item(0)))
        newLeft = Me.InsideWidth - 240 - CLng((headerDesignWidth - CLng(item(1))) * headerScale)
        control.left = newLeft
        control.Width = CLng(CLng(item(2)) * headerScale)
    Next item
    Me.banner.left = 0
    Me.banner.Width = Me.InsideWidth
    Me.subReports.left = 240
    Me.subReports.Width = availableWidth
    If Me.InsideHeight > 5000 Then Me.subReports.Height = Me.InsideHeight - Me.subReports.top - 240
Finished:
    resizingHeader = False
End Sub

Public Function NormalizeHeaderFilter(ByVal expression As String) As String
    Dim position As Long, closing As Long, character As String
    Dim quotedBy As String, token As String, output As String
    position = 1
    Do While position <= Len(expression)
        character = Mid$(expression, position, 1)
        If Len(quotedBy) > 0 Then
            output = output & character
            If character = quotedBy Then
                If Mid$(expression, position + 1, 1) = quotedBy Then
                    position = position + 1
                    output = output & quotedBy
                Else
                    quotedBy = ""
                End If
            End If
        ElseIf character = "'" Or character = Chr$(34) Then
            quotedBy = character
            output = output & character
        ElseIf character = "[" Then
            closing = InStr(position + 1, expression, "]")
            If closing > 0 Then
                token = LCase$(Mid$(expression, position + 1, closing - position - 1))
                If (token = "qrydailyreportgrid" Or token = "qrydailyreportpage" Or token = "lastrows" Or token = "previousrows") And Mid$(expression, closing + 1, 1) = "." Then
                    position = closing + 1
                Else
                    output = output & character
                End If
            Else
                output = output & character
            End If
        Else
            output = output & character
        End If
        position = position + 1
    Loop
    NormalizeHeaderFilter = output
End Function

Private Sub cmdPrintReports_Click()
    OpenDailyPrint
End Sub

Public Function OpenDailyPrint() As Boolean
    On Error GoTo Failed
    SyncGridActions
    CountMatchingRows
    If matchingRows = 0 Then
        MsgBox "There are no reports to print for the active filters.", vbInformation, "Print reports"
        Exit Function
    End If
    DoCmd.OpenReport "Daily Reports Print", acViewReport
    OpenDailyPrint = True
    Exit Function
Failed:
    MsgBox Err.Description, vbExclamation, "Print reports"
End Function

Public Function PrintReportSql(Optional ByVal columns As String = "*") As String
    PrintReportSql = "SELECT " & columns & " FROM qryDailyReportGrid" & WhereClause() & " ORDER BY " & SortClause()
End Function

Private Sub cmdExportExcel_Click()
    On Error GoTo Failed
    Dim picker As Object, filePath As String, folder As String, stamp As String, suffix As Long
    SyncGridActions
    CountMatchingRows
    If matchingRows = 0 Then
        MsgBox "There are no reports to export for the active filters.", vbInformation, "Export Excel"
        Exit Sub
    End If
    Set picker = Application.FileDialog(4)
    picker.title = "Choose a folder for the Excel export"
    If picker.Show <> -1 Then Exit Sub
    folder = picker.SelectedItems(1)
    If right$(folder, 1) <> "\" Then folder = folder & "\"
    stamp = folder & "Maintenance Daily Reports - " & Format$(Now(), "yyyymmdd-hhnnss")
    filePath = stamp & ".xlsx"
    Do While Len(Dir$(filePath, vbNormal Or vbReadOnly Or vbHidden Or vbSystem)) > 0
        suffix = suffix + 1
        filePath = stamp & "-" & suffix & ".xlsx"
    Loop
    ExportFilteredExcel filePath
    MsgBox CStr(matchingRows) & " reports exported to:" & vbCrLf & filePath, vbInformation, "Export Excel"
    Exit Sub
Failed:
    MsgBox "Could not export the reports: " & Err.Description, vbExclamation, "Export Excel"
End Sub

Public Sub ExportFilteredExcel(ByVal filePath As String)
    On Error GoTo Failed
    Dim database As DAO.database, exportQuery As DAO.QueryDef
    Dim queryName As String, columns As String, suffix As Long, failure As String, failureNumber As Long
    If Len(Dir$(filePath, vbNormal Or vbReadOnly Or vbHidden Or vbSystem)) > 0 Then Err.Raise 58
    columns = "ReportID AS [ID], ReportDate AS [Report Date], JalaliDate AS [Jalali Date], " & _
        "LocationTag AS [Location], DepartmentName AS [Department], [Description], ProjectName AS [Project], " & _
        "ActualStart AS [Actual Start], PriorityName AS [Priority], [Progress], ActionList AS [Action List], " & _
        "WorkOrderNumber AS [Work Order], PermitNumber AS [Permit]"
    Set database = CurrentDb
    Do
        suffix = suffix + 1
        Err.Clear
        On Error Resume Next
        Set exportQuery = database.CreateQueryDef("Filtered Reports " & suffix, PrintReportSql(columns))
        failureNumber = Err.Number
        failure = Err.Description
        On Error GoTo Failed
        If failureNumber <> 3012 Then Exit Do
    Loop
    If failureNumber <> 0 Then Err.Raise failureNumber, , failure
    queryName = exportQuery.Name
    exportQuery.Close
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel12Xml, queryName, filePath, True
    database.QueryDefs.Delete queryName
    Exit Sub
Failed:
    failureNumber = Err.Number
    failure = Err.Description
    On Error Resume Next
    If Len(queryName) <> 0 Then database.QueryDefs.Delete queryName
    On Error GoTo 0
    Err.Raise failureNumber, , failure
End Sub

Public Sub cmdGridView_Click()
    SyncGridActions
    With Me.subReports
        If .Form.Name = "Report Grid Centered" Then
            .SourceObject = "Form.Report Grid"
            .Form.rowHeight = 660
            Me.cmdGridView.Caption = "Centered rows"
        Else
            .SourceObject = "Form.Report Grid Centered"
            Me.cmdGridView.Caption = "Column menus"
        End If
        .Form.Filter = headerCriteria
        .Form.FilterOn = (Len(headerCriteria) > 0)
    End With
    PositionGridAtRight
End Sub

Private Sub PositionGridAtRight()
    Dim formWindow As LongPtr, child As LongPtr
    Dim className As String, area As GridWindowRect, info As GridScrollInfo
    Dim endpoint As Long
    formWindow = Me.subReports.Form.Hwnd
    child = GetWindow(formWindow, FirstChild)
    Do While child <> 0
        className = String$(40, vbNullChar)
        If left$(className, GetClassName(child, StrPtr(className), Len(className))) = "NUIScrollbar" Then
            If GetClientRect(child, area) <> 0 And area.right > area.bottom Then
                info.cbSize = LenB(info)
                info.mask = ScrollRangePagePosition
                If GetScrollInfo(child, ScrollBarControl, info) <> 0 And info.page > 0 Then
                    endpoint = info.maximum - info.page
                    If Me.subReports.Form.CurrentView = 2 Then endpoint = endpoint + 1
                    If endpoint > info.minimum And endpoint <> info.position Then
                        SendMessage formWindow, HorizontalScroll, CLngPtr(endpoint) * 65536 + ThumbPosition, child
                    End If
                End If
                Exit Sub
            End If
        End If
        child = GetWindow(child, NextSibling)
    Loop
End Sub
