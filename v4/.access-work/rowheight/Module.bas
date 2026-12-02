Option Compare Database
Option Explicit

Private Type NativeSystemTime
    Year As Integer
    Month As Integer
    DayOfWeek As Integer
    Day As Integer
    Hour As Integer
    Minute As Integer
    Second As Integer
    Milliseconds As Integer
End Type

Private Declare PtrSafe Function GetUserNameExW Lib "secur32.dll" (ByVal nameFormat As Long, ByVal nameBuffer As LongPtr, ByRef bufferSize As Long) As Long
Private Declare PtrSafe Function GetDateFormatEx Lib "kernel32.dll" (ByVal localeName As LongPtr, ByVal flags As Long, ByRef inputDate As NativeSystemTime, ByVal dateFormat As LongPtr, ByVal outputBuffer As LongPtr, ByVal outputLength As Long, ByVal reserved As LongPtr) As Long

Public Function WindowsAccount() As String
    Dim buffer As String, capacity As Long, result As Long
    capacity = 1024
    buffer = String$(capacity, vbNullChar)
    result = GetUserNameExW(2, StrPtr(buffer), capacity)
    If result = 0 Then Err.Raise vbObjectError + 710, "WindowsAccount", "Windows could not identify the signed-in account."
    WindowsAccount = left$(buffer, InStr(buffer, vbNullChar) - 1)
End Function

Public Function JalaliDate(ByVal dateValue As Variant) As Variant
    Dim nativeDate As NativeSystemTime, buffer As String, result As Long
    Dim localeName As String, dateFormat As String
    If IsNull(dateValue) Or IsEmpty(dateValue) Then
        JalaliDate = Null
        Exit Function
    End If
    If Not IsDate(dateValue) Then
        JalaliDate = Null
        Exit Function
    End If
    nativeDate.Year = Year(CDate(dateValue))
    nativeDate.Month = Month(CDate(dateValue))
    nativeDate.Day = Day(CDate(dateValue))
    localeName = "fa-IR"
    dateFormat = "yyyy/MM/dd"
    buffer = String$(64, vbNullChar)
    result = GetDateFormatEx(StrPtr(localeName), 0, nativeDate, StrPtr(dateFormat), StrPtr(buffer), Len(buffer), 0)
    If result = 0 Then Err.Raise vbObjectError + 711, "JalaliDate", "Windows could not convert this date to the Persian calendar: " & Err.LastDllError
    JalaliDate = left$(buffer, result - 1)
End Function

Public Sub StampAudit(ByVal records As DAO.Recordset, ByVal newRecord As Boolean)
    If newRecord Then
        records.Fields("CreatedBy").value = WindowsAccount()
        records.Fields("ModifiedBy").value = Null
    Else
        records.Fields("ModifiedBy").value = WindowsAccount()
    End If
    records.Fields("ModifiedAt").value = Now()
End Sub

Public Sub StampFormAudit(ByVal targetForm As Object)
    If targetForm.newRecord Then
        targetForm!CreatedBy = WindowsAccount()
        targetForm!ModifiedBy = Null
    Else
        targetForm!ModifiedBy = WindowsAccount()
    End If
    targetForm!ModifiedAt = Now()
End Sub

Public Function TryProgressPercent(ByVal inputValue As Variant, ByRef parsed As Variant) As Boolean
    Dim text As String, i As Long, value As Long
    parsed = Null
    text = Trim$(Nz(inputValue, ""))
    If Len(text) = 0 Then
        TryProgressPercent = True
        Exit Function
    End If
    If right$(text, 1) = "%" Or right$(text, 1) = ChrW(&H66A) Then text = Trim$(left$(text, Len(text) - 1))
    If Len(text) = 0 Then Exit Function
    For i = 0 To 9
        text = Replace(text, ChrW(&H6F0 + i), CStr(i))
        text = Replace(text, ChrW(&H660 + i), CStr(i))
    Next i
    If Len(text) > 3 Or text Like "*[!0-9]*" Then Exit Function
    value = CLng(text)
    If value > 100 Then Exit Function
    parsed = CInt(value)
    TryProgressPercent = True
End Function