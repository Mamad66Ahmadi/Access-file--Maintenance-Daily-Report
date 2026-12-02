Attribute VB_Name = "GridPreview"
Option Compare Database
Option Explicit

' ---------------------------------------------------------------------------
' Two line description preview for the centred report grid.
'
' A continuous form repeats one Detail section for every row, so a row cannot
' grow with its text.  The grid therefore shows a fixed two line preview that
' is laid out here with real font metrics, cut on a word boundary and closed
' with an ellipsis when more text exists.  The grid publishes the usable
' description width in pixels in GridDescriptionPixels whenever the column is
' resized.
' ---------------------------------------------------------------------------

Public GridDescriptionPixels As Long

Private Type GridTextSize
    cx As Long
    cy As Long
End Type

Private Declare PtrSafe Function GetDC Lib "user32" (ByVal windowHandle As LongPtr) As LongPtr
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal device As LongPtr, ByVal capIndex As Long) As Long
Private Declare PtrSafe Function CreateFontW Lib "gdi32" (ByVal fontHeight As Long, ByVal fontWidth As Long, ByVal escapement As Long, ByVal orientation As Long, ByVal fontWeight As Long, ByVal isItalic As Long, ByVal isUnderline As Long, ByVal isStrike As Long, ByVal charSet As Long, ByVal outputPrecision As Long, ByVal clipPrecision As Long, ByVal quality As Long, ByVal pitchAndFamily As Long, ByVal faceName As LongPtr) As LongPtr
Private Declare PtrSafe Function SelectObject Lib "gdi32" (ByVal device As LongPtr, ByVal fontHandle As LongPtr) As LongPtr
Private Declare PtrSafe Function GetTextExtentPoint32W Lib "gdi32" (ByVal device As LongPtr, ByVal textPointer As LongPtr, ByVal length As Long, ByRef extent As GridTextSize) As Long

Private previewDevice As LongPtr
Private previewFont As LongPtr
Private previewFace As String
Private previewSize As Long
Private previewDpi As Long

Public Function DescriptionPreview(ByVal sourceText As Variant) As String
    Dim text As String
    Dim words() As String
    Dim breaksBefore() As Boolean
    Dim wordCount As Long
    Dim maxWidth As Long
    Dim lines() As String
    Dim lineCount As Long

    On Error GoTo Failed
    text = Nz(sourceText, "")
    If Len(text) = 0 Then Exit Function
    TokenizePreview text, words, breaksBefore, wordCount
    If wordCount = 0 Then Exit Function
    maxWidth = PreviewWidthPixels()
    WrapPreview words, breaksBefore, wordCount, maxWidth, lines, lineCount

    Select Case lineCount
        Case 0
            DescriptionPreview = ""
        Case 1
            DescriptionPreview = lines(0)
        Case 2
            DescriptionPreview = lines(0) & vbCrLf & lines(1)
        Case Else
            DescriptionPreview = lines(0) & vbCrLf & TrimPreviewLine(lines(1), maxWidth) & ChrW(&H2026)
    End Select
    Exit Function
Failed:
    DescriptionPreview = PlainPreview(Nz(sourceText, ""))
End Function

Private Sub TokenizePreview(ByVal text As String, ByRef words() As String, ByRef breaksBefore() As Boolean, ByRef wordCount As Long)
    Dim paragraphs() As String
    Dim tokens() As String
    Dim normalized As String
    Dim paragraph As Long, token As Long
    Dim firstInParagraph As Boolean

    normalized = Replace(text, vbCrLf, vbCr)
    normalized = Replace(normalized, vbLf, vbCr)
    normalized = Replace(normalized, vbTab, " ")
    normalized = Replace(normalized, ChrW(&HA0), " ")
    ReDim words(0 To Len(normalized))
    ReDim breaksBefore(0 To Len(normalized))
    wordCount = 0
    paragraphs = Split(normalized, vbCr)
    If UBound(paragraphs) < LBound(paragraphs) Then Exit Sub

    For paragraph = LBound(paragraphs) To UBound(paragraphs)
        tokens = Split(paragraphs(paragraph), " ")
        firstInParagraph = True
        If UBound(tokens) >= LBound(tokens) Then
            For token = LBound(tokens) To UBound(tokens)
                If Len(tokens(token)) > 0 Then
                    words(wordCount) = tokens(token)
                    breaksBefore(wordCount) = firstInParagraph And (wordCount > 0)
                    firstInParagraph = False
                    wordCount = wordCount + 1
                End If
            Next token
        End If
    Next paragraph
End Sub

Private Sub WrapPreview(ByRef words() As String, ByRef breaksBefore() As Boolean, ByVal wordCount As Long, ByVal maxWidth As Long, ByRef lines() As String, ByRef lineCount As Long)
    Dim current As String
    Dim candidate As String
    Dim word As String
    Dim index As Long, splitAt As Long

    ' three lines are enough to know that the preview is incomplete
    ReDim lines(0 To wordCount * 2 + 8)
    lineCount = 0
    current = ""
    index = 0
    Do While index < wordCount
        If lineCount >= 3 Then Exit Do
        If breaksBefore(index) And Len(current) > 0 Then
            lines(lineCount) = current
            lineCount = lineCount + 1
            current = ""
        End If
        word = words(index)
        If Len(current) = 0 Then
            candidate = word
        Else
            candidate = current & " " & word
        End If

        If PreviewMeasure(candidate) <= maxWidth Then
            current = candidate
            index = index + 1
        ElseIf Len(current) > 0 Then
            lines(lineCount) = current
            lineCount = lineCount + 1
            current = ""
        Else
            splitAt = PreviewPrefixLength(word, maxWidth)
            If splitAt < 1 Then splitAt = 1
            If splitAt > Len(word) Then splitAt = Len(word)
            lines(lineCount) = left$(word, splitAt)
            lineCount = lineCount + 1
            words(index) = Mid$(word, splitAt + 1)
            If Len(words(index)) = 0 Then index = index + 1
        End If
    Loop

    If Len(current) > 0 And lineCount < 3 Then
        lines(lineCount) = current
        lineCount = lineCount + 1
    End If
End Sub

Private Function TrimPreviewLine(ByVal textLine As String, ByVal maxWidth As Long) As String
    Dim cut As Long

    textLine = Trim$(textLine)
    Do While Len(textLine) > 0
        If PreviewMeasure(textLine & ChrW(&H2026)) <= maxWidth Then Exit Do
        cut = InStrRev(textLine, " ")
        If cut > 1 Then
            textLine = Trim$(left$(textLine, cut - 1))
        Else
            textLine = left$(textLine, Len(textLine) - 1)
        End If
    Loop
    TrimPreviewLine = textLine
End Function

Private Function PreviewPrefixLength(ByVal word As String, ByVal maxWidth As Long) As Long
    Dim low As Long, high As Long, middle As Long

    low = 1
    high = Len(word)
    If high < 1 Then Exit Function
    If PreviewMeasure(word) <= maxWidth Then
        PreviewPrefixLength = high
        Exit Function
    End If
    Do While low < high
        middle = (low + high + 1) \ 2
        If PreviewMeasure(left$(word, middle)) <= maxWidth Then
            low = middle
        Else
            high = middle - 1
        End If
    Loop
    PreviewPrefixLength = low
End Function

Private Function PreviewMeasure(ByVal text As String) As Long
    Dim extent As GridTextSize

    If Len(text) = 0 Then Exit Function
    If Not PreviewReady() Then
        PreviewMeasure = Len(text) * 7
        Exit Function
    End If
    If GetTextExtentPoint32W(previewDevice, StrPtr(text), Len(text), extent) = 0 Then
        PreviewMeasure = Len(text) * 7
    Else
        PreviewMeasure = extent.cx
    End If
End Function

Private Function PreviewReady() As Boolean
    Dim face As String
    Dim height As Long

    On Error GoTo Failed
    face = "Tahoma"
    If previewDevice = 0 Then
        previewDevice = GetDC(0)
        If previewDevice = 0 Then Exit Function
        previewDpi = GetDeviceCaps(previewDevice, 90)
        If previewDpi < 72 Then previewDpi = 96
    End If
    If previewFont = 0 Or previewFace <> face Or previewSize <> 9 Then
        height = -CLng(9 * previewDpi / 72)
        previewFont = CreateFontW(height, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 5, 0, StrPtr(face))
        If previewFont = 0 Then Exit Function
        If SelectObject(previewDevice, previewFont) = 0 Then Exit Function
        previewFace = face
        previewSize = 9
    End If
    PreviewReady = True
    Exit Function
Failed:
    PreviewReady = False
End Function

Private Function PreviewWidthPixels() As Long
    Dim width As Long

    width = GridDescriptionPixels
    If width = 0 Then width = 300
    If width < 80 Then width = 80
    If width > 4000 Then width = 4000
    ' Access breaks a line a pixel or two earlier than the raw metric suggests,
    ' so keep a little slack and it will never have to wrap our lines again.
    PreviewWidthPixels = CLng(width * 0.96)
    If PreviewWidthPixels < 60 Then PreviewWidthPixels = 60
End Function

Private Function PlainPreview(ByVal text As String) As String
    Dim flat As String

    If Len(text) = 0 Then Exit Function
    flat = Replace(Replace(Replace(text, vbCrLf, " "), vbCr, " "), vbLf, " ")
    flat = Trim$(flat)
    If Len(flat) > 140 Then flat = left$(flat, 137) & ChrW(&H2026)
    PlainPreview = flat
End Function

