Attribute VB_Name = "TimelinePDFCommand"
Option Explicit

Private Const PDFTitle As String = "Export timeline PDF"
Private mExporting As Boolean
#If Mac Then
Private Const Sep As String = "/"
#Else
Private Const Sep As String = "\"
Private Declare PtrSafe Function MoveFileExW Lib "kernel32" (ByVal oldPath As LongPtr, ByVal newPath As LongPtr, ByVal flags As Long) As Long
#End If

Public Sub SFTExportPDF(ByVal control As IRibbonControl)
#If Mac Then
    On Error GoTo Failed
    Dim source As Presentation
    Set source = ActivePresentation
    source.FollowHyperlink "pptimeline://export-pdf?document=" & PDFDocumentQuery(source.FullName)
    Exit Sub
Failed:
    MsgBox "Open PPTimeline.app with a presentation open, then choose Export timeline PDF again.", vbInformation, PDFTitle
#Else
    ExportPDFWindows
#End If
End Sub

#If Mac Then
Private Function PDFDocumentQuery(ByVal value As String) As String
    Dim bytes() As Byte, n As Long, i As Long, b As Long, encoded As String
    TLUTF8Buffer value, bytes, n
    For i = 0 To n - 1
        b = bytes(i)
        Select Case b
        Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126
            encoded = encoded & Chr$(b)
        Case Else
            encoded = encoded & "%" & Right$("0" & Hex$(b), 2)
        End Select
    Next i
    PDFDocumentQuery = encoded
End Function

Public Function TLExportPDFForMac(ByVal folder As String, ByVal expectedDoc As String) As Long
    Dim session As String, tmp As String, leaf As String, detail As String, reply As String, fields() As String
    Dim source As Presentation, ownsExport As Boolean
    On Error GoTo Failed
    session = SlideFlowTimelineBridge.SessionPath(folder)
    If mExporting Then Err.Raise 5, , "Another timeline PDF export is in progress."
    mExporting = True
    ownsExport = True
    If Presentations.Count = 0 Or Len(expectedDoc) = 0 Then Err.Raise 5, , "Open the presentation you want to export."
    Set source = ActivePresentation
    If StrComp(source.FullName, expectedDoc, vbBinaryCompare) <> 0 Then Err.Raise 5, , "The active presentation changed. Choose Export timeline PDF in the presentation you want."
    TLPrepareStatePDF source
    tmp = MakePDFDirectory(session)
    reply = TLBuildStatePDF(source, tmp, tmp & "states.pdf")
    fields = Split(reply, vbTab, 3)
    If UBound(fields) < 2 Or fields(0) <> "OK" Then
        detail = "PowerPoint could not build the PDF."
        If UBound(fields) >= 1 Then detail = fields(1)
        Err.Raise 5, , detail
    End If
    If CLng(fields(1)) < 1 Then Err.Raise 5, , "PowerPoint returned an empty timeline."
    leaf = Mid$(tmp, Len(session) + 1, Len(tmp) - Len(session) - 1)
    TLPublishPDFResult session, "OK" & vbTab & leaf & vbTab & fields(1) & vbTab & fields(2)
    TLExportPDFForMac = 1
    mExporting = False
    Exit Function
Failed:
    detail = Replace(Replace(Replace(Err.Description, vbCr, " "), vbLf, " "), vbTab, " ")
    On Error Resume Next
    If Len(tmp) > 0 Then
        Kill tmp & "states.pdf"
        RmDir Left$(tmp, Len(tmp) - 1)
    End If
    If Len(session) > 0 Then TLPublishPDFResult session, "ERROR" & vbTab & detail
    If ownsExport Then mExporting = False
End Function

#Else
Private Sub ExportPDFWindows()
    Dim source As Presentation, dest As String, tmp As String, pdf As String, existed As Boolean
    Dim reply() As String, why As String, pageCount As Long
    If mExporting Then Exit Sub
    mExporting = True
    On Error GoTo Failed
    If Presentations.Count = 0 Then Err.Raise 5, , "Open the presentation you want to export."
    Set source = ActivePresentation
    dest = PickPDFName(source)
    If Len(dest) = 0 Then GoTo Cleanup
    existed = PathExists(dest)
    If LCase$(Right$(dest, 4)) <> ".pdf" Then
        dest = dest & ".pdf"
        existed = PathExists(dest)
        ' The Save dialog only authorizes replacing the exact name selected.
        If existed Then
            If MsgBox("Replace the existing PDF?" & vbCrLf & dest, vbYesNo Or vbDefaultButton2 Or vbQuestion, PDFTitle) <> vbYes Then GoTo Cleanup
        End If
    End If
    If existed Then
        If (GetAttr(dest) And vbDirectory) <> 0 Then Err.Raise 5, , "Choose a PDF filename."
    End If
    TLPrepareStatePDF source
    tmp = MakePDFDirectory(OfficeTempFolder())
    pdf = tmp & "states.pdf"
    reply = Split(TLBuildStatePDF(source, tmp, pdf), vbTab, 3)
    If UBound(reply) < 2 Or reply(0) <> "OK" Then
        why = "PowerPoint could not build the PDF."
        If UBound(reply) >= 1 Then why = reply(1)
        GoTo Cleanup
    End If
    pageCount = CLng(reply(1))
    If pageCount < 1 Then Err.Raise 5, , "PowerPoint returned an empty timeline."
    If Len(reply(2)) > 0 Then
        If Not AcceptApproximation(reply(2)) Then GoTo Cleanup
    End If
    PublishPDF pdf, dest, existed
    MsgBox "Exported " & CStr(pageCount) & IIf(pageCount = 1, " page", " pages") & " to" & vbCrLf & dest, vbInformation, PDFTitle
Cleanup:
    If Len(tmp) > 0 Then
        On Error Resume Next
        Kill tmp & "states.pdf"
        RmDir Left$(tmp, Len(tmp) - 1)
        On Error GoTo 0
    End If
    mExporting = False
    If Len(why) > 0 Then MsgBox why, vbExclamation, PDFTitle
    Exit Sub
Failed:
    why = Err.Description
    Resume Cleanup
End Sub

Private Function PickPDFName(ByVal source As Presentation) As String
    Dim title As String, folder As String, dot As Long
    folder = source.Path
    title = source.Name
    dot = InStrRev(title, ".")
    If dot > 1 Then title = Left$(title, dot - 1)
    title = title & " - Timeline.pdf"
    Dim picker As Office.FileDialog, i As Long
    Set picker = Application.FileDialog(msoFileDialogSaveAs)
    With picker
        .Title = PDFTitle
        For i = 1 To .Filters.Count
            If InStr(1, .Filters(i).Extensions, "*.pdf", vbTextCompare) > 0 Then
                .FilterIndex = i
                Exit For
            End If
        Next i
        If Mid$(folder, 2, 2) = ":\" Or Left$(folder, 2) = "\\" Then
            If Right$(folder, 1) <> Sep Then folder = folder & Sep
            If Len(folder & title) <= 256 Then title = folder & title
        End If
        .InitialFileName = title
        If .Show = -1 Then PickPDFName = .SelectedItems(1)
    End With
End Function

Private Function AcceptApproximation(ByVal warnings As String) As Boolean
    ' MsgBox truncates long prompts. Give each affected slide its full text,
    ' including for a presentation whose warning list needs several pages.
    Dim detail As String, remaining As String, splitAt As Long
    remaining = Replace(warnings, vbCrLf, vbLf)
    Do While Len(remaining) > 800
        splitAt = InStrRev(Left$(remaining, 800), vbLf)
        If splitAt = 0 Then splitAt = 800
        detail = Left$(remaining, splitAt)
        If MsgBox("Review these timeline pages before saving." & vbCrLf & Replace(detail, vbLf, vbCrLf) & vbCrLf & _
                  "Continue to the remaining warnings?", vbOKCancel Or vbExclamation, PDFTitle) <> vbOK Then Exit Function
        remaining = Mid$(remaining, splitAt + 1)
    Loop
    AcceptApproximation = MsgBox("Review these timeline pages before saving." & vbCrLf & Replace(remaining, vbLf, vbCrLf) & vbCrLf & vbCrLf & _
                         "Save these pages to the PDF?", vbYesNo Or vbDefaultButton2 Or vbExclamation, PDFTitle) = vbYes
End Function

Private Function OfficeTempFolder() As String
    OfficeTempFolder = Environ$("TEMP")
    If Len(OfficeTempFolder) = 0 Then Err.Raise 76, , "PowerPoint's temporary folder is unavailable."
End Function

Private Function CommitPDF(ByVal pdf As String, ByVal dest As String, ByVal replaceExisting As Boolean) As Boolean
    Const MoveWriteThrough As Long = 8
    Const MoveReplaceExisting As Long = 1
    Dim flags As Long
    flags = MoveWriteThrough
    If replaceExisting Then flags = flags Or MoveReplaceExisting
    CommitPDF = MoveFileExW(StrPtr(pdf), StrPtr(dest), flags) <> 0
End Function

Private Sub PublishPDF(ByVal pdf As String, ByVal dest As String, ByVal replaceExisting As Boolean)
    Dim stage As String, stagedFile As String, code As Long, detail As String
    On Error GoTo Failed
    ' The normal case only needs one rename. Files on other volumes must
    ' first be staged on the destination volume for the same atomic commit.
    If CommitPDF(pdf, dest, replaceExisting) Then Exit Sub
    stage = MakePDFDirectory(Left$(dest, InStrRev(dest, Sep)))
    stagedFile = stage & "states.pdf"
    FileCopy pdf, stagedFile
    If Not CommitPDF(stagedFile, dest, replaceExisting) Then
        Err.Raise 75, , "Could not save the PDF to " & dest & ". Check that the file is writable and try again."
    End If
Cleanup:
    On Error Resume Next
    If Len(stagedFile) > 0 Then Kill stagedFile
    If Len(stage) > 0 Then RmDir Left$(stage, Len(stage) - 1)
    On Error GoTo 0
    If code <> 0 Then Err.Raise code, , detail
    Exit Sub
Failed:
    code = Err.Number: detail = Err.Description
    Resume Cleanup
End Sub
#End If

Private Function MakePDFDirectory(ByVal parent As String) As String
    Dim prefix As String, folder As String, n As Long, code As Long, detail As String
    If Right$(parent, 1) <> Sep Then parent = parent & Sep
    prefix = parent & "PPTimeline-PDF-" & Format$(Now, "yyyymmdd-hhnnss") & "-"
    For n = 1 To 1000
        folder = prefix & CStr(n)
        On Error Resume Next
        Err.Clear
        MkDir folder
        code = Err.Number: detail = Err.Description
        On Error GoTo 0
        If code = 0 Then
            MakePDFDirectory = folder & Sep
            Exit Function
        End If
        If Not PathExists(folder) Then Err.Raise code, , detail
    Next n
    Err.Raise 75, , "Could not reserve a new temporary folder for the PDF."
End Function

Private Function PathExists(ByVal path As String) As Boolean
    Dim attributes As Long, code As Long, detail As String
    On Error Resume Next
    attributes = GetAttr(path)
    code = Err.Number: detail = Err.Description
    On Error GoTo 0
    Select Case code
        Case 0: PathExists = True
        Case 53, 76: PathExists = False
        Case Else: Err.Raise code, , detail
    End Select
End Function
