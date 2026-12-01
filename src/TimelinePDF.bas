Attribute VB_Name = "TimelinePDF"
Option Explicit

Private Sub AddPDFWarning(ByRef warnings As String, ByVal note As String)
    If Len(note) = 0 Then Exit Sub
    If Len(warnings) > 0 Then warnings = warnings & vbLf
    warnings = warnings & Replace(Replace(note, vbTab, " "), vbCr, " ")
End Sub

Private Sub StripAnimations(ByVal page As Slide)
    Dim i As Long, j As Long, seq As Sequence
    Set seq = page.TimeLine.MainSequence
    For j = seq.Count To 1 Step -1
        seq(j).Delete
    Next j
    For i = page.TimeLine.InteractiveSequences.Count To 1 Step -1
        Set seq = page.TimeLine.InteractiveSequences(i)
        For j = seq.Count To 1 Step -1
            seq(j).Delete
        Next j
    Next i
End Sub

Public Function TLPosePDFShape(ByVal page As Slide, ByVal item As Shape, ByVal x As Single, ByVal y As Single, _
                               ByVal w As Single, ByVal h As Single, ByVal folder As String, ByRef simplified As Boolean) As Shape
    Dim widthPixels As Long, heightPixels As Long, fallback As Boolean, copy As Shape
    If item.Visible <> msoTrue Then item.Visible = msoTrue
    If Abs(item.Width - w) > 0.01 Or Abs(item.Height - h) > 0.01 Then
        ' Native pictures can be scaled directly. For other artwork,
        ' PowerPoint exports a vector when available so type and strokes
        ' scale together, just as they do in the slide show.
        If item.Type <> msoPicture And item.Type <> msoLinkedPicture Then
            widthPixels = 2560
            heightPixels = CLng(widthPixels * page.Parent.PageSetup.SlideHeight / page.Parent.PageSetup.SlideWidth)
            If heightPixels > 3000 Then
                heightPixels = 3000
                widthPixels = CLng(heightPixels * page.Parent.PageSetup.SlideWidth / page.Parent.PageSetup.SlideHeight)
            End If
            Set copy = TLScaleArtwork(page, item, folder & "scaled.png", widthPixels, heightPixels, fallback, folder & "scaled.svg")
            Set item = copy
            If fallback Then simplified = True
        End If
        item.LockAspectRatio = msoFalse
        item.Width = w
        item.Height = h
    End If
    If Abs(item.Left - x) > 0.01 Then item.Left = x
    If Abs(item.Top - y) > 0.01 Then item.Top = y
    Set TLPosePDFShape = item
End Function

Private Sub SetPDFFrame(ByVal page As Slide, ByRef rows() As String, ByVal first As Long, ByVal after As Long, _
                        ByVal folder As String, ByRef simplified As Boolean)
    Dim originals() As Shape, shown() As Boolean, fields() As String, item As Shape
    Dim i As Long, z As Long, x As Single, y As Single, w As Single, h As Single
    StripAnimations page
    ReDim originals(0 To page.Shapes.Count)
    ReDim shown(0 To page.Shapes.Count)
    For i = 1 To page.Shapes.Count
        Set originals(i) = page.Shapes(i)
    Next i
    For i = first To after - 1
        fields = Split(rows(i), vbTab)
        z = CLng(Val(fields(7)))
        Set item = originals(z)
        x = CSng(Val(fields(3)))
        y = CSng(Val(fields(4)))
        w = CSng(Val(fields(5)))
        h = CSng(Val(fields(6)))
        shown(z) = True
        Set item = TLPosePDFShape(page, item, x, y, w, h, folder, simplified)
    Next i
    For z = 1 To UBound(originals)
        If Not shown(z) Then
            If originals(z).Visible <> msoFalse Then originals(z).Visible = msoFalse
        End If
    Next z
End Sub

Private Function ExpandPDFSlide(ByVal scratch As Presentation, ByVal page As Slide, ByVal sourceIndex As Long, _
                                ByVal folder As String, ByRef warnings As String) As Long
    Dim rows() As String, header() As String, starts() As Long, state As Long, lastState As Long, i As Long
    Dim copy As Slide, note As String, simplified As Boolean, scene As String
    If page.TimeLine.InteractiveSequences.Count > 0 Then
        AddPDFWarning warnings, "Slide " & sourceIndex & ": object-triggered animations are outside the presenter-click sequence."
    End If
    If page.TimeLine.MainSequence.Count = 0 Then
        ExpandPDFSlide = 1
        Exit Function
    End If
    scene = TLSceneForPDF(scratch, page)
    rows = Split(scene, vbLf)
    header = Split(rows(0), vbTab)
    lastState = CLng(Val(header(4)))
    TLFrameOffsets rows, lastState, starts
    For i = starts(lastState + 1) To UBound(rows)
        If Left$(rows(i), 7) = "NOTICE" & vbTab Then
            header = Split(rows(i), vbTab)
            note = "Slide " & sourceIndex & ": approximate artwork from state " & header(1) & ". " & header(2)
            AddPDFWarning warnings, note
            Exit For
        End If
    Next i
    Dim keep() As Boolean, firstKept As Long, count As Long, analysisNotice As String
    ReDim keep(0 To lastState)
    keep(lastState) = True
    If lastState > 0 Then
        analysisNotice = TLSelectPDFPages(page, rows, starts, keep, folder)
        If Len(analysisNotice) > 0 Then
            For state = 0 To lastState
                keep(state) = True
            Next state
            AddPDFWarning warnings, "Slide " & sourceIndex & ": kept every state because visibility analysis was unavailable. " & analysisNotice
        End If
    End If
    For firstKept = 0 To lastState
        If keep(firstKept) Then Exit For
    Next firstKept
    count = 1
    For state = lastState To firstKept + 1 Step -1
        If keep(state) Then
            Set copy = page.Duplicate.Item(1)
            If copy.Shapes.Count <> page.Shapes.Count Then Err.Raise 5, , "PowerPoint changed the slide's objects while duplicating a state."
            SetPDFFrame copy, rows, starts(state), starts(state + 1), folder, simplified
            count = count + 1
        End If
    Next state
    SetPDFFrame page, rows, starts(firstKept), starts(firstKept + 1), folder, simplified
    If simplified Then AddPDFWarning warnings, "Slide " & sourceIndex & ": PowerPoint simplified the appearance of scaled artwork."
    ExpandPDFSlide = count
End Function

#If Mac Then
' PowerPoint for Mac supports creating windowless presentations, but cannot
' open an existing file in that mode. Import slides against native clones of
' their masters and layouts so the user's document window never changes.
Private Sub ImportPDFSnapshot(ByVal source As Presentation, ByVal snapshot As String, ByVal scratch As Presentation)
    Dim designs() As Design, defaultDesign As Design, original As Slide, imported As Slide, expected As Design
    Dim i As Long, layout As Long
    scratch.PageSetup.SlideWidth = source.PageSetup.SlideWidth
    scratch.PageSetup.SlideHeight = source.PageSetup.SlideHeight
    scratch.PageSetup.FirstSlideNumber = source.PageSetup.FirstSlideNumber
    Set defaultDesign = scratch.Designs(1)
    ReDim designs(1 To source.Designs.Count)
    For i = 1 To source.Designs.Count
        Set designs(i) = scratch.Designs.Clone(source.Designs(i))
    Next i
    defaultDesign.Delete
    scratch.Slides.InsertFromFile snapshot, 0, 1, source.Slides.Count
    If scratch.Slides.Count <> source.Slides.Count Then Err.Raise 5, , "PowerPoint could not copy every slide."
    For i = 1 To source.Slides.Count
        Set original = source.Slides(i)
        Set imported = scratch.Slides(i)
        Set expected = designs(original.Design.Index)
        layout = original.CustomLayout.Index
        If imported.Design.Index <> expected.Index Then Set imported.Design = expected
        If imported.CustomLayout.Index <> layout Then Set imported.CustomLayout = expected.SlideMaster.CustomLayouts(layout)
        If imported.Shapes.Count <> original.Shapes.Count Then Err.Raise 5, , "PowerPoint changed the objects while importing slide " & i & "."
        imported.DisplayMasterShapes = original.DisplayMasterShapes
        imported.SlideShowTransition.Hidden = original.SlideShowTransition.Hidden
        If imported.FollowMasterBackground <> original.FollowMasterBackground Then imported.FollowMasterBackground = original.FollowMasterBackground
        If original.FollowMasterBackground = msoFalse And original.Background.Fill.Type = msoFillSolid Then
            imported.Background.Fill.Solid
            imported.Background.Fill.ForeColor.RGB = original.Background.Fill.ForeColor.RGB
            imported.Background.Fill.Transparency = original.Background.Fill.Transparency
        End If
    Next i
End Sub
#End If

Public Function TLBuildStatePDF(ByVal source As Presentation, ByVal scratchDirectory As String, ByVal outputFile As String) As String
    Dim scratch As Presentation, snapshot As String, page As Slide, i As Long, pages As Long, hidden As Long
    Dim warnings As String, stage As String, message As String, freshOutput As Boolean, ownSnapshot As Boolean
    Dim fileNo As Integer, checkHeader As String * 5, sourceCount As Long, numberNotice As String
    On Error GoTo Failed
    stage = "Opening the PDF workspace"
    If source Is Nothing Then Err.Raise 5, , "Open a presentation first."
    sourceCount = source.Slides.Count
    If sourceCount = 0 Then Err.Raise 5, , "The presentation has no slides."
    If Len(scratchDirectory) = 0 Or Len(outputFile) = 0 Then Err.Raise 5, , "A temporary export path is missing."
    snapshot = scratchDirectory & "source.pptx"
    If Len(Dir$(snapshot)) > 0 Or Len(Dir$(outputFile)) > 0 Then Err.Raise 5, , "The temporary export path is already in use."
    If Len(Dir$(scratchDirectory & "scaled.png")) > 0 Or Len(Dir$(scratchDirectory & "scaled.svg")) > 0 Then Err.Raise 5, , "The temporary artwork path is already in use."
    If Len(Dir$(scratchDirectory & "visibility.bmp")) > 0 Then Err.Raise 5, , "The temporary visibility path is already in use."
    freshOutput = True
    ownSnapshot = True
    stage = "Reading the current presentation"
    source.SaveCopyAs snapshot, ppSaveAsOpenXMLPresentation
#If Mac Then
    Set scratch = Presentations.Add(msoFalse)
    ImportPDFSnapshot source, snapshot, scratch
#Else
    Set scratch = Presentations.Open(snapshot, msoFalse, msoFalse, msoFalse)
#End If
    If scratch.Slides.Count <> sourceCount Then Err.Raise 5, , "PowerPoint could not copy every slide."
    For i = 1 To sourceCount
        stage = "Preparing slide " & i
        Set page = scratch.Slides(i)
        numberNotice = TLFreezePDFNumbers(page, source.PageSetup.FirstSlideNumber + i - 1)
        If Len(numberNotice) > 0 Then AddPDFWarning warnings, "Slide " & i & ": " & numberNotice
        If page.SlideShowTransition.Hidden = msoTrue Then
            hidden = hidden + 1
            page.SlideShowTransition.Hidden = msoFalse
        End If
    Next i
    If hidden > 0 Then AddPDFWarning warnings, "Included hidden slides: " & CStr(hidden) & "."
    For i = sourceCount To 1 Step -1
        stage = "Building PDF states for slide " & i
        pages = pages + ExpandPDFSlide(scratch, scratch.Slides(i), i, scratchDirectory, warnings)
    Next i
    If scratch.Slides.Count <> pages Then Err.Raise 5, , "PowerPoint could not create every state."
    stage = "Writing the PDF"
    scratch.PrintOptions.RangeType = ppPrintAll
    scratch.PrintOptions.OutputType = ppPrintOutputSlides
    scratch.SaveAs outputFile, ppSaveAsPDF
    fileNo = FreeFile
    Open outputFile For Binary Access Read As #fileNo
    Get #fileNo, 1, checkHeader
    Close #fileNo
    fileNo = 0
    If checkHeader <> "%PDF-" Then Err.Raise 5, , "PowerPoint did not write a PDF file."
    TLBuildStatePDF = "OK" & vbTab & CStr(pages) & vbTab & warnings
    GoTo Cleanup
Failed:
    message = Err.Description
    If Len(message) = 0 Then message = "PowerPoint could not complete this operation."
    TLBuildStatePDF = "ERROR" & vbTab & stage & ". " & Replace(Replace(message, vbTab, " "), vbCr, " ")
Cleanup:
    On Error Resume Next
    If fileNo > 0 Then Close #fileNo
    Set page = Nothing
    If Not scratch Is Nothing Then
        scratch.Saved = msoTrue
        scratch.Close
    End If
    Set scratch = Nothing
    If ownSnapshot Then
        Kill snapshot
        Kill scratchDirectory & "scaled.png"
        Kill scratchDirectory & "scaled.svg"
    End If
    If freshOutput And Left$(TLBuildStatePDF, 5) = "ERROR" Then Kill outputFile
End Function
