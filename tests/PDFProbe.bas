Attribute VB_Name = "PDFProbe"
Option Explicit

Private Function LabelAt(ByVal page As Slide, ByVal content As String, ByVal x As Single, ByVal y As Single) As Shape
    Dim item As Shape
    Set item = page.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, 330, 40)
    item.TextFrame.TextRange.Text = content
    item.TextFrame.TextRange.Font.Name = "Arial"
    item.TextFrame.TextRange.Font.Size = 20
    Set LabelAt = item
End Function

Public Function QAPreparePDFState() As String
    Dim doc As Presentation, page As Slide, item As Shape, arrived As Shape, following As Shape, packet As Shape
    Dim fx As Effect, r As TextRange, seq As Sequence
    On Error GoTo Failed
    Set doc = ActivePresentation
    If doc.Name <> "PDF-State-QA.pptx" Or doc.Slides.Count > 1 Then Err.Raise 5, , "Open an empty PDF-State-QA.pptx."
    If doc.Slides.Count = 0 Then
        Set page = doc.Slides.Add(1, ppLayoutBlank)
    Else
        Set page = doc.Slides(1)
        If page.Shapes.Count > 0 Then Err.Raise 5, , "The first fixture slide must be blank."
    End If
    doc.PageSetup.SlideWidth = 960
    doc.PageSetup.SlideHeight = 540
    doc.PageSetup.FirstSlideNumber = 7
    Set item = LabelAt(page, "STATIC ONE", 30, 32)
    Set page = doc.Slides.Add(2, ppLayoutBlank)
    Set item = LabelAt(page, "ROUTE TWO", 30, 32)
    Set item = LabelAt(page, "Inline ", 500, 32)
    Set r = item.TextFrame.TextRange.InsertSlideNumber
    Set r = item.TextFrame.TextRange.InsertAfter(" end")
    Set arrived = LabelAt(page, "GATE", 40, 310)
    Set following = LabelAt(page, "FOLLOW", 400, 310)
    Set packet = page.Shapes.AddShape(msoShapeRectangle, 80, 140, 48, 36)
    packet.Name = "PDF packet"
    packet.Line.Visible = msoFalse
    packet.Fill.Solid
    packet.Fill.ForeColor.RGB = RGB(0, 165, 95)
    Set seq = page.TimeLine.MainSequence
    Set fx = seq.AddEffect(arrived, msoAnimEffectFade, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
    Set fx = seq.AddEffect(following, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerAfterPrevious)
    Set fx = seq.AddEffect(packet, msoAnimEffectPathRight, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
    fx.Behaviors(1).MotionEffect.Path = "M 0 0 L 0.25 0.125 E"
    Set fx = seq.AddEffect(arrived, msoAnimEffectFade, msoAnimateLevelNone, msoAnimTriggerWithPrevious)
    fx.Exit = msoTrue
    Set page = doc.Slides.Add(3, ppLayoutBlank)
    Set item = LabelAt(page, "HIDDEN THREE", 30, 32)
    page.SlideShowTransition.Hidden = msoTrue
    For Each page In doc.Slides
        page.HeadersFooters.SlideNumber.Visible = msoTrue
    Next page
    QAPreparePDFState = "OK"
    Exit Function
Failed:
    QAPreparePDFState = "ERROR" & vbTab & Err.Description
End Function

Public Function QAExportStatesPDF(ByVal directory As String) As String
    Dim doc As Presentation, shapeCount As Long, effects As Long, saved As MsoTriState
    Dim page As Slide, reply As String, visibleSlide As Long
    On Error GoTo Failed
    Set doc = ActivePresentation
    If doc.Name <> "PDF-State-QA.pptx" Or doc.Slides.Count <> 3 Then Err.Raise 5, , "Open the prepared PDF-State-QA.pptx."
    Set page = doc.Slides(2)
    effects = page.TimeLine.MainSequence.Count
    shapeCount = page.Shapes.Count
    saved = doc.Saved
    visibleSlide = ActiveWindow.View.Slide.SlideID
    reply = TLBuildStatePDF(doc, directory, directory & "states.pdf")
    If Left$(reply, 3) <> "OK" & vbTab Then
        QAExportStatesPDF = reply
        Exit Function
    End If
    If Split(reply, vbTab)(1) <> "5" Or InStr(reply, "hidden") = 0 Then Err.Raise 5, , "Expected five pages including the hidden slide."
    If doc.Slides.Count <> 3 Or effects <> page.TimeLine.MainSequence.Count Or shapeCount <> page.Shapes.Count Then Err.Raise 5, , "Export changed the source deck."
    If ActiveWindow.View.Slide.SlideID <> visibleSlide Or doc.Saved <> saved Or doc.Slides(3).SlideShowTransition.Hidden <> msoTrue Then Err.Raise 5, , "Export changed the editor or source state."
    If Abs(page.Shapes("PDF packet").Left - 80) > 0.01 Then Err.Raise 5, , "Export moved the original shape."
    QAExportStatesPDF = reply
    Exit Function
Failed:
    QAExportStatesPDF = "ERROR" & vbTab & Err.Description
End Function
