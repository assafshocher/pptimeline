Attribute VB_Name = "PDFVisibilityProbe"
Option Explicit

Private Function Box(ByVal page As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, ByVal color As Long) As Shape
    Dim s As Shape
    Set s = page.Shapes.AddShape(msoShapeRectangle, x, y, w, h)
    s.Fill.Solid: s.Fill.ForeColor.RGB = color: s.Line.Visible = msoFalse
    Set Box = s
End Function

Private Function Caption(ByVal page As Slide, ByVal value As String, ByVal x As Single, ByVal y As Single) As Shape
    Dim s As Shape
    Set s = page.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, 260, 36)
    s.TextFrame.TextRange.Text = value
    s.TextFrame.TextRange.Font.Size = 18
    Set Caption = s
End Function

Private Sub Appear(ByVal page As Slide, ByVal obj As Shape, Optional ByVal disappear As Boolean = False)
    Dim fx As Effect
    Set fx = page.TimeLine.MainSequence.AddEffect(obj, msoAnimEffectAppear, , msoAnimTriggerOnPageClick)
    If disappear Then fx.Exit = msoTrue
End Sub

' Every mutation is confined to a new, windowless disposable presentation.
Public Function QADistillPDF(ByVal folder As String) As String
    Dim doc As Presentation, page As Slide, s As Shape, cover As Shape, label As Shape, fx As Effect, reply As String
    On Error GoTo Failed
    Set doc = Presentations.Add(msoFalse)
    doc.PageSetup.SlideWidth = 600: doc.PageSetup.SlideHeight = 360
    Set page = doc.Slides.Add(1, ppLayoutBlank)
    Set s = Caption(page, "BUILD", 290, 10)
    Set s = Box(page, 30, 120, 70, 42, RGB(0, 160, 80))
    Appear page, s
    Set fx = page.TimeLine.MainSequence.AddEffect(s, msoAnimEffectPathRight, , msoAnimTriggerOnPageClick)
    fx.Behaviors(1).MotionEffect.Path = "M 0 0 L 0.25 0 E"
    Set s = Caption(page, "LAST ADDITION", 30, 255)
    Appear page, s
    Set page = doc.Slides.Add(2, ppLayoutBlank)
    Set s = Caption(page, "EXIT", 290, 10)
    Set s = Caption(page, "TEMPORARY", 30, 120)
    Appear page, s: Appear page, s, True
    Set s = Caption(page, "AFTER EXIT", 30, 250)
    Appear page, s
    Set page = doc.Slides.Add(3, ppLayoutBlank)
    Set s = Caption(page, "COVER", 290, 10)
    Set label = Box(page, 70, 120, 85, 55, RGB(0, 160, 80))
    Set cover = Box(page, 55, 102, 125, 100, RGB(25, 55, 175))
    Appear page, cover
    Appear page, label, True  ' Already fully covered when it exits.
    Set s = Caption(page, "LAST ADDITION", 30, 255)
    Appear page, s
    Set page = doc.Slides.Add(4, ppLayoutBlank)
    Set s = Caption(page, "OPEN CENTER", 290, 10)
    Set label = Box(page, 125, 140, 20, 16, RGB(0, 160, 80))
    Set cover = page.Shapes.AddShape(msoShapeDonut, 75, 85, 120, 120)
    cover.Line.Visible = msoFalse
    Appear page, cover
    Set cover = Box(page, 80, 90, 115, 115, RGB(16, 35, 120))
    cover.Fill.Transparency = 0.65
    Appear page, cover
    Set page = doc.Slides.Add(5, ppLayoutBlank)
    Set s = Caption(page, "PARTIAL", 290, 10)
    Set label = Box(page, 40, 120, 120, 50, RGB(0, 160, 80))
    Set cover = Box(page, 100, 105, 80, 100, RGB(25, 55, 175))
    Appear page, cover
    Set page = doc.Slides.Add(6, ppLayoutBlank)
    Set s = Caption(page, "ONLY CONTENT", 30, 120)
    Appear page, s, True
    Set page = doc.Slides.Add(7, ppLayoutBlank)
    Set s = Caption(page, "MOVING COVER", 290, 10)
    Set label = Box(page, 270, 120, 55, 30, RGB(0, 160, 80))
    Set cover = Box(page, 40, 110, 80, 55, RGB(25, 55, 175))
    Set fx = page.TimeLine.MainSequence.AddEffect(cover, msoAnimEffectPathRight, , msoAnimTriggerOnPageClick)
    fx.Behaviors(1).MotionEffect.Path = "M 0 0 L 0.15 0 E"
    Set fx = page.TimeLine.MainSequence.AddEffect(cover, msoAnimEffectPathRight, , msoAnimTriggerOnPageClick)
    fx.Behaviors(1).MotionEffect.Path = "M 0.15 0 L 0.375 0 E"
    Set page = doc.Slides.Add(8, ppLayoutBlank)
    Set s = Caption(page, "OFF SLIDE", 290, 10)
    Set label = Box(page, 480, 120, 55, 30, RGB(0, 160, 80))
    Set fx = page.TimeLine.MainSequence.AddEffect(label, msoAnimEffectPathRight, , msoAnimTriggerOnPageClick)
    fx.Behaviors(1).MotionEffect.Path = "M 0 0 L 0.3 0 E"
    Set page = doc.Slides.Add(9, ppLayoutBlank)
    Set s = Caption(page, "BEHIND", 290, 10)
    Set cover = Box(page, 70, 120, 55, 30, RGB(25, 55, 175))
    Set label = Box(page, 55, 100, 90, 90, RGB(0, 160, 80))
    Appear page, cover
    Appear page, cover, True  ' Hidden for its entire lifetime.
    Set page = doc.Slides.Add(10, ppLayoutBlank)
    reply = TLBuildStatePDF(doc, folder, folder & "states.pdf")
    QADistillPDF = reply
    If reply <> "OK" & vbTab & "15" & vbTab Then QADistillPDF = "FAIL expected 15 pages without warnings. " & reply
    GoTo Cleanup
Failed:
    QADistillPDF = "ERROR " & Err.Description
Cleanup:
    On Error Resume Next
    If Not doc Is Nothing Then doc.Saved = msoTrue: doc.Close
End Function
