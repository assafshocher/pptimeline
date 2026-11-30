Attribute VB_Name = "SameStateProbe"
Option Explicit

Private Function MoveTo(ByVal s As Shape, ByVal click As Long, ByVal fromX As Double, ByVal toX As Double, Optional style As String = "path") As String
    MoveTo = TLMove(Join(Array(TLStamp(), CStr(click), CStr(s.Id), Trim$(Str$(fromX)), "80", Trim$(Str$(toX)), "80", style), vbTab))
End Function

Private Function HideAt(ByVal s As Shape, ByVal click As Long) As String
    HideAt = TLAuthor(Join(Array(TLStamp(), CStr(click), CStr(s.Id), "hide", CStr(msoAnimEffectFade)), vbTab))
End Function

Private Function TargetCount(ByVal seq As Sequence, ByVal s As Shape, ByVal preset As Long) As Long
    Dim e As Effect
    For Each e In seq
        If e.Shape.Id = s.Id And e.EffectType = preset Then TargetCount = TargetCount + 1
    Next e
End Function

Private Function SlidePose(ByVal frame As Long, ByVal s As Shape) As String
    Dim row As Variant, f As Variant
    For Each row In Split(TLScene(), vbLf)
        f = Split(row, vbTab)
        If f(0) = "SHAPE" Then
            If CLng(f(1)) = frame And CLng(f(2)) = s.Id Then SlidePose = f(3): Exit Function
        End If
    Next row
End Function

' On an explicitly named throwaway presentation, exercise real native effects.
' Return 1 for success or the negative step where validation failed.
Public Function QA28SameState() As Long
    Dim doc As Presentation, page As Slide, original As Slide, seq As Sequence
    Dim a As Shape, b As Shape, c As Shape, anchor As Shape, e As Effect
    Dim later As Effect, authored As Effect, retimed As Effect, chained As Effect
    Dim i As Long, stage As Long, before As Long, path As String
    If ActivePresentation.Name <> "Same state QA.pptx" Then Exit Function
    On Error GoTo Failed
    stage = 1
    Set doc = ActivePresentation
    Set original = ActiveWindow.View.Slide
    Set page = doc.Slides.Add(doc.Slides.Count + 1, ppLayoutBlank)
    ActiveWindow.View.GotoSlide page.SlideIndex
    Set seq = page.TimeLine.MainSequence
    Set a = page.Shapes.AddShape(msoShapeRectangle, 100, 80, 30, 25)
    Set b = page.Shapes.AddShape(msoShapeOval, 100, 80, 32, 28)
    Set c = page.Shapes.AddShape(msoShapeRectangle, 100, 80, 40, 25)
    For i = 1 To 3
        Set anchor = page.Shapes.AddShape(msoShapeOval, 16 * i, 20, 12, 12)
        Set e = seq.AddEffect(anchor, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
        If i = 1 Then
            Set authored = seq.AddEffect(b, msoAnimEffectPathRight, msoAnimateLevelNone, msoAnimTriggerAfterPrevious)
            authored.Behaviors(1).MotionEffect.Path = "M 0 0 L 0.12 0 E"
            authored.Timing.Duration = 0.83!
            path = authored.Behaviors(1).MotionEffect.Path
            Set chained = seq.AddEffect(anchor, msoAnimEffectSpin, msoAnimateLevelNone, msoAnimTriggerAfterPrevious)
            chained.Timing.TriggerDelayTime = 0.22!
        ElseIf i = 2 Then
            Set later = seq.AddEffect(a, msoAnimEffectPathRight, msoAnimateLevelNone, msoAnimTriggerWithPrevious)
            later.Behaviors(1).MotionEffect.Path = "M 0 0 L 0.4 0 E"
        End If
    Next i

    stage = 10
    before = seq.Count
    If MoveTo(a, 1, 100, 185) <> "OK" Then GoTo Failed
    If MoveTo(a, 1, 185, 212, "teleport") <> "OK" Then GoTo Failed
    If seq.Count <> before + 1 Or TargetCount(seq, a, msoAnimEffectPathRight) <> 2 Then GoTo Failed
    stage = 12
    If HideAt(a, 1) <> "OK" Then GoTo Failed
    stage = 13
    If seq.Count <> before + 1 Or TargetCount(seq, a, msoAnimEffectPathRight) <> 1 Then GoTo Failed
    stage = 14
    If TargetCount(seq, a, msoAnimEffectFade) <> 1 Or SlidePose(0, a) = "" Or SlidePose(1, a) <> "" Then GoTo Failed
    If later.Timing.TriggerType <> msoAnimTriggerWithPrevious Then GoTo Failed
    ' The original authored endpoint persists and its start again meets the base.
    Dim parts As Variant
    parts = Split(later.Behaviors(1).MotionEffect.Path, " ")
    If Abs(Val(parts(1))) > 0.00001 Or Abs(Val(parts(4)) - 0.4) > 0.00001 Then GoTo Failed
    If Abs(a.Left - 100) > 0.02 Or chained.Timing.TriggerType <> msoAnimTriggerAfterPrevious Or Abs(chained.Timing.TriggerDelayTime - 0.22) > 0.01 Then GoTo Failed

    stage = 20
    If MoveTo(b, 1, Val(SlidePose(1, b)), 280, "teleport") <> "OK" Then GoTo Failed
    stage = 21
    If HideAt(b, 1) <> "OK" Then GoTo Failed
    stage = 22
    If TargetCount(seq, b, msoAnimEffectPathRight) <> 1 Or authored.Behaviors(1).MotionEffect.Path <> path Then GoTo Failed
    If Abs(authored.Timing.Duration - 0.83) > 0.01 Or authored.Timing.TriggerType <> msoAnimTriggerAfterPrevious Then GoTo Failed

    stage = 30
    If MoveTo(c, 1, 100, 190) <> "OK" Then GoTo Failed
    For Each e In seq
        If e.Shape.Id = c.Id And e.EffectType = msoAnimEffectPathRight Then Set retimed = e
    Next e
    retimed.Timing.Duration = 1.2!
    If HideAt(c, 2) <> "OK" Then GoTo Failed
    If Abs(Val(SlidePose(1, c)) - 190) > 0.02 Or TargetCount(seq, c, msoAnimEffectPathRight) <> 1 Then GoTo Failed
    If HideAt(c, 1) <> "OK" Then GoTo Failed
    If TargetCount(seq, c, msoAnimEffectPathRight) <> 1 Or Abs(retimed.Timing.Duration - 1.2) > 0.01 Then GoTo Failed
    QA28SameState = 1
Done:
    On Error Resume Next
    If Not original Is Nothing Then ActiveWindow.View.GotoSlide original.SlideIndex
    If Not page Is Nothing Then page.Delete
    Exit Function
Failed:
    QA28SameState = -stage
    GoTo Done
End Function

Private Function ScopeAction(ByVal s As Shape, ByVal click As Long, ByVal kind As String) As String
    ScopeAction = TLAuthor(Join(Array(TLStamp(), CStr(click), CStr(s.Id), kind, CStr(msoAnimEffectFade)), vbTab))
End Function

Private Function Clicks(ByVal seq As Sequence) As Long
    Dim e As Effect
    For Each e In seq
        If e.Timing.TriggerType = msoAnimTriggerOnPageClick Then Clicks = Clicks + 1
    Next e
End Function

Public Function QA28ScopedDelete() As Long
    Dim doc As Presentation, original As Slide, page As Slide, legacy As Slide, seq As Sequence
    Dim a As Shape, b As Shape, c As Shape, d As Shape, node As Shape, copies(0 To 3) As Shape
    Dim reentry As Effect, e As Effect, anchor As Effect, i As Long, stage As Long, total As Long
    If ActivePresentation.Name <> "Same state QA.pptx" Then Exit Function
    On Error GoTo Failed
    stage = 1
    Set doc = ActivePresentation
    Set original = ActiveWindow.View.Slide
    Set page = doc.Slides.Add(doc.Slides.Count + 1, ppLayoutBlank)
    ActiveWindow.View.GotoSlide page.SlideIndex
    Set seq = page.TimeLine.MainSequence
    Set a = page.Shapes.AddShape(msoShapeRectangle, 100, 80, 30, 25)
    Set b = page.Shapes.AddShape(msoShapeOval, 100, 80, 30, 25)
    Set c = page.Shapes.AddShape(msoShapeRectangle, 100, 80, 30, 25)
    Set d = page.Shapes.AddShape(msoShapeDiamond, 100, 80, 30, 25)
    For i = 1 To 4
        Set node = page.Shapes.AddShape(msoShapeOval, 15 * i, 30, 12, 12)
        Set anchor = seq.AddEffect(node, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
        If i = 1 Then
            Set e = seq.AddEffect(d, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerWithPrevious)
            e.Exit = msoTrue
        ElseIf i = 2 Or i = 3 Then
            Set e = seq.AddEffect(d, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerWithPrevious)
        End If
        If i = 3 Then
            Set e = seq.AddEffect(b, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerWithPrevious)
            e.Exit = msoTrue
            Set e = seq.AddEffect(c, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerWithPrevious)
            e.Exit = msoTrue
        ElseIf i = 4 Then
            Set e = seq.AddEffect(b, msoAnimEffectFade, msoAnimateLevelNone, msoAnimTriggerWithPrevious)
            Set reentry = seq.AddEffect(c, msoAnimEffectFly, msoAnimateLevelNone, msoAnimTriggerAfterPrevious)
            reentry.Timing.Duration = 0.75!
        End If
    Next i
    stage = 10
    If MoveTo(a, 2, 100, 190) <> "OK" Then GoTo Failed
    If ScopeAction(a, 2, "hide-state") <> "OK" Then GoTo Failed
    If SlidePose(1, a) = "" Or SlidePose(2, a) <> "" Or Abs(Val(SlidePose(3, a)) - 100) > 0.02 Then GoTo Failed
    If TargetCount(seq, a, msoAnimEffectPathRight) <> 0 Or Clicks(seq) <> 4 Then GoTo Failed
    stage = 20
    total = seq.Count
    If ScopeAction(b, 2, "hide-state") <> "OK" Then GoTo Failed
    If seq.Count <> total + 1 Or SlidePose(1, b) = "" Or SlidePose(2, b) <> "" Or SlidePose(3, b) <> "" Or SlidePose(4, b) = "" Then GoTo Failed
    stage = 30
    total = seq.Count
    If ScopeAction(c, 2, "hide-following") <> "OK" Then GoTo Failed
    If seq.Count <> total + 2 Or SlidePose(1, c) = "" Or SlidePose(2, c) <> "" Or SlidePose(3, c) <> "" Or SlidePose(4, c) <> "" Then GoTo Failed
    If reentry.Timing.TriggerType <> msoAnimTriggerAfterPrevious Or Abs(reentry.Timing.Duration - 0.75) > 0.01 Then GoTo Failed
    If seq(seq.Count).Shape.Id <> c.Id Or seq(seq.Count).Exit <> msoTrue Or seq(seq.Count).Timing.TriggerType <> msoAnimTriggerAfterPrevious Then GoTo Failed
    stage = 40
    total = seq.Count
    If ScopeAction(d, 2, "hide-state") <> "OK" Then GoTo Failed
    If seq.Count <> total + 1 Or SlidePose(1, d) <> "" Or SlidePose(2, d) <> "" Or SlidePose(3, d) = "" Then GoTo Failed
    If Clicks(seq) <> 4 Then GoTo Failed

    stage = 50
    Set legacy = doc.Slides.Add(doc.Slides.Count + 1, ppLayoutBlank)
    ActiveWindow.View.GotoSlide legacy.SlideIndex
    Set seq = legacy.TimeLine.MainSequence
    legacy.Tags.Add "FLOW_RESULT", "1"
    legacy.Tags.Add "FLOW_STATE_COUNT", "4"
    For i = 0 To 3
        Set copies(i) = legacy.Shapes.AddShape(msoShapeRectangle, 50 + 10 * i, 80, 30, 25)
        copies(i).Tags.Add "FLOW_FRAME", CStr(i + 1)
        copies(i).Tags.Add "FLOW_OBJECT", "SHARED"
    Next i
    For i = 1 To 3
        Set e = seq.AddEffect(copies(i - 1), msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
        e.Exit = msoTrue
        Set e = seq.AddEffect(copies(i), msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerWithPrevious)
    Next i
    If InStr(TLScene(), vbTab & "SHARED") = 0 Then GoTo Failed
    If ScopeAction(copies(1), 1, "hide-following") <> "OK" Then GoTo Failed
    If SlidePose(0, copies(0)) = "" Or SlidePose(1, copies(1)) <> "" Or SlidePose(2, copies(2)) <> "" Or SlidePose(3, copies(3)) <> "" Then GoTo Failed
    If Clicks(seq) <> 3 Then GoTo Failed
    QA28ScopedDelete = 1
Done:
    On Error Resume Next
    If Not original Is Nothing Then ActiveWindow.View.GotoSlide original.SlideIndex
    If Not legacy Is Nothing Then legacy.Delete
    If Not page Is Nothing Then page.Delete
    Exit Function
Failed:
    QA28ScopedDelete = -stage
    GoTo Done
End Function
