Attribute VB_Name = "DragStateProbe"
Option Explicit

Private Function Projected(ByVal frame As Long, ByVal obj As Shape) As String
    Dim row As Variant, f As Variant, exported As String
    exported = TLScene()
    If Left$(exported, 6) <> "SCENE" & vbTab Then Err.Raise 5, , exported
    For Each row In Split(exported, vbLf)
        f = Split(row, vbTab)
        If f(0) = "SHAPE" Then
            If CLng(f(1)) = frame And CLng(f(2)) = obj.Id Then
                Projected = row
                Exit Function
            End If
        End If
    Next row
End Function

Public Function QA29GeneratedDrag() As Long
    Dim original As Slide, page As Slide, copies(1 To 3) As Shape, fx As Effect, seq As Sequence
    Dim i As Long, response As String, check As Long
    If ActivePresentation.Name <> "Drag-Surface-QA.pptx" Then Exit Function
    On Error GoTo Failed
    check = 1
    Set original = ActiveWindow.View.Slide
    Set page = ActivePresentation.Slides.Add(ActivePresentation.Slides.Count + 1, ppLayoutBlank)
    ActiveWindow.View.GotoSlide page.SlideIndex
    page.Tags.Add "FLOW_RESULT", "1"
    page.Tags.Add "FLOW_STATE_COUNT", "3"
    Set seq = page.TimeLine.MainSequence
    For i = 1 To 3
        Set copies(i) = page.Shapes.AddShape(msoShapeOval, 40 * i, 30 * i, 25, 25)
        copies(i).Tags.Add "FLOW_FRAME", CStr(i)
        copies(i).Tags.Add "FLOW_OBJECT", "qa"
    Next i
    For i = 1 To 2
        Set fx = seq.AddEffect(copies(i), msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
        fx.Exit = msoTrue
        Set fx = seq.AddEffect(copies(i + 1), msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerWithPrevious)
    Next i
    check = 10
    response = Drag(1, copies(2), 168, 145, "path")
    If response <> "OK" Or seq.Count <> 6 Then GoTo Failed
    For i = 1 To 3
        If Not AtBase(copies(i), 40 * i, 30 * i) Then GoTo Failed
    Next i
    If Not AtPose(0, copies(1), 40, 30) Or Not AtPose(1, copies(2), 168, 145) Or Not AtPose(2, copies(3), 120, 90) Then GoTo Failed
    If copies(2).Tags("FLOW_END_X") <> "168000" Or copies(2).Tags("FLOW_END_Y") <> "145000" Then GoTo Failed
    check = 20
    response = Drag(1, copies(2), 221, 198, "teleport")
    If response <> "OK" Or seq.Count <> 6 Then GoTo Failed
    For i = 1 To 3
        If Not AtBase(copies(i), 40 * i, 30 * i) Then GoTo Failed
    Next i
    If Not AtPose(0, copies(1), 40, 30) Or Not AtPose(1, copies(2), 221, 198) Or Not AtPose(2, copies(3), 120, 90) Then GoTo Failed
    QA29GeneratedDrag = 1
Done:
    On Error Resume Next
    If Not original Is Nothing Then ActiveWindow.View.GotoSlide original.SlideIndex
    If Not page Is Nothing Then page.Delete
    Exit Function
Failed:
    QA29GeneratedDrag = -check
    GoTo Done
End Function

Private Function AtPose(ByVal frame As Long, ByVal obj As Shape, ByVal x As Double, ByVal y As Double) As Boolean
    Dim row As String, f As Variant
    row = Projected(frame, obj)
    If row = "" Then Exit Function
    f = Split(row, vbTab)
    AtPose = Abs(Val(f(3)) - x) < 0.02 And Abs(Val(f(4)) - y) < 0.02 And f(9) = "1"
End Function

Private Function Drag(ByVal frame As Long, ByVal obj As Shape, ByVal x As Long, ByVal y As Long, ByVal style As String) As String
    Dim f As Variant
    f = Split(Projected(frame, obj), vbTab)
    Drag = TLMove(Join(Array(TLStamp(), CStr(frame), CStr(obj.Id), f(3), f(4), CStr(x), CStr(y), style), vbTab))
End Function

Private Function AtBase(ByVal obj As Shape, ByVal x As Double, ByVal y As Double) As Boolean
    AtBase = Abs(obj.Left - x) < 0.02 And Abs(obj.Top - y) < 0.02
End Function

Public Function QA29DragStates() As Long
    Dim original As Slide, page As Slide, seq As Sequence, obj As Shape, entrant As Shape, a As Shape, b As Shape, later As Shape
    Dim enter As Effect, fx As Effect, afterFx As Effect, count As Long, check As Long, response As String
    Dim token As String, stale As String, p As Integer, errText As String
    If ActivePresentation.Name <> "State-Drag-QA.pptx" And ActivePresentation.Name <> "Drag-Surface-QA.pptx" Then Exit Function
    On Error GoTo Failed
    check = 1
    Set original = ActiveWindow.View.Slide
    Set page = ActivePresentation.Slides.Add(ActivePresentation.Slides.Count + 1, ppLayoutBlank)
    ActiveWindow.View.GotoSlide page.SlideIndex
    Set seq = page.TimeLine.MainSequence
    Set obj = page.Shapes.AddShape(msoShapeRectangle, 85, 54, 50, 25)
    Set entrant = page.Shapes.AddShape(msoShapeRectangle, 95, 80, 40, 28)
    obj.Name = "QA route"
    entrant.Name = "QA entrance"
    Set a = page.Shapes.AddShape(msoShapeOval, 15, 50, 25, 25)
    Set b = page.Shapes.AddShape(msoShapeOval, 20, 60, 25, 25)
    Set later = page.Shapes.AddShape(msoShapeOval, 50, 95, 25, 25)
    a.Name = "QA after fast entrance"
    b.Name = "QA delayed entrance"
    later.Name = "QA after delayed entrance"
    Set enter = seq.AddEffect(entrant, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
    Set afterFx = seq.AddEffect(a, msoAnimEffectFade, msoAnimateLevelNone, msoAnimTriggerAfterPrevious)
    Set fx = seq.AddEffect(b, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
    fx.Timing.TriggerDelayTime = 0.36!
    Set fx = seq.AddEffect(later, msoAnimEffectFade, msoAnimateLevelNone, msoAnimTriggerAfterPrevious)
    fx.Timing.TriggerDelayTime = 0.18!
    Set fx = seq.AddEffect(a, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
    fx.Exit = msoTrue
    count = seq.Count
    ActivePresentation.SaveCopyAs Environ$("TMPDIR") & "SlideFlowDragStateBaseline.pptx", ppSaveAsOpenXMLPresentation
    check = 10
    response = Drag(3, obj, 242, 164, "path")
    If response <> "OK" Or seq.Count <> count + 1 Then GoTo Failed
    If Not AtBase(obj, 85, 54) Or Not AtPose(1, obj, 85, 54) Or Not AtPose(3, obj, 242, 164) Then GoTo Failed
    check = 11
    response = Drag(1, obj, 157, 131, "path")
    If response <> "OK" Or seq.Count <> count + 2 Then GoTo Failed
    If Not AtBase(obj, 85, 54) Or Not AtPose(0, obj, 85, 54) Or Not AtPose(2, obj, 157, 131) Or Not AtPose(3, obj, 242, 164) Then GoTo Failed
    check = 12
    response = Drag(1, obj, 162, 125, "teleport")
    If response <> "OK" Or seq.Count <> count + 2 Then GoTo Failed
    If Not AtBase(obj, 85, 54) Or Not AtPose(0, obj, 85, 54) Or Not AtPose(2, obj, 162, 125) Or Not AtPose(3, obj, 242, 164) Then GoTo Failed
    check = 20
    If Projected(0, entrant) <> "" Then GoTo Failed
    token = TLStamp()
    stale = Join(Array(token, "1", CStr(entrant.Id), "95", "80", "220", "147", "path"), vbTab)
    response = TLMove(stale)
    If response <> "OK" Or seq.Count <> count + 3 Then GoTo Failed
    If Not AtBase(entrant, 95, 80) Or Projected(0, entrant) <> "" Or Not AtPose(1, entrant, 220, 147) Or Not AtPose(3, entrant, 220, 147) Then GoTo Failed
    check = 21
    Set fx = seq(enter.Index + 1)
    If fx.Shape.Id <> entrant.Id Or fx.Timing.TriggerType <> msoAnimTriggerWithPrevious Or fx.Timing.Duration > 0.02 Then GoTo Failed
    If afterFx.Index <= fx.Index Or afterFx.Timing.TriggerType <> msoAnimTriggerAfterPrevious Then GoTo Failed
    If Left$(TLMove(stale), 5) <> "ERROR" Then GoTo Failed
    check = 22
    response = Drag(1, entrant, 204, 138, "path")
    If response <> "OK" Or seq.Count <> count + 3 Or fx.Timing.Duration > 0.02 Then GoTo Failed
    If Not AtBase(entrant, 95, 80) Or Projected(0, entrant) <> "" Or Not AtPose(3, entrant, 204, 138) Then GoTo Failed
    check = 23
    response = Drag(2, b, 88, 119, "path")
    If response <> "OK" Or seq.Count <> count + 4 Then GoTo Failed
    If Not AtBase(b, 20, 60) Or Projected(1, b) <> "" Or Not AtPose(2, b, 88, 119) Then GoTo Failed
    check = 30
    response = Drag(0, obj, 80, 62, "path")
    If response <> "OK" Or Not AtBase(obj, 80, 62) Or Not AtPose(0, obj, 80, 62) Or Not AtPose(1, obj, 162, 125) Or Not AtPose(3, obj, 242, 164) Then GoTo Failed
    check = 31
    ActivePresentation.SaveCopyAs Environ$("TMPDIR") & "SlideFlowDragStateEvidence.pptx", ppSaveAsOpenXMLPresentation
    QA29DragStates = 1
CleanUp:
    On Error Resume Next
    If Not original Is Nothing Then ActiveWindow.View.GotoSlide original.SlideIndex
    If Not page Is Nothing Then page.Delete
    Exit Function
Failed:
    errText = CStr(Err.Number) & " " & Err.Description
    QA29DragStates = -check
    On Error Resume Next
    p = FreeFile
    Open Environ$("TMPDIR") & "SlideFlowDragStateProbe.txt" For Output As #p
    Print #p, check, errText, response
    For Each fx In seq
        Print #p, fx.Index, fx.Shape.Name, fx.EffectType, fx.Timing.TriggerType, fx.Timing.Duration
    Next fx
    Print #p, TLScene()
    Close #p
    GoTo CleanUp
End Function
