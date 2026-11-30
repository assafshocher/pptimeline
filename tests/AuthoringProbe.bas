Attribute VB_Name = "AuthoringProbe"
Option Explicit

Private Function ItemInfo(ByVal frame As Long, ByVal id As Long) As String
    Dim line As Variant, fields As Variant, scene As String
    scene = TLScene()
    If Left$(scene, 6) <> "SCENE" & vbTab Then Err.Raise 5, , scene
    For Each line In Split(scene, vbLf)
        fields = Split(CStr(line), vbTab)
        If fields(0) = "SHAPE" Then
            If CLng(fields(1)) = frame And CLng(fields(2)) = id Then
                ItemInfo = CStr(line)
                Exit Function
            End If
        End If
    Next line
End Function

Private Function AtX(ByVal frame As Long, ByVal id As Long, ByVal x As Double) As Boolean
    Dim data As String, f As Variant
    data = ItemInfo(frame, id)
    If Len(data) = 0 Then Exit Function
    f = Split(data, vbTab)
    AtX = Abs(Val(f(3)) - x) < 0.02 And f(9) = "1"
End Function

Private Function Args(ByVal stepNo As Long, ByVal shapeId As Long, ByVal kind As String, ByVal preset As Long) As String
    Args = Join(Array(TLStamp(), CStr(stepNo), CStr(shapeId), kind, CStr(preset)), vbTab)
End Function

Private Function ClickFor(ByVal seq As Sequence, ByVal id As Long, ByVal preset As Long, ByVal isExit As Boolean) As Long
    Dim fx As Effect, n As Long
    ClickFor = -1
    For Each fx In seq
        If fx.Timing.TriggerType = msoAnimTriggerOnPageClick Then n = n + 1
        If fx.Shape.Id = id And fx.EffectType = preset And (fx.Exit = msoTrue) = isExit Then
            ClickFor = n
            Exit Function
        End If
    Next fx
End Function

Public Function QA26Author() As Long
    Dim page As Slide, original As Slide, seq As Sequence, accent As Shape, anchor(1 To 5) As Shape
    Dim fx As Effect, trailing As Shape, added As Shape, packet As Shape, state As Variant, token As String, ticket As String
    Dim i As Long, oldCount As Long, check As Long, move As String, nativeReply As String, id As Long, reply As String
    On Error GoTo Failed
    If ActivePresentation.Name <> "State-Author-QA.pptx" Then Exit Function
    check = 1
    Set original = ActiveWindow.View.Slide
    Set page = ActivePresentation.Slides.Add(ActivePresentation.Slides.Count + 1, ppLayoutBlank)
    ActiveWindow.View.GotoSlide page.SlideIndex
    Set seq = page.TimeLine.MainSequence
    Set packet = page.Shapes.AddShape(msoShapeRectangle, 100, 40, 60, 45)
    Set accent = page.Shapes.AddShape(msoShapeOval, 140, 120, 36, 36)
    Set trailing = page.Shapes.AddShape(msoShapeRectangle, 150, 230, 40, 30)
    For i = 1 To 5
        Set anchor(i) = page.Shapes.AddShape(msoShapeOval, 28 * i, 65, 22, 22)
        Set fx = seq.AddEffect(anchor(i), msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
        If i = 4 Then Set fx = seq.AddEffect(trailing, msoAnimEffectFade, msoAnimateLevelNone, msoAnimTriggerAfterPrevious)
    Next i
    check = 10
    oldCount = seq.Count
    reply = TLAuthor(Args(4, accent.Id, "effect", msoAnimEffectGrowShrink))
    If reply <> "OK" Then GoTo Failed
    check = 11
    If seq.Count <> oldCount + 1 Then GoTo Failed
    check = 12
    If ClickFor(seq, accent.Id, msoAnimEffectGrowShrink, False) <> 5 Then GoTo Failed
    check = 13
    If ClickFor(seq, anchor(5).Id, msoAnimEffectAppear, False) <> 6 Then GoTo Failed
    check = 14
    If ClickFor(seq, trailing.Id, msoAnimEffectFade, False) <> 4 Then GoTo Failed
    check = 20
    move = Join(Array(TLStamp(), "3", CStr(packet.Id), "100", "40", "160", "40", "teleport"), vbTab)
    reply = TLMove(move)
    If reply <> "OK" Then GoTo Failed
    check = 21
    If Not AtX(2, packet.Id, 100) Or Not AtX(3, packet.Id, 160) Or Not AtX(6, packet.Id, 160) Then GoTo Failed
    If seq.Count <> oldCount + 2 Then GoTo Failed
    For Each fx In seq
        If fx.Shape.Id = packet.Id Then
            If fx.Timing.Duration > 0.02 Then GoTo Failed
        End If
    Next fx
    check = 25
    move = Join(Array(TLStamp(), "2", CStr(packet.Id), "100", "40", "130", "40", "path"), vbTab)
    reply = TLMove(move)
    If reply <> "OK" Then GoTo Failed
    check = 26
    If Not AtX(1, packet.Id, 100) Or Not AtX(2, packet.Id, 130) Or Not AtX(3, packet.Id, 160) Then GoTo Failed
    check = 30
    reply = TLAuthor(Args(4, packet.Id, "hide", msoAnimEffectZoom))
    If reply <> "OK" Then GoTo Failed
    check = 31
    If ClickFor(seq, packet.Id, msoAnimEffectZoom, True) <> 4 Or ItemInfo(4, packet.Id) <> "" Then GoTo Failed
    If Not AtX(3, packet.Id, 160) Then GoTo Failed
    check = 40
    ticket = TLInsertStart(TLStamp(), 4, msoAnimEffectFly)
    If Left$(ticket, 5) = "ERROR" Then GoTo Failed
    Set fx = seq.AddEffect(accent, msoAnimEffectSpin, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
    nativeReply = TLTrackNativeAnimation(ticket, page)
    If nativeReply <> "" Then GoTo Failed
    If ClickFor(seq, accent.Id, msoAnimEffectSpin, False) <> 5 Then GoTo Failed
    If ClickFor(seq, accent.Id, msoAnimEffectGrowShrink, False) <> 6 Then GoTo Failed
    If ClickFor(seq, anchor(5).Id, msoAnimEffectAppear, False) <> 7 Then GoTo Failed
    state = Split(TLStepMetadata(ActivePresentation, page), vbTab)
    If state(5) <> "5" Then GoTo Failed
    check = 45
    Set fx = seq.AddEffect(accent, msoAnimEffectChangeLineColor, msoAnimateLevelNone, msoAnimTriggerAfterPrevious)
    nativeReply = TLTrackNativeAnimation(ticket, page)
    If nativeReply <> "" Then GoTo Failed
    If ClickFor(seq, accent.Id, msoAnimEffectChangeLineColor, False) <> 5 Then GoTo Failed
    state = Split(TLStepMetadata(ActivePresentation, page), vbTab)
    If state(3) <> "7" Or state(5) <> "5" Then GoTo Failed
    check = 50
    Set added = page.Shapes.AddShape(msoShapeRectangle, 200, 125, 33, 28)
    If TLInsertFinish(ticket) <> "OK" Then GoTo Failed
    If ClickFor(seq, added.Id, msoAnimEffectFly, False) <> 5 Then GoTo Failed
    If ItemInfo(4, added.Id) <> "" Or ItemInfo(5, added.Id) = "" Then GoTo Failed
    oldCount = seq.Count
    If TLInsertFinish(ticket) <> "NOCHANGE" Or seq.Count <> oldCount Then GoTo Failed
    TLInsertEnd ticket
    check = 60
    token = TLStamp()
    If TLAuthor(Args(0, accent.Id, "hide", msoAnimEffectAppear)) = "OK" Then GoTo Failed
    If TLAuthor(Args(2, accent.Id, "hide", msoAnimEffectSpin)) = "OK" Then GoTo Failed
    reply = TLAuthor(Args(2, accent.Id, "hide", msoAnimEffectShimmer))
    If InStr(1, reply, "different exit", vbTextCompare) = 0 Then GoTo Failed
    reply = TLAuthor(Args(2, accent.Id, "exit", msoAnimEffectShimmer))
    If InStr(1, reply, "different exit", vbTextCompare) = 0 Then GoTo Failed
    If seq.Count <> oldCount Or TLStamp() <> token Then GoTo Failed
    QA26Author = 1
    ActiveWindow.View.GotoSlide original.SlideIndex
    Exit Function
Failed:
    Dim failure As String, f As Integer
    failure = CStr(Err.Number) & " " & Err.Description
    On Error Resume Next
    f = FreeFile
    Open Environ$("TMPDIR") & "SlideFlowAuthorProbe.txt" For Output As #f
    Print #f, check, failure, reply, nativeReply, ticket
    For Each fx In seq
        Print #f, fx.Index, fx.Shape.Name, fx.EffectType, fx.Exit, fx.Timing.TriggerType, fx.Timing.Duration
    Next fx
    Close #f
    TLInsertEnd ticket
    QA26Author = -check
End Function
