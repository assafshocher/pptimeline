Attribute VB_Name = "PartialStateProbe"
Option Explicit

Private Function TestRow(ByVal scene As String, ByVal frame As Long, ByVal id As Long) As String
    Dim line As Variant, key As String
    key = "SHAPE" & vbTab & CStr(frame) & vbTab & CStr(id) & vbTab
    For Each line In Split(scene, vbLf)
        If Left$(CStr(line), Len(key)) = key Then TestRow = CStr(line): Exit Function
    Next line
End Function

' Run on a disposable copy of the two-click Packet presentation with this unique name.
Public Function QAPartialState() As Long
    Dim page As Slide, ordinary As Shape, emphasized As Shape, inserted As Shape
    Dim effect As Effect, scene As String, columns As Variant, move As String
    Dim ticket As String, stepNo As Long, check As Long
    On Error GoTo Failed
    If ActivePresentation.Name <> "Partial-State-QA.pptx" Then Exit Function
    Set page = ActiveWindow.View.Slide
    check = 10
    Set ordinary = page.Shapes.AddShape(msoShapeRectangle, 110, 120, 80, 40)
    Set emphasized = page.Shapes.AddShape(msoShapeOval, 210, 120, 80, 40)
    emphasized.Name = "Color animation test"
    Set effect = page.TimeLine.MainSequence.AddEffect(emphasized, msoAnimEffectChangeFillColor, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
    scene = TLScene()
    If Left$(scene, 6) <> "SCENE" & vbTab Then GoTo Failed
    If Split(Split(scene, vbLf)(0), vbTab)(4) <> "3" Then GoTo Failed
    For stepNo = 0 To 3
        If Right$(TestRow(scene, stepNo, ordinary.Id), 2) <> vbTab & "1" Then GoTo Failed
        If Right$(TestRow(scene, stepNo, emphasized.Id), 2) <> vbTab & "1" Then GoTo Failed
        If (InStr(scene, vbLf & "NOTICE" & vbTab & CStr(stepNo) & vbTab) <> 0) <> (stepNo = 3) Then GoTo Failed
    Next stepNo

    check = 20
    columns = Split(TestRow(scene, 2, ordinary.Id), vbTab)
    move = Join(Array(TLStamp(), "2", CStr(ordinary.Id), columns(3), columns(4), "180", "140"), vbTab)
    If TLMove(move) <> "OK" Then GoTo Failed
    If effect.Shape.Id <> emphasized.Id Or effect.EffectType <> msoAnimEffectChangeFillColor Then GoTo Failed

    ' A later pure color effect must not lock earlier states or its own state.
    For stepNo = 2 To 3
        scene = TLScene()
        columns = Split(TestRow(scene, stepNo, emphasized.Id), vbTab)
        move = Join(Array(TLStamp(), CStr(stepNo), CStr(emphasized.Id), columns(3), columns(4), CStr(200 + stepNo * 30), "155"), vbTab)
        If TLMove(move) <> "OK" Then GoTo Failed
        scene = TLScene()
        columns = Split(TestRow(scene, stepNo, emphasized.Id), vbTab)
        If Abs(Val(columns(3)) - (200 + stepNo * 30)) > 0.02 Then GoTo Failed
        If Abs(emphasized.Left - 210) > 0.02 Or Abs(emphasized.Top - 120) > 0.02 Then GoTo Failed
    Next stepNo
    If effect.EffectType <> msoAnimEffectChangeFillColor Or effect.Timing.TriggerType <> msoAnimTriggerOnPageClick Then GoTo Failed

    check = 30
    ticket = TLInsertStart(TLStamp(), 3)
    If ticket = "" Or Left$(ticket, 5) = "ERROR" Then GoTo Failed
    Set inserted = page.Shapes.AddShape(msoShapeRectangle, 310, 220, 40, 40)
    If TLInsertFinish(ticket) <> "OK" Then GoTo Failed
    TLInsertEnd ticket
    scene = TLScene()
    If Len(TestRow(scene, 2, inserted.Id)) > 0 Or Len(TestRow(scene, 3, inserted.Id)) = 0 Then GoTo Failed
    If effect.Shape.Id <> emphasized.Id Or effect.Timing.TriggerType <> msoAnimTriggerOnPageClick Then GoTo Failed
    QAPartialState = 1
    Exit Function
Failed:
    TLInsertEnd ticket
    QAPartialState = -check
End Function

' This uses real ScaleEffect by-percent values and exercises the conversion
' from the preview's upper-left corner to PowerPoint's unscaled layout.
Public Function QAGrowShrinkState() As Long
    Dim page As Slide, obj As Shape, fx As Effect, fields As Variant
    Dim scene As String, move As String, check As Long
    On Error GoTo Failed
    If ActivePresentation.Name <> "Grow-State-QA.pptx" Then Exit Function
    Set page = ActiveWindow.View.Slide
    check = 10
    Set obj = page.Shapes.AddShape(msoShapeRoundedRectangle, 200, 120, 80, 40)
    Set fx = page.TimeLine.MainSequence.AddEffect(obj, msoAnimEffectGrowShrink, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
    With fx.Behaviors(1).ScaleEffect
        .ByX = 150
        .ByY = 150
    End With
    scene = TLScene()
    If Left$(scene, 6) <> "SCENE" & vbTab Then GoTo Failed
    If InStr(scene, vbLf & "NOTICE" & vbTab) Then GoTo Failed
    fields = Split(TestRow(scene, 2, obj.Id), vbTab)
    If Val(fields(3)) <> 200 Or Val(fields(4)) <> 120 Then GoTo Failed
    If Val(fields(5)) <> 80 Or Val(fields(6)) <> 40 Then GoTo Failed
    fields = Split(TestRow(scene, 3, obj.Id), vbTab)
    If Val(fields(3)) <> 180 Or Val(fields(4)) <> 110 Then GoTo Failed
    If Val(fields(5)) <> 120 Or Val(fields(6)) <> 60 Or fields(9) <> "1" Then GoTo Failed

    check = 20
    move = Join(Array(TLStamp(), "3", CStr(obj.Id), fields(3), fields(4), "240", "160"), vbTab)
    If TLMove(move) <> "OK" Then GoTo Failed
    scene = TLScene()
    fields = Split(TestRow(scene, 3, obj.Id), vbTab)
    If Abs(Val(fields(3)) - 240) > 0.02 Or Abs(Val(fields(4)) - 160) > 0.02 Then GoTo Failed
    If Val(fields(5)) <> 120 Or Val(fields(6)) <> 60 Then GoTo Failed
    fields = Split(TestRow(scene, 2, obj.Id), vbTab)
    If Val(fields(3)) <> 200 Or Val(fields(4)) <> 120 Then GoTo Failed
    If obj.Width <> 80 Or obj.Height <> 40 Then GoTo Failed
    If fx.EffectType <> msoAnimEffectGrowShrink Or fx.Behaviors(1).ScaleEffect.ByX <> 150 Then GoTo Failed
    QAGrowShrinkState = 1
    Exit Function
Failed:
    QAGrowShrinkState = -check
End Function
