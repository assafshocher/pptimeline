Attribute VB_Name = "StateInsertProbe"
Option Explicit

Private Function InsertRow(ByVal scene As String, ByVal stepNo As Long, ByVal shapeID As Long) As String
    Dim row As Variant, prefix As String
    prefix = "SHAPE" & vbTab & CStr(stepNo) & vbTab & CStr(shapeID) & vbTab
    For Each row In Split(scene, vbLf)
        If Left$(CStr(row), Len(prefix)) = prefix Then
            InsertRow = CStr(row)
            Exit Function
        End If
    Next row
End Function

' Use a fresh disposable copy of the three-state Packet fixture. The changed
' slide is intentionally left open so the caller can save and inspect its XML.
Public Function QAStateInsertion() As Long
    Dim page As Slide, sentence As Shape, card As Shape, existing As Shape, allStates As Shape
    Dim seq As Sequence, e As Effect, title As String, ticket As String, reply As String
    Dim scene As String, row As String, f As Variant, move As String, checkpoint As Long
    On Error GoTo Failed
    checkpoint = 10
    title = ActivePresentation.Name
    If Not (title Like "*-Insert-QA.pptx") Then GoTo Failed
    Set page = ActiveWindow.View.Slide
    Set seq = page.TimeLine.MainSequence
    f = Split(TLScene(), vbTab)
    If CLng(Val(f(4))) <> 2 Then GoTo Failed
    checkpoint = 11
    ticket = TLInsertStart(TLStamp(), 1)
    If ticket = "" Or Left$(ticket, 5) = "ERROR" Then GoTo Failed
    If TLInsertFinish(ticket) <> "NOCHANGE" Then GoTo Failed
    checkpoint = 12
    Set sentence = page.Shapes.AddTextbox(msoTextOrientationHorizontal, 240, 65, 160, 35)
    sentence.TextFrame.TextRange.Text = "Added in state 1"
    sentence.Name = "Inserted sentence"
    Set card = page.Shapes.AddShape(msoShapeRectangle, 230, 40, 220, 70)
    card.Name = "Inserted card"
    card.Tags.Add "FLOW_FRAME", "8"
    card.Tags.Add "FLOW_OBJECT", "COPIED-ID"
    card.Tags.Add "SLIDEFLOW_LAYER", "Annotations"
    Set existing = page.Shapes.AddShape(msoShapeOval, 90, 185, 30, 30)
    existing.Name = "Pasted with own animation"
    Set e = seq.AddEffect(existing, msoAnimEffectFade, msoAnimateLevelNone, msoAnimTriggerWithPrevious)
    checkpoint = 13
    reply = TLInsertFinish(ticket)
    If Left$(reply, 5) <> "WARN" & vbTab Then GoTo Failed
    If TLInsertFinish(ticket) <> "NOCHANGE" Then GoTo Failed
    If card.Tags("FLOW_FRAME") <> "" Or card.Tags("FLOW_OBJECT") <> "" Or StrComp(card.Tags("SLIDEFLOW_LAYER"), "Annotations", vbTextCompare) <> 0 Then GoTo Failed
    checkpoint = 14
    scene = TLScene()
    If InsertRow(scene, 0, sentence.Id) <> "" Or InsertRow(scene, 0, card.Id) <> "" Then GoTo Failed
    If InsertRow(scene, 1, existing.Id) <> "" Or InsertRow(scene, 2, existing.Id) = "" Then GoTo Failed
    If InsertRow(scene, 1, sentence.Id) = "" Or InsertRow(scene, 1, card.Id) = "" Then GoTo Failed
    row = InsertRow(scene, 2, sentence.Id)
    If row = "" Or Right$(row, 2) <> vbTab & "1" Then GoTo Failed
    checkpoint = 15
    f = Split(row, vbTab)
    move = Join(Array(TLStamp(), "2", CStr(sentence.Id), CStr(f(3)), CStr(f(4)), "320", "75"), vbTab)
    If TLMove(move) <> "OK" Then GoTo Failed
    If InsertRow(TLScene(), 2, sentence.Id) = "" Then GoTo Failed
    TLInsertEnd ticket
    If Left$(TLInsertFinish(ticket), 5) <> "ERROR" Then GoTo Failed
    checkpoint = 16
    ticket = TLInsertStart(TLStamp(), 0)
    Set allStates = page.Shapes.AddShape(msoShapeRectangle, 110, 118, 60, 40)
    allStates.Name = "Inserted from zero"
    If TLInsertFinish(ticket) <> "OK" Then GoTo Failed
    TLInsertEnd ticket
    checkpoint = 17
    If TLAppend(TLStamp()) <> "OK" Then GoTo Failed
    scene = TLScene()
    If InsertRow(scene, 3, sentence.Id) = "" Then GoTo Failed
    If InsertRow(scene, 0, allStates.Id) = "" Or InsertRow(scene, 3, allStates.Id) = "" Then GoTo Failed
    ' A generated state on the legacy sample must keep objects inserted on top.
    If allStates.ZOrderPosition < page.Shapes.Count - 1 Then GoTo Failed
    QAStateInsertion = 1
    Exit Function
Failed:
    QAStateInsertion = -checkpoint
    TLInsertEnd ticket
End Function

' Requires a fresh one-slide, two-click fixture named Guard-Insert-QA.pptx.
' The disposable source slide is deleted to exercise the lost-session branch.
Public Function QAInsertNavigation() As Long
    Dim origin As Slide, destination As Slide, authored As Shape, untouched As Shape
    Dim d As Presentation, ticket As String, reply As String, checkpoint As Long
    Dim s As String, f As Variant
    On Error GoTo Failed
    checkpoint = 10
    Set d = ActivePresentation
    If d.Name <> "Guard-Insert-QA.pptx" Or d.Slides.Count <> 1 Then GoTo Failed
    Set origin = d.Slides(1)
    Set destination = d.Slides.Add(2, ppLayoutBlank)
    ActiveWindow.View.GotoSlide 1
    ticket = TLInsertStart(TLStamp(), 1)
    If ticket = "" Or Left$(ticket, 5) = "ERROR" Then GoTo Failed
    Set authored = origin.Shapes.AddShape(msoShapeRectangle, 30, 40, 60, 30)
    ActiveWindow.View.GotoSlide 2
    Set untouched = destination.Shapes.AddShape(msoShapeRectangle, 300, 140, 90, 30)
    checkpoint = 11
    If TLInsertFinish(ticket) <> "OK" Then GoTo Failed
    If destination.TimeLine.MainSequence.Count <> 0 Then GoTo Failed
    TLInsertEnd ticket
    ActiveWindow.View.GotoSlide 1
    s = TLScene()
    If InsertRow(s, 0, authored.Id) <> "" Or InsertRow(s, 1, authored.Id) = "" Then GoTo Failed
    checkpoint = 12
    ticket = TLInsertStart(TLStamp(), 1)
    If Left$(ticket, 5) = "ERROR" Then GoTo Failed
    origin.Delete
    reply = TLInsertFinish(ticket)
    If Left$(reply, 6) <> "ENDED" & vbTab Then GoTo Failed
    If destination.TimeLine.MainSequence.Count <> 0 Then GoTo Failed
    TLInsertEnd ticket
    QAInsertNavigation = 1
    Exit Function
Failed:
    QAInsertNavigation = -checkpoint
    TLInsertEnd ticket
End Function
