Attribute VB_Name = "LiveStepsRebaseProbe"
Option Explicit

' Run only on a fresh disposable copy of a fixture with two native clicks.
Public Function QARebaseClick() As Long
    Dim page As Slide, seq As Sequence, original As Long, ticket As String, checkpoint As Long
    Dim extra As Shape, fresh As Shape, e As Effect, first As Effect, trigger As Long
    Dim data As Variant, revision As String, reply As String, count As Long, stepNo As Long
    On Error GoTo Failed
    If ActivePresentation.Name <> "Rebase-Live-Steps-QA.pptx" Then Exit Function
    checkpoint = 10
    Set page = ActiveWindow.View.Slide
    Set seq = page.TimeLine.MainSequence
    original = seq.Count
    data = Split(TLStepMetadata(ActivePresentation, page), vbTab)
    If UBound(data) <> 7 Or data(3) <> "2" Or data(5) <> "-1" Then GoTo Failed
    If CLng(data(7)) <> original Then GoTo Failed
    ticket = TLInsertStart(TLStamp(), 2)
    If Left$(ticket, 5) = "ERROR" Then GoTo Failed

    checkpoint = 20
    Set extra = page.Shapes.AddShape(msoShapeRectangle, 40, 50, 44, 28)
    Set first = seq.AddEffect(extra, msoAnimEffectFly, msoAnimateLevelNone, msoAnimTriggerOnPageClick, 1)
    data = Split(TLStepMetadata(ActivePresentation, page), vbTab)
    If data(3) <> "3" Or data(5) <> "3" Or data(6) <> "" Then GoTo Failed
    If Left$(TLScene(), 6) <> "SCENE" & vbTab Then GoTo Failed
    revision = data(4)

    checkpoint = 30
    first.Timing.TriggerType = msoAnimTriggerWithPrevious
    data = Split(TLStepMetadata(ActivePresentation, page), vbTab)
    If data(3) <> "2" Or data(4) = revision Or data(5) <> "2" Then GoTo Failed
    If data(6) = "" Or CLng(data(7)) <> original + 1 Then GoTo Failed
    first.Timing.TriggerType = msoAnimTriggerOnPageClick

    checkpoint = 40
    Set fresh = page.Shapes.AddShape(msoShapeOval, 95, 40, 36, 36)
    reply = TLInsertFinish(ticket)
    If Left$(reply, 5) <> "WARN" & vbTab Then GoTo Failed
    If TLInsertFinish(ticket) <> "NOCHANGE" Then GoTo Failed
    For Each e In seq
        If e.Timing.TriggerType = msoAnimTriggerOnPageClick Then stepNo = stepNo + 1
        If e.Shape.Id = fresh.Id Then
            If stepNo <> 3 Then GoTo Failed
            count = count + 1
        End If
    Next e
    If count <> 1 Then GoTo Failed
    TLInsertEnd ticket
    QARebaseClick = 1
    Exit Function
Failed:
    TLInsertEnd ticket
    QARebaseClick = -checkpoint
End Function
