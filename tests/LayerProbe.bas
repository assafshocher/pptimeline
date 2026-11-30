Attribute VB_Name = "TimelineQALayers"
Option Explicit

Private Const QALayer As String = "QA LAYER"
Private Const LayerTag As String = "SLIDEFLOW_LAYER"
Private probeDetail As String

Public Function QALayersDetail() As String
    QALayersDetail = probeDetail
End Function

Private Function QAFind(ByVal page As Slide, ByVal id As Long) As Shape
    Dim shp As Shape
    For Each shp In page.Shapes
        If shp.Id = id Then
            Set QAFind = shp
            Exit Function
        End If
    Next shp
End Function

' Returns 1 on success, -checkpoint on an assertion, or -1000-checkpoint for
' a PowerPoint/VBA exception. The file and slide guards precede every change.
Public Function QALayers() As Long
    Dim page As Slide, shp As Shape, packet As Shape, status As Shape, i As Long
    Dim original As New Collection, oldLayer As New Collection, oldVisibility As New Collection
    Dim oldType As New Collection, members As New Collection, other As New Collection
    Dim baseScene As String, hiddenScene As String, menuXML As Variant, effects As String
    Dim checkpoint As Long, result As Long, touched As Boolean
    Dim selectedPacket As Boolean, selectedStatus As Boolean
    Dim isMember As Boolean, visibleCount As Long, hiddenCount As Long, copyKey As String
    Dim keys(0 To 1) As String, positions As Variant
    On Error GoTo Failed
    probeDetail = ""
    checkpoint = 10
    If Presentations.Count = 0 Then GoTo Finished
    If StrComp(ActivePresentation.Name, "Fixture.pptx", vbTextCompare) <> 0 Then GoTo Finished
    If ActiveWindow.ViewType <> ppViewNormal And ActiveWindow.ViewType <> ppViewSlide Then GoTo Finished
    Set page = ActiveWindow.View.Slide
    If page.SlideIndex <> 1 Then GoTo Finished
    If Len(page.Tags("FLOW_RESULT")) = 0 Then GoTo Finished
    checkpoint = 11
    baseScene = TLScene()
    If Left$(baseScene, 6) <> "SCENE" & vbTab Then GoTo Finished
    effects = QAAnimations(page)
    If page.TimeLine.MainSequence.Count < 1 Then GoTo Finished
    SFTRibLayerMenu Nothing, menuXML
    If InStr(1, CStr(menuXML), "label=""Signal""", vbTextCompare) = 0 Then GoTo Finished
    If InStr(1, CStr(menuXML), "label=""Diagram""", vbTextCompare) = 0 Then GoTo Finished
    checkpoint = 12
    For Each shp In page.Shapes
        original.Add CLng(shp.Id)
        oldLayer.Add CStr(shp.Tags(LayerTag)), "S" & shp.Id
        oldVisibility.Add CLng(shp.Visible), "S" & shp.Id
        oldType.Add CLng(shp.Type), "S" & shp.Id
        If StrComp(shp.Tags(LayerTag), QALayer, vbTextCompare) = 0 Then GoTo Finished
        If shp.Visible <> msoFalse And StrComp(shp.Tags(LayerTag), "Signal", vbTextCompare) = 0 Then
            If StrComp(shp.Name, "Packet", vbTextCompare) = 0 Then Set packet = shp
            If StrComp(shp.Name, "Packet status", vbTextCompare) = 0 Then Set status = shp
        End If
    Next shp
    If packet Is Nothing Or status Is Nothing Then GoTo Finished
    keys(0) = packet.Tags("FLOW_OBJECT")
    keys(1) = status.Tags("FLOW_OBJECT")
    If keys(0) = "" Or keys(1) = "" Or keys(0) = keys(1) Then GoTo Finished
    For Each shp In page.Shapes
        copyKey = shp.Tags("FLOW_OBJECT")
        If copyKey = keys(0) Or copyKey = keys(1) Then
            members.Add CLng(shp.Id)
            If shp.Visible <> msoFalse Then visibleCount = visibleCount + 1
            If shp.Tags("FLOW_VISIBLE") = "0" And shp.Visible = msoFalse Then hiddenCount = hiddenCount + 1
        Else
            other.Add CLng(shp.Id)
        End If
    Next shp
    If hiddenCount = 0 Or visibleCount < 2 Or members.Count <= 2 Or other.Count = 0 Then GoTo Finished

    checkpoint = 200
    positions = Array(packet.ZOrderPosition, status.ZOrderPosition)
    page.Shapes.Range(positions).Select
    checkpoint = 201
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then GoTo Finished
    checkpoint = 202
    If ActiveWindow.Selection.ShapeRange.Count <> 2 Then GoTo Finished
    checkpoint = 203
    For Each shp In ActiveWindow.Selection.ShapeRange
        If shp.Id = packet.Id Then selectedPacket = True
        If shp.Id = status.Id Then selectedStatus = True
    Next shp
    If Not selectedPacket Or Not selectedStatus Then GoTo Finished
    checkpoint = 204
    touched = True
    SFTLayerAction QALayer, "assign"
    If StrComp(packet.Tags(LayerTag), QALayer, vbTextCompare) <> 0 Then GoTo Finished
    If StrComp(status.Tags(LayerTag), QALayer, vbTextCompare) <> 0 Then GoTo Finished
    For i = 1 To original.Count
        Set shp = QAFind(page, CLng(original(i)))
        copyKey = shp.Tags("FLOW_OBJECT")
        isMember = (copyKey = keys(0) Or copyKey = keys(1))
        If isMember Then
            If shp.Visible = msoFalse Then checkpoint = 206 Else checkpoint = 205
            If StrComp(shp.Tags(LayerTag), QALayer, vbTextCompare) <> 0 Then GoTo Finished
        ElseIf shp.Tags(LayerTag) <> CStr(oldLayer("S" & shp.Id)) Then
            checkpoint = 207
            probeDetail = "Shape " & shp.Id & " " & shp.Name & " logical " & copyKey & _
                " old [" & CStr(oldLayer("S" & shp.Id)) & "] now [" & shp.Tags(LayerTag) & _
                "], selected keys [" & keys(0) & "," & keys(1) & "]"
            GoTo Finished
        End If
    Next i
    checkpoint = 21
    SFTRibLayerMenu Nothing, menuXML
    If InStr(1, CStr(menuXML), "label=""" & QALayer & """", vbTextCompare) = 0 Then GoTo Finished
    checkpoint = 30
    SFTLayerAction QALayer, "hide"
    For i = 1 To members.Count
        Set shp = QAFind(page, CLng(members(i)))
        If shp.Visible <> msoFalse Then GoTo Finished
    Next i
    hiddenScene = TLScene()
    If Left$(hiddenScene, 6) <> "SCENE" & vbTab Then GoTo Finished
    If InStr(hiddenScene, vbTab & packet.Name & vbTab) > 0 Then GoTo Finished
    If InStr(hiddenScene, vbTab & status.Name & vbTab) > 0 Then GoTo Finished
    checkpoint = 31
    SFTLayerAction QALayer, "show"
    For i = 1 To original.Count
        Set shp = QAFind(page, CLng(original(i)))
        If CLng(shp.Visible) <> CLng(oldVisibility("S" & shp.Id)) Then GoTo Finished
    Next i
    If TLScene() <> baseScene Then GoTo Finished
    checkpoint = 40
    SFTLayerAction QALayer, "select"
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then GoTo Finished
    If ActiveWindow.Selection.ShapeRange.Count <> visibleCount Then GoTo Finished
    For Each shp In ActiveWindow.Selection.ShapeRange
        If shp.Visible = msoFalse Or StrComp(shp.Tags(LayerTag), QALayer, vbTextCompare) <> 0 Then GoTo Finished
    Next shp
    checkpoint = 50
    SFTLayerAction QALayer, "front"
    If Not QAOrder(page, other, members) Then GoTo Finished
    checkpoint = 51
    SFTLayerAction QALayer, "back"
    If Not QAOrder(page, members, other) Then GoTo Finished
    checkpoint = 60
    If page.Shapes.Count <> original.Count Or QAAnimations(page) <> effects Then GoTo Finished
    For i = 1 To original.Count
        Set shp = QAFind(page, CLng(original(i)))
        If CLng(shp.Type) <> CLng(oldType("S" & shp.Id)) Then GoTo Finished
    Next i
    result = 1
Finished:
    If result = 0 Then result = -checkpoint
    If touched Then
        On Error GoTo CleanupFailed
        For i = 1 To original.Count
            Set shp = QAFind(page, CLng(original(i)))
            If shp.Tags(LayerTag) <> CStr(oldLayer("S" & shp.Id)) Then
                If Len(CStr(oldLayer("S" & shp.Id))) = 0 Then
                    shp.Tags.Delete LayerTag
                Else
                    shp.Tags.Add LayerTag, CStr(oldLayer("S" & shp.Id))
                End If
            End If
            If CLng(shp.Visible) <> CLng(oldVisibility("S" & shp.Id)) Then shp.Visible = CLng(oldVisibility("S" & shp.Id))
            shp.ZOrder msoBringToFront
        Next i
        If result = 1 Then
            If TLScene() <> baseScene Then result = -61
        End If
    End If
    QALayers = result
    Exit Function
Failed:
    result = -1000 - checkpoint
    probeDetail = CStr(Err.Number) & " " & Err.Description
    Debug.Print "QALayers " & CStr(checkpoint) & ": " & CStr(Err.Number) & " " & Err.Description
    Resume Finished
CleanupFailed:
    QALayers = -62
End Function

Private Function QAOrder(ByVal page As Slide, ByVal back As Collection, ByVal front As Collection) As Boolean
    Dim shapeId As Variant, i As Long
    For Each shapeId In back
        i = i + 1
        If page.Shapes(i).Id <> CLng(shapeId) Then Exit Function
    Next shapeId
    For Each shapeId In front
        i = i + 1
        If page.Shapes(i).Id <> CLng(shapeId) Then Exit Function
    Next shapeId
    QAOrder = (i = page.Shapes.Count)
End Function

Private Function QAAnimations(ByVal page As Slide) As String
    Dim fx As Effect, signature As String
    signature = CStr(page.TimeLine.InteractiveSequences.Count) & "/" & CStr(page.TimeLine.MainSequence.Count)
    For Each fx In page.TimeLine.MainSequence
        signature = signature & "|" & fx.Shape.Id & "/" & fx.EffectType & "/" & fx.Exit & "/" & fx.Timing.TriggerType
    Next fx
    QAAnimations = signature
End Function
