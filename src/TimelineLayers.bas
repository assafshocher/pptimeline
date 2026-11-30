Attribute VB_Name = "SlideFlowTimelineLayers"
Option Explicit

Private Const LayerTag As String = "SLIDEFLOW_LAYER"
Private Const LayerTitle As String = "PPTimeline Layers"
Private Const PageSize As Long = 8

Public Sub SFTLayerAction(ByVal layerName As String, ByVal action As String)
    On Error GoTo Failed
    Dim sld As Slide, members As ShapeRange
    layerName = Trim$(layerName)
    If Len(layerName) = 0 Then Exit Sub
    Set sld = EditingSlide()
    If sld Is Nothing Then Exit Sub
    Select Case LCase$(action)
        Case "assign"
            Set members = SelectedObjects(sld)
            If Not members Is Nothing Then ChangeMembership members, layerName
        Case "select"
            SelectMembers sld, layerName
        Case "front", "back"
            MoveLayer sld, layerName, LCase$(action) = "front"
        Case "show", "hide"
            Set members = MemberRange(sld, layerName)
            If members Is Nothing Then
                MsgBox "This slide has no objects in that layer.", vbInformation, LayerTitle
            ElseIf LCase$(action) = "show" Then
                SetMemberVisibility members, True
            Else
                SetMemberVisibility members, False
            End If
        Case Else
            MsgBox "Unknown layer action: " & action, vbExclamation, LayerTitle
    End Select
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, LayerTitle
End Sub

Public Sub SFTSelectLayerObject(ByVal expectedSlideID As Long, ByVal shapeID As Long, _
                                ByVal layerName As String)
    Dim sld As Slide, shp As Shape, copies As ShapeRange
    On Error GoTo Failed
    Set sld = EditingSlide()
    If sld Is Nothing Then Exit Sub
    If sld.SlideID = expectedSlideID Then
        For Each shp In sld.Shapes
            If shp.Id = shapeID And StrComp(shp.Tags(LayerTag), layerName, vbTextCompare) = 0 Then
                If shp.Visible = msoFalse Then
                    If Not SFTLayerCanShow(shp) Then Exit Sub
                    Set copies = LogicalMembers(sld, sld.Shapes.Range(Array(shp.ZOrderPosition)))
                    SetMemberVisibility copies, True
                End If
                shp.Select msoTrue
                Exit Sub
            End If
        Next shp
    End If
    MsgBox "Reopen Browse layers to see the objects on this slide.", vbInformation, LayerTitle
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, LayerTitle
End Sub

Private Sub MoveLayer(ByVal sld As Slide, ByVal layerName As String, ByVal toFront As Boolean)
    Dim original As New Collection, members As New Collection, shp As Shape
    Dim i As Long, moved As Long, message As String
    On Error GoTo Failed
    ' Save object references before ZOrder changes the indices of sld.Shapes.
    For i = 1 To sld.Shapes.Count
        Set shp = sld.Shapes(i)
        original.Add shp
        If StrComp(shp.Tags(LayerTag), layerName, vbTextCompare) = 0 Then members.Add shp
    Next i
    If members.Count = 0 Then
        MsgBox "This slide has no objects in that layer.", vbInformation, LayerTitle
        Exit Sub
    End If
    For i = 1 To members.Count
        If toFront Then
            Set shp = members(i)
            shp.ZOrder msoBringToFront
        Else
            Set shp = members(members.Count - i + 1)
            shp.ZOrder msoSendToBack
        End If
        moved = i
    Next i
    Exit Sub
Failed:
    message = Err.Description
    On Error Resume Next
    If moved > 0 Then
        For Each shp In original
            shp.ZOrder msoBringToFront
        Next shp
    End If
    On Error GoTo 0
    Err.Raise vbObjectError + 671, "PPTimeline Layers", message
End Sub

Public Sub SFTAssignLayer()
    On Error GoTo Failed
    Dim sld As Slide, selected As ShapeRange, layerName As String
    Set sld = EditingSlide()
    If sld Is Nothing Then Exit Sub
    Set selected = SelectedObjects(sld)
    If selected Is Nothing Then Exit Sub
    layerName = Trim$(InputBox("Name the layer for the selected objects." & vbCrLf & _
        "Enter an existing name to join it, or - to remove layer membership.", _
        LayerTitle, selected.Item(1).Tags(LayerTag)))
    If Len(layerName) = 0 Then Exit Sub
    If layerName = "-" Then layerName = vbNullString
    ChangeMembership selected, layerName
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, LayerTitle
End Sub

Public Sub SFTSelectLayer()
    On Error GoTo Failed
    Dim sld As Slide, layerName As String
    Set sld = EditingSlide()
    If sld Is Nothing Then Exit Sub
    layerName = ChooseLayer(sld)
    If Len(layerName) > 0 Then SelectMembers sld, layerName
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, LayerTitle
End Sub

Public Sub SFTManageLayers()
    On Error GoTo Failed
    Dim sld As Slide, members As ShapeRange, layerName As String, newName As String
    Dim actions As New Collection, target As ShapeRange
    Set sld = EditingSlide()
    If sld Is Nothing Then Exit Sub
    layerName = ChooseLayer(sld)
    If Len(layerName) = 0 Then Exit Sub
    Set members = MemberRange(sld, layerName)
    actions.Add "Select visible members"
    actions.Add "Show layer"
    actions.Add "Hide layer"
    actions.Add "Rename layer"
    actions.Add "Remove layer membership from every member"
    Select Case PickNumber(actions, layerName)
        Case 1
            SelectMembers sld, layerName
        Case 2
            SetMemberVisibility members, True
        Case 3
            SetMemberVisibility members, False
        Case 4
            newName = Trim$(InputBox("Enter a new layer name.", LayerTitle, layerName))
            If Len(newName) = 0 Then Exit Sub
            If StrComp(newName, layerName, vbTextCompare) = 0 Then Exit Sub
            If newName = "-" Then
                MsgBox "Choose a name other than -.", vbInformation, LayerTitle
                Exit Sub
            End If
            Set target = MemberRange(sld, newName)
            If Not target Is Nothing Then
                MsgBox "That layer already exists. Use Assign Layer to move objects into it.", _
                    vbInformation, LayerTitle
                Exit Sub
            End If
            ChangeMembership members, newName
        Case 5
            ChangeMembership members, vbNullString
    End Select
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, LayerTitle
End Sub

Public Sub SFTHideSelection()
    On Error GoTo Failed
    Dim sld As Slide, selected As ShapeRange
    Set sld = EditingSlide()
    If sld Is Nothing Then Exit Sub
    Set selected = SelectedObjects(sld)
    If Not selected Is Nothing Then SetMemberVisibility selected, False
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, LayerTitle
End Sub

Public Sub SFTRevealObjects()
    On Error GoTo Failed
    Dim sld As Slide, shp As Shape, hiddenObjects As New Collection, labels As New Collection
    Dim choice As Long, label As String, layerName As String, copies As ShapeRange
    Dim seen As New Collection, members As New Collection, key As String
    Set sld = EditingSlide()
    If sld Is Nothing Then Exit Sub
    For Each shp In sld.Shapes
        If shp.Visible = msoFalse And SFTLayerCanShow(shp) Then
            members.Add shp.ZOrderPosition
            key = SFTLayerObjectKey(sld, shp)
            If Not ContainsKey(seen, key) Then
                seen.Add True, key
                hiddenObjects.Add shp
                label = shp.Name
                If shp.HasTextFrame = msoTrue Then
                    If shp.TextFrame.HasText = msoTrue Then
                        label = label & " - " & Left$(shp.TextFrame.TextRange.Text, 35)
                    End If
                End If
                layerName = shp.Tags(LayerTag)
                If Len(layerName) > 0 Then label = label & " [" & layerName & "]"
                labels.Add label
            End If
        End If
    Next shp
    If hiddenObjects.Count = 0 Then
        MsgBox "There are no hidden objects to reveal.", vbInformation, LayerTitle
        Exit Sub
    End If
    choice = PickNumber(labels, "Choose a hidden object to show.", True)
    If choice > 0 Then
        Set shp = hiddenObjects.Item(choice)
        Set copies = LogicalMembers(sld, sld.Shapes.Range(Array(shp.ZOrderPosition)))
        SetMemberVisibility copies, True
    ElseIf choice = -1 Then
        Set copies = RangeFromPositions(sld, members)
        SetMemberVisibility copies, True
    End If
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, LayerTitle
End Sub

' A v1 published slide stores a physical copy for each click state. Its hidden
' copies have no entrance/exit effects. Revealing them would alter playback.
Public Function SFTLayerCanShow(ByVal shp As Shape) As Boolean
    SFTLayerCanShow = (shp.Tags("FLOW_CLICK_MARKER") <> "1" And shp.Tags("FLOW_VISIBLE") <> "0")
End Function

Public Function SFTLayerObjectKey(ByVal sld As Slide, ByVal shp As Shape) As String
    Dim objectKey As String
    If Len(sld.Tags("FLOW_RESULT")) > 0 Then objectKey = shp.Tags("FLOW_OBJECT")
    If Len(objectKey) > 0 Then
        SFTLayerObjectKey = "L" & objectKey
    Else
        SFTLayerObjectKey = "S" & CStr(shp.Id)
    End If
End Function

Private Function ContainsKey(ByVal items As Collection, ByVal key As String) As Boolean
    On Error Resume Next
    ' Missing keys leave the default False. Existing keys always store True.
    ContainsKey = CBool(items.Item(key))
    On Error GoTo 0
End Function

Private Function RangeFromPositions(ByVal sld As Slide, ByVal positions As Collection) As ShapeRange
    Dim indexes() As Variant, i As Long
    If positions.Count = 0 Then Exit Function
    ReDim indexes(0 To positions.Count - 1)
    For i = 1 To positions.Count
        indexes(i - 1) = positions(i)
    Next i
    Set RangeFromPositions = sld.Shapes.Range(indexes)
End Function

Private Function LogicalMembers(ByVal sld As Slide, ByVal selected As ShapeRange) As ShapeRange
    Dim keys As New Collection, positions As New Collection, shp As Shape, key As String
    If Len(sld.Tags("FLOW_RESULT")) = 0 Then
        Set LogicalMembers = selected
        Exit Function
    End If
    For Each shp In selected
        If shp.Tags("FLOW_CLICK_MARKER") <> "1" Then
            key = SFTLayerObjectKey(sld, shp)
            If Not ContainsKey(keys, key) Then keys.Add True, key
        End If
    Next shp
    For Each shp In sld.Shapes
        If ContainsKey(keys, SFTLayerObjectKey(sld, shp)) Then positions.Add shp.ZOrderPosition
    Next shp
    Set LogicalMembers = RangeFromPositions(sld, positions)
End Function

Private Sub SetMemberVisibility(ByVal members As ShapeRange, ByVal showMembers As Boolean)
    Dim before() As Long, i As Long, changed As Long, message As String, shp As Shape
    If members Is Nothing Then Exit Sub
    ReDim before(1 To members.Count)
    On Error GoTo Rollback
    For i = 1 To members.Count
        Set shp = members(i)
        before(i) = shp.Visible
        If showMembers Then
            If SFTLayerCanShow(shp) Then shp.Visible = msoTrue
        Else
            shp.Visible = msoFalse
        End If
        changed = i
    Next i
    Exit Sub
Rollback:
    message = Err.Description
    On Error Resume Next
    For i = 1 To changed
        members(i).Visible = before(i)
    Next i
    On Error GoTo 0
    Err.Raise vbObjectError + 672, "PPTimeline Layers", message
End Sub

Private Function EditingSlide() As Slide
    On Error Resume Next
    Select Case ActiveWindow.ViewType
        Case ppViewNormal, ppViewSlide
            Set EditingSlide = ActiveWindow.View.Slide
    End Select
    On Error GoTo 0
    If EditingSlide Is Nothing Then
        MsgBox "Open a slide in Normal view.", vbInformation, LayerTitle
    End If
End Function

Private Function SelectedObjects(ByVal sld As Slide) As ShapeRange
    Dim currentSelection As Selection
    Set currentSelection = ActiveWindow.Selection
    Select Case currentSelection.Type
        Case ppSelectionShapes, ppSelectionText
            If currentSelection.HasChildShapeRange Then
                MsgBox "Select the outer group to work with it as one layer member.", _
                    vbInformation, LayerTitle
                Exit Function
            End If
            Set SelectedObjects = LogicalMembers(sld, currentSelection.ShapeRange)
        Case Else
            MsgBox "Choose Master in the timeline, then select one or more objects on the slide.", vbInformation, LayerTitle
    End Select
End Function

Private Function ChooseLayer(ByVal sld As Slide) As String
    Dim layers As New Collection, shp As Shape, layerName As String, choice As Long
    For Each shp In sld.Shapes
        layerName = shp.Tags(LayerTag)
        If Len(layerName) > 0 Then
            ' A duplicate collection key means an earlier shape already added this name.
            On Error Resume Next
            layers.Add layerName, "L" & layerName
            On Error GoTo 0
        End If
    Next shp
    If layers.Count = 0 Then
        MsgBox "This slide has no layers yet. Select objects and use Assign Layer.", _
            vbInformation, LayerTitle
        Exit Function
    End If
    choice = PickNumber(layers, "Choose a layer on this slide.")
    If choice > 0 Then ChooseLayer = layers.Item(choice)
End Function

Private Sub SelectMembers(ByVal sld As Slide, ByVal layerName As String)
    Dim members As ShapeRange
    Set members = MemberRange(sld, layerName, True)
    If members Is Nothing Then
        MsgBox "All objects in this layer are hidden. Use Layers to show them.", _
            vbInformation, LayerTitle
    Else
        members.Select
    End If
End Sub

Private Function MemberRange(ByVal sld As Slide, ByVal layerName As String, _
                            Optional ByVal visibleOnly As Boolean = False) As ShapeRange
    Dim positions() As Variant, count As Long, shp As Shape
    If sld.Shapes.Count = 0 Then Exit Function
    ReDim positions(0 To sld.Shapes.Count - 1)
    For Each shp In sld.Shapes
        If StrComp(shp.Tags(LayerTag), layerName, vbTextCompare) = 0 Then
            If Not visibleOnly Or shp.Visible <> msoFalse Then
                positions(count) = shp.ZOrderPosition
                count = count + 1
            End If
        End If
    Next shp
    If count > 0 Then
        ReDim Preserve positions(0 To count - 1)
        Set MemberRange = sld.Shapes.Range(positions)
    End If
End Function

Private Sub ChangeMembership(ByVal members As ShapeRange, ByVal newName As String)
    Dim original() As String, i As Long, changed As Long, message As String
    ReDim original(1 To members.Count)
    On Error GoTo Rollback
    For i = 1 To members.Count
        original(i) = members.Item(i).Tags(LayerTag)
        If StrComp(original(i), newName, vbTextCompare) <> 0 Then
            WriteLayer members.Item(i), newName
        End If
        changed = i
    Next i
    Exit Sub
Rollback:
    message = Err.Description
    On Error Resume Next
    For i = 1 To changed
        WriteLayer members.Item(i), original(i)
    Next i
    On Error GoTo 0
    Err.Raise vbObjectError + 670, "PPTimeline Layers", message
End Sub

Private Sub WriteLayer(ByVal shp As Shape, ByVal layerName As String)
    If Len(layerName) > 0 Then
        shp.Tags.Add LayerTag, layerName
    ElseIf Len(shp.Tags(LayerTag)) > 0 Then
        shp.Tags.Delete LayerTag
    End If
End Sub

Private Function PickNumber(ByVal items As Collection, ByVal heading As String, _
                            Optional ByVal allowAll As Boolean = False) As Long
    Dim first As Long, last As Long, i As Long, prompt As String, answer As String
    first = 1
    Do
        last = first + PageSize - 1
        If last > items.Count Then last = items.Count
        prompt = Left$(heading, 120) & vbCrLf & vbCrLf
        For i = first To last
            prompt = prompt & CStr(i) & ". " & OneLine(CStr(items.Item(i))) & vbCrLf
        Next i
        prompt = prompt & vbCrLf & "Enter a number."
        If first > 1 Then prompt = prompt & " P = previous."
        If last < items.Count Then prompt = prompt & " N = next."
        If allowAll Then prompt = prompt & " ALL = show all objects."
        answer = UCase$(Trim$(InputBox(prompt, LayerTitle)))
        If Len(answer) = 0 Then Exit Function
        If allowAll And answer = "ALL" Then
            PickNumber = -1
            Exit Function
        End If
        For i = first To last
            If answer = CStr(i) Then
                PickNumber = i
                Exit Function
            End If
        Next i
        If answer = "P" And first > 1 Then
            first = first - PageSize
        ElseIf answer = "N" And last < items.Count Then
            first = last + 1
        Else
            MsgBox "Enter one of the choices shown.", vbInformation, LayerTitle
        End If
    Loop
End Function

Private Function OneLine(ByVal value As String) As String
    value = Replace(Replace(Replace(value, vbCr, " "), vbLf, " "), Chr$(11), " ")
    If Len(value) > 72 Then value = Left$(value, 69) & "..."
    OneLine = value
End Function
