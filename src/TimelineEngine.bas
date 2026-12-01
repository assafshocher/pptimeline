Attribute VB_Name = "TimelineEngine"
Option Explicit

' State zero is the settled layout before the first presenter click. Paths
' are normalized to slide size and measured from the shape's native origin.
' Reading a scene never changes the selection, shapes, effects or slides.
Private Const E_SHOW As Long = 1
Private Const E_HIDE As Long = 2
Private Const E_MOVE As Long = 3
Private Const E_PARTIAL As Long = 4
Private Const E_SCALE As Long = 5
Private Const C_POSITION As Long = 1
Private Const C_PATH As Long = 2
Private Const C_INSERT As Long = 3
Private Const C_TAG As Long = 4
Private Const C_EFFECT As Long = 5
Private Const C_REMOVE_DRAG As Long = 6
Private Const JUMP_DURATION As Double = 0.01
Private Const TOL As Double = 0.02
Private Const MAX_DRAG_RECORDS As Long = 256

Private Type TLEffectInfo
    item As Long
    stepNo As Long
    kind As Long
    ax As Double
    ay As Double
    bx As Double
    by As Double
    motion As AnimationBehavior
    teleport As Boolean
    appearanceOnly As Boolean
    factorX As Double
    factorY As Double
End Type

Private Type TLPose
    x As Double
    y As Double
    shown As Boolean
    motionIndex As Long
    scaleX As Double
    scaleY As Double
End Type

Private Type TLObject
    obj As Shape
    nativeId As Long
    frame As Long
    logicalKey As String
    originX As Double
    originY As Double
    wid As Double
    ht As Double
    z As Long
    editable As Boolean
    marker As Boolean
    physicalVisible As Boolean
    firstKind As Long
    limited As Boolean
    approximateFrom As Long
End Type

Private Type TLModel
    page As Slide
    doc As Presentation
    wid As Double
    ht As Double
    steps As Long
    nShapes As Long
    nEffects As Long
    managed As Boolean
    nativeAppend As Boolean
    title As String
    bg As String
    token As String
    items() As TLObject
    fx() As TLEffectInfo
    poses() As TLPose
End Type

Private Type TLChange
    kind As Long
    obj As Shape
    motion As AnimationBehavior
    created As Effect
    entrance As Effect
    timingEffect As Effect
    oldDuration As Single
    newDuration As Single
    teleport As Boolean
    preset As Long
    isExit As Boolean
    newClick As Boolean
    currentEntrance As Boolean
    afterPrevious As Boolean
    stepNo As Long
    attr As String
    oldVal As String
    newVal As String
    oldX As Double
    oldY As Double
    newX As Double
    newY As Double
End Type

' Effect has no persisted ID or tag in PowerPoint's object model. Keep the
' exact live effect and pre-drag path; an unknown/reopened path stays authored.
Private Type TLDragRecord
    fx As Effect
    anchor As Effect
    originalPath As String
    originalDuration As Single
    lastSignature As String
End Type
Private dragPage As Slide
Private dragDoc As Presentation
Private dragRecords() As TLDragRecord
Private dragCount As Long
Private replaceDragSlot As Long

' This ticket is kept by the loaded add-in while PowerPoint owns the canvas.
' A stored Presentation reference distinguishes a reopened document with the same name.
Private insertDocument As Presentation
Private insertSlideID As Long
Private insertFrame As Long
Private insertKnown As Collection
Private insertAtPreview As Collection
Private insertLastCount As Long
Private insertAnchors As String
Private insertUniqueClick As String
Private insertTicket As String
Private insertGeneration As Long
Private insertEntrance As Long
Private nativeSequence As Collection
Private nativeOrder() As String
Private removedOrder() As String
Private removedCount As Long
Private nativeGalleryBusy As Boolean
Private nativeRevision As String
' Baseline from the most recently rendered scene. A scrub only needs to verify
' the native slide, its shape identities, and the selected click prefix.
Private previewDocument As Presentation
Private previewSlideID As Long
Private previewToken As String
Private previewKnown As Collection
Private previewClicks() As String

Private Sub Refuse(ByVal why As String)
    Err.Raise vbObjectError + 3201, "PPTimeline", why
End Sub

Private Function CleanField(ByVal value As String) As String
    CleanField = Replace(Replace(Replace(value, vbTab, " "), vbCr, " "), vbLf, " ")
End Function

Private Function Num(ByVal value As Double) As String
    Num = Trim$(Str$(Round(value, 8)))
End Function

Private Function NumberValue(ByVal value As String) As Double
    Dim i As Long, c As String
    value = Trim$(value)
    If Len(value) = 0 Then Refuse "Missing numeric value."
    For i = 1 To Len(value)
        c = Mid$(value, i, 1)
        If InStr(1, "0123456789.+-Ee", c, vbBinaryCompare) = 0 Then Refuse "Invalid number."
    Next i
    If Not IsNumeric(Replace(value, ".", Mid$(CStr(1.5), 2, 1))) Then Refuse "Invalid number."
    NumberValue = Val(value)
End Function

Private Function IndexValue(ByVal value As String) As Long
    Dim d As Double
    d = NumberValue(value)
    If d < 0 Or d > 2147483647# Or d <> Int(d) Then Refuse "Invalid state or object number."
    IndexValue = CLng(d)
End Function

Private Function RGBValue(ByVal value As Long) As String
    RGBValue = "#" & Right$("0" & Hex$(value And 255&), 2) & _
        Right$("0" & Hex$((value \ 256&) And 255&), 2) & Right$("0" & Hex$((value \ 65536) And 255&), 2)
End Function

Private Function BackgroundRGB(ByVal page As Slide) As String
    On Error GoTo Plain
    BackgroundRGB = RGBValue(page.Background.Fill.ForeColor.RGB)
    Exit Function
Plain:
    BackgroundRGB = "#FFFFFF"
End Function

Private Sub AddHash(ByRef h As Double, ByVal piece As String)
    ' A non-cryptographic change token. All intermediate integer operations
    ' stay exactly representable as Doubles on 32-bit and 64-bit Office.
    Dim k As Long, n As Double
    For k = 1 To Len(piece)
        n = h * 257# + (AscW(Mid$(piece, k, 1)) And &HFFFF&)
        h = n - 2147483629# * Fix(n / 2147483629#)
    Next k
    n = h * 257# + 65536#
    h = n - 2147483629# * Fix(n / 2147483629#)
End Sub

Private Function EditableShape(ByVal obj As Shape) As Boolean
    On Error GoTo ReadOnlyShape
    Select Case obj.Type
        Case msoMedia, msoEmbeddedOLEObject, msoLinkedOLEObject, msoOLEControlObject
            Exit Function
    End Select
    If obj.Connector = msoTrue Then
        If obj.ConnectorFormat.BeginConnected = msoTrue Or obj.ConnectorFormat.EndConnected = msoTrue Then Exit Function
    End If
    EditableShape = True
ReadOnlyShape:
End Function

Private Function ParagraphTarget(ByVal fx As Effect) As Boolean
    On Error Resume Next
    ParagraphTarget = (fx.Paragraph > 0)
    On Error GoTo 0
End Function

Private Sub ReadPath(ByVal path As String, ByRef info As TLEffectInfo)
    Dim parts() As String
    path = Trim$(Replace(Replace(Replace(Replace(path, vbTab, " "), vbCr, " "), vbLf, " "), ",", " "))
    Do While InStr(path, "  ") > 0
        path = Replace(path, "  ", " ")
    Loop
    parts = Split(path, " ")
    If UBound(parts) <> 5 And UBound(parts) <> 6 Then Refuse "This path is curved or contains more than one line."
    If parts(0) <> "M" Or parts(3) <> "L" Then Refuse "This motion uses an unsupported path."
    If UBound(parts) = 6 Then
        If parts(6) <> "E" Then Refuse "This motion uses an unsupported path."
    End If
    info.ax = NumberValue(parts(1))
    info.ay = NumberValue(parts(2))
    info.bx = NumberValue(parts(4))
    info.by = NumberValue(parts(5))
End Sub

Private Sub ReadFx(ByVal effectObj As Effect, ByRef info As TLEffectInfo)
    Dim part As AnimationBehavior
    If ParagraphTarget(effectObj) Then Refuse "Paragraph animations require Master view."
    If effectObj.EffectInformation.AfterEffect <> ppAfterEffectNothing Then Refuse "This slide uses an unsupported after-effect."
    With effectObj.Timing
        If .AutoReverse = msoTrue Or .RewindAtEnd = msoTrue Or .RepeatCount > 1 Or .RepeatDuration > 0 Then _
            Refuse "Repeating and reversing animations require Master view."
    End With
    Select Case effectObj.EffectType
        ' The native entrance/exit presets share their enum values. Their intermediate
        ' frames differ; at rest their ordinary whole-shape visibility is selected by Exit.
        ' Flash Once, Credits and Random Effects do not guarantee this endpoint.
        Case msoAnimEffectAppear To msoAnimEffectFade, msoAnimEffectPeek To msoAnimEffectZoom, _
             msoAnimEffectBoomerang To msoAnimEffectColorReveal, msoAnimEffectEaseIn To msoAnimEffectFold
            If effectObj.Exit = msoTrue Then info.kind = E_HIDE Else info.kind = E_SHOW
        Case msoAnimEffectGrowShrink
            ReadGrowShrink effectObj, info
        Case Else
            For Each part In effectObj.Behaviors
                If part.Type <> msoAnimTypeMotion Then Refuse "Timeline supports whole-object entrances, exits and straight motion."
                If Not info.motion Is Nothing Then Refuse "A compound motion path requires Master view."
                Set info.motion = part
            Next part
            If info.motion Is Nothing Then Refuse "This effect requires Master view."
            If info.motion.Additive = msoAnimAdditiveAddSum Or info.motion.Accumulate = msoAnimAccumulateAlways Then _
                Refuse "Additive and accumulating paths require Master view."
            With info.motion.Timing
                If .AutoReverse = msoTrue Or .RewindAtEnd = msoTrue Or .RepeatCount > 1 Or .RepeatDuration > 0 Then _
                    Refuse "Repeating and reversing paths require Master view."
            End With
            ReadPath info.motion.MotionEffect.Path, info
            info.teleport = (Abs(info.ax - info.bx) < 0.0000001 And Abs(info.ay - info.by) < 0.0000001)
            info.kind = E_MOVE
    End Select
End Sub

Private Sub ReadGrowShrink(ByVal effectObj As Effect, ByRef info As TLEffectInfo)
    Dim part As AnimationBehavior
    If effectObj.Behaviors.Count <> 1 Then Refuse "Compound scaling requires native preview."
    Set part = effectObj.Behaviors(1)
    If part.Type <> msoAnimTypeScale Then Refuse "Unexpected scaling behavior."
    If part.Additive = msoAnimAdditiveAddSum Or part.Accumulate = msoAnimAccumulateAlways Then _
        Refuse "Custom scaling composition requires native preview."
    With part.Timing
        If .RepeatCount > 1 Or .RepeatDuration > 0 Or .AutoReverse = msoTrue Or .RewindAtEnd = msoTrue Then _
            Refuse "Repeated scaling requires native preview."
    End With
    With part.ScaleEffect
        ' Mac PowerPoint returns 0/100 for the absent From/To fields of a
        ' native by-only Grow/Shrink. Custom absolute endpoints use a different model.
        If .FromX <> 0# Or .FromY <> 0# Or .ToX <> 100# Or .ToY <> 100# Then _
            Refuse "Absolute scaling endpoints require native preview."
        info.factorX = CDbl(.ByX) / 100#
        info.factorY = CDbl(.ByY) / 100#
    End With
    If info.factorX <= 0# Or info.factorY <= 0# Or info.factorX > 100# Or info.factorY > 100# Then _
        Refuse "This scaling uses an unsupported endpoint."
    info.kind = E_SCALE
End Sub

Private Function ScaleOffset(ByVal original As Double, ByVal factor As Double) As Double
    ' A PowerPoint Grow/Shrink keeps the object's centre fixed.
    ScaleOffset = original * (1# - factor) / 2#
End Function

Private Sub LimitObject(ByRef item As TLObject, ByVal frame As Long, Optional ByVal appearanceOnly As Boolean = False)
    If Not item.limited Or frame < item.approximateFrom Then item.approximateFrom = frame
    item.limited = True
    If Not appearanceOnly Then item.editable = False
End Sub

' A pure color behavior needs a preview warning, but it leaves both the
' shape's position and its visibility intact. Keep geometry edits available.
Private Function ColorOnlyEffect(ByVal e As Effect) As Boolean
    Dim behavior As AnimationBehavior, sawColor As Boolean, nativeColorPreset As Boolean
    On Error GoTo Unknown
    If e.Exit = msoTrue Or e.EffectInformation.AfterEffect <> ppAfterEffectNothing Then Exit Function
    Select Case e.EffectType
        Case msoAnimEffectChangeFillColor, msoAnimEffectChangeFontColor, msoAnimEffectChangeLineColor
            nativeColorPreset = True
    End Select
    For Each behavior In e.Behaviors
        Select Case behavior.Type
            Case msoAnimTypeColor
                sawColor = True
            Case msoAnimTypeSet
                ' Office includes fill.type and fill.on setters in Change Fill Color.
                If Not nativeColorPreset Then Exit Function
                If Not ColorPresetSetter(behavior) Then Exit Function
            Case Else
                Exit Function
        End Select
    Next behavior
    ColorOnlyEffect = sawColor
Unknown:
End Function

Private Function ColorPresetSetter(ByVal behavior As AnimationBehavior) As Boolean
    Dim prop As Long
    On Error GoTo Unmapped
    prop = behavior.SetEffect.Property
    ' The Office shape-style properties start at 1000. The lower IDs include
    ' visibility and geometry, which a customized preset might also target.
    ColorPresetSetter = (prop >= 1000)
    Exit Function
Unmapped:
    ' PowerPoint for Mac cannot map the fill.type setter of its own preset.
    ColorPresetSetter = True
End Function

Private Function ReadPreviewFx(ByVal e As Effect, ByRef info As TLEffectInfo) As Boolean
    On Error GoTo Partial
    ReadFx e, info
    ReadPreviewFx = True
    Exit Function
Partial:
    ' ReadFx may already have seen one behavior before another made this effect
    ' unsupported. Never hand a partially read native path to the move planner.
    Set info.motion = Nothing
    info.kind = E_PARTIAL
    info.appearanceOnly = ColorOnlyEffect(e)
End Function

Private Function FirstApproximateState(ByVal e As Effect, ByVal frame As Long) As Long
    ' An entrance can change visibility before its own click, including partial text
    ' builds. Emphasis, media and motion begin affecting the view at their click.
    If e.EffectType >= msoAnimEffectChangeFillColor Or e.Exit = msoTrue Then FirstApproximateState = frame
End Function

Private Function ObjectIndex(ByVal lookup As Collection, ByVal nativeId As Long) As Long
    On Error Resume Next
    ObjectIndex = CLng(lookup.Item("S" & CStr(nativeId)))
    On Error GoTo 0
End Function

Private Function HasLogicalKey(ByVal keys As Collection, ByVal value As String) As Boolean
    On Error Resume Next
    HasLogicalKey = CBool(keys.Item("K" & value))
End Function

Private Sub IndexGroupMembers(ByVal group As Shape, ByVal rootIndex As Long, ByVal ids As Collection)
    Dim child As Shape, i As Long
    For i = 1 To group.GroupItems.Count
        Set child = group.GroupItems(i)
        ids.Add rootIndex, "S" & CStr(child.Id)
        If child.Type = msoGroup Then IndexGroupMembers child, rootIndex, ids
    Next i
End Sub

Private Sub InspectShape(ByVal obj As Shape, ByRef item As TLObject, ByRef h As Double)
    Set item.obj = obj
    item.nativeId = obj.Id
    item.frame = CLng(Val(obj.Tags("FLOW_FRAME")))
    item.logicalKey = obj.Tags("FLOW_OBJECT")
    item.marker = (obj.Tags("FLOW_CLICK_MARKER") = "1")
    item.originX = obj.Left
    item.originY = obj.Top
    item.wid = obj.Width
    item.ht = obj.Height
    item.z = obj.ZOrderPosition
    item.physicalVisible = (obj.Visible <> msoFalse)
    item.editable = EditableShape(obj) And Not item.marker
    AddHash h, CStr(item.nativeId) & "/" & obj.Name & "/" & CStr(item.frame) & "/" & item.logicalKey & "/" & CStr(item.z)
    AddHash h, Num(item.originX) & "/" & Num(item.originY) & "/" & Num(item.wid) & "/" & Num(item.ht) & "/" & Num(obj.Rotation) & "/" & CStr(item.physicalVisible)
    AddHash h, obj.Tags("FLOW_END_X") & "/" & obj.Tags("FLOW_END_Y") & "/" & obj.Tags("FLOW_VISIBLE")
    If obj.HasTextFrame = msoTrue Then
        If obj.TextFrame.HasText = msoTrue Then AddHash h, obj.TextFrame.TextRange.Text
    End If
End Sub

Private Sub ReadScene(ByRef m As TLModel)
    If Presentations.Count = 0 Or Windows.Count = 0 Then Refuse "Open a slide in PowerPoint."
    If ActiveWindow.ViewType <> ppViewNormal And ActiveWindow.ViewType <> ppViewSlide Then Refuse "Switch PowerPoint to Normal view."
    ReadPage m, ActivePresentation, ActiveWindow.View.Slide, False
End Sub

Private Sub ReadPage(ByRef m As TLModel, ByVal doc As Presentation, ByVal page As Slide, ByVal forPDF As Boolean)
    Dim ids As New Collection, members As New Collection, locked As New Collection, seq As Sequence, e As Effect, i As Long, j As Long, k As Long
    Dim h As Double, currentStep As Long, objectNo As Long, x As Double, y As Double, checkOrigin As Boolean
    Dim index As Long, frame As Long
    Set m.doc = doc
    Set m.page = page
    m.managed = (Len(m.page.Tags("FLOW_RESULT")) > 0)
    m.wid = m.doc.PageSetup.SlideWidth
    m.ht = m.doc.PageSetup.SlideHeight
    m.title = m.doc.Name & "  /  Slide " & CStr(m.page.SlideIndex)
    m.bg = BackgroundRGB(m.page)
    m.nShapes = m.page.Shapes.Count
    ReDim m.items(0 To m.nShapes)
    If m.page.TimeLine.InteractiveSequences.Count > 0 And Not forPDF Then Refuse "Object-triggered animations require Master view."
    Set seq = m.page.TimeLine.MainSequence
    m.nEffects = seq.Count
    ReDim m.fx(0 To m.nEffects)
    h = 370177#
    AddHash h, m.doc.FullName
    AddHash h, CStr(m.page.SlideID) & "/" & Num(m.wid) & "/" & Num(m.ht) & "/" & m.bg
    For i = 1 To m.nShapes
        InspectShape m.page.Shapes(i), m.items(i), h
        ids.Add i, "S" & CStr(m.items(i).nativeId)
        If m.items(i).obj.Type = msoGroup Then IndexGroupMembers m.items(i).obj, i, members
    Next i
    For i = 1 To m.nEffects
        Set e = seq.Item(i)
        Select Case e.Timing.TriggerType
            Case msoAnimTriggerOnPageClick
                currentStep = currentStep + 1
            Case msoAnimTriggerAfterPrevious, msoAnimTriggerWithPrevious
                If currentStep = 0 And Not forPDF Then Refuse "Animations starting automatically on slide entry require Master view."
            Case Else
                Refuse "This slide contains an unsupported animation trigger."
        End Select
        index = ObjectIndex(ids, e.Shape.Id)
        If index = 0 Then
            index = ObjectIndex(members, e.Shape.Id)
            If index = 0 Then Refuse "PowerPoint could not identify the object targeted by this animation."
            m.fx(i).kind = E_PARTIAL
        Else
            Call ReadPreviewFx(e, m.fx(i))
        End If
        m.fx(i).item = index
        m.fx(i).stepNo = currentStep
        If m.fx(i).kind = E_PARTIAL Then LimitObject m.items(index), FirstApproximateState(e, currentStep), m.fx(i).appearanceOnly
        If m.managed And e.Timing.TriggerType = msoAnimTriggerOnPageClick Then
            ' Managed transitions hide the old frame or reveal the next one.
            ' Replacing a click while keeping the same total can also break
            ' that correspondence. Preserve the tags and use native editing.
            If Not m.items(index).marker Then
                m.managed = (m.fx(i).kind = E_HIDE And m.items(index).frame = currentStep) Or _
                            (m.fx(i).kind = E_SHOW And m.items(index).frame = currentStep + 1)
            End If
        End If
        If m.items(index).firstKind = 0 Then m.items(index).firstKind = m.fx(i).kind
        AddHash h, ClickSignature(e)
        AddHash h, CStr(index) & "/" & CStr(currentStep) & "/" & CStr(m.fx(i).kind) & "/" & CStr(e.Timing.TriggerType) & "/" & Num(e.Timing.Duration)
        Select Case m.fx(i).kind
            Case E_MOVE: AddHash h, m.fx(i).motion.MotionEffect.Path
            Case E_SCALE: AddHash h, Num(m.fx(i).factorX) & "/" & Num(m.fx(i).factorY)
        End Select
    Next i
    m.steps = currentStep
    ' Native edits can add or remove clicks from a slide made by the legacy
    ' state-copy editor. Its live animation sequence then defines the states.
    If m.managed Then m.managed = (CLng(Val(m.page.Tags("FLOW_STATE_COUNT"))) = m.steps + 1)
    If (CDbl(m.steps) + 1) * (CDbl(m.nShapes) + 1) > 1000000# Then Refuse "This slide is too large for a timeline preview."
    ReDim m.poses(0 To m.steps, 0 To m.nShapes)
    For i = 1 To m.nShapes
        m.poses(0, i).x = m.items(i).originX
        m.poses(0, i).y = m.items(i).originY
        m.poses(0, i).scaleX = 1#
        m.poses(0, i).scaleY = 1#
        m.poses(0, i).shown = m.items(i).physicalVisible And (m.items(i).firstKind <> E_SHOW)
    Next i
    k = 1
    For frame = 0 To m.steps
        If frame > 0 Then
            For j = 1 To m.nShapes
                m.poses(frame, j).x = m.poses(frame - 1, j).x
                m.poses(frame, j).y = m.poses(frame - 1, j).y
                m.poses(frame, j).shown = m.poses(frame - 1, j).shown
                m.poses(frame, j).scaleX = m.poses(frame - 1, j).scaleX
                m.poses(frame, j).scaleY = m.poses(frame - 1, j).scaleY
            Next j
        End If
        Do While k <= m.nEffects
            If m.fx(k).stepNo <> frame Then Exit Do
            objectNo = m.fx(k).item
            Select Case m.fx(k).kind
                Case E_SHOW
                    m.poses(frame, objectNo).shown = m.items(objectNo).physicalVisible
                Case E_HIDE
                    m.poses(frame, objectNo).shown = False
                Case E_SCALE
                    With m.poses(frame, objectNo)
                        If .scaleX * m.fx(k).factorX > 100# Or .scaleY * m.fx(k).factorY > 100# Then
                            LimitObject m.items(objectNo), frame
                        Else
                            .scaleX = .scaleX * m.fx(k).factorX
                            .scaleY = .scaleY * m.fx(k).factorY
                        End If
                    End With
                Case E_MOVE
                    If m.poses(frame, objectNo).motionIndex <> 0 Then LimitObject m.items(objectNo), frame
                    x = m.items(objectNo).originX + m.fx(k).ax * m.wid
                    y = m.items(objectNo).originY + m.fx(k).ay * m.ht
                    checkOrigin = Not (m.managed And m.items(objectNo).frame = frame + 1)
                    If frame > 0 Then checkOrigin = checkOrigin Or m.poses(frame - 1, objectNo).shown
                    If Not m.fx(k).teleport And checkOrigin Then
                        If Abs(x - m.poses(frame, objectNo).x) > 0.15 Or Abs(y - m.poses(frame, objectNo).y) > 0.15 Then LimitObject m.items(objectNo), frame
                    End If
                    m.poses(frame, objectNo).x = m.items(objectNo).originX + m.fx(k).bx * m.wid
                    m.poses(frame, objectNo).y = m.items(objectNo).originY + m.fx(k).by * m.ht
                    m.poses(frame, objectNo).motionIndex = k
            End Select
            k = k + 1
        Loop
    Next frame
    If m.managed Then
        ' Moving one legacy object can rewrite another physical copy of the same
        ' logical object. Keep all of its copies out of that planning path.
        For i = 1 To m.nShapes
            With m.items(i)
                If .frame = m.steps + 1 And (m.poses(m.steps, i).scaleX <> 1# Or m.poses(m.steps, i).scaleY <> 1#) Then m.nativeAppend = True
                If .limited And .frame > 0 And .logicalKey <> "" Then
                    If Not .editable And Not HasLogicalKey(locked, .logicalKey) Then locked.Add True, "K" & .logicalKey
                    If .frame = m.steps + 1 Then m.nativeAppend = True
                End If
            End With
        Next i
        If locked.Count > 0 Then
            For i = 1 To m.nShapes
                If m.items(i).frame > 0 And HasLogicalKey(locked, m.items(i).logicalKey) Then m.items(i).editable = False
            Next i
        End If
    End If
    m.token = CStr(m.page.SlideID) & "-" & Hex$(CLng(h))
End Sub

Private Function Failure(ByVal message As String) As String
    If Len(message) = 0 Then message = "PowerPoint returned an unspecified timeline error."
    Failure = "ERROR" & vbTab & CleanField(message)
End Function

Public Function TLScene() As String
    Dim m As TLModel
    On Error GoTo Failed
    ReadScene m
    TLScene = SceneRecords(m)
    RememberInsertBaseline m
    Exit Function
Failed:
    TLScene = Failure(Err.Description)
End Function

' A PDF reads a windowless snapshot. Keep the live canvas and insertion watch
' tied to their current slide and use the same settled poses as the editor.
Public Function TLSceneForPDF(ByVal doc As Presentation, ByVal page As Slide) As String
    Dim m As TLModel
    ReadPage m, doc, page, True
    TLSceneForPDF = SceneRecords(m)
End Function

Private Function SceneRecords(ByRef m As TLModel) As String
    Dim lines() As String, i As Long, k As Long, n As Long, canMove As Boolean
    Dim affected As Long, firstName As String
    ReDim lines(0 To (m.steps + 1) * (m.nShapes + 1))
    lines(0) = Join(Array("SCENE", m.token, Num(m.wid), Num(m.ht), CStr(m.steps), CleanField(m.title), m.bg), vbTab)
    For k = 0 To m.steps
        For i = 1 To m.nShapes
            If m.poses(k, i).shown And Not m.items(i).marker Then
                canMove = m.items(i).editable And (m.doc.ReadOnly <> msoTrue)
                If m.managed And m.items(i).frame > 0 Then canMove = canMove And (m.items(i).frame = k + 1) And Len(m.items(i).logicalKey) > 0
                n = n + 1
                ' Shapes(i) is in back-to-front order. ZOrderPosition can include
                ' group children, so it is not an index into the top-level Shapes.
                lines(n) = Join(Array("SHAPE", CStr(k), CStr(m.items(i).nativeId), Num(m.poses(k, i).x + ScaleOffset(m.items(i).wid, m.poses(k, i).scaleX)), _
                    Num(m.poses(k, i).y + ScaleOffset(m.items(i).ht, m.poses(k, i).scaleY)), _
                    Num(m.items(i).wid * m.poses(k, i).scaleX), Num(m.items(i).ht * m.poses(k, i).scaleY), CStr(i), _
                    CleanField(m.items(i).obj.Name), IIf(canMove, "1", "0")), vbTab)
                If m.managed And m.items(i).frame > 0 And Len(m.items(i).logicalKey) > 0 Then _
                    lines(n) = lines(n) & vbTab & CleanField(m.items(i).logicalKey)
            End If
        Next i
    Next k
    ' All SHAPE records precede notices so the sequential artwork renderer can
    ' keep advancing by state without loading a second copy of the scene.
    For k = 0 To m.steps
        affected = 0
        For i = 1 To m.nShapes
            With m.items(i)
                If .limited And k >= .approximateFrom And .physicalVisible And Not .marker Then
                    affected = affected + 1
                    If affected = 1 Then firstName = CleanField(.obj.Name)
                End If
            End With
        Next i
        If affected > 0 Then
            n = n + 1
            If affected = 1 Then
                lines(n) = "NOTICE" & vbTab & CStr(k) & vbTab & "Approximate preview for " & firstName & ". PowerPoint plays its full animation."
            Else
                lines(n) = "NOTICE" & vbTab & CStr(k) & vbTab & "Approximate preview for " & CStr(affected) & " animated objects. PowerPoint plays their full animations."
            End If
        End If
    Next k
    ReDim Preserve lines(0 To n)
    SceneRecords = Join(lines, vbLf)
End Function

Public Function TLStamp() As String
    Dim m As TLModel
    On Error GoTo Failed
    ReadScene m
    TLStamp = m.token
    Exit Function
Failed:
    TLStamp = Failure(Err.Description)
End Function

' Pick by the projected object's identity. Its source geometry may be elsewhere,
' or underneath another shape, after a path or a scale animation.
Public Sub TLSelectVisible(ByVal ticket As String, ByVal token As String, ByVal frame As Long, ByVal shapeID As Long)
    Dim m As TLModel, i As Long
    If Len(ticket) = 0 Or ticket <> insertTicket Then Refuse "The selected state changed."
    ReadScene m
    If m.token <> token Or frame < 0 Or frame > m.steps Then Refuse "The slide changed. Select the state again."
    If ResolvedInsertFrame(m.page.TimeLine.MainSequence) <> frame Then Refuse "The selected click changed."
    If shapeID = 0 Then
        Select Case ActiveWindow.Selection.Type
            Case ppSelectionShapes, ppSelectionText: ActiveWindow.Selection.Unselect
        End Select
        Exit Sub
    End If
    For i = 1 To m.nShapes
        If m.items(i).nativeId = shapeID And m.poses(frame, i).shown And Not m.items(i).marker Then
            m.items(i).obj.Select msoTrue
            Exit Sub
        End If
    Next i
    Refuse "That object is no longer visible at this click."
End Sub

Private Sub BeginUndoGroup()
    ' Some Mac releases do not expose this optional method in their type library.
    Dim hostApp As Object
    On Error Resume Next
    Set hostApp = Application
    hostApp.StartNewUndoEntry
    On Error GoTo 0
End Sub

Private Function HostFailure(ByVal operation As String, ByVal code As Long, ByVal details As String) As String
    If code = vbObjectError + 3201 And Len(details) > 0 Then
        HostFailure = details
    Else
        HostFailure = operation & " (PowerPoint " & CStr(code) & ")"
        If Len(details) > 0 Then HostFailure = HostFailure & ". " & details
    End If
End Function

Private Function PathCoordinate(ByVal value As Double) As String
    PathCoordinate = Replace$(Format$(value, "0.00000000"), Mid$(CStr(0.5), 2, 1), ".")
End Function

Private Function LinePath(ByVal ax As Double, ByVal ay As Double, ByVal bx As Double, ByVal by As Double) As String
    LinePath = "M " & PathCoordinate(ax) & " " & PathCoordinate(ay) & " L " & PathCoordinate(bx) & " " & PathCoordinate(by) & " E"
End Function

Private Sub AddPosition(ByRef plan() As TLChange, ByRef count As Long, ByRef item As TLObject, ByVal x As Double, ByVal y As Double)
    If Abs(item.originX - x) < 0.0001 And Abs(item.originY - y) < 0.0001 Then Exit Sub
    count = count + 1
    With plan(count)
        .kind = C_POSITION
        Set .obj = item.obj
        .oldX = item.originX
        .oldY = item.originY
        .newX = x
        .newY = y
    End With
End Sub

Private Sub AddTag(ByRef plan() As TLChange, ByRef count As Long, ByVal obj As Shape, ByVal attr As String, ByVal value As String)
    If obj.Tags(attr) = value Then Exit Sub
    count = count + 1
    With plan(count)
        .kind = C_TAG
        Set .obj = obj
        .attr = attr
        .oldVal = obj.Tags(attr)
        .newVal = value
    End With
End Sub

Private Sub PlanLine(ByRef m As TLModel, ByVal i As Long, ByVal frame As Long, _
        ByVal baseX As Double, ByVal baseY As Double, ByVal fromX As Double, ByVal fromY As Double, _
        ByVal toX As Double, ByVal toY As Double, ByRef plan() As TLChange, ByRef count As Long, _
        Optional ByVal moveStyle As String = "", Optional ByVal enteringCopy As Boolean = False)
    Dim effectNo As Long, ax As Double, ay As Double, bx As Double, by As Double, jump As Boolean, formerlyJump As Boolean, k As Long
    effectNo = m.poses(frame, i).motionIndex
    ax = (fromX - baseX) / m.wid
    ay = (fromY - baseY) / m.ht
    bx = (toX - baseX) / m.wid
    by = (toY - baseY) / m.ht
    If effectNo > 0 Then formerlyJump = m.fx(effectNo).teleport
    jump = (moveStyle = "teleport") Or (formerlyJump And moveStyle <> "path")
    ' A zero-length path at the destination jumps on its first frame, on hosts
    ' that clamp animation durations as well as those that accept zero.
    If jump Then
        ax = bx
        ay = by
    End If
    If effectNo > 0 Then
        With m.fx(effectNo)
            If Abs(.ax - ax) < 0.0000005 And Abs(.ay - ay) < 0.0000005 And _
               Abs(.bx - bx) < 0.0000005 And Abs(.by - by) < 0.0000005 Then Exit Sub
        End With
        count = count + 1
        plan(count).kind = C_PATH
        Set plan(count).motion = m.fx(effectNo).motion
        plan(count).oldVal = m.fx(effectNo).motion.MotionEffect.Path
        If moveStyle <> "" And jump <> formerlyJump Then
            Set plan(count).timingEffect = m.page.TimeLine.MainSequence(effectNo)
            plan(count).oldDuration = plan(count).timingEffect.Timing.Duration
            If jump Then plan(count).newDuration = JUMP_DURATION Else plan(count).newDuration = 0.5!
        End If
    Else
        If Abs(toX - fromX) < TOL And Abs(toY - fromY) < TOL Then
            If Not enteringCopy Or (Abs(toX - baseX) < TOL And Abs(toY - baseY) < TOL) Then Exit Sub
            jump = True
        End If
        count = count + 1
        plan(count).kind = C_INSERT
        If Not m.poses(frame - 1, i).shown Then
            For k = 1 To m.nEffects
                If m.fx(k).stepNo = frame And m.fx(k).item = i And m.fx(k).kind = E_SHOW Then
                    Set plan(count).entrance = m.page.TimeLine.MainSequence(k)
                    Exit For
                End If
            Next k
        End If
    End If
    Set plan(count).obj = m.items(i).obj
    plan(count).stepNo = frame
    plan(count).newVal = LinePath(ax, ay, bx, by)
    plan(count).teleport = jump
End Sub

Private Sub PlanNative(ByRef m As TLModel, ByVal i As Long, ByVal frame As Long, ByVal x As Double, _
        ByVal y As Double, ByRef plan() As TLChange, ByRef count As Long, ByVal moveStyle As String)
    Dim px() As Double, py() As Double, k As Long, incomingStyle As String
    ReDim px(0 To m.steps)
    ReDim py(0 To m.steps)
    For k = 0 To m.steps
        px(k) = m.poses(k, i).x
        py(k) = m.poses(k, i).y
    Next k
    px(frame) = x
    py(frame) = y
    incomingStyle = moveStyle
    If frame = 0 Then
        AddPosition plan, count, m.items(i), x, y
    ElseIf Not m.poses(frame - 1, i).shown Then
        ' Place an entering object at the chosen spot on its entrance. Keep
        ' its physical base and the paths belonging to earlier clicks intact.
        k = m.poses(frame, i).motionIndex
        If k = 0 Then
            incomingStyle = "teleport"
        ElseIf m.fx(k).teleport Then
            incomingStyle = "teleport"
        End If
    End If
    ' Inherit the edited position across clicks devoted to other objects or
    ' properties. The next authored path retains its existing destination.
    For k = frame + 1 To m.steps
        If m.poses(k, i).motionIndex <> 0 Then Exit For
        px(k) = x
        py(k) = y
    Next k
    For k = 1 To m.steps
        If k >= frame Then
            PlanLine m, i, k, px(0), py(0), px(k - 1), py(k - 1), px(k), py(k), plan, count, IIf(k = frame, incomingStyle, "")
            If frame > 0 And k > frame And m.poses(k, i).motionIndex > 0 Then Exit For
        End If
    Next k
End Sub

Private Function LogicalObject(ByRef m As TLModel, ByVal frame As Long, ByVal key As String) As Long
    Dim i As Long
    For i = 1 To m.nShapes
        If m.items(i).frame = frame + 1 And m.items(i).logicalKey = key Then
            If LogicalObject <> 0 Then Refuse "Two shapes claim the same state identity."
            LogicalObject = i
        End If
    Next i
End Function

Private Sub NoForeignMotions(ByRef m As TLModel, ByVal i As Long, ByVal frame As Long)
    Dim k As Long
    For k = 1 To m.steps
        If k <> frame And m.poses(k, i).motionIndex > 0 Then _
            Refuse "This generated state copy has an additional motion path. Use Master to edit it."
    Next k
End Sub

Private Sub PlanManaged(ByRef m As TLModel, ByVal i As Long, ByVal frame As Long, ByVal x As Double, _
        ByVal y As Double, ByRef plan() As TLChange, ByRef count As Long, ByVal moveStyle As String)
    Dim prev As Long, following As Long, key As String
    Dim originX As Double, originY As Double, nextX As Double, nextY As Double
    key = m.items(i).logicalKey
    If key = "" Or m.items(i).frame <> frame + 1 Then Refuse "This shape is outside the stored state. Use Master to edit it."
    If LogicalObject(m, frame, key) <> i Then Refuse "This shape's state identity changed."
    NoForeignMotions m, i, frame
    If frame > 0 Then
        prev = LogicalObject(m, frame - 1, key)
        If prev > 0 Then
            If Not m.poses(frame - 1, prev).shown Then prev = 0
        End If
    End If
    If prev > 0 Then
        originX = m.poses(frame - 1, prev).x
        originY = m.poses(frame - 1, prev).y
        PlanLine m, i, frame, m.items(i).originX, m.items(i).originY, originX, originY, x, y, plan, count, moveStyle, True
    ElseIf frame = 0 Then
        AddPosition plan, count, m.items(i), x, y
    Else
        PlanLine m, i, frame, m.items(i).originX, m.items(i).originY, m.items(i).originX, m.items(i).originY, x, y, plan, count, "teleport"
    End If
    If frame < m.steps Then
        following = LogicalObject(m, frame + 1, key)
        If following > 0 Then
            If m.poses(frame + 1, following).shown Then
                NoForeignMotions m, following, frame + 1
                nextX = m.poses(frame + 1, following).x
                nextY = m.poses(frame + 1, following).y
                PlanLine m, following, frame + 1, m.items(following).originX, m.items(following).originY, x, y, nextX, nextY, plan, count, "", True
            End If
        End If
    End If
    AddTag plan, count, m.items(i).obj, "FLOW_END_X", CStr(CLng(x * 1000#))
    AddTag plan, count, m.items(i).obj, "FLOW_END_Y", CStr(CLng(y * 1000#))
End Sub

Private Function NextClickIndex(ByVal seq As Sequence, ByVal targetStep As Long) As Long
    Dim i As Long, stepNo As Long
    For i = 1 To seq.Count
        If seq(i).Timing.TriggerType = msoAnimTriggerOnPageClick Then stepNo = stepNo + 1
        If stepNo > targetStep Then
            NextClickIndex = i
            Exit For
        End If
    Next i
    If targetStep < 0 Or stepNo < targetStep Then Refuse "The click group changed while applying this edit."
End Function

Private Function CreateAtBoundary(ByVal seq As Sequence, ByVal obj As Shape, ByVal preset As Long, _
        ByVal trigger As MsoAnimTriggerType, ByVal before As Long, ByRef created As Effect) As Boolean
    Dim boundary As Effect
    If before > 0 Then Set boundary = seq(before)
    Set created = seq.AddEffect(obj, preset, msoAnimateLevelNone, trigger)
    ' PowerPoint for Mac accepts AddEffect's Index argument but can silently
    ' append anyway. Place the actual effect, retaining its undo/rollback handle.
    If before > 0 Then
        If created.Index <> before Then created.MoveBefore boundary
        If created.Index <> before Then Refuse "PowerPoint could not place the animation in the selected click."
    End If
    CreateAtBoundary = True
End Function

Private Sub InsertLine(ByRef m As TLModel, ByRef change As TLChange)
    Dim seq As Sequence, before As Long, behavior As AnimationBehavior, millis As Long, entranceMillis As Long
    Set seq = m.page.TimeLine.MainSequence
    before = NextClickIndex(seq, change.stepNo)
    If Not change.entrance Is Nothing Then
        ' Start alongside the entrance even when a later After Previous effect
        ' belongs to this click. Resolve the live index after earlier inserts.
        before = change.entrance.Index + 1
        If before > seq.Count Then before = 0
    End If
    Call CreateAtBoundary(seq, change.obj, msoAnimEffectPathRight, msoAnimTriggerWithPrevious, before, change.created)
    For Each behavior In change.created.Behaviors
        If behavior.Type = msoAnimTypeMotion Then
            behavior.MotionEffect.Path = change.newVal
            If m.managed Then millis = CLng(Val(m.page.Tags("FLOW_DURATION_" & CStr(change.stepNo + 1))))
            If millis < 1 Or millis > 600000 Then millis = 500
            If change.teleport Then millis = CLng(JUMP_DURATION * 1000#)
            If change.teleport And Not change.entrance Is Nothing Then
                ' Parallel effects share a timing block. A placement must not
                ' extend a 1 ms Appear and delay the next After Previous effect.
                entranceMillis = CLng(change.entrance.Timing.Duration * 1000#)
                If entranceMillis < 1 Then entranceMillis = 1
                If entranceMillis < millis Then millis = entranceMillis
            End If
            change.created.Timing.Duration = CSng(millis) / 1000!
            Exit Sub
        End If
    Next behavior
    Refuse "PowerPoint could not create a native motion path for this click."
End Sub

Private Function IsEntrance(ByVal fx As Effect) As Boolean
    IsEntrance = fx.EffectType >= msoAnimEffectAppear And fx.EffectType <= msoAnimEffectFold And fx.Exit <> msoTrue
End Function

' Ignore the newly added effect while locating the original click. A replacement
' occupies the same slot so paths and After Previous effects retain their order.
Private Sub PlaceEntrance(ByVal seq As Sequence, ByVal added As Effect, ByVal frame As Long)
    Dim fx As Effect, previous As Effect, boundary As Effect, originalNext As Effect
    Dim originalTrigger As MsoAnimTriggerType, trigger As MsoAnimTriggerType
    Dim i As Long, stepNo As Long, entrances As Long, atClick As Boolean, moved As Boolean
    Dim originalIndex As Long, changedTrigger As Boolean, detail As String
    originalIndex = added.Index
    originalTrigger = added.Timing.TriggerType
    If originalIndex < seq.Count Then Set originalNext = seq(originalIndex + 1)
    For i = 1 To seq.Count
        If i <> originalIndex Then
            Set fx = seq(i)
            If fx.Timing.TriggerType = msoAnimTriggerOnPageClick Then stepNo = stepNo + 1
            If stepNo > frame Then
                If boundary Is Nothing Then Set boundary = fx
                Exit For
            End If
            If stepNo = frame Then
                atClick = True
                If originalTrigger = msoAnimTriggerOnPageClick And fx.Timing.TriggerType = msoAnimTriggerAfterPrevious Then
                    If boundary Is Nothing Then Set boundary = fx
                End If
                If fx.Shape.Id = added.Shape.Id And IsEntrance(fx) Then
                    If Not ParagraphTarget(fx) And Not ParagraphTarget(added) Then
                        entrances = entrances + 1
                        Set previous = fx
                    End If
                End If
            End If
        End If
    Next i
    If Not atClick Then Refuse "The click selected for the entrance no longer exists."
    trigger = originalTrigger
    If trigger = msoAnimTriggerOnPageClick Then trigger = msoAnimTriggerWithPrevious
    If entrances = 1 Then
        Set boundary = previous
        If originalTrigger = msoAnimTriggerOnPageClick Or previous.Timing.TriggerType = msoAnimTriggerOnPageClick Then trigger = previous.Timing.TriggerType
    End If
    On Error GoTo Restore
    If Not boundary Is Nothing Then
        If added.Index + 1 <> boundary.Index Then
            moved = True
            added.MoveBefore boundary
            If added.Index + 1 <> boundary.Index Then Refuse "PowerPoint could not place the entrance at the selected click."
        End If
    ElseIf added.Index <> seq.Count Then
        moved = True
        added.MoveTo seq.Count
        If added.Index <> seq.Count Then Refuse "PowerPoint could not place the entrance at the selected click."
    End If
    If added.Timing.TriggerType <> trigger Then
        changedTrigger = True
        added.Timing.TriggerType = trigger
    End If
    If added.Timing.TriggerType <> trigger Then Refuse "PowerPoint did not retain the entrance timing."
    ' Delete only after the replacement has the requested slot and trigger.
    If entrances = 1 Then previous.Delete
    Exit Sub
Restore:
    detail = Err.Description
    On Error Resume Next
    If moved Then
        If originalNext Is Nothing Then added.MoveTo seq.Count Else added.MoveBefore originalNext
    End If
    If changedTrigger Or moved Then added.Timing.TriggerType = originalTrigger
    On Error GoTo 0
    Refuse detail
End Sub

Private Sub InsertEffect(ByVal page As Slide, ByRef change As TLChange)
    Dim seq As Sequence, before As Long, trigger As MsoAnimTriggerType
    Set seq = page.TimeLine.MainSequence
    If change.currentEntrance Then
        Set change.created = seq.AddEffect(change.obj, change.preset, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
        If Not IsEntrance(change.created) Or change.created.EffectType <> change.preset Then Refuse "PowerPoint could not create this entrance."
        PlaceEntrance seq, change.created, change.stepNo
        Exit Sub
    End If
    before = NextClickIndex(seq, change.stepNo)
    If change.newClick Then
        trigger = msoAnimTriggerOnPageClick
    Else
        If change.stepNo < 1 Then Refuse "Choose a presenter click for this shortcut."
        If change.afterPrevious Then trigger = msoAnimTriggerAfterPrevious Else trigger = msoAnimTriggerWithPrevious
    End If
    Call CreateAtBoundary(seq, change.obj, change.preset, trigger, before, change.created)
    If change.isExit Then change.created.Exit = msoTrue
    If (change.created.Exit = msoTrue) <> change.isExit Or change.created.EffectType <> change.preset Then _
        Refuse "PowerPoint does not support this animation on the selected object."
    If change.created.Timing.TriggerType <> trigger Then Refuse "PowerPoint could not use the requested click timing."
End Sub

Private Sub ApplyChanges(ByRef m As TLModel, ByRef plan() As TLChange, ByVal count As Long)
    Dim i As Long, done As Long, message As String, restoreProblem As Boolean
    Dim code As Long, details As String
    If count = 0 Then Exit Sub
    On Error GoTo Rollback
    BeginUndoGroup
    For i = 1 To count
        done = i
        With plan(i)
            Select Case .kind
                Case C_POSITION
                    .obj.Left = CSng(.newX)
                    .obj.Top = CSng(.newY)
                Case C_PATH
                    .motion.MotionEffect.Path = .newVal
                    If Not .timingEffect Is Nothing Then .timingEffect.Timing.Duration = .newDuration
                Case C_INSERT
                    InsertLine m, plan(i)
                Case C_EFFECT
                    InsertEffect m.page, plan(i)
                Case C_REMOVE_DRAG
                    ' Deletion is the final operation, after every fallible
                    ' path adjustment and creation of the requested exit.
                    .timingEffect.Delete
                Case C_TAG
                    If Len(.newVal) > 0 Then .obj.Tags.Add .attr, .newVal Else .obj.Tags.Delete .attr
            End Select
        End With
    Next i
    Exit Sub
Rollback:
    code = Err.Number
    details = Err.Description
    message = HostFailure("Applying animation change " & CStr(done), code, details)
    On Error Resume Next
    For i = done To 1 Step -1
        Err.Clear
        With plan(i)
            Select Case .kind
                Case C_POSITION
                    .obj.Left = CSng(.oldX)
                    .obj.Top = CSng(.oldY)
                Case C_PATH
                    .motion.MotionEffect.Path = .oldVal
                    If Not .timingEffect Is Nothing Then .timingEffect.Timing.Duration = .oldDuration
                Case C_INSERT, C_EFFECT
                    If Not .created Is Nothing Then .created.Delete
                Case C_TAG
                    If Len(.oldVal) > 0 Then .obj.Tags.Add .attr, .oldVal Else .obj.Tags.Delete .attr
            End Select
        End With
        If Err.Number <> 0 Then restoreProblem = True
    Next i
    On Error GoTo 0
    If restoreProblem Then message = message & " PowerPoint could not fully roll back the edit. Use Undo before saving."
    Refuse message
End Sub

Private Function DragSignature(ByVal fx As Effect) As String
    Dim motion As AnimationBehavior
    If fx.Behaviors.Count <> 1 Then Exit Function
    Set motion = fx.Behaviors(1)
    If motion.Type <> msoAnimTypeMotion Then Exit Function
    With fx.Timing
        DragSignature = fx.EffectType & "/" & fx.Exit & "/" & .TriggerType & "/" & Num(.Duration) & "/" & _
            Num(.TriggerDelayTime) & "/" & Num(.Accelerate) & "/" & Num(.Decelerate) & "/" & motion.MotionEffect.Path
    End With
End Function

Private Function DragAnchor(ByRef m As TLModel, ByVal effectNo As Long) As Effect
    Dim i As Long
    For i = effectNo To 1 Step -1
        If m.page.TimeLine.MainSequence(i).Timing.TriggerType = msoAnimTriggerOnPageClick Then
            Set DragAnchor = m.page.TimeLine.MainSequence(i)
            Exit Function
        End If
    Next i
End Function

Public Sub TLReleaseDragHistory(ByVal closedDocument As Presentation)
    If Not closedDocument Is Nothing Then
        If Not (closedDocument Is dragDoc) Then Exit Sub
    End If
    Erase dragRecords
    dragCount = 0
    replaceDragSlot = 0
    Set dragPage = Nothing
    Set dragDoc = Nothing
End Sub

Private Function TrackedDrag(ByRef m As TLModel, ByVal item As Long, ByVal frame As Long) As Long
    Dim fx As Effect, anchor As Effect, effectNo As Long, i As Long
    On Error GoTo Untracked
    If frame = 0 Or m.managed Or Not m.items(item).editable Then Exit Function
    If Not (dragPage Is m.page) Or Not (dragDoc Is m.doc) Then Exit Function
    effectNo = m.poses(frame, item).motionIndex
    If effectNo = 0 Then Exit Function
    Set fx = m.page.TimeLine.MainSequence(effectNo)
    For i = 1 To dragCount
        With dragRecords(i)
            If .fx Is fx Then
                Set anchor = DragAnchor(m, effectNo)
                If .anchor Is anchor Then
                    If Len(.lastSignature) > 0 And .lastSignature = DragSignature(fx) Then TrackedDrag = i
                End If
                Exit Function
            End If
        End With
    Next i
Untracked:
End Function

Private Sub RememberDrag(ByRef m As TLModel, ByVal item As Long, ByVal frame As Long, _
        ByRef plan() As TLChange, ByVal count As Long, ByVal slot As Long)
    Dim i As Long, fx As Effect, k As Long, oldPath As String, oldDuration As Single, signature As String
    On Error GoTo Untracked
    If frame = 0 Or m.managed Then Exit Sub
    For i = 1 To count
        If plan(i).stepNo = frame Then
            Select Case plan(i).kind
                Case C_INSERT
                    Set fx = plan(i).created
                Case C_PATH
                    Set fx = m.page.TimeLine.MainSequence(m.poses(frame, item).motionIndex)
                    oldPath = plan(i).oldVal
                    oldDuration = fx.Timing.Duration
                    If Not plan(i).timingEffect Is Nothing Then oldDuration = plan(i).oldDuration
            End Select
            If Not fx Is Nothing Then Exit For
        End If
    Next i
    If fx Is Nothing Then Exit Sub
    signature = DragSignature(fx)
    If Len(signature) = 0 Then Exit Sub
    If Not (dragPage Is m.page) Or Not (dragDoc Is m.doc) Then
        Set dragPage = m.page
        Set dragDoc = m.doc
        Erase dragRecords
        dragCount = 0
        replaceDragSlot = 0
    End If
    If slot = 0 Then
        For k = 1 To dragCount
            If dragRecords(k).fx Is Nothing Or dragRecords(k).fx Is fx Then slot = k: Exit For
        Next k
        If slot = 0 Then
            If dragCount < MAX_DRAG_RECORDS Then
                dragCount = dragCount + 1
                ReDim Preserve dragRecords(1 To dragCount)
                slot = dragCount
            Else
                ' Native deletion can leave a stale COM reference. Evict the
                ' oldest slot without writing anything to its underlying slide.
                replaceDragSlot = (replaceDragSlot Mod MAX_DRAG_RECORDS) + 1
                slot = replaceDragSlot
            End If
        End If
        dragRecords(slot).originalPath = oldPath
        dragRecords(slot).originalDuration = oldDuration
    End If
    With dragRecords(slot)
        Set .fx = fx
        Set .anchor = DragAnchor(m, fx.Index)
        .lastSignature = signature
    End With
Untracked:
End Sub

' Restore the source of the first later path to the pre-drag endpoint while
' keeping its destination, trigger and duration. Intervening clicks inherit it.
Private Sub CancelDragForExit(ByRef m As TLModel, ByVal item As Long, ByVal frame As Long, ByVal slot As Long, _
        ByRef changes() As TLChange, ByRef count As Long)
    Dim x As Double, y As Double, k As Long, old As TLEffectInfo, fx As Effect
    Set fx = dragRecords(slot).fx
    x = m.poses(frame - 1, item).x
    y = m.poses(frame - 1, item).y
    If Len(dragRecords(slot).originalPath) > 0 Then
        ReadPath dragRecords(slot).originalPath, old
        x = m.items(item).originX + old.bx * m.wid
        y = m.items(item).originY + old.by * m.ht
        count = count + 1
        With changes(count)
            .kind = C_PATH
            Set .motion = m.fx(m.poses(frame, item).motionIndex).motion
            .oldVal = .motion.MotionEffect.Path
            .newVal = dragRecords(slot).originalPath
            Set .timingEffect = fx
            .oldDuration = fx.Timing.Duration
            .newDuration = dragRecords(slot).originalDuration
        End With
    End If
    For k = frame + 1 To m.steps
        If m.poses(k, item).motionIndex <> 0 Then
            PlanLine m, item, k, m.items(item).originX, m.items(item).originY, x, y, _
                m.poses(k, item).x, m.poses(k, item).y, changes, count
            Exit For
        End If
    Next k
    If Len(dragRecords(slot).originalPath) = 0 Then
        count = count + 1
        changes(count).kind = C_REMOVE_DRAG
        Set changes(count).timingEffect = fx
    End If
End Sub

Private Sub CheckToken(ByRef m As TLModel, ByVal token As String)
    If token <> m.token Then Refuse "The presentation or slide changed. Refresh Timeline and drag again."
    If m.doc.ReadOnly = msoTrue Then Refuse "The current presentation is read-only."
End Sub

Public Function TLMove(ByVal args As String) As String
    Dim m As TLModel, f() As String, frame As Long, nativeId As Long, i As Long, idx As Long
    Dim x As Double, y As Double, offsetX As Double, offsetY As Double, plan() As TLChange, count As Long
    Dim stage As String, code As Long, details As String, dragSlot As Long
    On Error GoTo Failed
    stage = "Reading move parameters"
    f = Split(args, vbTab)
    Dim moveStyle As String
    If UBound(f) <> 6 And UBound(f) <> 7 Then Refuse "Invalid timeline move."
    moveStyle = "path"
    If UBound(f) = 7 Then moveStyle = f(7)
    If moveStyle <> "path" And moveStyle <> "teleport" Then Refuse "Unknown drag animation."
    stage = "Reading the slide before the move"
    ReadScene m
    stage = "Validating the move"
    CheckToken m, f(0)
    stage = "Reading the target state"
    frame = IndexValue(f(1))
    stage = "Reading the target shape"
    nativeId = IndexValue(f(2))
    If frame > m.steps Then Refuse "That timeline state no longer exists."
    For i = 1 To m.nShapes
        If m.items(i).nativeId = nativeId Then idx = i
    Next i
    If idx = 0 Then Refuse "That object no longer exists."
    If Not m.items(idx).editable Or Not m.poses(frame, idx).shown Then Refuse "That object is not editable in this state."
    stage = "Checking the original position"
    offsetX = ScaleOffset(m.items(idx).wid, m.poses(frame, idx).scaleX)
    offsetY = ScaleOffset(m.items(idx).ht, m.poses(frame, idx).scaleY)
    If Abs(NumberValue(f(3)) - m.poses(frame, idx).x - offsetX) > TOL Or Abs(NumberValue(f(4)) - m.poses(frame, idx).y - offsetY) > TOL Then _
        Refuse "That object moved. Refresh the state and drag again."
    stage = "Reading the new position"
    x = NumberValue(f(5)) - offsetX
    y = NumberValue(f(6)) - offsetY
    If Abs(x) > 100000# Or Abs(y) > 100000# Then Refuse "The requested position is outside PowerPoint's coordinate range."
    If Abs(x - m.poses(frame, idx).x) > 0.001 Or Abs(y - m.poses(frame, idx).y) > 0.001 Then
        stage = "Computing motion paths"
        ReDim plan(1 To m.steps + 10)
        If m.managed And m.items(idx).frame > 0 Then
            PlanManaged m, idx, frame, x, y, plan, count, moveStyle
        Else
            PlanNative m, idx, frame, x, y, plan, count, moveStyle
        End If
        stage = "Writing motion paths"
        dragSlot = TrackedDrag(m, idx, frame)
        ApplyChanges m, plan, count
        RememberDrag m, idx, frame, plan, count, dragSlot
    End If
    TLMove = "OK"
    Exit Function
Failed:
    code = Err.Number
    details = Err.Description
    TLMove = Failure(HostFailure(stage, code, details))
End Function

' An off-slide shape with no paint gives an empty click a native time group.
Private Sub AppendMarker(ByRef m As TLModel, ByRef made As Collection)
    Dim marker As Shape, fx As Effect, stage As String, code As Long, details As String
    On Error GoTo Failed
    stage = "Creating the click marker"
    Set marker = m.page.Shapes.AddShape(msoShapeRectangle, -4, -4, 1, 1)
    made.Add marker
    stage = "Formatting the click marker"
    marker.Tags.Add "FLOW_CLICK_MARKER", "1"
    marker.Name = "PPTimeline step " & CStr(m.steps + 1)
    marker.Fill.Visible = msoFalse
    marker.Line.Visible = msoFalse
    stage = "Adding the click to the animation sequence"
    Set fx = m.page.TimeLine.MainSequence.AddEffect(marker, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
    Exit Sub
Failed:
    code = Err.Number
    details = Err.Description
    Refuse HostFailure(stage, code, details)
End Sub

Private Sub RemoveCloneAnimations(ByVal seq As Sequence, ByVal obj As Shape)
    Dim j As Long
    For j = seq.Count To 1 Step -1
        If seq(j).Shape.Id = obj.Id Then seq(j).Delete
    Next j
End Sub

' Move a newly created copy down one top-level shape at a time. Groups can
' occupy several native stacking positions but take only one ZOrder step.
Public Sub TLPlaceCopyAbove(ByVal page As Slide, ByVal copy As Shape, ByVal original As Shape)
    Dim item As Shape, lo As Long, hi As Long, moves As Long, i As Long
    lo = original.ZOrderPosition
    hi = copy.ZOrderPosition
    For Each item In page.Shapes
        If item.ZOrderPosition > lo And item.ZOrderPosition < hi Then moves = moves + 1
    Next item
    For i = 1 To moves
        copy.ZOrder msoSendBackward
    Next i
End Sub

Private Sub AppendStored(ByRef m As TLModel, ByRef made As Collection, ByRef addedExits As Collection)
    Dim i As Long, lastFrame As Long, nextFrame As Long, copies As New Collection
    Dim duplicateObj As Shape, e As Effect, seq As Sequence, n As Long, visibleCount As Long
    Dim trigger As MsoAnimTriggerType, hasNative As Boolean
    lastFrame = m.steps + 1
    nextFrame = lastFrame + 1
    Set seq = m.page.TimeLine.MainSequence
    For i = 1 To m.nShapes
        If m.items(i).frame = lastFrame Then n = n + 1
        If m.items(i).frame = 0 And Not m.items(i).marker Then hasNative = True
    Next i
    If m.page.Tags("FLOW_FRAME_SIZE_" & CStr(lastFrame)) <> CStr(n) Then Refuse "The final state's stored objects are incomplete."
    For i = 1 To m.nShapes
        If m.items(i).frame = lastFrame Then
            Set duplicateObj = m.items(i).obj.Duplicate.Item(1)
            made.Add duplicateObj
            copies.Add duplicateObj, "S" & CStr(i)
            RemoveCloneAnimations seq, duplicateObj
            duplicateObj.ZOrder msoBringToFront
            If hasNative Then
                ' Keep each generated copy beside its source in the stacking order.
                ' A native picture or text box can be above, below, or between them.
                TLPlaceCopyAbove m.page, duplicateObj, m.items(i).obj
            End If
            duplicateObj.Name = m.items(i).obj.Name
            duplicateObj.Left = CSng(m.poses(m.steps, i).x)
            duplicateObj.Top = CSng(m.poses(m.steps, i).y)
            duplicateObj.Tags.Add "FLOW_FRAME", CStr(nextFrame)
            duplicateObj.Tags.Add "FLOW_END_X", CStr(CLng(m.poses(m.steps, i).x * 1000#))
            duplicateObj.Tags.Add "FLOW_END_Y", CStr(CLng(m.poses(m.steps, i).y * 1000#))
            If m.poses(m.steps, i).shown Then
                duplicateObj.Visible = msoTrue
                duplicateObj.Tags.Add "FLOW_VISIBLE", "1"
            Else
                duplicateObj.Visible = msoFalse
                duplicateObj.Tags.Add "FLOW_VISIBLE", "0"
            End If
        End If
    Next i
    trigger = msoAnimTriggerOnPageClick
    For i = 1 To m.nShapes
        If m.items(i).frame = lastFrame And m.poses(m.steps, i).shown Then
            Set e = seq.AddEffect(m.items(i).obj, msoAnimEffectAppear, msoAnimateLevelNone, trigger)
            addedExits.Add e
            e.Exit = msoTrue
            trigger = msoAnimTriggerWithPrevious
            visibleCount = visibleCount + 1
        End If
    Next i
    For i = 1 To m.nShapes
        If m.items(i).frame = lastFrame And m.poses(m.steps, i).shown Then
            Set duplicateObj = copies.Item("S" & CStr(i))
            Set e = seq.AddEffect(duplicateObj, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerWithPrevious)
        End If
    Next i
    If visibleCount = 0 Then AppendMarker m, made
    m.page.Tags.Add "FLOW_FRAME_SIZE_" & CStr(nextFrame), CStr(n)
    m.page.Tags.Add "FLOW_DURATION_" & CStr(nextFrame), "500"
    m.page.Tags.Add "FLOW_STATE_COUNT", CStr(nextFrame)
End Sub

Public Function TLAppend(ByVal token As String) As String
    Dim m As TLModel, made As New Collection, addedExits As New Collection, i As Long
    Dim message As String, attempted As Boolean, nextFrame As Long, stage As String
    Dim code As Long, details As String
    On Error GoTo Failed
    stage = "Reading the slide before adding a state"
    ReadScene m
    stage = "Validating the new state"
    CheckToken m, token
    nextFrame = m.steps + 2
    If m.managed And Not m.nativeAppend Then
        If Len(m.page.Tags("FLOW_FRAME_SIZE_" & CStr(nextFrame))) > 0 Or _
           Len(m.page.Tags("FLOW_DURATION_" & CStr(nextFrame))) > 0 Then Refuse "This state slot already has stored information."
    End If
    BeginUndoGroup
    attempted = True
    If m.managed And Not m.nativeAppend Then
        stage = "Extending the stored state"
        AppendStored m, made, addedExits
    Else
        stage = "Adding a click state"
        AppendMarker m, made
    End If
    TLAppend = "OK"
    Exit Function
Failed:
    code = Err.Number
    details = Err.Description
    message = HostFailure(stage, code, details)
    If attempted Then
        On Error Resume Next
        For i = addedExits.Count To 1 Step -1
            addedExits.Item(i).Delete
        Next i
        For i = made.Count To 1 Step -1
            made.Item(i).Delete
        Next i
        If m.managed And Not m.nativeAppend Then
            m.page.Tags.Delete "FLOW_FRAME_SIZE_" & CStr(nextFrame)
            m.page.Tags.Delete "FLOW_DURATION_" & CStr(nextFrame)
            m.page.Tags.Add "FLOW_STATE_COUNT", CStr(m.steps + 1)
        End If
        On Error GoTo 0
    End If
    TLAppend = Failure(message)
End Function

' The first N click anchors identify the selected state even when unrelated
' shapes, styles, or later animations change during native editing.
Private Function ClickSignature(ByVal e As Effect) As String
    ClickSignature = "/" & CStr(e.Shape.Id) & "," & CStr(e.EffectType) & "," & CStr(e.Exit)
End Function

Private Sub RememberInsertBaseline(ByRef m As TLModel)
    Dim ids As New Collection, i As Long, frame As Long
    previewToken = ""
    For i = 1 To m.nShapes
        ids.Add m.items(i).nativeId, "S" & CStr(m.items(i).nativeId)
    Next i
    ReDim previewClicks(0 To m.steps)
    For i = 1 To m.nEffects
        If m.fx(i).stepNo > frame Then
            frame = m.fx(i).stepNo
            previewClicks(frame) = ClickSignature(m.page.TimeLine.MainSequence(i))
        End If
    Next i
    Set previewDocument = m.doc
    previewSlideID = m.page.SlideID
    Set previewKnown = ids
    previewToken = m.token
End Sub

Private Function ClickPrefix(ByVal seq As Sequence, ByVal frame As Long) As String
    Dim e As Effect, count As Long, value As String
    If frame = 0 Then Exit Function
    For Each e In seq
        If e.Timing.TriggerType = msoAnimTriggerOnPageClick Then
            value = value & ClickSignature(e)
            count = count + 1
            If count = frame Then
                ClickPrefix = value
                Exit Function
            End If
        End If
    Next e
    ' An empty prefix for a positive frame means its original click has gone.
End Function

Private Function GallerySignature(ByVal e As Effect) As String
    GallerySignature = ClickSignature(e) & "/" & CStr(e.Timing.TriggerType) & "/" & Num(e.Timing.Duration)
End Function

Private Sub RememberNativeSequence(ByVal seq As Sequence)
    Dim refs As New Collection, e As Effect, i As Long
    On Error GoTo Unavailable
    ReDim nativeOrder(0 To seq.Count)
    For Each e In seq
        i = i + 1
        nativeOrder(i) = GallerySignature(e)
        refs.Add e
    Next e
    Set nativeSequence = refs
    nativeRevision = ""
    Exit Sub
Unavailable:
    Set nativeSequence = Nothing
    Erase nativeOrder
End Sub

Private Function SameTracked(ByVal e As Effect, ByVal i As Long, ByVal identity As Boolean) As Boolean
    Dim old As Effect
    If nativeOrder(i) <> GallerySignature(e) Then Exit Function
    If identity Then
        Set old = nativeSequence(i)
        SameTracked = (old Is e)
    Else
        SameTracked = True
    End If
End Function

' The whole previous sequence must survive in order, with a single new block.
' Object identity disambiguates repeated identical effects on hosts that carry
' wrappers across native edits. Equivalent signatures are accepted only if unique.
Private Function AddedBlock(ByVal seq As Sequence, ByVal extra As Long, ByVal identity As Boolean) As Long
    Dim prefix As Long, suffix As Long, i As Long
    For i = 1 To nativeSequence.Count
        If Not SameTracked(seq(i), i, identity) Then Exit For
        prefix = i
    Next i
    For i = nativeSequence.Count To 1 Step -1
        If Not SameTracked(seq(i + extra), i, identity) Then Exit For
        suffix = suffix + 1
    Next i
    If prefix = nativeSequence.Count - suffix Then AddedBlock = prefix + 1
End Function

Private Function ReplacedEntranceAnchor(ByVal seq As Sequence) As Boolean
    Dim i As Long, changed As Long, fx As Effect, fields As Variant, target As Variant
    ' The normal ribbon can replace a preset in place. Its click remains the
    ' same even though the old anchor signature included a different preset.
    If nativeSequence Is Nothing Then Exit Function
    If nativeSequence.Count <> seq.Count Then Exit Function
    For i = 1 To seq.Count
        Set fx = seq(i)
        If GallerySignature(fx) <> nativeOrder(i) Then
            changed = changed + 1
            If changed > 1 Or Not IsEntrance(fx) Then Exit Function
            If fx.Timing.TriggerType <> msoAnimTriggerOnPageClick Then Exit Function
            fields = Split(nativeOrder(i), "/")
            target = Split(fields(1), ",")
            If CStr(fx.Shape.Id) <> target(0) Or CStr(fx.Timing.TriggerType) <> fields(2) Then Exit Function
            If CStr(fx.EffectType) = target(1) Then Exit Function
        End If
    Next i
    ReplacedEntranceAnchor = (changed = 1)
End Function

Private Function OldPrefix(ByVal frame As Long, ByVal seq As Sequence, ByVal first As Long, ByVal extra As Long) As String
    Dim i As Long, n As Long, value As String
    If frame = 0 Then Exit Function
    For i = 1 To seq.Count
        If i < first Or i >= first + extra Then
            If seq(i).Timing.TriggerType = msoAnimTriggerOnPageClick Then
                n = n + 1
                value = value & ClickSignature(seq(i))
                If n = frame Then
                    OldPrefix = value
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Private Sub MoveBeforeBoundary(ByVal seq As Sequence, ByVal block As Collection, ByVal boundary As Effect)
    Dim item As Variant, e As Effect
    For Each item In block
        Set e = item
        If boundary Is Nothing Then
            e.MoveTo seq.Count
        Else
            e.MoveBefore boundary
        End If
    Next item
End Sub

Private Sub FollowClick(ByVal seq As Sequence, ByVal frame As Long)
    Dim fx As Effect, anchor As String, n As Long, same As Long
    For Each fx In seq
        If fx.Timing.TriggerType = msoAnimTriggerOnPageClick Then
            n = n + 1
            If n = frame Then
                anchor = ClickSignature(fx)
                Exit For
            End If
        End If
    Next fx
    For Each fx In seq
        If fx.Timing.TriggerType = msoAnimTriggerOnPageClick Then
            If ClickSignature(fx) = anchor Then same = same + 1
        End If
    Next fx
    insertFrame = frame
    insertAnchors = ClickPrefix(seq, frame)
    insertUniqueClick = ""
    If same = 1 Then insertUniqueClick = anchor
End Sub

' Called only for the watched window, by the event bridge. A stock-gallery
' Add Animation normally appends its effect to the end of the main sequence.
' Move the same native Effect, keeping its parameters and slide object intact.
Public Function TLTrackNativeAnimation(ByVal ticket As String, ByVal page As Slide) As String
    Dim seq As Sequence, e As Effect, before As Effect, oldBefore As Effect, block As New Collection
    Dim first As Long, extra As Long, i As Long, n As Long, clicks As Long, watched As Long
    Dim moved As Boolean, atIndex As Long, entrancesOnly As Boolean, changedTriggers As Long, previousTypes() As Long
    If Len(ticket) = 0 Or ticket <> insertTicket Or nativeGalleryBusy Then Exit Function
    If page.SlideID <> insertSlideID Or Not (page.Parent Is insertDocument) Then Exit Function
    Set seq = page.TimeLine.MainSequence
    If nativeSequence Is Nothing Then
        RememberNativeSequence seq
        Exit Function
    End If
    extra = seq.Count - nativeSequence.Count
    If extra = 0 Then Exit Function
    nativeGalleryBusy = True
    On Error GoTo Failed
    If insertDocument.ReadOnly = msoTrue Then GoTo Done
    If extra < 0 Then
        removedCount = nativeSequence.Count
        ReDim removedOrder(1 To removedCount)
        For i = 1 To removedCount
            removedOrder(i) = nativeOrder(i)
        Next i
        GoTo Done
    End If
    ' Undo of a deletion restores an authored effect to its original slot.
    If removedCount = seq.Count Then
        For i = 1 To removedCount
            If removedOrder(i) <> GallerySignature(seq(i)) Then Exit For
        Next i
        removedCount = 0
        Erase removedOrder
        If i > seq.Count Then GoTo Done
    End If
    first = AddedBlock(seq, extra, True)
    If first = 0 Then first = AddedBlock(seq, extra, False)
    If first = 0 Then
        TLTrackNativeAnimation = "The sequence changed in several places. Timeline kept PowerPoint's animation order."
        GoTo Done
    End If
    If insertFrame = 0 And seq(first).Timing.TriggerType <> msoAnimTriggerOnPageClick Then GoTo Done
    entrancesOnly = (insertFrame > 0)
    For i = first To first + extra - 1
        Set e = seq(i)
        If Not IsEntrance(e) Then entrancesOnly = False
        ' Pasted animation belongs to the pasted objects; leave its sequence alone.
        If ObjectIndex(insertKnown, e.Shape.Id) = 0 Then GoTo Done
        Select Case e.Timing.TriggerType
            Case msoAnimTriggerOnPageClick: clicks = clicks + 1
            Case msoAnimTriggerWithPrevious, msoAnimTriggerAfterPrevious
            Case Else: GoTo Done
        End Select
        block.Add e
    Next i
    If OldPrefix(insertFrame, seq, first, extra) <> insertAnchors Then
        TLTrackNativeAnimation = "The selected click moved during the native edit. Timeline kept PowerPoint's animation order."
        GoTo Done
    End If
    watched = insertFrame
    If watched > 0 And extra = 1 Then
        If IsEntrance(seq(first)) Then
            PlaceEntrance seq, seq(first), watched
            FollowClick seq, watched
            GoTo Done
        End If
    End If
    If first + extra <= seq.Count Then Set oldBefore = seq(first + extra)
    For i = 1 To seq.Count
        If i < first Or i >= first + extra Then
            Set e = seq(i)
            If e.Timing.TriggerType = msoAnimTriggerOnPageClick Then n = n + 1
            If n > watched Then
                Set before = e
                Exit For
            End If
        End If
    Next i
    atIndex = seq.Count - extra + 1
    If Not before Is Nothing Then
        atIndex = before.Index
        If atIndex > first Then atIndex = atIndex - extra
    End If
    If atIndex <> first Then
        moved = True
        MoveBeforeBoundary seq, block, before
        If block(1).Index <> atIndex Then Refuse "PowerPoint did not insert the effect at the selected click."
    End If
    If entrancesOnly And clicks > 0 Then
        ' A gallery operation can emit a block of paragraph entrances. Keep
        ' its internal order and automatic timings inside the selected click.
        ReDim previousTypes(1 To block.Count)
        For i = 1 To block.Count
            Set e = block(i)
            previousTypes(i) = e.Timing.TriggerType
            changedTriggers = i
            If previousTypes(i) = msoAnimTriggerOnPageClick Then
                e.Timing.TriggerType = msoAnimTriggerWithPrevious
                If e.Timing.TriggerType <> msoAnimTriggerWithPrevious Then Refuse "PowerPoint did not retain the entrance timing."
            End If
        Next i
        GoTo Done
    End If
    ' With/After Previous follows the last effect of the selected group. The
    ' existing click and its anchor continue to own ordinary edits and insertion.
    If clicks = 0 Then GoTo Done
    FollowClick seq, watched + clicks
Done:
    RememberNativeSequence seq
    nativeGalleryBusy = False
    Exit Function
Failed:
    On Error Resume Next
    If moved Then MoveBeforeBoundary seq, block, oldBefore
    For i = 1 To changedTriggers
        Set e = block(i)
        e.Timing.TriggerType = previousTypes(i)
    Next i
    TLTrackNativeAnimation = "PowerPoint could not place this effect at the requested click. Check its order in the Animation Pane."
    Resume Done
End Function

Private Sub ValidateVisibilityPreset(ByVal preset As Long, Optional ByVal isExit As Boolean = False)
    If preset < msoAnimEffectAppear Or preset > msoAnimEffectFold Then Refuse "Choose a PowerPoint entrance or exit preset."
    If isExit And preset = msoAnimEffectShimmer Then Refuse "Shimmer is available as an entrance. Choose a different exit such as Fade or Disappear."
End Sub

Public Function TLSetInsertEntrance(ByVal ticket As String, ByVal preset As Long) As Boolean
    If ticket = "" Or ticket <> insertTicket Then Exit Function
    On Error GoTo Finished
    ValidateVisibilityPreset preset
    insertEntrance = preset
    TLSetInsertEntrance = True
Finished:
End Function

' Follow visibility through the original effects, including separate physical
' copies of a legacy logical object. Write only the missing transitions.
Private Sub PlanScopedExit(ByRef m As TLModel, ByVal selected As Long, ByVal frame As Long, _
        ByVal preset As Long, ByVal onlyHere As Boolean, ByRef changes() As TLChange, ByRef count As Long)
    Dim target() As Boolean, shown() As Boolean, lastEntrance() As Long, logical As String
    Dim k As Long, i As Long, n As Long, finalStep As Long, want As Boolean
    ReDim target(0 To m.nShapes)
    ReDim shown(0 To m.nShapes)
    ReDim lastEntrance(0 To m.nShapes)
    If m.items(selected).frame > 0 And Len(m.items(selected).logicalKey) > 0 Then
        If Not m.managed Then Refuse "The stored state copies no longer match the native timeline. Edit their visibility in Master."
        logical = m.items(selected).logicalKey
    End If
    For i = 1 To m.nShapes
        target(i) = (i = selected) Or (Len(logical) > 0 And m.items(i).frame > 0 And m.items(i).logicalKey = logical)
        If target(i) Then shown(i) = m.poses(frame - 1, i).shown
    Next i
    finalStep = m.steps
    If onlyHere And frame < m.steps Then finalStep = frame + 1
    n = 1
    For k = frame To finalStep
        Do While n <= m.nEffects
            If m.fx(n).stepNo > k Then Exit Do
            i = m.fx(n).item
            If m.fx(n).stepNo = k And target(i) Then
                Select Case m.fx(n).kind
                    Case E_SHOW
                        shown(i) = m.items(i).physicalVisible
                        lastEntrance(i) = k
                    Case E_HIDE
                        shown(i) = False
                    Case E_PARTIAL
                        If Not m.fx(n).appearanceOnly Then Refuse "PowerPoint controls this object's visibility at a later effect. Edit that effect in Master."
                End Select
            End If
            n = n + 1
        Loop
        For i = 1 To m.nShapes
            If target(i) Then
                want = onlyHere And k > frame And m.poses(k, i).shown
                If shown(i) <> want Then
                    count = count + 1
                    With changes(count)
                        .kind = C_EFFECT
                        Set .obj = m.items(i).obj
                        .stepNo = k
                        .isExit = Not want
                        .preset = msoAnimEffectAppear
                        If k = frame Then .preset = preset
                        ' A later explicit entrance is allowed to finish. Its
                        ' compensating Disappear still belongs to this click.
                        .afterPrevious = .isExit And lastEntrance(i) = k
                    End With
                    shown(i) = want
                End If
            End If
        Next i
    Next k
End Sub

Public Function TLAuthor(ByVal args As String) As String
    Dim f() As String, m As TLModel, changes() As TLChange, count As Long, dragSlot As Long
    Dim frame As Long, id As Long, i As Long, idx As Long, preset As Long, action As String
    Dim code As Long, reason As String, scoped As Boolean, hide As Boolean
    On Error GoTo Failed
    f = Split(args, vbTab)
    If UBound(f) <> 4 Then Refuse "Invalid animation request."
    ReadScene m
    CheckToken m, f(0)
    frame = IndexValue(f(1))
    id = IndexValue(f(2))
    action = f(3)
    scoped = (action = "hide-state" Or action = "hide-following")
    hide = scoped Or action = "hide"
    preset = IndexValue(f(4))
    If frame > m.steps Then Refuse "The selected click has changed."
    For i = 1 To m.nShapes
        If m.items(i).nativeId = id Then idx = i
    Next i
    If idx = 0 Then Refuse "The selected object no longer exists."
    If m.items(idx).marker Or Not m.poses(frame, idx).shown Then Refuse "Select a visible object at this click."
    Select Case action
        Case "hide", "hide-state", "hide-following", "exit", "entrance"
            ValidateVisibilityPreset preset, (action <> "entrance")
        Case "effect"
            If preset < msoAnimEffectChangeFillColor Or preset > msoAnimEffectPathRight Then Refuse "Choose a native emphasis or motion effect."
            If preset >= msoAnimEffectMediaPlay And preset <= msoAnimEffectMediaStop Then Refuse "Use PowerPoint to control media playback."
        Case Else
            Refuse "Unknown timeline edit."
    End Select
    If hide And frame = 0 Then Refuse "Choose a numbered click for an exit. Use Master to remove an object from the slide."
    If scoped Then
        ReDim changes(1 To m.nEffects + 2 * m.nShapes + 4)
        PlanScopedExit m, idx, frame, preset, (action = "hide-state"), changes, count
    Else
        ReDim changes(1 To 4)
        With changes(1)
            .kind = C_EFFECT
            Set .obj = m.items(idx).obj
            .preset = preset
            .stepNo = frame
            .isExit = (action = "exit" Or hide)
            .currentEntrance = (action = "entrance" And frame > 0)
            .newClick = Not hide And Not .currentEntrance
        End With
        count = 1
    End If
    If hide Then
        dragSlot = TrackedDrag(m, idx, frame)
        If dragSlot > 0 Then CancelDragForExit m, idx, frame, dragSlot, changes, count
    End If
    ApplyChanges m, changes, count
    If dragSlot > 0 Then
        Set dragRecords(dragSlot).fx = Nothing
        Set dragRecords(dragSlot).anchor = Nothing
    End If
    TLAuthor = "OK"
    Exit Function
Failed:
    code = Err.Number
    reason = Err.Description
    TLAuthor = Failure(HostFailure("Authoring the animation", code, reason))
End Function

Public Function TLInsertStart(ByVal token As String, ByVal frame As Long, Optional ByVal entrance As Long = 1) As String
    Dim m As TLModel, i As Long, anchors As String, source As Presentation, page As Slide, shp As Shape
    Dim details As String, code As Long, sameClick As Long
    On Error GoTo Failed
    If ActiveWindow.ViewType <> ppViewNormal And ActiveWindow.ViewType <> ppViewSlide Then Refuse "Switch PowerPoint to Normal view."
    Set source = ActivePresentation
    Set page = ActiveWindow.View.Slide
    ValidateVisibilityPreset entrance
    If previewToken <> token Or Len(previewToken) = 0 Then
        ReadScene m
        If token <> m.token Then Refuse "The slide changed. Refresh Timeline."
        RememberInsertBaseline m
    End If
    If Not (source Is previewDocument) Or page.SlideID <> previewSlideID Then Refuse "The active slide changed. Refresh Timeline."
    If frame < 0 Or frame > UBound(previewClicks) Then Refuse "Choose a numbered state before inserting."
    If page.Shapes.Count <> previewKnown.Count Then Refuse "The slide's objects changed. Refresh Timeline."
    For Each shp In page.Shapes
        If ObjectIndex(previewKnown, shp.Id) = 0 Then Refuse "The slide's objects changed. Refresh Timeline."
    Next shp
    For i = 1 To frame
        anchors = anchors & previewClicks(i)
    Next i
    If ClickPrefix(page.TimeLine.MainSequence, frame) <> anchors Then Refuse "The selected click changed. Refresh Timeline."
    If insertGeneration = 2147483647 Then insertGeneration = 0
    insertGeneration = insertGeneration + 1
    insertTicket = token & "-" & Format$(Now, "yyyymmddhhnnss") & "-" & CStr(insertGeneration)
    Set insertDocument = source
    insertSlideID = page.SlideID
    insertFrame = frame
    insertAnchors = anchors
    insertUniqueClick = ""
    If frame > 0 Then
        For i = 1 To UBound(previewClicks)
            If previewClicks(i) = previewClicks(frame) Then sameClick = sameClick + 1
        Next i
        If sameClick = 1 Then insertUniqueClick = previewClicks(frame)
    End If
    Set insertKnown = previewKnown
    Set insertAtPreview = previewKnown
    insertLastCount = page.Shapes.Count
    insertEntrance = entrance
    RememberNativeSequence page.TimeLine.MainSequence
    TLInsertStart = insertTicket
    Exit Function
Failed:
    code = Err.Number
    details = Err.Description
    TLInsertStart = Failure(HostFailure("Starting native insertion", code, details))
End Function

Public Sub TLInsertEnd(ByVal ticket As String)
    If ticket <> insertTicket Then Exit Sub
    Set insertKnown = Nothing
    Set insertAtPreview = Nothing
    Set insertDocument = Nothing
    Set nativeSequence = Nothing
    Erase nativeOrder
    Erase removedOrder
    removedCount = 0
    insertTicket = ""
    insertAnchors = ""
    insertUniqueClick = ""
    insertSlideID = 0
    insertFrame = 0
    insertLastCount = 0
End Sub

' A save can assign timing while a newly drawn text box still has the caret.
' It becomes ordinary slide content only after a fresh preview includes it.
Public Function TLIsNewNativeShape(ByVal ticket As String, ByVal page As Slide, ByVal shp As Shape) As Boolean
    Dim item As Shape
    If Len(ticket) = 0 Or ticket <> insertTicket Then Exit Function
    If ObjectIndex(insertAtPreview, shp.Id) <> 0 Then Exit Function
    ' Selection can also return a group member or a table cell.
    For Each item In page.Shapes
        If item.Id = shp.Id Then
            TLIsNewNativeShape = True
            Exit Function
        End If
    Next item
End Function

Public Sub TLResetNativeBaseline(ByVal ticket As String)
    If Len(ticket) > 0 And ticket = insertTicket Then Set insertAtPreview = previewKnown
End Sub

' Keep the logical click when an earlier click is inserted, removed or
' reordered. If its identity is ambiguous after a prefix change, never assign
' a newly created object to a different click just because it has that index.
Private Function ResolvedInsertFrame(ByVal seq As Sequence) As Long
    Dim e As Effect, frame As Long, found As Long
    On Error GoTo Lost
    If insertFrame = 0 Then Exit Function
    If ClickPrefix(seq, insertFrame) = insertAnchors Then
        ResolvedInsertFrame = insertFrame
        Exit Function
    End If
    ResolvedInsertFrame = -2
    If Len(insertUniqueClick) = 0 Then Exit Function
    For Each e In seq
        If e.Timing.TriggerType = msoAnimTriggerOnPageClick Then
            frame = frame + 1
            If ClickSignature(e) = insertUniqueClick Then
                If found > 0 Then Exit Function
                found = frame
            End If
        End If
    Next e
    If found > 0 Then ResolvedInsertFrame = found
    Exit Function
Lost:
    ResolvedInsertFrame = -2
End Function

Private Function LiveEffectDetails(ByVal e As Effect, ByRef h As Double) As String
    Dim info As TLEffectInfo
    On Error GoTo Unsupported
    AddHash h, ClickSignature(e) & "/" & Num(e.Timing.Duration)
    If ReadPreviewFx(e, info) Then
        Select Case info.kind
            Case E_MOVE: AddHash h, info.motion.MotionEffect.Path
            Case E_SCALE: AddHash h, Num(info.factorX) & "/" & Num(info.factorY)
        End Select
    Else
        LiveEffectDetails = "Timeline approximates the animated appearance of " & CleanField(e.Shape.Name) & "."
        AddHash h, LiveEffectDetails
    End If
    Exit Function
Unsupported:
    LiveEffectDetails = CleanField(Err.Description)
    If Len(LiveEffectDetails) = 0 Then LiveEffectDetails = "This animation requires Master view."
    AddHash h, LiveEffectDetails
End Function

' Inspect just the animation sequence. A click count is meaningful even when a
' particular effect cannot be rendered by the numbered-state editor.
Public Function TLStepMetadata(ByVal doc As Presentation, ByVal page As Slide) As String
    Dim seq As Sequence, e As Effect, clicks As Long, trigger As Long, h As Double
    Dim watch As Long, interactive As Long, reason As String, effectReason As String
    Set seq = page.TimeLine.MainSequence
    interactive = page.TimeLine.InteractiveSequences.Count
    If interactive > 0 Then reason = "Object-triggered animations require Master view."
    h = 370177#
    AddHash h, CStr(interactive)
    For Each e In seq
        trigger = e.Timing.TriggerType
        AddHash h, CStr(trigger)
        Select Case trigger
        Case msoAnimTriggerOnPageClick
            clicks = clicks + 1
        Case msoAnimTriggerAfterPrevious, msoAnimTriggerWithPrevious
            If clicks = 0 And reason = "" Then reason = "Animations starting automatically on slide entry require Master view."
        Case Else
            If reason = "" Then reason = "This slide contains an unsupported animation trigger."
        End Select
        effectReason = LiveEffectDetails(e, h)
        If reason = "" Then reason = effectReason
    Next e
    watch = -1
    If Len(insertTicket) > 0 And (doc Is insertDocument) And page.SlideID = insertSlideID Then
        watch = ResolvedInsertFrame(seq)
        If Not nativeSequence Is Nothing Then
            If seq.Count = nativeSequence.Count Then
                ' PowerPoint's Change Effect acts on the selected native effect
                ' at its authored position, even when viewing another click.
                If nativeRevision <> Hex$(CLng(h)) Then
                    If ClickPrefix(seq, insertFrame) <> insertAnchors Then
                        If ReplacedEntranceAnchor(seq) Then
                            FollowClick seq, insertFrame
                            watch = insertFrame
                        End If
                    End If
                    RememberNativeSequence seq
                    nativeRevision = Hex$(CLng(h))
                End If
            End If
        End If
    End If
    TLStepMetadata = Join(Array("STEPS", CleanField(doc.FullName), CStr(page.SlideID), _
        CStr(clicks), Hex$(CLng(h)), CStr(watch), reason, CStr(seq.Count)), vbTab)
End Function

Private Function SourceForInsert(ByVal ticket As String, ByRef endedReason As String) As Slide
    Dim d As Presentation, s As Slide
    If Len(ticket) = 0 Or ticket <> insertTicket Then Refuse "This insertion session has ended. Reopen the timeline."
    For Each d In Presentations
        If d Is insertDocument Then
            On Error Resume Next
            Set s = d.Slides.FindBySlideID(insertSlideID)
            On Error GoTo 0
            If s Is Nothing Then
                endedReason = "The original slide was removed. Its insertion session has ended."
                Exit Function
            End If
            Set SourceForInsert = s
            Exit Function
        End If
    Next d
    endedReason = "The original presentation was closed. Reopen its timeline to add objects."
End Function

Private Sub CollectTargets(ByVal seq As Sequence, ByVal targets As Collection)
    Dim e As Effect, id As Long
    For Each e In seq
        id = e.Shape.Id
        If ObjectIndex(targets, id) = 0 Then targets.Add id, "S" & CStr(id)
    Next e
End Sub

Private Function ContainsTarget(ByVal shp As Shape, ByVal targets As Collection) As Boolean
    Dim i As Long
    If ObjectIndex(targets, shp.Id) > 0 Then
        ContainsTarget = True
    ElseIf shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.Count
            If ContainsTarget(shp.GroupItems(i), targets) Then
                ContainsTarget = True
                Exit For
            End If
        Next i
    End If
End Function

Public Function TLInsertFinish(ByVal ticket As String) As String
    Dim m As TLModel, shp As Shape, added As New Collection, targets As New Collection
    Dim seenAfter As New Collection, id As Variant, attr As Variant, seq As Sequence
    Dim plan() As TLChange, count As Long, kept As Long, code As Long, details As String, targetFrame As Long
    On Error GoTo Failed
    Set m.page = SourceForInsert(ticket, details)
    If m.page Is Nothing Then
        TLInsertFinish = "ENDED" & vbTab & details
        Exit Function
    End If
    For Each shp In m.page.Shapes
        If ObjectIndex(insertKnown, shp.Id) = 0 Then added.Add shp
    Next shp
    If added.Count = 0 Then
        If m.page.Shapes.Count = insertLastCount Then
            TLInsertFinish = "NOCHANGE"
        Else
            ' A native delete or undo also invalidates the cached preview.
            TLInsertFinish = "OK"
            insertLastCount = m.page.Shapes.Count
        End If
        Exit Function
    End If
    If insertDocument.ReadOnly = msoTrue Then
        TLInsertFinish = "ENDED" & vbTab & "The presentation is read-only. PowerPoint kept the objects with their current timing."
        Exit Function
    End If

    targetFrame = ResolvedInsertFrame(m.page.TimeLine.MainSequence)
    If targetFrame < 0 Then
        TLInsertFinish = "ENDED" & vbTab & "The selected click changed. PowerPoint kept your new objects with their current timing. Choose a state to continue."
        Exit Function
    End If
    CollectTargets m.page.TimeLine.MainSequence, targets
    For Each seq In m.page.TimeLine.InteractiveSequences
        CollectTargets seq, targets
    Next seq

    ' Prepare the next tracking set before mutation so a lost reply or retry
    ' cannot add another entrance. Keep old IDs to recognize undo followed by redo.
    For Each id In insertKnown
        seenAfter.Add id, "S" & CStr(id)
    Next id
    ReDim plan(1 To added.Count * 7)
    For Each shp In added
        seenAfter.Add shp.Id, "S" & CStr(shp.Id)
        ' PowerPoint copies shape tags when pasting a legacy state copy. Only
        ' the original copies may claim v1 frame/object identities on this slide.
        For Each attr In Array("FLOW_FRAME", "FLOW_OBJECT", "FLOW_VISIBLE", "FLOW_END_X", "FLOW_END_Y", "FLOW_CLICK_MARKER")
            AddTag plan, count, shp, CStr(attr), ""
        Next attr
        If ContainsTarget(shp, targets) Or ContainsTarget(shp, insertKnown) Then
            kept = kept + 1
        ElseIf targetFrame > 0 Then
            count = count + 1
            plan(count).kind = C_EFFECT
            plan(count).preset = insertEntrance
            Set plan(count).obj = shp
            plan(count).stepNo = targetFrame
        End If
    Next shp
    ApplyChanges m, plan, count
    Set insertKnown = seenAfter
    RememberNativeSequence m.page.TimeLine.MainSequence
    insertLastCount = m.page.Shapes.Count
    If kept > 0 Then
        TLInsertFinish = "WARN" & vbTab & "PowerPoint kept the existing timing of pasted animations or grouped objects. Other new objects start at your selected state."
    Else
        TLInsertFinish = "OK"
    End If
    Exit Function
Failed:
    code = Err.Number
    details = Err.Description
    TLInsertFinish = Failure(HostFailure("Placing new objects in the selected state", code, details))
End Function
