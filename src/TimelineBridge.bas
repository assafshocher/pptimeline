Attribute VB_Name = "SlideFlowTimelineBridge"
Option Explicit

' The companion owns a temporary directory for each PowerPoint session.
' Preview artwork is built offscreen. Edits target native shapes and animations.
Private mArtFolder As String
Private mArtToken As String
Private mRenderedScene As String
Private mRenderedSteps As Long
Private mSimplifiedFrames() As Boolean
Private mCanReuse As Boolean
Private mInsertFolder As String
Private mInsertTicket As String
Private mInsertWarning As String
Private mInsertActive As Boolean
Private mInsertChanged As Boolean
Private mInsertSignalled As Boolean
Private mNewShapeSelected As Boolean
Private mNativeText As Collection
Private mCaretShape As Shape
Private mRibbonShapeID As String
Private mKeyboardTextShape As Shape
Private mKeyboardTextValue As String
Private mCaretBounds As String
Private mCaretOriginal As String
Private mNativeCaretFlag As Boolean
Private mInsertStateRequest As String
Private mFinishedFolder As String
Private mFinishedStatus As String
Private mInsertEvents As SFTInsertEvents
Private mInsertDoc As Presentation
Private mInsertWindow As DocumentWindow
Private mInsertPage As Long
Private mLiveFolder As String
Private mLiveLast As String
Private mLiveBusy As Boolean
Private mLivePending As Boolean
Private mChangingScene As Boolean

Public Function SessionPath(ByVal folder As String) As String
    Dim prefix As String, leaf As String, separator As String
#If Mac Then
    prefix = Environ$("TMPDIR")
    separator = "/"
#Else
    prefix = Environ$("TEMP")
    separator = "\"
#End If
    If Len(prefix) = 0 Then GoTo InvalidPath
    If Right$(prefix, 1) <> separator Then prefix = prefix & separator
    If Right$(folder, 1) = separator Then folder = Left$(folder, Len(folder) - 1)
#If Mac Then
    If StrComp(Left$(folder, Len(prefix)), prefix, vbBinaryCompare) <> 0 Then GoTo InvalidPath
#Else
    If StrComp(Left$(folder, Len(prefix)), prefix, vbTextCompare) <> 0 Then GoTo InvalidPath
#End If
    leaf = Mid$(folder, Len(prefix) + 1)
    If Not leaf Like "SlideFlowTimeline-?*" Or Len(leaf) > 92 Then GoTo InvalidPath
    If leaf Like "*[!A-Za-z0-9-]*" Then GoTo InvalidPath
    SessionPath = folder & separator
    Exit Function
InvalidPath:
    Err.Raise vbObjectError + 410, "PPTimeline", "The timeline session folder is invalid. Reopen Timeline."
End Function

Private Function CleanField(ByVal value As String) As String
    CleanField = Replace(Replace(Replace(value, vbTab, " "), vbCr, " "), vbLf, " ")
End Function

Private Function Num(ByVal value As Double) As String
    Num = Trim$(Str$(value))
End Function

Public Sub TLUTF8Buffer(ByVal value As String, ByRef bytes() As Byte, ByRef n As Long)
    Dim i As Long, code As Long, second As Long
    n = 0
    ReDim bytes(0 To Len(value) * 3 + 3)
    For i = 1 To Len(value)
        code = AscW(Mid$(value, i, 1)) And &HFFFF&
        If code >= &HD800& And code <= &HDBFF& And i < Len(value) Then
            second = AscW(Mid$(value, i + 1, 1)) And &HFFFF&
            If second >= &HDC00& And second <= &HDFFF& Then
                code = &H10000 + (code - &HD800&) * 1024 + second - &HDC00&
                i = i + 1
            End If
        End If
        Select Case code
        Case 0 To 127
            bytes(n) = code: n = n + 1
        Case 128 To 2047
            bytes(n) = 192 Or (code \ 64)
            bytes(n + 1) = 128 Or (code And 63): n = n + 2
        Case 2048 To 65535
            bytes(n) = 224 Or (code \ 4096)
            bytes(n + 1) = 128 Or ((code \ 64) And 63)
            bytes(n + 2) = 128 Or (code And 63): n = n + 3
        Case Else
            bytes(n) = 240 Or (code \ 262144)
            bytes(n + 1) = 128 Or ((code \ 4096) And 63)
            bytes(n + 2) = 128 Or ((code \ 64) And 63)
            bytes(n + 3) = 128 Or (code And 63): n = n + 4
        End Select
    Next i
End Sub

Private Sub UTF8Text(ByVal file As String, ByVal value As String)
    Dim bytes() As Byte, n As Long, h As Integer, failure As Long, message As String
    TLUTF8Buffer value, bytes, n
    On Error GoTo Failed
    h = FreeFile
    Open file For Output As #h
    Close #h
    If n > 0 Then
        ReDim Preserve bytes(0 To n - 1)
        h = FreeFile
        Open file For Binary Access Write As #h
        Put #h, 1, bytes
        Close #h
    End If
    Exit Sub
Failed:
    failure = Err.Number: message = Err.Description
    On Error Resume Next
    Close #h
    On Error GoTo 0
    Err.Raise failure, "PPTimeline", message
End Sub

Private Sub RecordError(ByVal dir As String, ByVal message As String)
    On Error Resume Next
    If Len(dir) <> 0 Then UTF8Text dir & "status.txt", "ERROR" & vbTab & CleanField(message)
End Sub

Public Function TLStatus(ByVal folder As String) As Long
    Dim dir As String, w As DocumentWindow, s As Slide, d As Presentation
    Dim l As Long, t As Long, r As Long, b As Long, geom As String
    On Error GoTo Failed
    dir = SessionPath(folder)
    If SlideShowWindows.Count > 0 Then
        UTF8Text dir & "geometry.tsv", "SHOW"
        Exit Function
    End If
    If Windows.Count = 0 Then GoTo Idle
    Set w = ActiveWindow
    If w.WindowState = ppWindowMinimized Then
        UTF8Text dir & "geometry.tsv", "SUSPEND"
        Exit Function
    End If
    If w.ViewType <> ppViewNormal And w.ViewType <> ppViewSlide Then GoTo Idle
    Set s = w.View.Slide
    Set d = w.Presentation
    l = w.PointsToScreenPixelsX(0)
    t = w.PointsToScreenPixelsY(0)
    r = w.PointsToScreenPixelsX(d.PageSetup.SlideWidth)
    b = w.PointsToScreenPixelsY(d.PageSetup.SlideHeight)
    geom = "GEOM" & vbTab & CleanField(d.FullName) & vbTab & CStr(s.SlideID) & vbTab & _
        Num(w.Left) & vbTab & Num(w.Top) & vbTab & Num(w.Width) & vbTab & Num(w.Height) & vbTab & _
        CStr(l) & vbTab & CStr(t) & vbTab & CStr(r - l) & vbTab & CStr(b - t) & vbTab & CStr(s.Shapes.Count)
    UTF8Text dir & "geometry.tsv", geom
    TLStatus = 1
    Exit Function
Idle:
    UTF8Text dir & "geometry.tsv", "IDLE" & vbTab & "Open a slide in PowerPoint's Normal view."
    Exit Function
Failed:
    RecordError dir, "PowerPoint could not locate the slide canvas. Click inside the slide and try again."
    TLStatus = -1
End Function

' Passive geometry checks leave focus alone. An explicit state selection may
' need the slide pane before PowerPoint can translate slide points to pixels.
Public Function TLStateStatus(ByVal folder As String) As Long
    Dim result As Long, w As DocumentWindow, p As Pane
    result = TLStatus(folder)
    TLStateStatus = result
    If result <> -1 Then Exit Function
    On Error GoTo Finished
    Set w = ActiveWindow
    If w.ViewType <> ppViewNormal Or w.ActivePane.ViewType = ppViewSlide Then Exit Function
    For Each p In w.Panes
        If p.ViewType = ppViewSlide Then
            p.Activate
            TLStateStatus = TLStatus(folder)
            Exit Function
        End If
    Next p
Finished:
End Function

Private Sub DeleteFile(ByVal file As String)
    On Error Resume Next
    Kill file
End Sub

Private Sub ConnectEvents()
    If mInsertEvents Is Nothing Then
        Set mInsertEvents = New SFTInsertEvents
        Set mInsertEvents.PPT = Application
    End If
End Sub

Private Sub DisconnectUnusedEvents()
    If Len(mLiveFolder) > 0 Or Len(mInsertTicket) > 0 Then Exit Sub
    TLReleaseDragHistory Nothing
    If Not mInsertEvents Is Nothing Then Set mInsertEvents.PPT = Nothing
    Set mInsertEvents = Nothing
End Sub

Private Sub PublishSteps(ByVal value As String)
    If value = mLiveLast Then Exit Sub
    UTF8Text mLiveFolder & "live-steps.tmp", value
    DeleteFile mLiveFolder & "live-steps.tsv"
    Name mLiveFolder & "live-steps.tmp" As mLiveFolder & "live-steps.tsv"
    mLiveLast = value
End Sub

Private Sub ReviewNativeEffects(ByVal page As Slide)
    Dim notice As String
    If Not OnWatchedSlide() Then Exit Sub
    notice = TLTrackNativeAnimation(mInsertTicket, page)
    If Len(notice) = 0 Then Exit Sub
    UTF8Text mInsertFolder & "animation-notice.tmp", notice
    DeleteFile mInsertFolder & "animation-notice.txt"
    Name mInsertFolder & "animation-notice.tmp" As mInsertFolder & "animation-notice.txt"
End Sub

Private Function RefreshLiveSteps(Optional ByVal showEnded As Boolean = False) As Long
    Dim w As DocumentWindow, page As Slide, value As String, attr As Long
    If Len(mLiveFolder) = 0 Or mLiveBusy Or mChangingScene Or mInsertActive Then Exit Function
    mLiveBusy = True
    ' A helper closed or replaced outside PowerPoint stops using native events.
    On Error GoTo MissingFolder
    attr = GetAttr(Left$(mLiveFolder, Len(mLiveFolder) - 1))
    On Error GoTo Finished
    value = "IDLE"
    If SlideShowWindows.Count > 0 And Not showEnded Then
        value = "SHOW"
    ElseIf Windows.Count > 0 Then
        Set w = ActiveWindow
        If w.ViewType = ppViewNormal Or w.ViewType = ppViewSlide Then
            Set page = w.View.Slide
            ReviewNativeEffects page
            value = TLStepMetadata(w.Presentation, page)
        End If
    End If
    PublishSteps value
    If mLivePending Then
        DeleteFile mLiveFolder & "metadata-pending"
        mLivePending = False
    End If
    RefreshLiveSteps = 1
Finished:
    mLiveBusy = False
    Exit Function
MissingFolder:
    mLiveFolder = ""
    mLiveLast = ""
    DisconnectUnusedEvents
    Resume Finished
End Function

' The companion calls this once on opening, then only after settled native
' animation edits that did not raise a selection or navigation event.
Public Function TLLiveSteps(ByVal folder As String) As Long
    Dim dir As String
    On Error GoTo Finished
    dir = SessionPath(folder)
    If dir <> mLiveFolder Then
        mLiveLast = ""
        mLivePending = False
    End If
    mLiveFolder = dir
    ConnectEvents
    TLLiveSteps = RefreshLiveSteps()
Finished:
End Function

Public Function TLLiveStop(ByVal folder As String) As Long
    If SessionPath(folder) = mLiveFolder Then
        If mLivePending Then DeleteFile mLiveFolder & "metadata-pending"
        mLivePending = False
        mLiveFolder = ""
        mLiveLast = ""
        DisconnectUnusedEvents
    End If
    TLLiveStop = 1
End Function

' A saved local source can be imported directly. A dirty or unsaved source
' first gets a short-lived native snapshot so the preview includes current edits.
Private Function Artwork(ByVal dir As String, ByVal doc As Presentation, ByVal source As Slide, ByVal reuse As Boolean) As Presentation
    Dim tempDoc As Presentation, designCopy As Design, imported As Slide
    Dim sourcePath As String, snapshot As String, savedArt As String, problem As String
    savedArt = dir & "artwork.pptx"
    On Error GoTo Failed
    If reuse Then
        Set Artwork = Presentations.Open(savedArt, msoTrue, msoFalse, msoFalse)
        Exit Function
    End If
#If Mac Then
    If doc.Saved = msoTrue And Left$(doc.FullName, 1) = "/" Then
#Else
    If doc.Saved = msoTrue And doc.FullName Like "[A-Za-z]:\*" Then
#End If
        sourcePath = doc.FullName
    Else
        snapshot = dir & "source-snapshot.pptx"
        DeleteFile snapshot
        doc.SaveCopyAs snapshot, ppSaveAsOpenXMLPresentation
        sourcePath = snapshot
    End If
    Set tempDoc = Presentations.Add(msoFalse)
    tempDoc.PageSetup.SlideWidth = doc.PageSetup.SlideWidth
    tempDoc.PageSetup.SlideHeight = doc.PageSetup.SlideHeight
    Set designCopy = tempDoc.Designs.Clone(source.Design)
    If tempDoc.Designs.Count > 1 Then
        If tempDoc.Designs(1).Index <> designCopy.Index Then tempDoc.Designs(1).Delete
    End If
    tempDoc.Slides.InsertFromFile sourcePath, 0, source.SlideIndex, source.SlideIndex
    If Len(snapshot) > 0 Then DeleteFile snapshot
    If tempDoc.Slides.Count <> 1 Then Err.Raise 5, , "PowerPoint could not render this slide."
    Set imported = tempDoc.Slides(1)
    If imported.Shapes.Count <> source.Shapes.Count Then Err.Raise 5, , "The slide changed during preview. Reopen Timeline."
    imported.DisplayMasterShapes = source.DisplayMasterShapes
    If source.FollowMasterBackground = msoFalse And source.Background.Fill.Type = msoFillSolid Then
        imported.FollowMasterBackground = msoFalse
        imported.Background.Fill.Solid
        imported.Background.Fill.ForeColor.RGB = source.Background.Fill.ForeColor.RGB
        imported.Background.Fill.Transparency = source.Background.Fill.Transparency
    End If
    DeleteFile savedArt
    tempDoc.SaveAs savedArt, ppSaveAsOpenXMLPresentation
    Set Artwork = tempDoc
    Exit Function
Failed:
    problem = Err.Description
    On Error Resume Next
    If Len(snapshot) > 0 Then DeleteFile snapshot
    If Not tempDoc Is Nothing Then
        tempDoc.Saved = msoTrue
        tempDoc.Close
    End If
    On Error GoTo 0
    Err.Raise vbObjectError + 411, "PPTimeline", "Preview could not be created. " & problem
End Function

Public Function TLScaleArtwork(ByVal page As Slide, ByVal original As Shape, ByVal path As String, _
                              ByVal w As Long, ByVal h As Long, ByRef simplified As Boolean, Optional ByVal vectorFile As String = "") As Shape
    Dim picture As Shape, angle As Single
    Dim x As Single, y As Single, problem As String
    angle = original.Rotation
    x = original.Left
    y = original.Top
    original.Visible = msoTrue
    ' Scaling the rendered art preserves text, corners and line widths. All of
    ' these operations are on the windowless scratch slide.
    On Error Resume Next
    If angle <> 0 Then original.Rotation = 0
    If Len(vectorFile) > 0 Then
        DeleteFile vectorFile
        original.Export vectorFile, 6  ' ppShapeFormatSVG on recent PowerPoint versions
        If Err.Number = 0 Then Set picture = page.Shapes.AddPicture(vectorFile, msoFalse, msoTrue, x, y, original.Width, original.Height)
        Err.Clear
    End If
    If picture Is Nothing Then
        DeleteFile path
        original.Export path, ppShapeFormatPNG, w, h, ppRelativeToSlide
        If Err.Number <> 0 Then
            Err.Clear
            original.Export path, ppShapeFormatPNG
        End If
        If Err.Number = 0 Then Set picture = page.Shapes.AddPicture(path, msoFalse, msoTrue, x, y, original.Width, original.Height)
    End If
    Err.Clear
    On Error GoTo Failed
    If angle <> 0 Then original.Rotation = angle
    original.Left = x
    original.Top = y
    If picture Is Nothing Then
        Set picture = original.Duplicate.Item(1)
        simplified = True
    End If
    original.Visible = msoFalse
    picture.LockAspectRatio = msoFalse
    picture.Rotation = angle
    TLPlaceCopyAbove page, picture, original
    Set TLScaleArtwork = picture
    Exit Function
Failed:
    problem = Err.Description
    Err.Raise vbObjectError + 413, "PPTimeline", "PowerPoint could not render the scaled object. " & problem
End Function

Public Sub TLFrameOffsets(ByRef rows() As String, ByVal lastState As Long, ByRef starts() As Long)
    Dim state As Long, cursor As Long, prefix As String
    ReDim starts(0 To lastState + 1)
    cursor = 1
    For state = 0 To lastState
        starts(state) = cursor
        prefix = "SHAPE" & vbTab & CStr(state) & vbTab
        Do While cursor <= UBound(rows)
            If Left$(rows(cursor), Len(prefix)) <> prefix Then Exit Do
            cursor = cursor + 1
        Loop
    Next state
    starts(lastState + 1) = cursor
End Sub

Private Function SameFrameRows(ByRef rows() As String, ByRef starts() As Long, _
                               ByRef prior() As String, ByRef oldStarts() As Long, ByVal state As Long) As Boolean
    Dim offset As Long, count As Long
    count = starts(state + 1) - starts(state)
    If count <> oldStarts(state + 1) - oldStarts(state) Then Exit Function
    For offset = 0 To count - 1
        If StrComp(rows(starts(state) + offset), prior(oldStarts(state) + offset), vbBinaryCompare) <> 0 Then Exit Function
    Next offset
    SameFrameRows = True
End Function

Private Sub RenderScene(ByVal dir As String, ByRef scene As String)
    Dim rows() As String, fields() As String, header() As String, doc As Presentation, source As Slide
    Dim scratch As Presentation, page As Slide, shp As Shape, state As Long, lastState As Long
    Dim rowIndex As Long, i As Long, j As Long, z As Long, w As Long, h As Long
    Dim issue As String, reuse As Boolean, exported As New Collection
    Dim originals() As Shape, scaled() As Shape, simplified() As Boolean
    Dim baseWidth() As Single, baseHeight() As Single, drawWidth As Single, drawHeight As Single
    Dim notes As String, usedSimplified As Boolean, cached As Boolean, sameFramesAvailable As Boolean
    Dim prior() As String, starts() As Long, oldStarts() As Long, stateFile As String
    Dim placed() As Shape, seen() As Long, lastX() As Single, lastY() As Single
    Dim lastW() As Single, lastH() As Single, x As Single, y As Single, switched As Boolean
    Dim newSimplified() As Boolean
    On Error GoTo Failed
    rows = Split(Replace(scene, vbCr, ""), vbLf)
    header = Split(rows(0), vbTab)
    lastState = CLng(Val(header(4)))
    Set doc = ActivePresentation
    Set source = ActiveWindow.View.Slide
    reuse = mCanReuse And dir = mArtFolder
    mCanReuse = False
    If reuse Then
        On Error Resume Next
        Set scratch = Artwork(dir, doc, source, True)
        On Error GoTo Failed
    End If
    If scratch Is Nothing Then
        reuse = False
        Set scratch = Artwork(dir, doc, source, False)
    End If
    TLFrameOffsets rows, lastState, starts
    sameFramesAvailable = reuse And mRenderedSteps = lastState And Len(mRenderedScene) > 0
    If sameFramesAvailable Then
        prior = Split(mRenderedScene, vbLf)
        TLFrameOffsets prior, lastState, oldStarts
    End If
    ReDim newSimplified(0 To lastState)
    Set page = scratch.Slides(1)
    If page.Shapes.Count <> source.Shapes.Count Then Err.Raise 5, , "The slide's objects changed. Reopen Timeline."
    w = 1280
    h = CLng(w * scratch.PageSetup.SlideHeight / scratch.PageSetup.SlideWidth)
    If h > 1500 Then
        h = 1500
        w = CLng(h * scratch.PageSetup.SlideWidth / scratch.PageSetup.SlideHeight)
    End If
    ' Render the complete slide from its windowless copy, before changing
    ' visibility for the numbered frames. A numbered drag changes only paths.
    If Not reuse Or Len(VBA.Dir$(dir & "master.png")) = 0 Then page.Export dir & "master.png", "PNG", w, h
    For j = page.TimeLine.MainSequence.Count To 1 Step -1
        page.TimeLine.MainSequence(j).Delete
    Next j
    ReDim originals(0 To page.Shapes.Count)
    ReDim scaled(0 To page.Shapes.Count)
    ReDim simplified(0 To page.Shapes.Count)
    ReDim baseWidth(0 To page.Shapes.Count)
    ReDim baseHeight(0 To page.Shapes.Count)
    ReDim placed(0 To page.Shapes.Count)
    ReDim seen(0 To page.Shapes.Count)
    ReDim lastX(0 To page.Shapes.Count)
    ReDim lastY(0 To page.Shapes.Count)
    ReDim lastW(0 To page.Shapes.Count)
    ReDim lastH(0 To page.Shapes.Count)
    For j = 1 To page.Shapes.Count
        Set originals(j) = page.Shapes(j)
        baseWidth(j) = source.Shapes(j).Width
        baseHeight(j) = source.Shapes(j).Height
        originals(j).Visible = msoFalse
    Next j
    page.Export dir & "background.png", "PNG", w, h
    For state = 0 To lastState
        stateFile = dir & "state-" & CStr(state) & ".png"
        cached = False
        If sameFramesAvailable Then
            If SameFrameRows(rows, starts, prior, oldStarts, state) Then cached = Len(VBA.Dir$(stateFile)) > 0
        End If
        If cached Then
            usedSimplified = mSimplifiedFrames(state)
        Else
            usedSimplified = False
            For rowIndex = starts(state) To starts(state + 1) - 1
                fields = Split(rows(rowIndex), vbTab)
                z = CLng(Val(fields(7)))
                drawWidth = CSng(Val(fields(5)))
                drawHeight = CSng(Val(fields(6)))
                x = CSng(Val(fields(3)))
                y = CSng(Val(fields(4)))
                Set shp = originals(z)
                If Abs(drawWidth - baseWidth(z)) > 0.01 Or Abs(drawHeight - baseHeight(z)) > 0.01 Then
                    If scaled(z) Is Nothing Then
                        Set scaled(z) = TLScaleArtwork(page, shp, dir & "scaled-" & fields(2) & ".png", w * 2, h * 2, simplified(z))
                    End If
                    Set shp = scaled(z)
                    If drawWidth <> lastW(z) Then shp.Width = drawWidth
                    If drawHeight <> lastH(z) Then shp.Height = drawHeight
                    If simplified(z) Then usedSimplified = True
                End If
                switched = Not (placed(z) Is shp)
                If switched Then
                    If Not placed(z) Is Nothing Then placed(z).Visible = msoFalse
                    shp.Visible = msoTrue
                    Set placed(z) = shp
                End If
                If switched Or x <> lastX(z) Or drawWidth <> lastW(z) Then shp.Left = x
                If switched Or y <> lastY(z) Or drawHeight <> lastH(z) Then shp.Top = y
                lastX(z) = x
                lastY(z) = y
                lastW(z) = drawWidth
                lastH(z) = drawHeight
                seen(z) = state + 1
                If fields(9) = "1" Then ExportSprite dir, shp, fields(2), exported, reuse
            Next rowIndex
            For z = 1 To UBound(originals)
                If seen(z) <> state + 1 And Not placed(z) Is Nothing Then
                    placed(z).Visible = msoFalse
                    Set placed(z) = Nothing
                End If
            Next z
            page.Export stateFile, "PNG", w, h
        End If
        newSimplified(state) = usedSimplified
        If usedSimplified Then notes = notes & vbLf & "NOTICE" & vbTab & CStr(state) & vbTab & _
            "PowerPoint used a simplified preview for scaled artwork on this click."
    Next state
    ' A known geometry-only commit may reuse the existing source artwork and the
    ' PNGs for states whose complete ordered shape records still match.
    mRenderedScene = ""
    If Len(scene) <= 4000000 Then mRenderedScene = Replace(scene, vbCr, "")
    mRenderedSteps = lastState
    mSimplifiedFrames = newSimplified
    scene = scene & notes
    scratch.Saved = msoTrue
    scratch.Close
    mArtFolder = dir
    mArtToken = header(1)
    Exit Sub
Failed:
    issue = Err.Description
    mRenderedScene = ""
    On Error Resume Next
    If Not scratch Is Nothing Then
        scratch.Saved = msoTrue
        scratch.Close
    End If
    On Error GoTo 0
    Err.Raise vbObjectError + 412, "PPTimeline", issue
End Sub

Private Sub ExportSprite(ByVal dir As String, ByVal shp As Shape, ByVal id As String, ByVal exported As Collection, ByVal reuse As Boolean)
    ' Sprite is only a drag aid. Export once per native shape per render pass.
    On Error Resume Next
    Dim key As String
    key = "S" & id
    exported.Add True, key
    If Err.Number <> 0 Then Exit Sub
    Dim sprite As String
    sprite = dir & "shape-" & CStr(CLng(Val(id))) & ".png"
    If reuse And Len(VBA.Dir$(sprite)) > 0 Then Exit Sub
    If Not reuse Then DeleteFile sprite
    shp.Export sprite, ppShapeFormatPNG
End Sub

Public Function TLLoad(ByVal folder As String) As Long
    Dim dir As String, scene As String
    On Error GoTo Failed
    dir = SessionPath(folder)
    If SlideShowWindows.Count > 0 Then Err.Raise 5, , "Return to the slide editor to open Timeline."
    scene = TLScene()
    If Left$(scene, 6) <> "SCENE" & vbTab Then
        UTF8Text dir & "status.txt", scene
        Exit Function
    End If
    mChangingScene = True
    RenderScene dir, scene
    mChangingScene = False
    UTF8Text dir & "scene.tsv", scene
    UTF8Text dir & "status.txt", "OK"
    TLLoad = 1
    Exit Function
Failed:
    mChangingScene = False
    RecordError dir, CStr(Err.Number) & " " & Err.Description
End Function

Private Function ReadRequest(ByVal dir As String) As String
    Dim handle As Integer, length As Long, message As String, value As String
    On Error GoTo Failed
    handle = FreeFile
    Open dir & "request.tsv" For Binary Access Read As #handle
    length = LOF(handle)
    If length < 1 Or length > 1024 Then Err.Raise 5, , "Invalid timeline edit."
    value = Space$(length)
    Get #handle, 1, value
    Close #handle
    ReadRequest = value
    Exit Function
Failed:
    message = "Reading edit: " & CStr(Err.Number) & " " & Err.Description
    On Error Resume Next
    Close #handle
    On Error GoTo 0
    Err.Raise 5, "PPTimeline", message
End Function

Public Function TLCommit(ByVal folder As String) As Long
    Dim args As String
    Dim dir As String, reply As String, fields() As String
    Dim stage As String, failure As String
    On Error GoTo Failed
    stage = "Checking the timeline session"
    dir = SessionPath(folder)
    stage = "Reading the move"
    args = ReadRequest(dir)
    stage = "Applying the edit"
    mChangingScene = True
    reply = TLMove(args)
    mChangingScene = False
    stage = "Recording the edit"
    UTF8Text dir & "status.txt", reply
    If reply = "OK" Then
        fields = Split(args, vbTab)
        ' Start changes the native layout, so the saved artwork and Master
        ' thumbnail both need fresh source geometry.
        mCanReuse = (CLng(fields(1)) > 0 And mArtFolder = dir And mArtToken = fields(0))
        TLCommit = 1
    End If
    Call RefreshLiveSteps
    Exit Function
Failed:
    mChangingScene = False
    failure = stage & ": " & CStr(Err.Number) & " " & Err.Description
    RecordError dir, failure
End Function

Public Function TLAppendBridge(ByVal folder As String) As Long
    Dim token As String
    Dim dir As String, reply As String
    Dim stage As String, failure As String
    On Error GoTo Failed
    stage = "Checking the timeline session"
    dir = SessionPath(folder)
    stage = "Reading the state"
    token = ReadRequest(dir)
    stage = "Applying the edit"
    mChangingScene = True
    reply = TLAppend(token)
    mChangingScene = False
    stage = "Recording the edit"
    UTF8Text dir & "status.txt", reply
    mCanReuse = False
    If reply = "OK" Then TLAppendBridge = 1
    Call RefreshLiveSteps
    Exit Function
Failed:
    mChangingScene = False
    failure = stage & ": " & CStr(Err.Number) & " " & Err.Description
    RecordError dir, failure
End Function

Public Function TLAuthorBridge(ByVal folder As String) As Long
    Dim dir As String, reply As String, detail As String
    On Error GoTo Failed
    dir = SessionPath(folder)
    mChangingScene = True
    reply = TLAuthor(ReadRequest(dir))
    mChangingScene = False
    UTF8Text dir & "status.txt", reply
    If reply = "OK" Then
        mCanReuse = False
        TLAuthorBridge = 1
    End If
    Call RefreshLiveSteps
    Exit Function
Failed:
    detail = Err.Description
    mChangingScene = False
    RecordError dir, detail
End Function

Public Function TLSelectObject(ByVal folder As String, ByVal token As String, ByVal clickIndex As String, ByVal shapeID As String, Optional ByVal forRibbon As String = "") As Long
    Dim dir As String
    On Error GoTo Failed
    dir = SessionPath(folder)
    If dir <> mInsertFolder Or Not OnWatchedSlide() Then Err.Raise 5, , "The active slide changed."
    If Len(clickIndex) = 0 Or clickIndex Like "*[!0-9]*" Then Err.Raise 5, , "Invalid timeline state."
    If Len(shapeID) = 0 Or shapeID Like "*[!0-9]*" Then Err.Raise 5, , "Invalid shape."
    TLSelectVisible mInsertTicket, token, CLng(clickIndex), CLng(shapeID)
    mRibbonShapeID = ""
    If forRibbon = "ribbon" And shapeID <> "0" Then mRibbonShapeID = shapeID
    TLSelectObject = 1
    Exit Function
Failed:
    RecordError dir, Err.Description
End Function

' Keep an object selected only in the projected state. Anchor native keyboard
' input to the slide editing pane before clearing a previous source selection.
Public Function TLFocusStateCanvas(ByVal folder As String) As Long
    Dim panel As Pane
    On Error GoTo Finished
    If SessionPath(folder) <> mInsertFolder Or Not OnWatchedSlide() Then Exit Function
    If ActiveWindow.ActivePane.ViewType <> ppViewSlide Then
        For Each panel In ActiveWindow.Panes
            If panel.ViewType = ppViewSlide Then
                panel.Activate
                Exit For
            End If
        Next panel
    End If
    If ActiveWindow.ActivePane.ViewType <> ppViewSlide Then Exit Function
    If ActiveWindow.Selection.Type <> ppSelectionNone Then ActiveWindow.Selection.Unselect
    If ActiveWindow.ActivePane.ViewType = ppViewSlide And ActiveWindow.Selection.Type = ppSelectionNone Then TLFocusStateCanvas = 1
Finished:
End Function

' The first non-Delete input on the local state responder uses Office's own
' editing command. Revalidate the exact projected object before touching it.
Public Function TLStateKeyboardCommand(ByVal folder As String, ByVal token As String, ByVal clickIndex As String, ByVal shapeID As String, ByVal command As String, ByVal value As String) As Long
    Dim dir As String, shp As Shape, target As TextRange, shapes As ShapeRange
    On Error GoTo Failed
    dir = SessionPath(folder)
    If dir <> mInsertFolder Or Not OnWatchedSlide() Then Err.Raise 5, , "The active slide changed."
    If Len(clickIndex) = 0 Or clickIndex Like "*[!0-9]*" Or Len(shapeID) = 0 Or shapeID Like "*[!0-9]*" Then Err.Raise 5
    If command = "appendText" Or command = "backspace" Or command = "forwardDelete" Then
        ' The original stamp includes the old text. Certify the continuation
        ' with the exact object and text last written in this insertion watch.
        Set shp = mKeyboardTextShape
        If shp Is Nothing Then Err.Raise 5, , "The native text session ended."
        If shp.Id <> CLng(shapeID) Then Err.Raise 5, , "The selected text box changed."
        If StrComp(shp.TextFrame.TextRange.Text, mKeyboardTextValue, vbBinaryCompare) <> 0 Then Err.Raise 5, , "The text changed in PowerPoint."
        If ActiveWindow.Selection.Type = ppSelectionText Then
            Dim selected As Shape
            Set selected = TextShape(ActiveWindow.Selection)
            If selected Is Nothing Then Err.Raise 5
            If selected.Id <> shp.Id Then Err.Raise 5, , "The native text selection changed."
        ElseIf ActiveWindow.Selection.Type = ppSelectionShapes Then
            If ActiveWindow.Selection.ShapeRange.Count <> 1 Then Err.Raise 5
            If ActiveWindow.Selection.ShapeRange(1).Id <> shp.Id Then Err.Raise 5, , "The native selection moved to another shape."
        Else
            Err.Raise 5, , "The native selection changed."
        End If
        Set target = shp.TextFrame.TextRange
        If command = "appendText" Then
            target.InsertAfter value
        ElseIf command = "backspace" And target.Length > 0 Then
            Dim last As TextRange, unit As Long
            Set last = target.Characters(target.Length, 1)
            If Len(last.Text) = 1 And target.Length > 1 Then
                unit = AscW(last.Text) And &HFFFF&
                If unit >= &HDC00& And unit <= &HDFFF& Then Set last = target.Characters(target.Length - 1, 2)
            End If
            last.Delete
        End If
        ' During this short handoff the text insertion point is at the end,
        ' so forward Delete cannot remove a character.
        TLStateKeyboardCommand = KeyboardTextCaret(shp)
        Exit Function
    End If
    If command = "type" Or command = "editText" Then
        Set mKeyboardTextShape = Nothing
        mKeyboardTextValue = ""
    End If
    TLSelectVisible mInsertTicket, token, CLng(clickIndex), CLng(shapeID)
    Set shp = ActiveWindow.Selection.ShapeRange(1)
    Select Case command
        Case "paste"
            ActiveWindow.Selection.Unselect
            Set shapes = ActiveWindow.View.Slide.Shapes.Paste
            shapes.Select
        Case "copy"
            shp.Copy
        Case "save"
            ActivePresentation.Save
        Case "undo"
            Application.CommandBars.ExecuteMso "Undo"
        Case "redo"
            Application.CommandBars.ExecuteMso "Redo"
        Case "selectAll"
            ActiveWindow.View.Slide.Shapes.SelectAll
        Case "duplicate"
            Set shapes = shp.Duplicate
            shapes.Select
        Case "editText", "type"
            If shp.HasTextFrame <> msoTrue Then Err.Raise 5, , "This object has no editable text."
            Set target = shp.TextFrame.TextRange
            If command = "type" Then target.Text = value
            TLStateKeyboardCommand = KeyboardTextCaret(shp)
            Exit Function
        Case Else
            Err.Raise 5, , "Unknown state keyboard command."
    End Select
    TLStateKeyboardCommand = 1
    Exit Function
Failed:
    RecordError dir, Err.Description
End Function

Private Function KeyboardTextCaret(ByVal shp As Shape) As Long
    Set mKeyboardTextShape = shp
    mKeyboardTextValue = shp.TextFrame.TextRange.Text
    ' Some Mac builds update the text before they switch selection type.
    ' The write succeeded even if the native caret is not ready yet.
    KeyboardTextCaret = 2
    On Error Resume Next
    With shp.TextFrame.TextRange
        .Characters(.Length + 1, 0).Select
    End With
    If ActiveWindow.Selection.Type = ppSelectionText Then
        TrackNativeSelection ActiveWindow.Selection
        KeyboardTextCaret = 1
    End If
End Function

' Check the native selection after a projected Delete keystroke was consumed.
' A changed caret, pane, window or selected object leaves the slide untouched.
Public Function TLIsStateShapeSelected(ByVal folder As String, ByVal shapeID As String) As Long
    On Error GoTo Finished
    If SessionPath(folder) <> mInsertFolder Or Not OnWatchedSlide() Then Exit Function
    If ActiveWindow.ActivePane.ViewType <> ppViewSlide Then Exit Function
    With ActiveWindow.Selection
        If .Type <> ppSelectionShapes Then Exit Function
        If .ShapeRange.Count <> 1 Then Exit Function
        If CStr(.ShapeRange(1).Id) = shapeID Then TLIsStateShapeSelected = 1
    End With
Finished:
End Function

Private Sub ReleaseRibbonShape()
    Dim previous As String
    previous = mRibbonShapeID
    mRibbonShapeID = ""
    If Len(previous) = 0 Then Exit Sub
    On Error GoTo Finished
    ' Address the window which lent the selection. Switching documents may
    ' have already activated a different slide with the same native shape ID.
    If mInsertWindow Is Nothing Then Exit Sub
    If Not (mInsertWindow.Presentation Is mInsertDoc) Then Exit Sub
    If mInsertWindow.View.Slide.SlideID <> mInsertPage Then Exit Sub
    If mInsertWindow.ActivePane.ViewType <> ppViewSlide Then Exit Sub
    With mInsertWindow.Selection
        If .Type <> ppSelectionShapes Then Exit Sub
        If .ShapeRange.Count <> 1 Then Exit Sub
        If CStr(.ShapeRange(1).Id) = previous Then .Unselect
    End With
Finished:
End Sub

' A stale release cannot clear a later watch, a text caret or another object.
Public Function TLReleaseRibbonSelection(ByVal folder As String, ByVal token As String, ByVal clickIndex As String, ByVal shapeID As String) As Long
    Dim f() As String
    On Error GoTo Finished
    If SessionPath(folder) <> mInsertFolder Or shapeID <> mRibbonShapeID Then Exit Function
    f = Split(mInsertStateRequest, vbTab)
    If UBound(f) < 1 Then Exit Function
    If f(0) <> token Or f(1) <> clickIndex Then Exit Function
    ReleaseRibbonShape
    TLReleaseRibbonSelection = 1
Finished:
End Function

Public Function TLUpdateEntrance(ByVal folder As String, ByVal preset As String) As Long
    Dim dir As String
    On Error GoTo Failed
    dir = SessionPath(folder)
    If dir <> mInsertFolder Or Not OnWatchedSlide() Then Exit Function
    If Len(preset) = 0 Or preset Like "*[!0-9]*" Then Exit Function
    If TLSetInsertEntrance(mInsertTicket, CLng(preset)) Then TLUpdateEntrance = 1
    Exit Function
Failed:
    RecordError dir, Err.Description
End Function

Private Sub ReleaseInsertion()
    ReleaseRibbonShape
    If Len(mInsertFolder) > 0 Then
        DeleteFile mInsertFolder & "insert-show"
        DeleteFile mInsertFolder & "insert-native-edit"
        DeleteFile mInsertFolder & "insert-native-settled"
        DeleteFile mInsertFolder & "insert-native-caret"
        DeleteFile mInsertFolder & "insert-caret-bounds"
    End If
    mCaretBounds = ""
    Set mKeyboardTextShape = Nothing
    mKeyboardTextValue = ""
    Set mInsertDoc = Nothing
    Set mInsertWindow = Nothing
    If Len(mInsertTicket) > 0 Then TLInsertEnd mInsertTicket
    mInsertTicket = ""
    mInsertFolder = ""
    mInsertWarning = ""
    mInsertPage = 0
    mInsertStateRequest = ""
    mInsertChanged = False
    mInsertSignalled = False
    mNewShapeSelected = False
    mNativeCaretFlag = False
    Set mNativeText = Nothing
    Set mCaretShape = Nothing
    mCaretOriginal = ""
    DisconnectUnusedEvents
End Sub

Public Function TLBeginInsert(ByVal folder As String) As Long
    Dim dir As String, f() As String, frame As Long, reply As String, detail As String
    Dim source As Presentation, page As Slide, began As Boolean, request As String, oldDir As String, preset As Long
    On Error GoTo Failed
    dir = SessionPath(folder)
    request = ReadRequest(dir)
    f = Split(request, vbTab)
    If UBound(f) <> 1 And UBound(f) <> 2 Then Err.Raise 5, , "Invalid insertion request."
    preset = 1
    If UBound(f) = 2 Then
        If Len(f(2)) = 0 Or f(2) Like "*[!0-9]*" Then Err.Raise 5, , "Invalid entrance preset."
        preset = CLng(f(2))
    End If
    If Len(f(1)) = 0 Or f(1) Like "*[!0-9]*" Then Err.Raise 5, , "Invalid timeline state."
    frame = CLng(f(1))
    Set source = ActivePresentation
    Set page = ActiveWindow.View.Slide
    If mInsertTicket <> "" Then
        If mInsertFolder = dir And mInsertStateRequest = request And (source Is mInsertDoc) And (ActiveWindow Is mInsertWindow) Then
            If page.SlideID = mInsertPage Then
                UTF8Text dir & "status.txt", "OK"
                Call RefreshLiveSteps
                TLBeginInsert = 1
                Exit Function
            End If
        End If
        ' Finish any previous state's native work before taking a new baseline.
        oldDir = mInsertFolder
        If SyncInsertion(oldDir, True) = 0 Then Err.Raise 5, , "PowerPoint could not finish editing the previous state."
        If oldDir <> dir Then UTF8Text oldDir & "insert-navigated", "1"
    End If
    reply = TLInsertStart(f(0), frame, preset)
    If Left$(reply, 5) = "ERROR" Then
        UTF8Text dir & "status.txt", reply
        Exit Function
    End If
    mInsertFolder = dir
    mInsertTicket = reply
    mInsertStateRequest = request
    mFinishedFolder = ""
    began = True
    Set mInsertDoc = source
    Set mInsertWindow = ActiveWindow
    mInsertPage = page.SlideID
    CaptureNativeText page
    mCaretBounds = ""
    DeleteFile dir & "insert-caret-bounds"
    DeleteFile dir & "insert-navigated"
    DeleteFile dir & "insert-native-edit"
    DeleteFile dir & "insert-native-settled"
    DeleteFile dir & "insert-native-caret"
    DeleteFile dir & "insert-show"
    ConnectEvents
    TrackNativeSelection ActiveWindow.Selection
    mCanReuse = False
    UTF8Text dir & "status.txt", "OK"
    TLBeginInsert = 1
    Call RefreshLiveSteps
    Exit Function
Failed:
    detail = Err.Description
    If Len(detail) = 0 Then detail = "PowerPoint could not start object insertion."
    If began Then ReleaseInsertion
    RecordError dir, detail
End Function

Private Function SyncInsertion(ByVal dir As String, ByVal finish As Boolean, Optional ByVal publish As Boolean = True) As Long
    Dim reply As String, detail As String, ended As Boolean, status As String
    On Error GoTo Failed
    If mInsertTicket = "" Or dir <> mInsertFolder Then Err.Raise 5, , "This insertion session is no longer open."
    If mInsertActive Then Exit Function
    mInsertActive = True
    If OnWatchedSlide() Then ReviewNativeEffects ActiveWindow.View.Slide
    ' A palette action and Save can run while the original caret is still in
    ' place, including on hosts that omit a selection event while typing.
    If CaretChanged() Then
        mInsertChanged = True
        mCanReuse = False
        If Not finish And Not mInsertSignalled Then SignalNativeSettled
    End If
    reply = TLInsertFinish(mInsertTicket)
    If Left$(reply, 6) = "ENDED" & vbTab Then
        mInsertWarning = "WARN" & Mid$(reply, 6)
        ended = True
        reply = "NOCHANGE"
    ElseIf Left$(reply, 4) = "WARN" Then
        mInsertWarning = reply
    End If
    If reply = "OK" Or reply = "NOCHANGE" Or Left$(reply, 4) = "WARN" Then
        If reply <> "NOCHANGE" Then
            mCanReuse = False
            mInsertChanged = True
            If Not finish And Not mInsertSignalled Then SignalNativeSettled
        End If
        If finish Or ended Then
            status = "NOCHANGE"
            If mInsertChanged Then status = "OK"
            If mInsertWarning <> "" Then status = mInsertWarning
            UTF8Text dir & "status.txt", status
            mFinishedFolder = dir
            mFinishedStatus = status
            ReleaseInsertion
            If ended And Not finish Then UTF8Text dir & "insert-navigated", "1"
        End If
        SyncInsertion = 1
    Else
        UTF8Text dir & "status.txt", reply
    End If
    mInsertActive = False
    If publish Then Call RefreshLiveSteps
    Exit Function
Failed:
    detail = Err.Description
    mInsertActive = False
    RecordError dir, detail
End Function

' A clean scrub needs one synchronous native turn. Verify the underlying
' scene, settle pending creation, collect the window geometry, then re-arm.
' Return zero for a stale cache and let the caller refresh the native scene.
Public Function TLSelectCached(ByVal folder As String) As Long
    Dim dir As String, fields() As String
    On Error GoTo Failed
    dir = SessionPath(folder)
    If mInsertFolder <> dir Or Not OnWatchedSlide() Then Exit Function
    If mInsertChanged Or mInsertSignalled Or CaretChanged() Then Exit Function
    fields = Split(ReadRequest(dir), vbTab)
    If UBound(fields) <> 2 Then Exit Function
    If TLStamp() <> fields(0) Then Exit Function
    If SyncInsertion(dir, True, False) <> 1 Then GoTo ReportedFailure
    If mFinishedStatus <> "NOCHANGE" Then Exit Function
    If TLStatus(folder) <> 1 Then Exit Function
    If TLBeginInsert(folder) <> 1 Then Exit Function
    TLSelectCached = 1
    Exit Function
Failed:
    RecordError dir, Err.Description
ReportedFailure:
    TLSelectCached = -1
End Function

Public Function TLFinishInsert(ByVal folder As String) As Long
    Dim dir As String
    dir = SessionPath(folder)
    If Len(mInsertTicket) = 0 Or dir <> mInsertFolder Then
        If dir = mFinishedFolder Then
            UTF8Text dir & "status.txt", mFinishedStatus
        Else
            UTF8Text dir & "status.txt", "NOCHANGE"
        End If
        TLFinishInsert = 1
    Else
        TLFinishInsert = SyncInsertion(dir, True)
    End If
End Function

' Recheck the selection in PowerPoint's own event turn. A new click/keystroke
' between the companion's settle timer and this call can resume native editing.
Public Function TLRestorePreview(ByVal folder As String) As Long
    Dim dir As String, ticket As String
    On Error GoTo Failed
    dir = SessionPath(folder)
    If dir <> mInsertFolder Or mChangingScene Or mInsertActive Or mLiveBusy Then Exit Function
    If Not OnWatchedSlide() Then Exit Function
    SFTNativeSelection ActiveWindow.Selection
    ' A selection of newly placed shapes can settle while it is still selected.
    ' A live text caret keeps ownership until typing finishes.
    If mInsertSignalled And Not mNewShapeSelected Then Exit Function
    ticket = mInsertTicket
    If SyncInsertion(dir, False) <> 1 Then GoTo ReportedFailure
    If ticket <> mInsertTicket Or Not OnWatchedSlide() Then Exit Function
    mCanReuse = False
    If TLLoad(folder) <> 1 Then GoTo ReportedFailure
    If Not OnWatchedSlide() Then Exit Function
    If TLStatus(folder) <> 1 Then Err.Raise 5, , "PowerPoint could not locate the slide canvas."
    TLResetNativeBaseline ticket
    CaptureNativeText ActiveWindow.View.Slide
    TrackNativeSelection ActiveWindow.Selection
    DeleteFile dir & "insert-native-settled"
    Call RefreshLiveSteps
    TLRestorePreview = 1
    Exit Function
Failed:
    RecordError dir, Err.Description
ReportedFailure:
    TLRestorePreview = -1
End Function

Private Sub SignalNativeEdit(ByVal shapeSelection As Boolean)
    If mInsertSignalled And mNewShapeSelected = shapeSelection Then Exit Sub
    UTF8Text mInsertFolder & "insert-native-edit", IIf(shapeSelection, "shape", "text")
    DeleteFile mInsertFolder & "insert-native-settled"
    mInsertSignalled = True
    mNewShapeSelected = shapeSelection
End Sub

Private Sub SignalNativeSettled()
    UTF8Text mInsertFolder & "insert-native-settled", "1"
    DeleteFile mInsertFolder & "insert-native-edit"
    mInsertSignalled = False
    mNewShapeSelected = False
    mCanReuse = False
End Sub

' Publish the bounds of the live native text, in slide coordinates. Only this
' small part of the native slide needs to show through the current state.
#If Mac Then
Private Function NativeTextBounds(ByVal shp As Shape) As String
    Dim tr As TextRange, x As Double, y As Double, w As Double, h As Double
    If shp Is Nothing Then Exit Function
    On Error GoTo EmptyRange
    Set tr = shp.TextFrame.TextRange
    x = tr.BoundLeft: y = tr.BoundTop
    w = tr.BoundWidth: h = tr.BoundHeight
    If h > 0 Then GoTo HaveBounds
EmptyRange:
    ' Office can omit bounds until an empty text box has its first glyph.
    ' A narrow caret aperture also avoids exposing unrelated Master artwork.
    On Error Resume Next
    Err.Clear
    x = shp.Left + shp.TextFrame.MarginLeft: y = shp.Top + shp.TextFrame.MarginTop
    If Err.Number <> 0 Then Exit Function
    w = 2: h = shp.TextFrame.TextRange.Font.Size
HaveBounds:
    If h < 1 Then h = 12
    If w < 2 Then w = 2
    NativeTextBounds = Num(x) & vbTab & Num(y) & vbTab & Num(w) & vbTab & Num(h)
End Function
#End If

Private Sub PublishCaretBounds(ByVal shp As Shape)
#If Mac Then
    Dim bounds As String, nextBounds As String
    On Error GoTo Finished
    bounds = NativeTextBounds(shp)
    If Len(bounds) > 0 Then nextBounds = CleanField(mInsertDoc.FullName) & vbTab & CStr(mInsertPage) & vbTab & bounds
    If nextBounds = mCaretBounds Then Exit Sub
    If Len(nextBounds) > 0 Then
        UTF8Text mInsertFolder & "insert-caret-bounds", nextBounds
    Else
        DeleteFile mInsertFolder & "insert-caret-bounds"
    End If
    mCaretBounds = nextBounds
Finished:
#End If
End Sub

Private Sub MarkNativeCaret(ByVal watching As Boolean)
    If mNativeCaretFlag = watching Then Exit Sub
    If watching Then
        UTF8Text mInsertFolder & "insert-native-caret", "1"
    Else
        DeleteFile mInsertFolder & "insert-native-caret"
    End If
    mNativeCaretFlag = watching
End Sub

Private Sub RememberNativeText(ByVal shp As Shape)
    Dim child As Shape, i As Long
    On Error GoTo Finished
    If shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.Count
            Set child = shp.GroupItems(i)
            RememberNativeText child
        Next i
    ElseIf shp.HasTextFrame = msoTrue Then
        mNativeText.Add shp.TextFrame.TextRange.Text, "S" & CStr(shp.Id)
    End If
Finished:
End Sub

Private Sub CaptureNativeText(ByVal page As Slide)
    Dim shp As Shape
    Set mNativeText = New Collection
    Set mCaretShape = Nothing
    mCaretOriginal = ""
    For Each shp In page.Shapes
        RememberNativeText shp
    Next shp
End Sub

Private Function SameCaret(ByVal shp As Shape) As Boolean
    On Error GoTo Finished
    If Not shp Is Nothing And Not mCaretShape Is Nothing Then SameCaret = (shp Is mCaretShape)
Finished:
End Function

Private Function CaretChanged() As Boolean
    On Error GoTo Finished
    If Not mCaretShape Is Nothing Then
        CaretChanged = StrComp(mCaretShape.TextFrame.TextRange.Text, mCaretOriginal, vbBinaryCompare) <> 0
    End If
Finished:
End Function

Private Sub RememberChangedCaret()
    Dim key As String, latest As String
    On Error GoTo Finished
    key = "S" & CStr(mCaretShape.Id)
    latest = mCaretShape.TextFrame.TextRange.Text
    On Error Resume Next
    mNativeText.Remove key
    mNativeText.Add latest, key
Finished:
End Sub

Private Function TextShape(ByVal sel As Selection) As Shape
    Dim shp As Shape
    On Error Resume Next
    Set shp = sel.TextRange.Parent.Parent
    If shp Is Nothing Then Set shp = sel.ShapeRange(1)
    Set TextShape = shp
End Function

Private Sub TrackCaret(ByVal shp As Shape)
    Dim original As String
    On Error GoTo Finished
    original = shp.TextFrame.TextRange.Text
    ' Some embedded text (for example a table cell) has no slide-level ID
    ' in the preview. Its first caret event supplies the comparison text.
    On Error Resume Next
    original = mNativeText.Item("S" & CStr(shp.Id))
    On Error GoTo Finished
    Set mCaretShape = shp
    mCaretOriginal = original
Finished:
End Sub

Private Function OnWatchedSlide() As Boolean
    On Error GoTo Finished
    If Len(mInsertTicket) = 0 Or SlideShowWindows.Count > 0 Then Exit Function
    If Not (ActivePresentation Is mInsertDoc) Then Exit Function
    If Not (ActiveWindow Is mInsertWindow) Then Exit Function
    If ActiveWindow.ViewType <> ppViewNormal And ActiveWindow.ViewType <> ppViewSlide Then Exit Function
    OnWatchedSlide = (ActiveWindow.View.Slide.SlideID = mInsertPage)
Finished:
End Function

Private Function InNotesOrOutline() As Boolean
    Dim view As PpViewType
    On Error GoTo Finished
    view = ActiveWindow.ActivePane.ViewType
    InNotesOrOutline = (view = ppViewNotesPage Or view = ppViewOutline)
Finished:
End Function

Public Sub SFTNativeSelection(ByVal sel As Selection)
    If mChangingScene Or mInsertActive Or mLiveBusy Then Exit Sub
    On Error GoTo Finished
    TrackNativeSelection sel
    ' Selection is on PowerPoint's input stack. Defer scanning native effects
    ' until the editor is idle; detection of actual native edits above stays immediate.
    If sel.Type <> ppSelectionText And Len(mLiveFolder) > 0 And Not mLivePending Then
        UTF8Text mLiveFolder & "metadata-pending", "1"
        mLivePending = True
    End If
Finished:
End Sub

' Called after keyboard activity with a watched caret. Only the active text
' selection and its source are read; this does not query slide animation data.
Public Function TLCheckNativeText(ByVal folder As String) As Long
    On Error GoTo Finished
    If SessionPath(folder) <> mInsertFolder Then Exit Function
    If Not mNativeCaretFlag And Not mInsertSignalled Then Exit Function
    If mChangingScene Or mInsertActive Or mLiveBusy Or Not OnWatchedSlide() Then Exit Function
    TrackNativeSelection ActiveWindow.Selection
    TLCheckNativeText = 1
Finished:
End Function

' GetPressedMso reads Office's own current drawing intent. An unrecognized
' control on an older Office build is skipped; no command is executed.
Public Function TLNativeDrawingTool(ByVal folder As String) As Long
    On Error GoTo Finished
    If SessionPath(folder) <> mInsertFolder Or Not OnWatchedSlide() Then Exit Function
    If mChangingScene Or mInsertActive Or mLiveBusy Then Exit Function
    Dim controls As Variant, id As Variant, pressed As Boolean
    controls = Array("TextBoxInsert", "TextBoxInsertHorizontal", "TextBoxInsertVertical", _
        "ShapeRectangle", "ShapeRoundedRectangle", "ShapeOval", "ShapeIsoscelesTriangle", "ShapeStar", _
        "ShapeRightArrow", "ShapeDownArrow", "ShapeArc", "ShapeLeftBrace", "ShapeRightBrace", _
        "ShapeRoundedRectangularCallout", "ShapeStraightConnector", "ShapeStraightConnectorArrow", _
        "ShapeElbowConnector", "ShapeElbowConnectorArrow")
    On Error Resume Next
    For Each id In controls
        pressed = False
        Err.Clear
        pressed = Application.CommandBars.GetPressedMso(CStr(id))
        If Err.Number = 0 And pressed Then
            TLNativeDrawingTool = 1
            Exit Function
        End If
    Next id
Finished:
End Function

Private Sub TrackNativeSelection(ByVal sel As Selection)
    Dim shp As Shape, caret As Shape, page As Slide, kind As PpSelectionType
    Dim editing As Boolean, changedOnLeaving As Boolean, same As Boolean, textChanged As Boolean, isNew As Boolean
    On Error GoTo Finished
    kind = sel.Type
    If Not OnWatchedSlide() Then Exit Sub
    Set page = ActiveWindow.View.Slide
    If InNotesOrOutline() Then kind = ppSelectionNone
    If kind = ppSelectionText Then Set caret = TextShape(sel)
    same = SameCaret(caret)
    If Not same Then
        ' Some Office builds only report the next selection after a text edit.
        ' Check the old text while leaving it, even if no typing event arrived.
        changedOnLeaving = CaretChanged()
        If changedOnLeaving Then RememberChangedCaret
        Set mCaretShape = Nothing
        If Not caret Is Nothing Then TrackCaret caret
    End If
    textChanged = CaretChanged()
    If kind = ppSelectionShapes Then
        For Each shp In sel.ShapeRange
            If TLIsNewNativeShape(mInsertTicket, page, shp) Then
                editing = True
                Exit For
            End If
        Next shp
    ElseIf Not caret Is Nothing Then
        If Not same Or Not mNativeCaretFlag Then isNew = TLIsNewNativeShape(mInsertTicket, page, caret)
        editing = isNew Or textChanged
        ' Keep the native caret if the user undoes the text change while typing.
        If same And mInsertSignalled Then editing = True
    End If
    MarkNativeCaret (Not mCaretShape Is Nothing And Not isNew)
    If changedOnLeaving Or textChanged Then
        mInsertChanged = True
        mCanReuse = False
    End If
    PublishCaretBounds caret
    If editing Then
        SignalNativeEdit (kind = ppSelectionShapes)
    ElseIf mInsertSignalled Or changedOnLeaving Then
        SignalNativeSettled
    End If
Finished:
End Sub

#If Mac Then
Public Sub TLPublishPDFResult(ByVal folder As String, ByVal reply As String)
    Dim dir As String
    dir = SessionPath(folder)
    UTF8Text dir & "pdf-result.tmp", reply
    DeleteFile dir & "pdf-result.tsv"
    Name dir & "pdf-result.tmp" As dir & "pdf-result.tsv"
End Sub
#End If

Public Sub TLPrepareStatePDF(ByVal source As Presentation)
    If mChangingScene Or mInsertActive Then Err.Raise 5, , "Finish the current timeline edit and export again."
    If Len(mInsertTicket) = 0 Then Exit Sub
    If source Is mInsertDoc Then
        If SyncInsertion(mInsertFolder, False) <> 1 Then Err.Raise 5, , "PowerPoint could not finish the pending timeline edit."
    End If
End Sub

Public Sub SFTBeforeNativeSave(ByVal doc As Presentation)
    If mChangingScene Or mInsertActive Then Exit Sub
    If mInsertTicket = "" Then
        Call RefreshLiveSteps
        Exit Sub
    End If
    If doc Is mInsertDoc Then Call SyncInsertion(mInsertFolder, False)
End Sub

Public Sub SFTNativeNavigation(ByVal doc As Presentation, ByVal slideID As Long)
    Dim dir As String
    If mChangingScene Or mInsertActive Then Exit Sub
    Call RefreshLiveSteps
    If mInsertTicket = "" Then Exit Sub
    If doc Is mInsertDoc Then
        If slideID = mInsertPage And (ActiveWindow Is mInsertWindow) Then Exit Sub
    End If
    On Error Resume Next
    dir = mInsertFolder
    If SyncInsertion(dir, True) = 1 Then UTF8Text dir & "insert-navigated", "1"
End Sub

Public Function TLCancelInsert(ByVal folder As String) As Long
    Dim dir As String
    dir = SessionPath(folder)
    If mInsertFolder <> "" And mInsertFolder <> dir Then Exit Function
    ReleaseInsertion
    DeleteFile dir & "insert-navigated"
    TLCancelInsert = 1
End Function

Public Sub SFTNativeClosing(ByVal doc As Presentation)
    Dim dir As String, active As Presentation
    TLReleaseDragHistory doc
    If mChangingScene Or mInsertActive Then Exit Sub
    On Error Resume Next
    If Len(mInsertTicket) > 0 And (doc Is mInsertDoc) Then
        dir = mInsertFolder
        If SyncInsertion(dir, True) = 1 Then UTF8Text dir & "insert-navigated", "1"
    End If
    If Len(mLiveFolder) = 0 Then Exit Sub
    Set active = ActivePresentation
    If active Is Nothing Or (doc Is active) Then
        PublishSteps "IDLE"
    Else
        Call RefreshLiveSteps
    End If
End Sub


Public Sub SFTNativeShow(ByVal doc As Presentation, ByVal showing As Boolean)
    If mChangingScene Or mInsertActive Then Exit Sub
    Call RefreshLiveSteps(Not showing)
    If Len(mInsertTicket) = 0 Then Exit Sub
    If showing Then
        SFTBeforeNativeSave doc
        If Len(mInsertFolder) > 0 Then UTF8Text mInsertFolder & "insert-show", "1"
    Else
        DeleteFile mInsertFolder & "insert-show"
    End If
End Sub
