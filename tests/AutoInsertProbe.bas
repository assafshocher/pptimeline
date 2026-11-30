Attribute VB_Name = "AutoInsertProbe"
Option Explicit

' These calls are split at real PowerPoint message-loop boundaries. Run them in
' order on a fresh, saved copy of a fixture with at least one click.
Private Function IsFixture() As Boolean
    On Error Resume Next
    IsFixture = (ActivePresentation.Name Like "*-Auto-Insert-QA.pptx")
End Function

Private Function Status(ByVal folder As String) As String
    Dim h As Integer
    h = FreeFile
    Open folder & "/status.txt" For Input As #h
    Line Input #h, Status
    Close #h
End Function

Private Sub RequestState(ByVal folder As String, ByVal token As String)
    Dim h As Integer, payload As String
    h = FreeFile
    payload = token & vbTab & "1"
    Open folder & "/request.tsv" For Output As #h
    Print #h, payload;
    Close #h
End Sub

Public Function QAAutoArm(ByVal folder As String) As Long
    Dim token As String, seq As Sequence, original As Long
    On Error GoTo Failed
    If Not IsFixture() Then Exit Function
    If ActivePresentation.Saved <> msoTrue Then Exit Function
    Set seq = ActiveWindow.View.Slide.TimeLine.MainSequence
    original = seq.Count
    token = Split(TLScene(), vbTab)(1)
    RequestState folder, token
    If TLBeginInsert(folder) <> 1 Then Exit Function
    If TLFinishInsert(folder) <> 1 Or Status(folder) <> "NOCHANGE" Then Exit Function
    If ActivePresentation.Saved <> msoTrue Or seq.Count <> original Then Exit Function
    If Dir$(folder & "/insert-native-edit") <> "" Then Exit Function
    If TLBeginInsert(folder) <> 1 Or TLBeginInsert(folder) <> 1 Then Exit Function
    QAAutoArm = 1
Failed:
End Function

Public Function QAAutoDraw() As Long
    Dim shp As Shape
    If Not IsFixture() Then Exit Function
    Set shp = ActiveWindow.View.Slide.Shapes.AddTextbox(msoTextOrientationHorizontal, 32, 40, 155, 34)
    shp.Name = "Automatic insertion QA"
    shp.TextFrame.TextRange.Text = "Native text at click one"
    shp.Select
    QAAutoDraw = 1
End Function

Public Function QAAutoAssert(ByVal folder As String) As Long
    Dim page As Slide, shp As Shape, seq As Sequence, e As Effect, n As Long, click As Long
    On Error GoTo Failed
    If Not IsFixture() Then Exit Function
    If Dir$(folder & "/insert-native-edit") = "" Then Exit Function
    Set page = ActiveWindow.View.Slide
    Set shp = page.Shapes("Automatic insertion QA")
    Set seq = page.TimeLine.MainSequence
    For Each e In seq
        If e.Shape.Id = shp.Id Then Exit Function
    Next e
    ' Selection only reveals the native editor. The save takes ownership of
    ' finishing the click timing even if the user never touches the timeline.
    ActivePresentation.Save
    If TLFinishInsert(folder) <> 1 Or Status(folder) <> "OK" Then Exit Function
    If TLFinishInsert(folder) <> 1 Or Status(folder) <> "OK" Then Exit Function
    If Dir$(folder & "/insert-native-edit") <> "" Then Exit Function
    For Each e In seq
        If e.Timing.TriggerType = msoAnimTriggerOnPageClick Then click = click + 1
        If e.Shape.Id = shp.Id Then
            If click <> 1 Or e.EffectType <> msoAnimEffectAppear Then Exit Function
            n = n + 1
        End If
    Next e
    If n = 1 Then QAAutoAssert = 1
Failed:
End Function
