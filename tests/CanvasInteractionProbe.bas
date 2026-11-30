Attribute VB_Name = "CanvasInteractionProbe"
Option Explicit

Private Function Markers(ByVal folder As String, ByVal editing As Boolean, ByVal settled As Boolean) As Boolean
    Markers = ((Dir$(folder & "/insert-native-edit") <> "") = editing) And _
              ((Dir$(folder & "/insert-native-settled") <> "") = settled)
End Function

Private Sub SelectText(ByVal obj As Shape)
    obj.TextFrame.TextRange.Characters(1, 0).Select
    If ActiveWindow.Selection.Type <> ppSelectionText Then Err.Raise 5
    SFTNativeSelection ActiveWindow.Selection
End Sub

Private Sub Deselect()
    ActiveWindow.Selection.Unselect
    SFTNativeSelection ActiveWindow.Selection
End Sub

Public Function QACanvasInteraction(ByVal folder As String) As Long
    Dim page As Slide, original As Shape, added As Shape, fx As Effect
    Dim token As String, file As Integer, check As Long
    On Error GoTo Failed
    If ActivePresentation.Name <> "Canvas-Interaction-QA.pptx" Then Exit Function
    Set page = ActiveWindow.View.Slide
    check = 10
    Set original = page.Shapes.AddTextbox(msoTextOrientationHorizontal, 55, 55, 170, 32)
    original.TextFrame.TextRange.Text = "Existing hidden text"
    Set fx = page.TimeLine.MainSequence.AddEffect(original, msoAnimEffectAppear, msoAnimateLevelNone, msoAnimTriggerOnPageClick)
    token = Split(TLScene(), vbTab)(1)
    file = FreeFile
    Open folder & "/request.tsv" For Output As #file
    Print #file, token & vbTab & "0";
    Close #file
    If TLBeginInsert(folder) <> 1 Then GoTo Failed

    check = 20
    original.Select
    SFTNativeSelection ActiveWindow.Selection
    If Not Markers(folder, False, False) Then GoTo Failed
    SelectText original
    If Not Markers(folder, False, False) Then GoTo Failed
    If Dir$(folder & "/insert-native-caret") = "" Then GoTo Failed
    If TLCheckNativeText(folder) <> 1 Or Not Markers(folder, False, False) Then GoTo Failed
    Deselect
    If Not Markers(folder, False, False) Then GoTo Failed
    If Dir$(folder & "/insert-native-caret") <> "" Then GoTo Failed
    If TLCheckNativeText(folder) <> 0 Then GoTo Failed

    check = 30
    SelectText original
    original.TextFrame.TextRange.InsertAfter " edited"
    If TLCheckNativeText(folder) <> 1 Then GoTo Failed
    If Not Markers(folder, True, False) Then GoTo Failed
    If TLRestorePreview(folder) <> 0 Then GoTo Failed
    Deselect
    If Not Markers(folder, False, True) Then GoTo Failed
    If TLRestorePreview(folder) <> 1 Or Not Markers(folder, False, False) Then GoTo Failed
    SelectText original
    If Not Markers(folder, False, False) Then GoTo Failed

    check = 40
    Set added = page.Shapes.AddTextbox(msoTextOrientationHorizontal, 60, 125, 160, 32)
    added.TextFrame.TextRange.Text = "Freshly inserted"
    added.Select
    SFTNativeSelection ActiveWindow.Selection
    If Not Markers(folder, True, False) Then GoTo Failed
    SFTBeforeNativeSave ActivePresentation
    SFTNativeSelection ActiveWindow.Selection
    If Not Markers(folder, True, False) Then GoTo Failed
    SelectText original
    If Not Markers(folder, False, True) Then GoTo Failed
    If TLRestorePreview(folder) <> 1 Then GoTo Failed
    added.Select
    SFTNativeSelection ActiveWindow.Selection
    If Not Markers(folder, False, False) Then GoTo Failed

    check = 50
    Set added = page.Shapes.AddShape(msoShapeRectangle, 65, 190, 72, 38)
    ' A native add without a selection event can first be discovered on save.
    ' It marks the preview stale without entering native editing.
    Deselect
    SFTBeforeNativeSave ActivePresentation
    If Not Markers(folder, False, True) Then GoTo Failed
    If TLFinishInsert(folder) <> 1 Or Not Markers(folder, False, False) Then GoTo Failed
    QACanvasInteraction = 1
    Exit Function
Failed:
    On Error Resume Next
    Call TLCancelInsert(folder)
    QACanvasInteraction = -check
End Function
