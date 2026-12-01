Attribute VB_Name = "GroupedArtworkProbe"
Option Explicit

' Run on a disposable *-Group-QA.pptx slide with grouped artwork and at
' least two presenter clicks. The production add-in must already be loaded.
Public Function QAGroupedArtwork(ByVal folder As String) As String
    Dim w As DocumentWindow, page As Slide, pane As Pane, shape As Shape
    Dim rows As Variant, row As Variant, f As Variant, slot As Long, sparse As Boolean
    On Error GoTo Failed
    Set w = ActiveWindow
    If Not (w.Presentation.Name Like "*-Group-QA.pptx") Then Err.Raise 5, , "Use a disposable grouped-slide fixture."
    Set page = w.View.Slide
    For Each shape In page.Shapes
        If shape.ZOrderPosition > page.Shapes.Count Then sparse = True
    Next shape
    If Not sparse Then Err.Raise 5, , "Fixture must contain gaps in the native stacking positions."
    For Each pane In w.Panes
        If pane.ViewType = ppViewThumbnails Then pane.Activate: Exit For
    Next pane
    If w.ActivePane.ViewType <> ppViewThumbnails Then Err.Raise 5, , "The thumbnail pane must have focus."
    If Application.Run("TLStateStatus", folder) <> 1 Then Err.Raise 5, , "Could not locate the canvas from the thumbnail pane."
    If Application.Run("TLLoad", folder) <> 1 Then Err.Raise 5, , "Could not render the grouped slide."
    rows = Split(Application.Run("TLScene"), vbLf)
    f = Split(rows(0), vbTab)
    If f(0) <> "SCENE" Or Val(f(4)) < 2 Then Err.Raise 5, , "Expected at least two animation clicks."
    For Each row In rows
        f = Split(row, vbTab)
        If f(0) = "SHAPE" Then
            slot = CLng(f(7))
            If slot < 1 Or slot > page.Shapes.Count Then Err.Raise 5, , "Object slot is outside the top-level collection."
            If page.Shapes(slot).Id <> CLng(f(2)) Then Err.Raise 5, , "Wrong object at a visible slot."
        End If
    Next row
    QAGroupedArtwork = "OK"
    Exit Function
Failed:
    QAGroupedArtwork = "ERROR " & Err.Description
End Function
