Attribute VB_Name = "TimelinePDFNumbers"
Option Explicit

' Run on a full working copy, once per original slide before inserting PDF pages.
' An ordinary number field can be anywhere in a sentence. PowerPoint exposes
' its displayed text but does not enumerate fields. Read it at two slide
' numbers and freeze only the parts that actually track the slide number.
Public Function TLFreezePDFNumbers(ByVal page As Slide, ByVal originalNumber As Long) As String
    Dim doc As Presentation, oldFirst As Long, shifted As Boolean
    Dim leaves As New Collection, before As New Collection, changed As New Collection
    Dim inherited As Shape, obj As Shape, i As Long
    Dim initial As String, probe As String, wanted As String, detail As String
    Dim enabled As Boolean, hasLocalSlot As Boolean
    On Error GoTo Failed
    Set doc = page.Parent
    oldFirst = doc.PageSetup.FirstSlideNumber
    initial = CStr(page.SlideNumber)
    wanted = CStr(originalNumber)
    enabled = (page.HeadersFooters.SlideNumber.Visible = msoTrue)
    If page.Layout = ppLayoutTitle And page.Design.SlideMaster.HeadersFooters.DisplayOnTitleSlide = msoFalse Then enabled = False
    For Each obj In page.Shapes
        If IsNumberPlaceholder(obj) Then
            hasLocalSlot = True
            If enabled Then
                Dim r As TextRange, mark As Long
                Set r = obj.TextFrame.TextRange
                mark = InStr(1, r.Text, "<#>", vbBinaryCompare)
                Select Case r.Text
                    Case "", "#", initial: r.Text = wanted
                    Case Else
                        If mark > 0 Then
                            r.Characters(mark, 3).Text = wanted
                        Else
                            CollectNumberCandidates obj, initial, leaves, before
                        End If
                End Select
            End If
        Else
            CollectNumberCandidates obj, initial, leaves, before
        End If
    Next
    If leaves.Count > 0 Then
        Dim nextFirst As Long
        If oldFirst >= 9999 Then nextFirst = oldFirst - 1 Else nextFirst = oldFirst + 1
        doc.PageSetup.FirstSlideNumber = nextFirst
        shifted = True
        probe = CStr(page.SlideNumber)
        For Each obj In leaves
            changed.Add obj.TextFrame.TextRange.Text
        Next
        doc.PageSetup.FirstSlideNumber = oldFirst
        shifted = False
        For i = 1 To leaves.Count
            If StrComp(before(i), changed(i), vbBinaryCompare) <> 0 Then
                Set obj = leaves(i)
                FreezeNumberRuns obj.TextFrame.TextRange, CStr(before(i)), CStr(changed(i)), initial, probe, wanted
            End If
        Next
    End If
    If Not hasLocalSlot And enabled And page.DisplayMasterShapes = msoTrue Then
        Set inherited = NumberPlaceholder(page.CustomLayout.Shapes)
        If inherited Is Nothing And page.CustomLayout.DisplayMasterShapes = msoTrue Then Set inherited = NumberPlaceholder(page.Design.SlideMaster.Shapes)
        If Not inherited Is Nothing Then
            If inherited.Visible = msoTrue Then
                PlaceInheritedNumber page, inherited, wanted
                page.HeadersFooters.SlideNumber.Visible = msoFalse
            End If
        End If
    End If
    Exit Function
Failed:
    detail = Err.Description
    If shifted Then
        On Error Resume Next
        doc.PageSetup.FirstSlideNumber = oldFirst
        On Error GoTo 0
    End If
    TLFreezePDFNumbers = "Could not freeze every slide number. " & detail
End Function

Private Function IsNumberPlaceholder(ByVal obj As Shape) As Boolean
    If obj.Type = msoPlaceholder Then IsNumberPlaceholder = (obj.PlaceholderFormat.Type = ppPlaceholderSlideNumber)
End Function

Private Function NumberPlaceholder(ByVal items As Shapes) As Shape
    Dim obj As Shape
    For Each obj In items
        If IsNumberPlaceholder(obj) Then
            Set NumberPlaceholder = obj
            Exit Function
        End If
    Next
End Function

Private Sub CollectNumberCandidates(ByVal obj As Shape, ByVal label As String, ByVal leaves As Collection, ByVal before As Collection)
    Dim child As Shape, row As Long, col As Long, text As String
    If obj.Type = msoGroup Then
        For Each child In obj.GroupItems
            CollectNumberCandidates child, label, leaves, before
        Next
    ElseIf obj.HasTable = msoTrue Then
        For row = 1 To obj.Table.Rows.Count
            For col = 1 To obj.Table.Columns.Count
                CollectNumberCandidates obj.Table.Cell(row, col).Shape, label, leaves, before
            Next
        Next
    ElseIf obj.HasTextFrame = msoTrue Then
        text = obj.TextFrame.TextRange.Text
        If InStr(1, text, label, vbBinaryCompare) > 0 Then
            leaves.Add obj
            before.Add text
        End If
    End If
End Sub

Private Sub FreezeNumberRuns(ByVal target As TextRange, ByVal original As String, ByVal shifted As String, _
                             ByVal oldLabel As String, ByVal newLabel As String, ByVal wanted As String)
    Dim offsets As New Collection, a As Long, b As Long, i As Long
    If original = shifted Then Exit Sub
    a = 1: b = 1
    Do While a <= Len(original) And b <= Len(shifted)
        If Mid$(original, a, Len(oldLabel)) = oldLabel And Mid$(shifted, b, Len(newLabel)) = newLabel Then
            offsets.Add a
            a = a + Len(oldLabel): b = b + Len(newLabel)
        ElseIf Mid$(original, a, 1) = Mid$(shifted, b, 1) Then
            a = a + 1: b = b + 1
        Else
            Err.Raise vbObjectError + 498, , "PowerPoint returned an unexpected field value."
        End If
    Loop
    If a <= Len(original) Or b <= Len(shifted) Then Err.Raise vbObjectError + 498, , "PowerPoint returned an incomplete field."
    For i = offsets.Count To 1 Step -1
        target.Characters(CLng(offsets(i)), Len(oldLabel)).Text = wanted
    Next
End Sub

' Most numbered slides contain their own placeholder, whose native transform
' and formatting can stay in place. Some templates expose only a layout slot.
Private Sub PlaceInheritedNumber(ByVal page As Slide, ByVal template As Shape, ByVal wanted As String)
    Dim label As Shape, original As TextFrame, target As TextFrame
    Set original = template.TextFrame
    Set label = page.Shapes.AddTextbox(original.Orientation, template.Left, template.Top, template.Width, template.Height)
    On Error GoTo Failed
    template.PickUp
    label.Apply
    Set target = label.TextFrame
    With target
        .AutoSize = ppAutoSizeNone
        .MarginTop = original.MarginTop
        .MarginLeft = original.MarginLeft
        .MarginRight = original.MarginRight
        .MarginBottom = original.MarginBottom
        .VerticalAnchor = original.VerticalAnchor
        .WordWrap = original.WordWrap
        .TextRange.Text = wanted
        .TextRange.ParagraphFormat.Alignment = original.TextRange.ParagraphFormat.Alignment
    End With
    With target.TextRange.Font
        .Name = original.TextRange.Font.Name
        .Size = original.TextRange.Font.Size
        .Bold = original.TextRange.Font.Bold
        .Italic = original.TextRange.Font.Italic
        .Color.RGB = original.TextRange.Font.Color.RGB
    End With
    label.Rotation = template.Rotation
    label.ZOrder msoSendToBack
    Exit Sub
Failed:
    Dim detail As String
    detail = Err.Description
    On Error Resume Next
    label.Delete
    On Error GoTo 0
    Err.Raise vbObjectError + 498, , detail
End Sub
