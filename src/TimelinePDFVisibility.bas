Attribute VB_Name = "TimelinePDFVisibility"
Option Explicit

' Raster measurements select pages. The pages themselves are made from the
' original PowerPoint shapes, independently of the analysis resolution.
Private Const LongEdge As Long = 768
Private Const OpaqueCover As Long = 224
Private Const LossRatio As Double = 0.85
Private Const IntactRatio As Double = 0.97

Private Type InkMask
    pose As String
    x As Long
    y As Long
    width As Long
    height As Long
    alpha() As Byte
End Type

Private Function LongAt(ByRef b() As Byte, ByVal n As Long) As Long
    Dim v As Long
    v = CLng(b(n)) + 256& * b(n + 1) + 65536 * CLng(b(n + 2))
    LongAt = v Or (CLng(b(n + 3) And 127) * &H1000000)
    If b(n + 3) >= 128 Then LongAt = LongAt Or &H80000000
End Function

Private Sub ReadBitmap(ByVal path As String, ByRef bytes() As Byte)
    Dim f As Integer, problem As String
    On Error GoTo Failed
    f = FreeFile
    Open path For Binary Access Read As #f
    If LOF(f) < 54 Then Err.Raise 5, , "Incomplete visibility bitmap."
    ReDim bytes(0 To LOF(f) - 1)
    Get #f, , bytes
    Close #f
    Exit Sub
Failed:
    problem = Err.Description
    On Error Resume Next
    Close #f
    On Error GoTo 0
    Err.Raise 5, , problem
End Sub

Private Sub MeasureMask(ByRef m As InkMask, ByVal page As Slide, ByVal path As String, ByVal w As Long, ByVal h As Long, _
                        ByRef backdrop() As Byte, Optional ByVal calibrate As Boolean = False)
    Dim dark() As Byte, light() As Byte, alpha() As Byte
    Dim offset As Long, stride As Long, channels As Long, topDown As Boolean, y As Long, x As Long
    Dim k As Long, a As Long, pos As Long, right As Long, bottom As Long
    page.Background.Fill.ForeColor.RGB = RGB(0, 0, 0)
    page.Export path, "BMP", w, h
    ReadBitmap path, dark
    page.Background.Fill.ForeColor.RGB = RGB(255, 255, 255)
    page.Export path, "BMP", w, h
    ReadBitmap path, light
    If dark(0) <> 66 Or dark(1) <> 77 Or LongAt(dark, 14) < 40 Or LongAt(dark, 30) <> 0 Then Err.Raise 5, , "Unsupported visibility bitmap format."
    If LongAt(dark, 18) <> w Or Abs(LongAt(dark, 22)) <> h Then Err.Raise 5, , "Unexpected visibility bitmap dimensions."
    channels = dark(28) \ 8
    If channels <> 3 And channels <> 4 Then Err.Raise 5, , "Expected a true-color visibility bitmap."
    offset = LongAt(dark, 10)
    topDown = (LongAt(dark, 22) < 0)
    stride = ((w * channels + 3) \ 4) * 4
    If offset < 54 Or UBound(light) <> UBound(dark) Or offset + stride * h > UBound(dark) + 1 Then Err.Raise 5, , "Invalid visibility bitmap length."
    ReDim alpha(0 To w * h - 1)
    m.x = w: m.y = h: right = -1: bottom = -1
    For y = 0 To h - 1
        If topDown Then pos = offset + y * stride + 1 Else pos = offset + (h - 1 - y) * stride + 1
        k = y * w
        For x = 0 To w - 1
            ' Changing only the backdrop measures opacity, including for white
            ' objects, antialiased text, group holes and transparent pictures.
            a = CLng(light(pos)) - dark(pos)
            If a < 0 Then a = 0
            If calibrate Then
                backdrop(k) = a
                a = 0
            ElseIf backdrop(k) < 32 Then
                a = 0
            Else
                a = 255 - ((a * 255 + backdrop(k) \ 2) \ backdrop(k))
            End If
            If a >= 12 Then
                If a > 255 Then a = 255
                alpha(k) = CByte(a)
                If x < m.x Then m.x = x
                If x > right Then right = x
                If y < m.y Then m.y = y
                bottom = y
            End If
            k = k + 1: pos = pos + channels
        Next x
    Next y
    m.width = 0: m.height = 0
    Erase m.alpha
    If right < m.x Then Exit Sub
    m.width = right - m.x + 1: m.height = bottom - m.y + 1
    ReDim m.alpha(0 To m.width * m.height - 1)
    k = 0
    For y = m.y To bottom
        pos = y * w + m.x
        For x = 1 To m.width
            m.alpha(k) = alpha(pos): k = k + 1: pos = pos + 1
        Next x
    Next y
End Sub

Private Sub Composite(ByRef m As InkMask, ByRef cover() As Byte, ByVal canvasW As Long, ByRef ink() As Double, _
                      ByRef isolated() As Double, ByVal state As Long, ByVal region As Long, ByVal columns As Long, ByVal bands As Long, _
                      ByVal left As Double, ByVal top As Double, ByVal width As Double, ByVal height As Double, ByVal angle As Double)
    Dim x As Long, y As Long, k As Long, pos As Long, a As Long, above As Long
    Dim col As Long, row As Long, bucket As Long, counts(0 To 15) As Double, own(0 To 15) As Double, denom As Double
    Dim cx As Double, cy As Double, rx As Double, ry As Double, clipped As Boolean, canvasH As Long
    If m.width = 0 Then Exit Sub
    canvasH = (UBound(cover) + 1) \ canvasW
    cx = left + width / 2: cy = top + height / 2
    angle = angle * (Atn(1) / 45)
    rx = (Abs(Cos(angle)) * width + Abs(Sin(angle)) * height) / 2
    ry = (Abs(Sin(angle)) * width + Abs(Cos(angle)) * height) / 2
    clipped = (cx - rx < -0.5 Or cy - ry < -0.5 Or cx + rx > canvasW + 0.5 Or cy + ry > canvasH + 0.5)
    If width < 1 Then width = 1
    If height < 1 Then height = 1
    For y = m.y To m.y + m.height - 1
        If bands > 1 Then
            row = Int((y + 0.5 - top) * bands / height)
            If row < 0 Then row = 0
            If row >= bands Then row = bands - 1
        End If
        pos = y * canvasW + m.x
        For x = m.x To m.x + m.width - 1
            a = m.alpha(k)
            If a > 0 Then
                above = cover(pos)
                If columns > 1 Then
                    col = Int((x + 0.5 - left) * columns / width)
                    If col < 0 Then col = 0
                    If col >= columns Then col = columns - 1
                    bucket = row * columns + col
                End If
                own(bucket) = own(bucket) + a
                If above < OpaqueCover Then counts(bucket) = counts(bucket) + a
                cover(pos) = above + ((255 - above) * a + 127) \ 255
            End If
            pos = pos + 1: k = k + 1
        Next x
    Next y
    denom = 255# * width * height
    For bucket = 0 To columns * bands - 1
        ' Discard isolated antialiasing specks. Normalize to object area so
        ' ordinary growth and translation do not read as lost content.
        If own(bucket) >= 255 Then isolated(region + bucket, state) = IIf(clipped, -1#, 1#) * own(bucket) / denom
        If counts(bucket) >= 255 Then ink(region + bucket, state) = counts(bucket) / denom
    Next bucket
End Sub

Private Function LogicalRegion(ByVal keys As Collection, ByVal key As String, ByVal cells As Long, ByRef n As Long) As Long
    Dim found As Long
    On Error Resume Next
    found = keys(key)
    On Error GoTo 0
    If found = 0 Then
        found = n + 1: n = n + cells
        keys.Add found, key
    End If
    LogicalRegion = found
End Function

Private Sub SelectLosses(ByRef ink() As Double, ByRef isolated() As Double, ByVal regions As Long, ByRef keep() As Boolean)
    Dim region As Long, state As Long, last As Long, lastVisible As Long, intact As Long
    Dim peak As Double, value As Double, previous As Double, declining As Boolean, trough As Double, whole As Double, mass As Double
    last = UBound(keep)
    lastVisible = -1
    For region = 1 To regions
        whole = 0
        For state = 0 To last
            mass = Abs(isolated(region, state))
            If mass > whole Then whole = mass
        Next state
        peak = 0: previous = 0: declining = False
        For state = 0 To last
            value = ink(region, state)
            ' A fully on-slide object is measured against its own artwork at
            ' this exact pose. This cancels sampling differences during moves
            ' and scaling. At the edge, retain the missing off-slide portion.
            mass = isolated(region, state)
            If mass < 0 Then mass = whole
            If mass > 0 Then value = value / mass
            If value > 0 And state > lastVisible Then lastVisible = state
            If declining Then
                If value < trough Then trough = value
                If value - trough > peak * (1 - LossRatio) Then
                    peak = value: declining = False
                End If
            End If
            If value = 0 Then
                If previous > 0 Then keep(state - 1) = True
                peak = 0: declining = False
            ElseIf value >= peak * IntactRatio Then
                If value > peak Then peak = value
                intact = state: declining = False
            ElseIf value < peak * LossRatio And Not declining Then
                keep(intact) = True
                declining = True: trough = value
            End If
            previous = value
        Next state
    Next region
    If lastVisible >= 0 Then
        keep(last) = False
        keep(lastVisible) = True
    End If
End Sub

Public Function TLSelectPDFPages(ByVal source As Slide, ByRef rows() As String, ByRef starts() As Long, _
                                 ByRef keep() As Boolean, ByVal folder As String) As String
    Dim page As Slide, art() As Shape, obj As Shape, posed As Shape, masks() As InkMask, ink() As Double, isolated() As Double, cover() As Byte
    Dim fields() As String, keys As New Collection, regions() As Long, columns() As Long, bands() As Long, regionCount As Long, z As Long
    Dim i As Long, state As Long, n As Long, w As Long, h As Long, ctx As String, path As String, pose As String
    Dim sw As Double, sh As Double, x As Single, y As Single, wid As Single, ht As Single, logical As String
    Dim simplified As Boolean, oldW As Single, oldH As Single, backdrop() As Byte, blank As InkMask, master As InkMask, masterRegion As Long
    On Error GoTo Failed
    path = folder & "visibility.bmp"
    Set page = source.Duplicate.Item(1)
    n = page.Shapes.Count
    ReDim art(0 To n): ReDim masks(0 To n): ReDim regions(0 To n): ReDim columns(0 To n): ReDim bands(0 To n)
    sw = source.Parent.PageSetup.SlideWidth: sh = source.Parent.PageSetup.SlideHeight
    If sw >= sh Then
        w = LongEdge: h = CLng(w * sh / sw)
    Else
        h = LongEdge: w = CLng(h * sw / sh)
    End If
    page.DisplayMasterShapes = msoFalse
    page.FollowMasterBackground = msoFalse
    page.Background.Fill.Solid
    page.Background.Fill.Transparency = 0
    For i = 1 To n
        Set art(i) = page.Shapes(i)
        art(i).Visible = msoFalse
        columns(i) = 1: bands(i) = 1
        If art(i).Type = msoGroup Or art(i).HasTable = msoTrue Then
            columns(i) = 4: bands(i) = 4
        ElseIf art(i).HasTextFrame = msoTrue Then
            If art(i).TextFrame.HasText = msoTrue Then columns(i) = 4
        End If
    Next i
    ReDim backdrop(0 To w * h - 1)
    MeasureMask blank, page, path, w, h, backdrop, True
    If source.DisplayMasterShapes = msoTrue Then
        page.DisplayMasterShapes = msoTrue
        MeasureMask master, page, path, w, h, backdrop
        page.DisplayMasterShapes = msoFalse
        If master.width > 0 Then masterRegion = LogicalRegion(keys, "Master", 1, regionCount)
    End If
    ' Native slots identify ordinary shapes. Older timeline files store another
    ' physical copy at each click; continuity follows the authored object key.
    For i = starts(0) To starts(UBound(keep) + 1) - 1
        fields = Split(rows(i), vbTab)
        z = CLng(fields(7))
        If regions(z) = 0 Then
            logical = "N" & z
            If UBound(fields) >= 10 Then
                logical = "L" & fields(10) & "/" & columns(z) & "/" & bands(z)
                If art(z).HasTextFrame = msoTrue Then logical = logical & "/" & art(z).TextFrame.TextRange.Text
            End If
            regions(z) = LogicalRegion(keys, logical, columns(z) * bands(z), regionCount)
        End If
    Next i
    ReDim ink(0 To regionCount, 0 To UBound(keep))
    ReDim isolated(0 To regionCount, 0 To UBound(keep))
    For state = 0 To UBound(keep)
        ReDim cover(0 To w * h - 1)
        For i = starts(state + 1) - 1 To starts(state) Step -1
            fields = Split(rows(i), vbTab)
            z = CLng(fields(7))
            Set obj = art(z)
            pose = fields(3) & "/" & fields(4) & "/" & fields(5) & "/" & fields(6)
            x = Val(fields(3)): y = Val(fields(4)): wid = Val(fields(5)): ht = Val(fields(6))
            If masks(z).pose <> pose Then
                ctx = "Object " & obj.Name & " at click " & state & ". "
                oldW = obj.Width: oldH = obj.Height
                Set posed = TLPosePDFShape(page, obj, x, y, wid, ht, folder, simplified)
                MeasureMask masks(z), page, path, w, h, backdrop
                If posed Is obj Then
                    obj.Visible = msoFalse
                    If Abs(obj.Width - oldW) > 0.01 Then obj.Width = oldW
                    If Abs(obj.Height - oldH) > 0.01 Then obj.Height = oldH
                Else
                    posed.Delete
                End If
                masks(z).pose = pose
            End If
            Composite masks(z), cover, w, ink, isolated, state, regions(z), columns(z), bands(z), x * w / sw, y * h / sh, wid * w / sw, ht * h / sh, obj.Rotation
        Next i
        If masterRegion > 0 Then Composite master, cover, w, ink, isolated, state, masterRegion, 1, 1, 0, 0, w, h, 0
    Next state
    SelectLosses ink, isolated, regionCount, keep
    GoTo Cleanup
Failed:
    TLSelectPDFPages = ctx & Err.Description
Cleanup:
    On Error Resume Next
    If Not page Is Nothing Then page.Delete
    If Len(path) > 0 Then Kill path
End Function
