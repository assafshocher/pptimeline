Attribute VB_Name = "SlideFlowTimelineRibbon"
Option Explicit

Public Sub SFTShowTimeline(ByVal control As IRibbonControl)
    On Error GoTo Failed
#If Mac Then
    ActivePresentation.FollowHyperlink "slideflow-timeline://open"
#Else
    Dim installRoot As String, executable As String
    installRoot = Environ$("LOCALAPPDATA")
    If Len(installRoot) = 0 Then GoTo Failed
    executable = installRoot & "\Cueweave\Cueweave.exe"
    If Len(Dir$(executable)) = 0 Then GoTo Failed
    Shell Chr$(34) & executable & Chr$(34), vbNormalNoFocus
#End If
    Exit Sub
Failed:
#If Mac Then
    MsgBox "Open SlideFlow Timeline.app in Finder with a slide selected in PowerPoint.", vbInformation, "Timeline"
#Else
    MsgBox "Run Cueweave.exe from the installed Cueweave folder with a slide open in PowerPoint.", vbInformation, "Cueweave"
#End If
End Sub

Public Sub SFTRibAssign(ByVal control As IRibbonControl)
    SFTAssignLayer
End Sub

Public Sub SFTRibLayers(ByVal control As IRibbonControl)
    SFTManageLayers
End Sub

Public Sub SFTRibHide(ByVal control As IRibbonControl)
    SFTHideSelection
End Sub

Public Sub SFTRibShow(ByVal control As IRibbonControl)
    SFTRevealObjects
End Sub

Private Function XmlText(ByVal value As String) As String
    value = Replace(value, "&", "&amp;")
    value = Replace(value, "<", "&lt;")
    value = Replace(value, ">", "&gt;")
    XmlText = Replace(value, """", "&quot;")
End Function

Private Function LayerList(ByVal page As Slide) As Collection
    Dim list As New Collection, item As Shape, value As String, name As Variant, found As Boolean
    For Each item In page.Shapes
        value = item.Tags("SLIDEFLOW_LAYER")
        If Len(value) > 0 Then
            found = False
            For Each name In list
                If StrComp(CStr(name), value, vbTextCompare) = 0 Then found = True
            Next name
            If Not found Then list.Add value
        End If
    Next item
    Set LayerList = list
End Function

Private Function MenuStart() As String
    MenuStart = "<menu xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">"
End Function

Private Function LayerObjectsMenu(ByVal page As Slide, ByVal layerName As String, ByVal layerIndex As Long) As String
    Dim shp As Shape, i As Long, items As String, caption As String, tip As String
    Dim key As String, keys As New Collection, best As New Collection, entry As Variant
    Dim prior As Shape, disabled As String
    ' One entry per logical object, in front-to-back order. Prefer an already
    ' visible copy, followed by one that the author made visible in a state.
    For i = page.Shapes.Count To 1 Step -1
        Set shp = page.Shapes(i)
        If StrComp(shp.Tags("SLIDEFLOW_LAYER"), layerName, vbTextCompare) = 0 Then
            key = SFTLayerObjectKey(page, shp)
            Set prior = Nothing
            On Error Resume Next
            Set prior = best(key)
            On Error GoTo 0
            If prior Is Nothing Then
                keys.Add key
                best.Add shp, key
            ElseIf ObjectRank(shp) > ObjectRank(prior) Then
                best.Remove key
                best.Add shp, key
            End If
        End If
    Next i
    For Each entry In keys
        Set shp = best(CStr(entry))
        caption = shp.Name
        tip = "Select this object in Master"
        disabled = ""
        If shp.Visible = msoFalse Then
            If SFTLayerCanShow(shp) Then
                caption = "Show and select " & caption
                tip = "Reveal this object and select it in Master"
            Else
                caption = caption & " (hidden in every state)"
                disabled = " enabled=""false"""
            End If
        End If
        items = items & "<button id=""sftObj" & layerIndex & "_" & CStr(shp.Id) & """ label=""" & XmlText(caption) & _
            """ screentip=""" & tip & """ tag=""" & CStr(page.SlideID) & "|" & CStr(shp.Id) & "|" & _
            XmlText(layerName) & """ onAction=""SFTRibLayerObject""" & disabled & "/>"
    Next entry
    LayerObjectsMenu = "<menu id=""sftObjects" & CStr(layerIndex) & """ label=""Objects"">" & items & "</menu>"
End Function

Private Function ObjectRank(ByVal shp As Shape) As Long
    If shp.Visible <> msoFalse Then
        ObjectRank = 2
    ElseIf SFTLayerCanShow(shp) Then
        ObjectRank = 1
    End If
End Function

Public Sub SFTRibLayerMenu(ByVal control As IRibbonControl, ByRef result)
    Dim xml As String, names As Collection, name As Variant, i As Long, action As Variant
    Dim page As Slide, j As Long, labels As Variant
    On Error GoTo Failed
    Set page = ActiveWindow.View.Slide
    Set names = LayerList(page)
    xml = MenuStart()
    labels = Array("Select members", "Show layer", "Hide layer", "Assign selection here", "Bring layer to front", "Send layer to back")
    For Each name In names
        i = i + 1
        xml = xml & "<menu id=""sftLM" & i & """ label=""" & XmlText(CStr(name)) & """>"
        xml = xml & LayerObjectsMenu(page, CStr(name), i)
        j = 0
        For Each action In Array("select", "show", "hide", "assign", "front", "back")
            xml = xml & "<button id=""sftLA" & i & "_" & j & """ label=""" & labels(j) & _
                """ tag=""" & action & "|" & XmlText(CStr(name)) & """ onAction=""SFTRibLayerAction""/>"
            j = j + 1
        Next action
        xml = xml & "</menu>"
    Next name
    If names.Count = 0 Then xml = xml & "<button id=""sftNoLayer"" enabled=""false"" label=""No layers on this slide""/>"
    result = xml & "</menu>"
    Exit Sub
Failed:
    result = MenuStart() & "<button id=""sftNoLayerPage"" enabled=""false"" label=""Open a slide to see layers""/></menu>"
End Sub

Public Sub SFTRibLayerObject(ByVal control As IRibbonControl)
    Dim parts As Variant
    parts = Split(control.Tag, "|", 3)
    If UBound(parts) = 2 Then
        SFTSelectLayerObject CLng(parts(0)), CLng(parts(1)), CStr(parts(2))
    End If
End Sub

Public Sub SFTRibLayerAction(ByVal control As IRibbonControl)
    Dim value As String, splitAt As Long
    value = control.Tag
    splitAt = InStr(value, "|")
    If splitAt > 0 Then SFTLayerAction Mid$(value, splitAt + 1), Left$(value, splitAt - 1)
End Sub
