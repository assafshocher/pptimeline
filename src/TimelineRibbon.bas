Attribute VB_Name = "SlideFlowTimelineRibbon"
Option Explicit

Public Sub SFTShowTimeline(ByVal control As IRibbonControl)
    On Error GoTo Failed
#If Mac Then
    ActivePresentation.FollowHyperlink "pptimeline://open"
#Else
    Dim installRoot As String, executable As String
    installRoot = Environ$("LOCALAPPDATA")
    If Len(installRoot) = 0 Then GoTo Failed
    executable = installRoot & "\PPTimeline\PPTimeline.exe"
    If Len(Dir$(executable)) = 0 Then GoTo Failed
    Shell Chr$(34) & executable & Chr$(34), vbNormalNoFocus
#End If
    Exit Sub
Failed:
#If Mac Then
    MsgBox "Open PPTimeline.app in Finder with a slide selected in PowerPoint.", vbInformation, "PPTimeline"
#Else
    MsgBox "Run PPTimeline.exe from the installed PPTimeline folder with a slide open in PowerPoint.", vbInformation, "PPTimeline"
#End If
End Sub
