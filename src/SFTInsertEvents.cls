Attribute VB_Name = "SFTInsertEvents"
Option Explicit

Public WithEvents PPT As PowerPoint.Application

Private Sub PPT_WindowSelectionChange(ByVal Sel As Selection)
    SFTNativeSelection Sel
End Sub

Private Sub PPT_PresentationBeforeSave(ByVal Pres As Presentation, Cancel As Boolean)
    SFTBeforeNativeSave Pres
End Sub

Private Sub PPT_PresentationBeforeClose(ByVal Pres As Presentation, Cancel As Boolean)
    SFTBeforeNativeSave Pres
End Sub

Private Sub PPT_SlideShowBegin(ByVal Wn As SlideShowWindow)
    On Error Resume Next
    SFTNativeShow Wn.Presentation, True
End Sub

Private Sub PPT_SlideShowEnd(ByVal Pres As Presentation)
    On Error Resume Next
    SFTNativeShow Pres, False
End Sub

Private Sub PPT_SlideSelectionChanged(ByVal SldRange As SlideRange)
    On Error Resume Next
    If SldRange.Count > 0 Then SFTNativeNavigation PPT.ActivePresentation, SldRange(1).SlideID
End Sub

Private Sub PPT_WindowActivate(ByVal Pres As Presentation, ByVal Wn As DocumentWindow)
    On Error Resume Next
    SFTNativeNavigation Pres, Wn.View.Slide.SlideID
End Sub

Private Sub PPT_PresentationClose(ByVal Pres As Presentation)
    SFTNativeClosing Pres
End Sub
