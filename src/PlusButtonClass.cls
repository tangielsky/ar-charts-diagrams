VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PlusButtonClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents PlusButton As MSForms.CommandButton
Attribute PlusButton.VB_VarHelpID = -1

Private Sub PlusButton_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  PlusButton.backColor = FormButtonHighlightColor
End Sub

Private Sub PlusButton_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  PlusButton.backColor = &H8000000F
End Sub

Public Sub StandardColor()
  PlusButton.backColor = &H8000000F
End Sub


Public Sub SetNameAndPic(name As String, pic As String, width As Integer, height As Integer)
  
  If name = "" Then
    PlusButton.caption = ""
  Else
    PlusButton.caption = Translate(name)
  End If
  
  
  If pic = "" Then Exit Sub
  
  Set PlusButton.Picture = Application.CommandBars.GetImageMso(pic, width, height)
  
  If name = "" Then
    PlusButton.PicturePosition = fmPicturePositionCenter
  Else
    PlusButton.PicturePosition = fmPicturePositionLeftCenter
  End If
End Sub

