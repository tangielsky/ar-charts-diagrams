VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArYesNoForm 
   Caption         =   "YesNoForm"
   ClientHeight    =   3770
   ClientLeft      =   50
   ClientTop       =   170
   ClientWidth     =   5540
   OleObjectBlob   =   "ArYesNoForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArYesNoForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass
Private helpId As HelpPageEnum

Public Sub Prepare(helpPage As HelpPageEnum, icon As String)
On Error Resume Next

  If icon = "" Then icon = "TentativeAcceptInvitation"
  Set Image1.Picture = Application.CommandBars.GetImageMso(icon, 48, 48)
  
  helpId = helpPage
  If helpPage = HelpPageEnum.none Then
    CommandButtonHelp.visible = False
  Else
    CommandButtonHelp.visible = True
  End If
  
  
  QuestionDlgResult = False
End Sub


Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(helpId)
End Sub

Private Sub CommandButtonYes_Click()
  QuestionDlgResult = True
  Unload Me
End Sub

Private Sub CommandButtonNo_Click()
  Unload Me
End Sub



Private Sub UserForm_Initialize()
On Error Resume Next
  
  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005

  Set PlusButton1.PlusButton = CommandButtonYes
  Call PlusButton1.SetNameAndPic("Ja", "AcceptInvitation", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonHelp
  Call PlusButton2.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = False
  
  Set PlusButton3.PlusButton = CommandButtonNo
  Call PlusButton3.SetNameAndPic("Nein", "DeclineInvitation", 32, 32)
  
  'CommandButtonHelp.visible = False
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub

