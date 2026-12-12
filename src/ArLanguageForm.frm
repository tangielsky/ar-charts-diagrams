VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArLanguageForm 
   Caption         =   "Sprache einstellen / Set language"
   ClientHeight    =   3650
   ClientLeft      =   10
   ClientTop       =   -260
   ClientWidth     =   4740
   OleObjectBlob   =   "ArLanguageForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArLanguageForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass
Private PlusButton4 As New PlusButtonClass


Private Sub CommandButton4_Click()
  Call ArSetupHelpPathByDialog
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
  Call PlusButton4.StandardColor
End Sub

Private Sub Frame1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call UserForm_MouseMove(Button, Shift, X, Y)
End Sub



Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub

Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(Language)
End Sub

Private Sub CommandButtonOk_Click()
On Error Resume Next

  If ComboBox1.value <> ArLanguageModul.GetLanguage() Then
    ThisWorkbook.Sheets(SHEET_SETUP).Range("app_language") = ComboBox1.value
    ThisWorkbook.Save
  End If
  
  Unload Me

End Sub


Private Sub UserForm_Initialize()
On Error Resume Next

  ComboBox1.Clear
  ComboBox1.AddItem "DE"
  ComboBox1.AddItem "EN"
  ComboBox1.value = GetLanguage()
  
  Set PlusButton1.PlusButton = CommandButtonCancel
  Call PlusButton1.SetNameAndPic("Cancel", "WindowClose", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonOk
  Call PlusButton2.SetNameAndPic("Ok", "AcceptInvitation", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
  
  Set PlusButton4.PlusButton = CommandButton4
  Call PlusButton4.SetNameAndPic("PfadZurDoku", "FileOpen", 32, 32)
  
End Sub

