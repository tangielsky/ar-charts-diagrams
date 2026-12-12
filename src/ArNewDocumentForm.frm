VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArNewDocumentForm 
   Caption         =   "UserForm1"
   ClientHeight    =   4650
   ClientLeft      =   80
   ClientTop       =   240
   ClientWidth     =   7350
   OleObjectBlob   =   "ArNewDocumentForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArNewDocumentForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass


Private Sub ComboBox1_Change()
  If ComboBox1.text = "DE" Then
    CheckBox1.Enabled = True
  Else
    CheckBox1.Enabled = False
  End If
End Sub

Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub


Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.NewDocument)
End Sub

Private Sub CommandButtonOk_Click()
On Error Resume Next

  Call CopySetupSheet(ComboBox1.text, CheckBox1.value, CheckBox2.value)
  QuestionDlgResult = True
  Unload Me
End Sub


Private Sub UserForm_Activate()
Dim sap As SheetArcPositionType
Dim i As Integer

On Error Resume Next
  
  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  
  Set Image1.Picture = Application.CommandBars.GetImageMso("SourceControlAddObjects", 48, 48)
  
  Me.caption = Translate("NewDocumentForm.Title")
  LabelText.caption = Translate("NewDocumentForm.Text")
  Label7.caption = Translate("NewDocumentForm.Label7")
  CheckBox1.caption = Translate("NewDocumentForm.CheckBox1")
  CheckBox2.caption = Translate("NewDocumentForm.CheckBox2")
  


  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic("Insert", "AddAccount", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonCancel
  Call PlusButton2.SetNameAndPic("Close", "WindowClose", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
  
  ComboBox1.Clear
  ComboBox1.AddItem "DE"
  ComboBox1.AddItem "EN"
  ComboBox1.value = GetLanguage()
  Call ComboBox1_Change
  QuestionDlgResult = False
    
  'CommandButtonHelp.visible = False
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub

