VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArArcGenerateForm 
   Caption         =   "UserForm1"
   ClientHeight    =   8210.001
   ClientLeft      =   200
   ClientTop       =   560
   ClientWidth     =   9350.001
   OleObjectBlob   =   "ArArcGenerateForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
   WhatsThisHelp   =   -1  'True
End
Attribute VB_Name = "ArArcGenerateForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass

Private buttonInsert As String


Private Sub CheckBoxSheetRatings_Click()
  ListBoxReason.Enabled = CheckBoxSheetRatings.value
  CommandButton2.Enabled = CheckBoxSheetRatings.value
  CommandButton3.Enabled = CheckBoxSheetRatings.value
  CheckBoxSheetColor.Enabled = CheckBoxSheetRatings.value
  CheckBoxSheetSplitted.Enabled = CheckBoxSheetRatings.value
End Sub

Private Sub CommandButton2_Click()
  Call ListboxSelectAll(ListBoxReason, False)
End Sub

Private Sub CommandButton3_Click()
  Call ListboxSelectAll(ListBoxReason, True)
End Sub

Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub

Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.GenerateArc)
End Sub

Private Sub CommandButtonInsert_Click()
Dim i As Integer

On Error Resume Next

  For i = 0 To ListBoxReason.ListCount - 1
    If ListBoxReason.selected(i) = False Then
      reasonObjects(i + 1).visible = False
    End If
  Next
  
  Call ReadListRatings
  

  If OptionButtonSheet.value = True Then
    'sheet ARC
    Call CreateSheetARC(ActiveSheet.name, TextBox1.text, Not CheckBoxSheetSplitted.value, CheckBoxSheetCaptions.value)
    If CheckBoxSheetRatings.value = True Then
      Call SetRatingSheet(ActiveSheet.name, Not CheckBoxSheetSplitted.value, CheckBoxSheetColor.value, False, ClearedRatingType())
    End If
  Else
    'shape ARC
    Call CreateShapeARC(CheckBoxSheetRatings.value, Not CheckBoxSheetSplitted.value, CheckBoxSheetColor.value, CheckBoxShapeBackcolor.value, CheckBoxSheetCaptions.value)
  End If

  Call CommandButtonCancel_Click
End Sub



Private Sub ShowImage()
  ImageSheet.visible = OptionButtonSheet.value
  ImageShape.visible = Not OptionButtonSheet.value

  CheckBoxShapeBackcolor.visible = OptionButtonShape.value
  LabelSheetInsert.visible = OptionButtonSheet.value
  TextBox1.visible = OptionButtonSheet.value
  
  If OptionButtonSheet.value = True Then
    CommandButtonInsert.caption = buttonInsert
  Else
    CommandButtonInsert.caption = Translate("GenerateArcForm.ButtonNewChart")
  End If
  
End Sub

Private Sub OptionButtonSheet_Click()
  Call ShowImage
End Sub


Private Sub OptionButtonShape_Click()
  Call ShowImage
End Sub


Private Sub UserForm_Initialize()
Dim sap As SheetArcPositionType
Dim i As Integer
  
On Error Resume Next
 
  Frame3.BorderColor = &H80000005
  Frame4.BorderColor = &H80000005
  
  Set PlusButton1.PlusButton = CommandButtonInsert
  Call PlusButton1.SetNameAndPic("GenerateArcForm.CommandButtonInsert", "AddAccount", 32, 32)
  buttonInsert = CommandButtonInsert.caption

  Set PlusButton2.PlusButton = CommandButtonCancel
  Call PlusButton2.SetNameAndPic("Cancel", "WindowClose", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp


  Me.caption = Translate("GenerateArcForm.Caption")
  MultiPage1.Pages(0).caption = Translate("Format")
  MultiPage1.Pages(1).caption = Translate("Auswahl")
  
  CheckBoxShapeBackcolor.caption = Translate("GenerateArcForm.CheckBoxShapeBackcolor")
  
  
  LabelSheet.caption = Translate("GenerateArcForm.LabelSheet")
  Label4.caption = Translate("GenerateArcForm.Label4")
  CheckBoxSheetRatings.caption = Translate("GenerateArcForm.CheckBoxSheetRatings")
  CheckBoxSheetColor.caption = Translate("GenerateArcForm.CheckBoxSheetColor")
  CheckBoxSheetSplitted.caption = Translate("GenerateArcForm.CheckBoxSheetSplitted")
  CheckBoxSheetCaptions.caption = Translate("GenerateArcForm.CheckBoxSheetCaptions")
  
  OptionButtonSheet.caption = Translate("GenerateArcForm.PageSheet")
  OptionButtonShape.caption = Translate("GenerateArcForm.PageShape")
  
  
  
  'gibt es bereits ein ARC auf diesem Tabellenblatt?
  sap = GetSheetArcData(ActiveSheet.name)
  If sap.col = 0 Or sap.row = 0 Then
    'nein
    TextBox1.text = ActiveCell.Address
    LabelSheetInsert.caption = Translate("GenerateArcForm.NewSheetChart")
    buttonInsert = Translate("GenerateArcForm.ButtonNewChart")
  Else
    TextBox1.text = ActiveSheet.Range(SHEET_ARC_NAME).Address
    LabelSheetInsert.caption = Translate("GenerateArcForm.UpdateSheetChart")
    buttonInsert = Translate("GenerateArcForm.ButtonUpdateChart")
  End If
  
  MultiPage1.value = 0
  
  'CommandButtonHelp.visible = False
  
  Label3.caption = Translate("GenerateArcForm.Label3")
  
  Call ReadReasonObjects
  ListBoxReason.Clear
  For i = 1 To UBound(reasonObjects)
    ListBoxReason.AddItem reasonObjects(i).code
    ListBoxReason.List(ListBoxReason.ListCount - 1, 1) = reasonObjects(i).description
  Next
  
  
  Call ShowImage
  Call CommandButton3_Click
  
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub




