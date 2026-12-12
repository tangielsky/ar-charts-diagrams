VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArMsgBoxForm 
   Caption         =   "MsgBox"
   ClientHeight    =   3720
   ClientLeft      =   170
   ClientTop       =   620
   ClientWidth     =   5520
   OleObjectBlob   =   "ArMsgBoxForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArMsgBoxForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass
Private helpId As HelpPageEnum
Private plusAction As PlusActionEnum

Public Sub Prepare(helpPage As Integer, icon As String, plusActionSelected As PlusActionEnum, plusCaption As String)
On Error Resume Next


  If icon = "" Then icon = "Info"
  Set Image1.Picture = Application.CommandBars.GetImageMso(icon, 48, 48)
  
  helpId = helpPage
  If helpPage = 0 Then
    CommandButtonHelp.visible = False
  Else
    CommandButtonHelp.visible = True
  End If
  
  plusAction = plusActionSelected
  If plusAction = PlusActionEnum.none Then
    CommandButtonPlus.visible = False
  Else
    CommandButtonPlus.visible = True
    CommandButtonHelp.visible = False
    CommandButtonPlus.caption = Translate(plusCaption)
  End If
  

End Sub


Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(helpId)
End Sub

Private Sub CommandButtonOk_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  CommandButtonOk.backColor = FormButtonHighlightColor
End Sub

Private Sub CommandButtonOk_Click()
  Unload Me
End Sub

Private Sub CommandButtonPlus_Click()
On Error Resume Next

  If plusAction = PlusActionEnum.Setup Then
    'ActiveWorkbook.Sheets(SHEET_INPUT).Select
    Call ActivateSheet(SHEET_INPUT, ROW_INPUT_START, COL_DEPARTMENT)
  
  ElseIf plusAction = PlusActionEnum.Dimensions Then
    Call ActivateSheet(SHEET_INPUT, ROW_INPUT_START, COL_DEPARTMENT + 2)
  
  ElseIf plusAction = PlusActionEnum.MfSheetnameMissing Then
    Call ActivateSheet(SHEET_INPUT, 0, 0, "flow_sheetname")
  
  ElseIf plusAction = PlusActionEnum.MfFromColumnMissing Then
    Call ActivateSheet(SHEET_INPUT, 0, 0, "flow_from_column")
  
  ElseIf plusAction = PlusActionEnum.MfToColumnMissing Then
    Call ActivateSheet(SHEET_INPUT, 0, 0, "flow_to_column")
  
  ElseIf plusAction = PlusActionEnum.MfFlowColumnMissing Then
    Call ActivateSheet(SHEET_INPUT, 0, 0, "flow_flow_column")
  
  End If
  
  Unload Me
End Sub



Private Sub UserForm_Initialize()
On Error Resume Next

  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005

  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic("ok", "AcceptInvitation", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonHelp
  Call PlusButton2.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = False
  
  Set PlusButton3.PlusButton = CommandButtonPlus
  Call PlusButton3.SetNameAndPic("ok", "GoTo", 32, 32)
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub


