VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArInsertSpecialFieldForm 
   Caption         =   "UserForm1"
   ClientHeight    =   5130
   ClientLeft      =   130
   ClientTop       =   500
   ClientWidth     =   5820
   OleObjectBlob   =   "ArInsertSpecialFieldForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArInsertSpecialFieldForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False




Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass

Private insertLeft As Double


Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub


Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.InsertSpecialField)
End Sub

Private Sub CommandButtonInsert_Click()
Dim s As String
Dim nf As String

On Error Resume Next

  If IsNull(ListBox1.value) Then Exit Sub

  
  s = ""
  nf = ""
  
  If ListBox1.value = Translate("ard_score") Then
    s = "ard_score"
    nf = "#,##0"
  ElseIf ListBox1.value = Translate("ard_area") Then
    s = "ard_area"
    nf = ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_area", "0")
  ElseIf ListBox1.value = Translate("ard_usage") Then
    s = "ard_usage"
    nf = "0.00%"
  ElseIf ListBox1.value = Translate("mf_score") Then
    s = "mf_score"
    nf = "#,##0"
  ElseIf ListBox1.value = Translate("mf_length") Then
    s = "mf_length"
    nf = ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")
  ElseIf ListBox1.value = Translate("department_insert_position") Then
    s = "department_insert_position"
    nf = ""
  End If
  
  If s = "" Then Exit Sub

  
  If IsWorkbookSheetName(ActiveWorkbook.name, ActiveSheet.name, s) = True Then
    ActiveWorkbook.Names(ActiveSheet.name & "!" & s).Delete
  End If
  
  ActiveWorkbook.ActiveSheet.Names.add name:=s, RefersToR1C1:="='" & ActiveSheet.name & "'!" & ActiveCell.Address(ReferenceStyle:=xlR1C1)
  If s <> "department_insert_position" Then ActiveCell.value = 0
  If nf <> "" Then ActiveCell.NumberFormat = nf
  
  Unload Me
  
End Sub


Private Sub CommandButtonOk_Click()
  Unload Me
End Sub


Private Sub Frame1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call UserForm_MouseMove(Button, Shift, X, Y)
End Sub

Private Sub UserForm_Activate()
Dim i As Integer
Dim arr() As String

On Error Resume Next
  
  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  Set Image1.Picture = Application.CommandBars.GetImageMso("FieldInsert", 48, 48)
  
  Me.caption = Translate("InsertSpecialFieldForm.Caption")
  Label1.caption = Translate("InsertSpecialFieldForm.Label1")
  
  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic("Close", "WindowClose", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonInsert
  Call PlusButton2.SetNameAndPic("Insert", "AddAccount", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
  
  ListBox1.Clear
  arr = Split(SPECIALFIELDS_STR & ";department_insert_position", ";")
  For i = LBound(arr) To UBound(arr)
    ListBox1.AddItem Translate(arr(i))
  Next
  
End Sub


Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub


