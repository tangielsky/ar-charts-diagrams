VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArLinkSpecialFieldsForm 
   Caption         =   "UserForm1"
   ClientHeight    =   5160
   ClientLeft      =   50
   ClientTop       =   180
   ClientWidth     =   8460.001
   OleObjectBlob   =   "ArLinkSpecialFieldsForm.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArLinkSpecialFieldsForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass


Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub


Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.LinkSpecialShapes)
End Sub

Private Sub CommandButtonInsert_Click()
Dim i As Integer
Dim j As Integer
Dim col As Integer
Dim row As Integer

On Error Resume Next
  
  row = ActiveCell.row
  For i = 0 To ListBox1.ListCount - 1
    If ListBox1.selected(i) = True Then
      row = row + 1
      col = ActiveCell.column
      ActiveSheet.Cells(row, col) = ListBox1.List(i)
      For j = 0 To ListBox2.ListCount - 1
        If ListBox2.selected(j) = True Then
          col = col + 1
          ActiveSheet.Cells(ActiveCell.row, col) = ListBox2.List(j, 1)
          ActiveSheet.Cells(row, col).Formula = "='" & ListBox1.List(i) & "'!" & ListBox2.List(j)
        End If
      Next
    End If
  Next
  
  Call CommandButtonOk_Click
 
End Sub


Private Sub CommandButtonOk_Click()
  Unload Me
End Sub


Private Sub Frame1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call UserForm_MouseMove(Button, Shift, X, Y)
End Sub


Private Sub UserForm_Activate()
Dim s As String
Dim i As Integer
Dim j As Integer
Dim found As Boolean
Dim arr() As String
Dim sh As Worksheet

On Error Resume Next


  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  Set Image1.Picture = Application.CommandBars.GetImageMso("TableColumnsGallery", 48, 48)
  
  Me.caption = Translate("LinkSpecialShapesForm.Caption")
  Label1.caption = Translate("Tabellenblätter")
  Label2.caption = Translate("BerechneteFelder")
  Label3.caption = Translate("LinkSpecialShapesForm.Label3")

  
  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic("Cancel", "WindowClose", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonInsert
  Call PlusButton2.SetNameAndPic("ExportMenuForm.ButtonInsert", "AddAccount", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
  
  
  'TextBox3.text = ActiveCell.Address

  arr = Split(SPECIALFIELDS_STR, ";")
  ListBox2.Clear
  For i = LBound(arr) To UBound(arr)
    ListBox2.AddItem arr(i)
    ListBox2.List(ListBox2.ListCount - 1, 1) = Translate(arr(i))
  Next
  

  ListBox1.Clear
  
  For i = 1 To ActiveWorkbook.Sheets.count
    Set sh = ActiveWorkbook.Sheets(i)
    found = False
    For j = 1 To UBound(arr)
      If IsWorkbookSheetName(ActiveWorkbook.name, sh.name, arr(j)) = True Then found = True
    Next
    If found = True Then
      ListBox1.AddItem sh.name
    End If
  Next
  
  
  
End Sub


Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub


