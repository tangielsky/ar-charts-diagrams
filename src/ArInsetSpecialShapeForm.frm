VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArInsetSpecialShapeForm 
   Caption         =   "UserForm1"
   ClientHeight    =   4850
   ClientLeft      =   50
   ClientTop       =   180
   ClientWidth     =   5770
   OleObjectBlob   =   "ArInsetSpecialShapeForm.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArInsetSpecialShapeForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False




Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass
Private NumTextBoxLength As New NumTextBox
Private NumTextBoxWidth As New NumTextBox
Private NumTextBoxDepth As New NumTextBox

Private insertLeft As Double


Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub


Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.InsertSpecialShape)
End Sub

Private Sub CommandButtonInsert_Click()
Dim s As String
Dim shp As Shape
Dim shpSource As Shape

On Error Resume Next

  If NumTextBoxLength.valueDouble = 0 Then Exit Sub
  If NumTextBoxWidth.valueDouble = 0 Then Exit Sub

  If IsNull(ListBox1.value) Then Exit Sub

  If ListBox1.value = Translate("Block") Then 'Block
  
    Set shpSource = Sheets(SHEET_INPUT).Shapes("SpecialShapeBlock")
    shpSource.Copy
    ActiveSheet.Paste
    Set shp = GetSelectedShape
    
    If Not shp Is Nothing Then
      shp.name = PREFIX_SPECIALSHAPE & CStr(GetSpecialShapeMaxNumber + 1)
      shp.width = ConvertLengthUnitToPixel(NumTextBoxLength.valueDouble)
      shp.height = ConvertLengthUnitToPixel(NumTextBoxWidth.valueDouble)
      Call ArStoreValueToAlternativeText(shp, "Height", NumTextBoxDepth.TextBox.text)
    End If
    
  
  
  ElseIf ListBox1.value = Translate("Weg") Then 'Weg
  
    Set shpSource = Sheets(SHEET_INPUT).Shapes("SpecialShapeAisle")
    shpSource.Copy
    ActiveSheet.Paste
    Set shp = GetSelectedShape
    If Not shp Is Nothing Then
      shp.name = PREFIX_SPECIALSHAPE & CStr(GetSpecialShapeMaxNumber + 1)
      shp.Line.Weight = ConvertLengthUnitToPixel(NumTextBoxWidth.valueDouble)
    End If
  
  End If
  
End Sub


Private Sub CommandButtonOk_Click()
  Unload Me
End Sub


Private Sub Frame1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call UserForm_MouseMove(Button, Shift, X, Y)
End Sub

Private Sub ListBox1_Change()
On Error Resume Next

  If IsNull(ListBox1.value) Then Exit Sub
  
  If ListBox1.value = Translate("Block") Then 'Block
    Call Textbox_SetReadOnly(TextBoxLength, False)
    Call Textbox_SetReadOnly(TextBoxWidth, False)
    
    LabelLength.Enabled = True
    LabelWidth.Enabled = True
    LabelDepth.Enabled = True
    
  ElseIf ListBox1.value = Translate("Weg") Then 'Weg
    Call Textbox_SetReadOnly(TextBoxLength, True)
    Call Textbox_SetReadOnly(TextBoxWidth, False)

    LabelLength.Enabled = False
    LabelWidth.Enabled = True
    LabelDepth.Enabled = True
    
  Else
    Call Textbox_SetReadOnly(TextBoxLength, True)
    Call Textbox_SetReadOnly(TextBoxWidth, True)

    LabelLength.Enabled = False
    LabelWidth.Enabled = False
    LabelDepth.Enabled = False
    
  End If

End Sub


Private Sub UserForm_Activate()
Dim s As String

On Error Resume Next

  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  Set Image1.Picture = Application.CommandBars.GetImageMso("ShapesMoreShapes", 48, 48)
  
  Me.caption = Translate("InsertSpecialShapeForm.Caption")
  Label1.caption = Translate("InsertSpecialShapeForm.Label1")
  
  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic("Close", "WindowClose", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonInsert
  Call PlusButton2.SetNameAndPic("Insert", "AddAccount", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
  
  Set NumTextBoxLength.TextBox = TextBoxLength
  Set NumTextBoxWidth.TextBox = TextBoxWidth
  Set NumTextBoxDepth.TextBox = TextBoxDepth
  
  NumTextBoxLength.AllowDecimalSeparator = True
  NumTextBoxWidth.AllowDecimalSeparator = True
  NumTextBoxDepth.AllowDecimalSeparator = True
  
  s = ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "")
  LabelLength.caption = Translate("Länge") & " (" & s & ")"
  LabelWidth.caption = Translate("Breite") & " (" & s & ")"
  LabelDepth.caption = Translate("Höhe") & " (" & s & ")"
  
  ListBox1.Clear
  ListBox1.AddItem Translate("Block")
  'ListBox1.AddItem Translate("Weg")
  
  ListBox1.selected(0) = True
  Call ListBox1_Change
  
End Sub


Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub


