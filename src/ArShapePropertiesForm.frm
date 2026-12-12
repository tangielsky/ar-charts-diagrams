VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArShapePropertiesForm 
   Caption         =   "UserForm1"
   ClientHeight    =   6950
   ClientLeft      =   50
   ClientTop       =   170
   ClientWidth     =   6120
   OleObjectBlob   =   "ArShapePropertiesForm.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArShapePropertiesForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass
Private PlusButton4 As New PlusButtonClass
Private PlusButton5 As New PlusButtonClass
Private NumTextBoxWidth As New NumTextBox
Private NumTextBoxHeight As New NumTextBox
Private NumTextBoxDepth As New NumTextBox

Private specialShape As SpecialShapeType
Private allowChangeWidth As Boolean
Private allowChangeHeight As Boolean

Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub




Private Sub CommandButton1_Click()
Dim shp As Shape
Dim i As Integer
Dim w As Double
Dim h As Double
Dim B As Boolean
Dim dp As DepartmentInsertType

On Error Resume Next

  Set shp = GetSelectedShape
  specialShape = GetSpecialShapeType(shp)
  
  If specialShape.typeName = "" Then
    CommandButtonUpdate.Enabled = False
    Exit Sub
  End If
  
  TextBox1.text = specialShape.name
  TextBox2.text = specialShape.comments
  TextBoxTitle.text = specialShape.title
    
  CommandButtonUpdate.Enabled = True
  
  B = ShapeExists(ActiveSheet.name, "DiagramLengthScale")
  
  Call Textbox_SetReadOnly(TextBoxWidth, Not B)
  Call Textbox_SetReadOnly(TextBoxHeight, Not B)
  Call Textbox_SetReadOnly(TextBoxDepth, Not B)
  
  TextBoxWidth.text = ""
  TextBoxHeight.text = ""
  TextBoxDepth.text = ""
  TextBoxArea.text = ""
  
  ToggleButton1.Enabled = True
  
  
  If B = True Then 'nur Längenmaßstab
    If specialShape.typeName = "Line" Then
      TextBoxWidth.text = ""
      Call Textbox_SetReadOnly(TextBoxTitle, True)
      Call Textbox_SetReadOnly(TextBoxWidth, True)
      Call Textbox_SetReadOnly(TextBoxHeight, False)
      Call Textbox_SetReadOnly(TextBoxDepth, True)
      TextBoxArea.text = ""
      TextBoxHeight.text = RoundValueToStr(specialShape.height)
    Else
      TextBoxWidth.text = RoundValueToStr(specialShape.width)
      Call Textbox_SetReadOnly(TextBoxTitle, False)
      Call Textbox_SetReadOnly(TextBoxWidth, False)
      TextBoxArea.text = RoundValueToStr(specialShape.area)
      TextBoxHeight.text = RoundValueToStr(specialShape.height)

      If left$(shp.name, Len(PREFIX_SPECIALSHAPE)) = PREFIX_SPECIALSHAPE Or shp.name = "A--DiagramArea" Then
        'TextBoxDepth.text = RoundValueToStr(ToNumber(shp.title))
        NumTextBoxDepth.valueDouble = RoundValueToStr(ToNumber((ArReadValueFromAlternativeText(shp, "Height"))))
        Call Textbox_SetReadOnly(TextBoxDepth, True)
      Else
        'dp = GetDepartmentInsertTypeByDepartmentCode(right$(shp.name, Len(shp.name) - Len(PREFIX_DEPARTMENT)))
        'TextBoxDepth.text = RoundValueToStr(dp.depth)
        'NumTextBoxDepth.valueDouble = ToNumber(shp.title)
        NumTextBoxDepth.valueDouble = ToNumber(ArReadValueFromAlternativeText(shp, "Height"))
        Call Textbox_SetReadOnly(TextBoxDepth, False)
        
        If NumTextBoxDepth.valueDouble = 0 Then
          dp = GetDepartmentInsertTypeByDepartmentCode(right$(shp.name, Len(shp.name) - Len(PREFIX_DEPARTMENT)))
          TextBoxDepth.text = RoundValueToStr(dp.depth)
        End If
      End If
    End If
  End If
  
  'Prüfen, ob Arbeitsplatzform
  For i = 1 To DepartmentsCount
    If shp.name = GetDepartmentShapename(ArApp.departments(i).department) Then
      'prüfen, ob Abmessungen geändert werden dürfen
      If ArApp.departments(i).allowDimensionChange = False Then
        Call Textbox_SetReadOnly(TextBoxWidth, True)
        Call Textbox_SetReadOnly(TextBoxHeight, True)
        Call Textbox_SetReadOnly(TextBoxDepth, True)
        ToggleButton1.Enabled = False
      End If
    End If
  Next
End Sub


Private Sub CommandButton2_Click()
Dim i As Integer
On Error Resume Next

'  If ListBoxAssign.visible = True And IsNull(ListBoxAssign) = False Then
'    'Layout-Objekt ist ausgewählt --> übernehmen
'    Call AssignDepartment(ListBoxAssign)
'  End If
  
  ListBoxAssign.visible = Not ListBoxAssign.visible
  
  If ListBoxAssign.visible = True Then
    'Alle Layout-Objekte auf dem aktuellen Tabellenblatt überprüfen gegen "AR Data" prüfen
    ListBoxAssign.Clear
    Call ReadDepartmentObjects
    For i = 1 To DepartmentsCount()
      If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ArApp.departments(i).department)) = False Then
        ListBoxAssign.AddItem ArApp.departments(i).department
        ListBoxAssign.List(ListBoxAssign.ListCount - 1, 1) = ArApp.departments(i).department & " " & ArApp.departments(i).description
      End If
    Next
    If ListBoxAssign.ListCount = 0 Then ListBoxAssign.visible = False
  End If
  
  If ListBoxAssign.visible = True Then
    Call PlusButton5.SetNameAndPic("Zuweisen", "OutlineMoveUp", 16, 16)
  Else
    Call PlusButton5.SetNameAndPic("Zuweisen", "OutlineMoveDown", 16, 16)
  End If

  
End Sub

Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.ShapeProperties)
End Sub

Private Sub CommandButtonOk_Click()
  Unload Me
End Sub


Private Sub CommandButtonUpdate_Click()
Dim shp As Shape
Dim sst As SpecialShapeType
Dim w As Double
Dim h As Double

On Error Resume Next

  Call TextBoxChange("")
  
  Set shp = GetSelectedShape
  
  If shp Is Nothing Then Exit Sub
  
  If shp.ID <> specialShape.ID Then
    Call ShowMsgBox("Attention", "Formänderung nicht möglich1", "Formänderung nicht möglich2", "ok")
    Exit Sub
  End If
  
  sst = GetSpecialShapeType(shp)
  
  Call SetShapeText(shp, TextBoxTitle.text)
  shp.alternativeText = TextBox2.text
  
  If TextBoxHeight.Locked = False Then
    'falls Eingaben in Breite, Länge oder Höhe möglich sind
  
    h = NumTextBoxHeight.valueDouble
    
    If sst.typeName = "Line" Then
      If h > 0 Then
        shp.Line.Weight = ConvertLengthUnitToPixel(h)
      End If
    Else
      w = NumTextBoxWidth.valueDouble
      If w > 0 And h > 0 Then
        shp.width = ConvertLengthUnitToPixel(w)
        shp.height = ConvertLengthUnitToPixel(h)
      End If
    
      If left$(shp.name, Len(PREFIX_SPECIALSHAPE)) = PREFIX_SPECIALSHAPE Or shp.name = "A--DiagramArea" Or TextBoxDepth.Locked = False Then
        'shp.title = CStr(NumTextBoxDepth.valueDouble)
        Call ArStoreValueToAlternativeText(shp, "Height", NumTextBoxDepth.TextBox.text)
      End If
    End If
  End If
   
End Sub

Private Sub Frame1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call UserForm_MouseMove(Button, Shift, X, Y)
End Sub


Private Sub TextBoxChange(changeStr As String)
Dim w As Double
Dim h As Double
Dim a As Double

On Error Resume Next

  w = NumTextBoxWidth.valueDouble
  h = NumTextBoxHeight.valueDouble
  a = ToNumber(TextBoxArea.text)
  
  If w = 0 Or h = 0 Then Exit Sub
  
  If changeStr <> "" Then
    If ToggleButton1.value = True Then
      'Fläche soll fix bleiben
      If changeStr = "h" Then
        w = a / h
      ElseIf changeStr = "w" Then
        h = a / w
      End If
    Else
      'Fläche wird geändert
    End If
  End If
  
  If changeStr = "w" Then
    'TextBoxHeight.text = CStr(h)
    NumTextBoxHeight.valueDouble = h
  ElseIf changeStr = "h" Then
    'TextBoxWidth.text = CStr(w)
    NumTextBoxWidth.valueDouble = w
  End If
  
  TextBoxArea.text = RoundValueToStr(w * h)
End Sub

Private Sub AssignDepartment(department As String)
Dim shp As Shape
'On Error Resume Next

  If QuestionDlg("Layoutobjekt-Zuweisen", "Layoutobjekt-Zuweisen1", "Layoutobjekt-Zuweisen2", "AutoFormatChange") = True Then
  
    Set shp = GetSelectedShape

    If shp Is Nothing Then Exit Sub

    If shp.ID <> specialShape.ID Then
      Call ShowMsgBox("Attention", "Formänderung nicht möglich1", "Formänderung nicht möglich2", "ok")
      Exit Sub
    End If

    shp.name = GetDepartmentShapename(department)
'  Debug.Print PREFIX_DEPARTMENT & department
'  TextBox1.text = PREFIX_DEPARTMENT & department
  
  End If
End Sub


Private Sub ListBoxAssign_DblClick(ByVal Cancel As MSForms.ReturnBoolean)

  If IsNull(ListBoxAssign) = True Then Exit Sub
  
  Call AssignDepartment(ListBoxAssign)

  ListBoxAssign.visible = False
  
End Sub

Private Sub TextBoxFind_Change()
Dim shp As Shape
Dim t As Double
Dim l As Double

On Error GoTo TextFind_Change_Err

  Set shp = ActiveSheet.Shapes(GetDepartmentShapename(TextBoxFind.text))
  shp.Select
  Call CommandButton1_Click
  
  'Call ShowMsgBox("Gefunden", "ShapeVorhandenMarkiert", "*" & TextBoxFind.text, "ok")
  Exit Sub

TextFind_Change_Err:

End Sub

Private Sub TextBoxHeight_Exit(ByVal Cancel As MSForms.ReturnBoolean)
  'Call TextBoxChange("h")

End Sub

Private Sub TextBoxHeight_Change()
  Call TextBoxChange("h")
End Sub


Private Sub TextBoxWidth_Change()
  Call TextBoxChange("w")
End Sub

Private Sub TextBoxWidth_Exit(ByVal Cancel As MSForms.ReturnBoolean)
  'Call TextBoxChange("w")
End Sub

Private Sub TextBoxWidth_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
  If KeyCode = 13 Then
    Call TextBoxChange("w")
    TextBoxWidth.SetFocus
  End If
End Sub

Private Sub TextBoxHeight_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
  If KeyCode = 13 Then
    Call TextBoxChange("h")
    TextBoxHeight.SetFocus
  End If
End Sub


Private Sub UserForm_Activate()
Dim s As String
Dim B As Boolean

On Error Resume Next

  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  Set Image1.Picture = Application.CommandBars.GetImageMso("ShapeRerouteConnectors", 48, 48)
  
  Me.caption = Translate("buttonArDiagramShapeProperties")
  
  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic("Close", "WindowClose", 32, 32)
  CommandButton1.ControlTipText = Translate("Auswählen")
  
  Set PlusButton2.PlusButton = CommandButtonUpdate
  Call PlusButton2.SetNameAndPic("Update", "MoviePlay", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
  
  Set PlusButton4.PlusButton = CommandButton1
  Call PlusButton4.SetNameAndPic("", "WebGoForward", 32, 32)
  
  Set PlusButton5.PlusButton = CommandButton2
  Call PlusButton5.SetNameAndPic("Zuweisen", "OutlineMoveDown", 16, 16)
  
  Set NumTextBoxWidth.TextBox = TextBoxWidth
  Set NumTextBoxHeight.TextBox = TextBoxHeight
  Set NumTextBoxDepth.TextBox = TextBoxDepth
  
  NumTextBoxWidth.AllowDecimalSeparator = True
  NumTextBoxHeight.AllowDecimalSeparator = True
  NumTextBoxDepth.AllowDecimalSeparator = True
  
  ListBoxAssign.visible = False
  ToggleButton1.Picture = Application.CommandBars.GetImageMso("Lock", 16, 16)
  
  s = ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "")
  LabelWidth.caption = Translate("Länge") & " (" & s & ")"
  LabelHeight.caption = Translate("Breite") & " (" & s & ")"
  LabelDepth.caption = Translate("Höhe") & " (" & s & ")"
  LabelArea.caption = Translate("Fläche") & " (" & s & "²)"
  
  Label1.caption = Translate("Name")
  Label2.caption = Translate("Information")
  LabelTitle.caption = Translate("Bezeichnung")
  Label3.caption = Translate("Finden")
  
  specialShape.typeName = ""
  specialShape.ID = 0
  
  allowChangeWidth = True
  allowChangeHeight = True
  
  
  Call ReadDepartmentObjects
  
  
  Call CommandButton1_Click
  
  
End Sub


Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
  Call PlusButton4.StandardColor
  Call PlusButton5.StandardColor
End Sub

