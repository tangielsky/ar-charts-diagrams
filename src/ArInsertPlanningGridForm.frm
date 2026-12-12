VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArInsertPlanningGridForm 
   Caption         =   "UserForm1"
   ClientHeight    =   5770
   ClientLeft      =   140
   ClientTop       =   500
   ClientWidth     =   7100
   OleObjectBlob   =   "ArInsertPlanningGridForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArInsertPlanningGridForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass
Private PlusButton4 As New PlusButtonClass
Private NumTextBoxColumnWidth As New NumTextBox
Private NumTextBoxRowHeight As New NumTextBox
Private NumTextBoxColumns As New NumTextBox
Private NumTextBoxRows As New NumTextBox
Private wbTemplate As Workbook
Private templates As String
Private columnFactor As Double

Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub


Private Sub CommandButtonDelete_Click()
On Error Resume Next

  If QuestionDlg("DeleteTemplateFile", "DeleteTemplateFile1", "DeleteTemplateFile2") = False Then Exit Sub
  
  ThisWorkbook.Sheets(SHEET_SETUP).Range("app_grid_templates") = ""
  ThisWorkbook.Save
  Call UpdateTemplates
End Sub

Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.InsertPlanningGrid)
End Sub


Private Sub CommandButtonInsert_Click()
Dim i As Integer
Dim wbFrom As Workbook
Dim wbTo As Workbook
Dim sheetName As String
Dim c As Integer
Dim r As Integer
Dim languageCode As String
Dim s As String
Dim w As Double
Dim h As Double
Dim t As Double

On Error GoTo CommandButtonInsert_Click_Err

  If MultiPage1.SelectedItem.name = "PageTemplate" Then

    If IsNull(ListBox1.value) = True Then
      If Trim(ThisWorkbook.Sheets(SHEET_SETUP).Range("app_grid_templates")) = "" Then Call CommandButtonPath_Click
      Exit Sub
    End If
  
    If IsNull(TextBox1.text) = True Then TextBox1.text = Translate("Raster")
    
    sheetName = TextBox1.text
    If SheetExists(sheetName) = True Then
      'Name bereits vorhanden, hochzählen
      c = 0
      For i = 1 To ActiveWorkbook.Sheets.count
        If UCase(left$(ActiveWorkbook.Sheets(i).name, Len(sheetName))) = UCase(sheetName) Then
          r = CInt(Abs(ToNumber(right$(ActiveWorkbook.Sheets(i).name, Len(ActiveWorkbook.Sheets(i).name) - Len(sheetName)))))
          If r > c Then c = r
        End If
      Next
      c = c + 1
      If c = 1 Then c = 2
      sheetName = sheetName & " " & CStr(c)
    End If
    
    Set wbTo = ActiveWorkbook
    Set wbFrom = Workbooks.Open(templates, ReadOnly:=True)
    wbFrom.Sheets(ListBox1.value).Copy After:=wbTo.Sheets(wbTo.Sheets.count)
    wbFrom.Close SaveChanges:=False
    wbTo.Sheets(wbTo.Sheets.count).Select
    wbTo.ActiveSheet.name = sheetName
    
    Set wbTo = Nothing
    
    'Übersetze erste 10 Zeilen
'    languageCode = GetLanguage()
'    For r = 1 To 10
'      For c = 1 To 1
'        s = ActiveSheet.Cells(r, c)
'        If s <> "" Then
'          If left$(s, 1) = AppTextSetupIdent Then
'            ActiveSheet.Cells(r, c) = ArTranslateToLanguage(languageCode, Trim(s))
'          End If
'        End If
'      Next
'    Next
    
    
  Else
    ' Spalten- und Zeilenraster anpassen
    If NumTextBoxRowHeight.valueDouble = 0 Or NumTextBoxColumnWidth.valueDouble = 0 Or NumTextBoxRows.valueDouble = 0 Or NumTextBoxColumns.valueDouble = 0 Then
      Exit Sub
    End If
    
  
    Call ArCreatePlanningGridOnSheet(ActiveSheet.name, ActiveCell.column, ActiveCell.row, _
      NumTextBoxColumnWidth.valueDouble, NumTextBoxRowHeight.valueDouble, _
      NumTextBoxColumns.ValueLong, NumTextBoxRows.ValueLong)
  End If
  

CommandButtonInsert_Click_Err:
  Unload Me
  
End Sub


Private Sub CommandButtonOk_Click()
  Unload Me
End Sub


Private Sub CommandButtonPath_Click()
Dim i As Integer
Dim filename As String

On Error Resume Next

  filename = ThisWorkbook.Sheets(SHEET_SETUP).Range("app_grid_templates")
  

  With Application.FileDialog(msoFileDialogOpen)
    .AllowMultiSelect = False
    If Dir(filename) <> "" Then
      .InitialFileName = filename
    Else
      .InitialFileName = ""
    End If
    
    .title = Translate("PlanungsrasterVorlageWählen")
    .Filters.add "Excel " & Translate("Arbeitsmappe"), "*.xls*", 1
    .FilterIndex = 1
    .show
    
    filename = ""
    For i = 1 To .SelectedItems.count
      If .SelectedItems(i) <> "" Then filename = .SelectedItems(i)
    Next
    
    If filename <> "" Then
      ThisWorkbook.Sheets(SHEET_SETUP).Range("app_grid_templates") = filename
      ThisWorkbook.Save
      Call UpdateTemplates
    End If
  End With
    
End Sub

Private Sub Frame3_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call UserForm_MouseMove(Button, Shift, X, Y)
End Sub

Private Sub Frame4_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call UserForm_MouseMove(Button, Shift, X, Y)
End Sub

Private Sub ChangeGridParameters()
Dim unit As String
Dim fmt As String

  unit = ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "")
  fmt = ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")
  LabelGrid.caption = Translate("Planungsraster") & " " & Format(NumTextBoxColumns.valueDouble * NumTextBoxColumnWidth.valueDouble, fmt) & " " & unit & " x " & Format(NumTextBoxRows.valueDouble * NumTextBoxRowHeight.valueDouble, fmt) & " " & unit
End Sub


Private Sub TextBoxColumns_Change()
  Call ChangeGridParameters
End Sub

Private Sub TextBoxRows_Change()
  Call ChangeGridParameters
End Sub

Private Sub TextBoxColumnWidth_Change()
  Call ChangeGridParameters
End Sub

Private Sub TextBoxRowHeight_Change()
  Call ChangeGridParameters
End Sub


Private Sub UserForm_Activate()
Dim filename As String
Dim t As Double
Dim unit As String

On Error Resume Next


  
  Me.caption = Translate("InsertPlanningGridForm.Caption")
  
  Label1.caption = Translate("InsertPlanningGridForm.Label1")
  Label2.caption = Translate("InsertPlanningGridForm.Label2")
  MultiPage1.Pages(0).caption = Translate("InsertPlanningGridForm.Page1")
  MultiPage1.Pages(1).caption = Translate("InsertPlanningGridForm.Page1")
  
  unit = ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "")
  
  Label4.caption = Translate("ExportMenuForm.ButtonInsert")
  Label5.caption = Translate("InsertPlanningGridForm.Label5") & " [" & unit & "]"
  Label6.caption = Translate("InsertPlanningGridForm.Label6") & " [" & unit & "]"
  Label7.caption = Translate("InsertPlanningGridForm.Label7") & " [" & unit & "]"
  Label8.caption = Translate("InsertPlanningGridForm.Label8") & " [" & unit & "]"
  
  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic("Cancel", "WindowClose", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonInsert
  Call PlusButton2.SetNameAndPic("Insert", "AddAccount", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
  
  Set PlusButton4.PlusButton = CommandButtonPath
  Call PlusButton4.SetNameAndPic("Vorlage", "HeaderFooterFilePathInsert", 16, 16)
  
  
  Set NumTextBoxColumnWidth.TextBox = TextBoxColumnWidth
  Set NumTextBoxRowHeight.TextBox = TextBoxRowHeight
  Set NumTextBoxColumns.TextBox = TextBoxColumns
  Set NumTextBoxRows.TextBox = TextBoxRows
  
  
  NumTextBoxColumnWidth.AllowDecimalSeparator = True
  NumTextBoxRowHeight.AllowDecimalSeparator = True
  
  Call Textbox_SetReadOnly(TextBoxCell, True)
  
  
  'prüfen, ob Vorlage im Ordner des Add-ins ist, dann automatisch verbinden
  templates = ThisWorkbook.Sheets(SHEET_SETUP).Range("app_grid_templates")
  If templates = "" Then
    filename = ThisWorkbook.path
    If right$(filename, 1) <> Application.PathSeparator Then filename = filename & Application.PathSeparator
    filename = filename & Translate("Planungsraster Vorlagen.xlsx")
    If Dir(filename) <> "" Then 'vorhanden
      ThisWorkbook.Sheets(SHEET_SETUP).Range("app_grid_templates") = filename
      ThisWorkbook.Save
    End If
    
  End If
  
  
  
  Call UpdateTemplates
  
  
  
  If ArExistsLengthScale = True Then
    TextBoxCell.text = ActiveCell.Address
  
    t = ActiveSheet.Columns(1).columnWidth
    ActiveSheet.Columns(1).columnWidth = Sheets(SHEET_INPUT).Shapes("DiagramLengthScale").width
    columnFactor = ActiveSheet.Columns(1).columnWidth / ActiveSheet.Columns(1).width
    ActiveSheet.Columns(1).columnWidth = t
    
    Call TextBoxColumns_Change
    Call TextBoxRows_Change
  
  Else
    MultiPage1.Pages(1).Enabled = False
  End If
  
  MultiPage1.value = 0
  
End Sub

Sub UpdateTemplates()
Dim i As Integer


On Error GoTo UpdateTemplates_Err

  Application.Cursor = xlWait

  ListBox1.Clear
  
  templates = ThisWorkbook.Sheets(SHEET_SETUP).Range("app_grid_templates")
  
  If Dir(templates) <> "" Then
    'Vorlage öffnen, wenn vorhanden

    Set wbTemplate = GetObject(templates)
    For i = 1 To wbTemplate.Worksheets.count
      ListBox1.AddItem wbTemplate.Worksheets(i).name
    Next
    wbTemplate.Close
    
    Set wbTemplate = Nothing
    
  End If
  
UpdateTemplates_Err:
  Application.Cursor = xlDefault
  
End Sub


Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
  Call PlusButton4.StandardColor
End Sub


