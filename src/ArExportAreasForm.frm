VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArExportAreasForm 
   Caption         =   "UserForm1"
   ClientHeight    =   4860
   ClientLeft      =   190
   ClientTop       =   720
   ClientWidth     =   8610.001
   OleObjectBlob   =   "ArExportAreasForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArExportAreasForm"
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
  Call OpenHelpPage(HelpPageEnum.ExportAreas)
End Sub


Private Sub CommandButtonOk_Click()
Dim c As CellPositionType

  If IsNull(ListBoxLayout) = True Then Exit Sub
  
  c.leftCell = ActiveCell.column
  c.topCell = ActiveCell.row
  
  Call MfExportAreas(ListBoxLayout, ActiveSheet.name, c)
  
  Unload Me
End Sub




Private Sub ListBoxLayout_Change()
Dim c As CellPositionType

  If IsNull(ListBoxLayout) = True Then Exit Sub
    
  Call MfExportAreas(ListBoxLayout, ActiveSheet.name, c, False)

End Sub

Private Sub UserForm_Activate()
Dim i As Integer

On Error Resume Next

  
  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  'Set Image1.Picture = Application.CommandBars.GetImageMso("ImportTextFile", 48, 48)
  
  Me.caption = Translate("ArExportAreaForm.Title")
  LabelCell.caption = Translate("ArExportDistanceForm.LabelCell")
  LabelLayout.caption = Translate("ArExportDistanceForm.LabelLayout")
  LabelPreview.caption = Translate("Vorschau")
  
  
  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic("Exportieren", "AcceptInvitation", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonCancel
  Call PlusButton2.SetNameAndPic("Close", "WindowClose", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
  
  Call Textbox_SetReadOnly(TextBoxCell, True)
  TextBoxCell.text = ActiveCell.Address
  
  Call ReadDepartmentObjects
  ListBoxLayout.Clear
  For i = 0 To Sheets.count - 1
    If ArExistsLengthScale(Sheets(i).name) = True Then
      ListBoxLayout.AddItem Sheets(i).name ' & " " & CStr(c)
    End If
  Next
  
  Call ListBoxLayout_Change
    
End Sub


Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub



Private Sub MfExportAreas(sourceSheetName As String, destinationSheetName As String, startCell As CellPositionType, Optional outputSheet As Boolean = True)
Dim i As Integer
Dim p As Integer
Dim sh As Worksheet
Dim valid As Double
Dim shp As Shape
Dim w As Double
Dim h As Double
Dim add As Boolean
Dim typ As String
Dim code As String
Dim u As String

On Error GoTo MfExportAreas_Err

  If outputSheet = False Then ListBoxPreview.Clear
  

  If MfCheckSetup = False Then Exit Sub
  If MfUpdateMatrixFlow = False Then Exit Sub
  
  If SheetExists(sourceSheetName) = False Then Exit Sub
  If SheetExists(destinationSheetName) = False Then Exit Sub
  

  u = ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "")

  
  If outputSheet = True Then
    Set sh = Sheets(destinationSheetName)
    sh.Cells(startCell.topCell, startCell.leftCell + 0) = Translate("Name")
    sh.Cells(startCell.topCell, startCell.leftCell + 1) = Translate("Bezeichnung")
    sh.Cells(startCell.topCell, startCell.leftCell + 2) = Translate("Typ")
    sh.Cells(startCell.topCell, startCell.leftCell + 3) = Translate("*Code")
    sh.Cells(startCell.topCell, startCell.leftCell + 4) = Translate("Länge") & " [" & u & "]"
    sh.Cells(startCell.topCell, startCell.leftCell + 5) = Translate("Breite") & " [" & u & "]"
    sh.Cells(startCell.topCell, startCell.leftCell + 6) = Translate("Fläche") & " [" & u & "²]"
  Else
    ListBoxPreview.ColumnCount = 3
    ListBoxPreview.AddItem Translate("Name")
    ListBoxPreview.List(ListBoxPreview.ListCount - 1, 1) = Translate("Typ")
    ListBoxPreview.List(ListBoxPreview.ListCount - 1, 2) = Translate("Fläche") & " [" & u & "²]"
    ListBoxPreview.ColumnWidths = "70;70;"
  End If
  
  p = 0
  For Each shp In Sheets(sourceSheetName).Shapes
    code = ""
    typ = ""
    add = False
    
    If left$(shp.name, Len(PREFIX_DEPARTMENT)) = PREFIX_DEPARTMENT Then
      For i = 1 To DepartmentsCount
        If LCase(shp.name) = LCase(GetDepartmentShapename(ArApp.departments(i).department)) Then
          code = ArApp.departments(i).department
          typ = Translate("Layout-Objekt")
          add = True
          Exit For
        End If
      Next
    End If
    
    If left$(shp.name, Len(PREFIX_SPECIALSHAPE)) = PREFIX_SPECIALSHAPE Or (add = False And left$(shp.name, Len(PREFIX_DEPARTMENT)) = PREFIX_DEPARTMENT) Then
      code = ""
      typ = Translate("Sonderform")
      add = True
    End If
    
    If left$(shp.name, Len(PREFIX_AREA)) = PREFIX_AREA Then
      code = ""
      typ = Translate("DiagramArea")
      add = True
    End If
      
    If add = True Then
      p = p + 1
      w = ConvertPixelToLengthUnit(shp.width, sourceSheetName)
      h = ConvertPixelToLengthUnit(shp.height, sourceSheetName)
      
      If outputSheet = True Then
        sh.Cells(startCell.topCell + p, startCell.leftCell + 0) = shp.name
        sh.Cells(startCell.topCell + p, startCell.leftCell + 1) = shp.TextFrame2.TextRange.text
        sh.Cells(startCell.topCell + p, startCell.leftCell + 2) = typ
        sh.Cells(startCell.topCell + p, startCell.leftCell + 3) = code
        sh.Cells(startCell.topCell + p, startCell.leftCell + 4) = w
        sh.Cells(startCell.topCell + p, startCell.leftCell + 5) = h
        sh.Cells(startCell.topCell + p, startCell.leftCell + 6) = w * h
      Else
        ListBoxPreview.AddItem shp.name
        ListBoxPreview.List(ListBoxPreview.ListCount - 1, 1) = typ
        ListBoxPreview.List(ListBoxPreview.ListCount - 1, 2) = Format(w * h, "0.0")
      End If
    End If
    
  Next
  
  
MfExportAreas_Err:

End Sub


