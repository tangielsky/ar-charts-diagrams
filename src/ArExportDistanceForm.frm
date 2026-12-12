VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArExportDistanceForm 
   Caption         =   "UserForm1"
   ClientHeight    =   6270
   ClientLeft      =   190
   ClientTop       =   720
   ClientWidth     =   9240.001
   OleObjectBlob   =   "ArExportDistanceForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArExportDistanceForm"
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
  Call OpenHelpPage(HelpPageEnum.ExportDistances)
End Sub


Private Sub CommandButtonOk_Click()
Dim i As Integer
Dim c As CellPositionType

  If IsNull(ListBoxStyle) = True Then Exit Sub
  If IsNull(ListBoxLayout) = True Then Exit Sub
  
  c.leftCell = ActiveCell.column
  c.topCell = ActiveCell.row
  
'  Debug.Print ListBoxStyle
'  Debug.Print ListBoxStyle.ListIndex
  
  If ListBoxStyle.ListIndex = 5 Then
    Call MfExportList(ListBoxLayout, ActiveSheet.name, c)
  ElseIf ListBoxStyle.ListIndex < 5 Then
    Call MfExportMatrix(ListBoxLayout, ListBoxStyle.ListIndex, ActiveSheet.name, c)
  End If
  
  
  Unload Me
End Sub



Private Sub ListBoxStyle_AfterUpdate()
  If IsNull(ListBoxStyle) = True Then Exit Sub
  
  If ListBoxStyle.ListIndex = 5 Then
    ImageList.visible = True
    ImageMatrix.visible = False
  Else
    ImageMatrix.visible = True
    ImageList.visible = False
  End If
End Sub


Private Sub UserForm_Activate()
Dim i As Integer
Dim j As Integer
Dim c As Integer
Dim u As String

On Error Resume Next

  
  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  'Set Image1.Picture = Application.CommandBars.GetImageMso("ImportTextFile", 48, 48)
  
  Me.caption = Translate("ArExportDistanceForm.Title")
  LabelCell.caption = Translate("ArExportDistanceForm.LabelCell")
  LabelLayout.caption = Translate("ArExportDistanceForm.LabelLayout")
  LabelStyle.caption = Translate("ArExportDistanceForm.LabelStyle")
  
  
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
    'Längenmaßstab vorhanden
    If ArExistsLengthScale(Sheets(i).name) = True Then
      'Layout-Objekte vorhanden?
      c = 0
      For j = 1 To DepartmentsCount
        If ShapeExists(Sheets(i).name, GetDepartmentShapename(ArApp.departments(j).department)) = True Then
          c = c + 1
        End If
      Next
      If c > 0 Then ListBoxLayout.AddItem Sheets(i).name ' & " " & CStr(c)
    End If
  Next
  
  ListBoxStyle.Clear
  u = ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "")
  For i = 0 To 5
    ListBoxStyle.AddItem Replace(Translate("ArExportDistanceForm.Style" & CStr(i)), "%", u)
  Next
  
  ListBoxStyle.selected(1) = True
  Call ListBoxStyle_AfterUpdate
    
End Sub


Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub


Private Sub MfExportMatrix(sourceSheetName As String, exportType As Integer, destinationSheetName As String, startCell As CellPositionType)
'0 = Distanz Pixel
'1 = Distanz Einheit
'2 = Fluss
'3 = Distanz Pixel * Fluss
'4 = Distanz Einheit * Fluss

Dim i As Integer
Dim j As Integer
Dim sh As Worksheet
Dim value As Double

On Error GoTo MfExportMatrix_Err

  If MfCheckSetup = False Then Exit Sub
  If MfUpdateMatrixFlow = False Then Exit Sub
  
  If SheetExists(sourceSheetName) = False Then Exit Sub
  If SheetExists(destinationSheetName) = False Then Exit Sub
  
  
  'Call MfUpdateMatrixDistance(sourceSheetName)
  Call MfCalcScore(sourceSheetName)
  
  Set sh = Sheets(destinationSheetName)

  For i = 1 To DepartmentsCount
    sh.Cells(startCell.topCell, startCell.leftCell + i) = ArApp.departments(i).department
    sh.Cells(startCell.topCell + i, startCell.leftCell) = ArApp.departments(i).department
    
    For j = 1 To DepartmentsCount
      value = 0
      If exportType = 0 Then
        value = mfMatrixDistance(i, j)
      ElseIf exportType = 1 Then
        value = ConvertPixelToLengthUnit(mfMatrixDistance(i, j), sourceSheetName)
      ElseIf exportType = 2 Then
        value = mfMatrixFlow(i, j)
      ElseIf exportType = 3 Then
        value = mfMatrixDistance(i, j) * mfMatrixFlow(i, j)
      ElseIf exportType = 4 Then
        value = ConvertPixelToLengthUnit(mfMatrixDistance(i, j), sourceSheetName) * mfMatrixFlow(i, j)
      End If
      sh.Cells(startCell.topCell + i, startCell.leftCell + j) = value
    Next
  Next
  
  
MfExportMatrix_Err:

End Sub


