VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArArcSetupForm 
   Caption         =   "UserForm1"
   ClientHeight    =   6580
   ClientLeft      =   190
   ClientTop       =   560
   ClientWidth     =   7060
   OleObjectBlob   =   "ArArcSetupForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
   WhatsThisHelp   =   -1  'True
End
Attribute VB_Name = "ArArcSetupForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass


Private Sub CommandButton2_Click()
  Call ListboxSelectAll(ListBoxDepartments, False)
End Sub

Private Sub CommandButton3_Click()
  Call ListboxSelectAll(ListBoxDepartments, True)
End Sub

Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub

Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.ArcSetupFilter)
End Sub


Private Sub CommandButtonSave_Click()
Dim shData As Worksheet
Dim i As Integer
Dim j As Integer
Dim s As String

On Error Resume Next

  Set shData = Sheets(SHEET_INPUT)
  
  j = 0
  For i = 0 To ListBoxDepartments.ListCount - 1
    If ListBoxDepartments.selected(i) = True Then j = j + 1
  Next
  
  If j < 3 Then
    MsgBox "mind. 3"
    Exit Sub
  End If
  
  
  For i = 0 To ListBoxDepartments.ListCount - 1
    'Arbeitsplatz in AR Data suchen
    For j = 0 To DepartmentsCount - 1
      If CStr(ListBoxDepartments.List(i, 0)) = CStr(shData.Cells(ROW_INPUT_START + j, COL_DEPARTMENT)) Then
        'gefunden: Selektion speichern
        If ListBoxDepartments.selected(i) = False Then
          shData.Cells(ROW_INPUT_START + j, COL_DEPARTMENT + 7) = "X"
        Else
          shData.Cells(ROW_INPUT_START + j, COL_DEPARTMENT + 7) = ""
        End If
      End If
    Next
  Next
  
  s = ""
  If CheckBoxArcDialogAllDepartments.value = True Then s = "X"
  Call WriteWorkbookNameAsVariant(SHEET_INPUT, "arc_rate_all_departments", s)
  
  Call CommandButtonCancel_Click
End Sub

Private Sub UserForm_Initialize()
Dim i As Integer
Dim s As String
 
On Error Resume Next
 
  Set PlusButton1.PlusButton = CommandButtonSave
  Call PlusButton1.SetNameAndPic("Speichern", "FileSave", 32, 32)

  Set PlusButton2.PlusButton = CommandButtonCancel
  Call PlusButton2.SetNameAndPic("Cancel", "WindowClose", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp

  
  Me.caption = Translate("SetupArcForm.Caption")
  CheckBoxArcDialogAllDepartments.caption = Translate("SetupArcForm.CheckBoxArcDialogAllDepartments")
  Label2.caption = Translate("SetupArcForm.Label2")
  Label3.caption = Translate("SetupArcForm.Label3")
  
  
  Call ReadDepartmentObjects
  ListBoxDepartments.Clear
  For i = 1 To DepartmentsCount
    ListBoxDepartments.AddItem ArApp.departments(i).department
    ListBoxDepartments.List(ListBoxDepartments.ListCount - 1, 1) = ArApp.departments(i).description
    ListBoxDepartments.selected(ListBoxDepartments.ListCount - 1) = ArApp.departments(i).selected
  Next
  
  
  s = ReadWorkbookName(SHEET_INPUT, "arc_rate_all_departments", "")
  If UCase(s) = "X" Then
    CheckBoxArcDialogAllDepartments.value = True
  Else
    CheckBoxArcDialogAllDepartments.value = False
  End If
  
 
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub


