VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArExportMenuForm 
   Caption         =   "UserForm1"
   ClientHeight    =   5390
   ClientLeft      =   230
   ClientTop       =   830
   ClientWidth     =   9590.001
   OleObjectBlob   =   "ArExportMenuForm.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   2  'Bildschirmmitte
   WhatsThisHelp   =   -1  'True
End
Attribute VB_Name = "ArExportMenuForm"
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
  Call OpenHelpPage(HelpPageEnum.ExportArData)
End Sub

Private Sub CommandButtonInsert_Click()
On Error Resume Next

  If MultiPage1.value = 0 Then
    If OptionButton1.value = True Then
      Call ExportMatrixRatings(CheckBoxMatrixFillUpperHalf.value, CheckBoxMatrixShowDescriptions.value, CheckBoxMatrixPoints.value)
    ElseIf OptionButton2.value = True Then
      Call ExportMatrixReasons(CheckBoxMatrixFillUpperHalf.value, CheckBoxMatrixShowDescriptions.value)
    Else
      Call ExportMatrixPoints(CheckBoxMatrixFillUpperHalf.value, CheckBoxMatrixShowDescriptions.value, CheckBoxMatrixPoints.value)
    End If
  ElseIf MultiPage1.value = 1 Then
    Call ExportFromToTable(CheckBoxFromToShowDescriptions.value, CheckBoxFromToCodes.value)
  End If

  Call CommandButtonCancel_Click
End Sub



Private Sub UserForm_Initialize()
Dim sap As SheetArcPositionType
Dim i As Integer
Dim s As String
  
On Error Resume Next
  
  FrameForm.BorderColor = &H80000005
   
  
  Set PlusButton1.PlusButton = CommandButtonInsert
  Call PlusButton1.SetNameAndPic("ExportMenuForm.ButtonInsert", "AddAccount", 32, 32)

  Set PlusButton2.PlusButton = CommandButtonCancel
  Call PlusButton2.SetNameAndPic("Cancel", "WindowClose", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp

  Me.caption = Translate("ExportMenuForm.Caption")
  MultiPage1.Pages(0).caption = Translate("ExportMenuForm.PageMatrix")
  MultiPage1.Pages(1).caption = Translate("ExportMenuForm.PageFromTo")
  
  LabelMatrix.caption = Translate("ExportMenuForm.LabelMatrix")
  LabelFromTo.caption = Translate("ExportMenuForm.LabelFromTo")
  CheckBoxMatrixShowDescriptions.caption = Translate("ExportMenuForm.CheckBoxMatrixShowDescriptions")
  CheckBoxMatrixFillUpperHalf.caption = Translate("ExportMenuForm.CheckBoxMatrixFillUpperHalf")
  CheckBoxMatrixPoints.caption = Translate("ExportMenuForm.CheckBoxMatrixPoints")
  Label5.caption = Translate("ExportMenuForm.Label5")
  
  
  
  Call ReadRatingObjects
  s = ""
  For i = 1 To UBound(ratingObjects)
    s = s & ratingObjects(i).type & ","
  Next
  If Len(s) > 1 Then s = " (" & left$(s, Len(s) - 1) & ")"
  OptionButton1.caption = Translate("Bewertungstyp") & s
  
  
  Call ReadReasonObjects
  s = ""
  For i = 1 To UBound(reasonObjects)
    s = s & reasonObjects(i).code & ","
  Next
  If Len(s) > 1 Then s = " (" & left$(s, Len(s) - 1) & ")"
  OptionButton2.caption = Translate("Bewertungsgrund") & s
  
  OptionButton3.caption = Translate("Punktebewertung")
  
  CheckBoxFromToShowDescriptions.caption = Translate("ExportMenuForm.CheckBoxMatrixShowDescriptions")
  CheckBoxFromToCodes.caption = Translate("ExportMenuForm.CheckBoxFromToCodes")
  
  
  'CommandButtonHelp.visible = False
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub



'Daten als Matrix exportieren
Sub ExportMatrixRatings(fillUpperHalf As Boolean, showDescriptions As Boolean, showPoints)
Dim row As Integer
Dim column As Integer
Dim i As Integer
Dim j As Integer
Dim rt As RatingType
Dim p1 As Integer
Dim p2 As Integer
Dim dc As Integer
Dim rc As Integer
Dim s As String
Dim deltaStart As Integer
  
On Error GoTo ExportMatrixRatings_Err

  Application.ScreenUpdating = False
  Application.Cursor = xlWait
  
  row = ActiveCell.row
  column = ActiveCell.column
  
  
  Call ReadListRatings
  rc = ListRatingsCount
  dc = DepartmentsCount
  
  Call ReadRatingObjects
  
  If showDescriptions = True Then
    deltaStart = 1
  Else
    deltaStart = 0
  End If
  
  'Zellbereich löschen
  If showPoints = True Then
    ActiveSheet.Range(Cells(row + deltaStart, column), Cells(row + deltaStart + dc, column + deltaStart + dc + UBound(ratingObjects))).ClearContents
  Else
    ActiveSheet.Range(Cells(row + deltaStart, column), Cells(row + deltaStart + dc, column + deltaStart + dc)).ClearContents
  End If
 
  For i = 1 To dc
    ActiveSheet.Cells(row + deltaStart + i, column) = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_DEPARTMENT)
    ActiveSheet.Cells(row, column + deltaStart + i) = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_DEPARTMENT)
    If showDescriptions = True Then
      ActiveSheet.Cells(row + deltaStart + i, column + deltaStart) = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_DEPARTMENT + 1)
      ActiveSheet.Cells(row + deltaStart, column + deltaStart + i) = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_DEPARTMENT + 1)
    End If
  Next
   

  ActiveSheet.Cells(row, column) = Translate("Arbeitsplatz")
  If fillUpperHalf = True Then
    For i = 1 To dc
      For j = i + 1 To dc
        rt = GetRatingByDepartments(ArApp.departments(i).department, ArApp.departments(j).department)
        ActiveSheet.Cells(row + deltaStart + i, column + deltaStart + j) = rt.type
      Next
    Next
  Else
    For i = 1 To dc
      For j = i + 1 To dc
        rt = GetRatingByDepartments(ArApp.departments(i).department, ArApp.departments(j).department)
        ActiveSheet.Cells(row + deltaStart + j, column + deltaStart + i) = rt.type
      Next
    Next
  End If
  

  If showPoints = True Then
    ActiveSheet.Cells(row, column + deltaStart + dc + UBound(ratingObjects) + 1) = Translate("Punktebewertung")
    For i = 1 To UBound(ratingObjects)
      ActiveSheet.Cells(row, column + deltaStart + dc + i) = ratingObjects(i).type
      If showDescriptions = True Then
        ActiveSheet.Cells(row + deltaStart, column + deltaStart + dc + i) = ratingObjects(i).description
      End If
    Next
    
    For i = 1 To dc
      'Anzahl ermitteln
      For j = 1 To UBound(ratingObjects)
        ActiveSheet.Cells(row + deltaStart + i, column + deltaStart + dc + j).Formula = _
          "=CountIf(" & Range(Cells(row + deltaStart + i, column + deltaStart + 1), Cells(row + deltaStart + i, column + deltaStart + dc)).Address & "," & ActiveSheet.Cells(row, column + deltaStart + dc + j).Address & ")" & _
          "+CountIf(" & Range(Cells(row + deltaStart + 1, column + deltaStart + i), Cells(row + deltaStart + dc, column + deltaStart + i)).Address & "," & ActiveSheet.Cells(row, column + deltaStart + dc + j).Address & ")"
      Next
      
      'Punkte ermitteln
      s = ""
      For j = 1 To UBound(ratingObjects)
        s = s & "+(" & Str(ratingObjects(j).points) & ")*" & ActiveSheet.Cells(row + deltaStart + i, column + deltaStart + dc + j).Address
      Next
      If Len(s) > 0 Then ActiveSheet.Cells(row + deltaStart + i, column + deltaStart + dc + UBound(ratingObjects) + 1).Formula = "=" & right$(s, Len(s) - 1)
    
    Next
  End If
  
  
ExportMatrixRatings_Err:
  Application.ScreenUpdating = True
  Application.Cursor = xlDefault
  
End Sub


'Daten als Matrix exportieren
Sub ExportMatrixPoints(fillUpperHalf As Boolean, showDescriptions As Boolean, showPoints)
Dim row As Integer
Dim column As Integer
Dim i As Integer
Dim j As Integer
Dim rt As RatingType
Dim p1 As Integer
Dim p2 As Integer
Dim dc As Integer
Dim rc As Integer
Dim s As String
Dim deltaStart As Integer
  
On Error GoTo ExportMatrixPoints_Err

  Application.ScreenUpdating = False
  Application.Cursor = xlWait
  
  row = ActiveCell.row
  column = ActiveCell.column
  
  
  Call ReadListRatings
  rc = ListRatingsCount
  dc = DepartmentsCount
  
  Call ReadRatingObjects
  
  If showDescriptions = True Then
    deltaStart = 1
  Else
    deltaStart = 0
  End If
  
  'Zellbereich löschen
  If showPoints = True Then
    ActiveSheet.Range(Cells(row + deltaStart, column), Cells(row + deltaStart + dc, column + deltaStart + dc + UBound(ratingObjects))).ClearContents
  Else
    ActiveSheet.Range(Cells(row + deltaStart, column), Cells(row + deltaStart + dc, column + deltaStart + dc)).ClearContents
  End If
 
  For i = 1 To dc
    ActiveSheet.Cells(row + deltaStart + i, column) = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_DEPARTMENT)
    ActiveSheet.Cells(row, column + deltaStart + i) = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_DEPARTMENT)
    If showDescriptions = True Then
      ActiveSheet.Cells(row + deltaStart + i, column + deltaStart) = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_DEPARTMENT + 1)
      ActiveSheet.Cells(row + deltaStart, column + deltaStart + i) = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_DEPARTMENT + 1)
    End If
  Next
   

  ActiveSheet.Cells(row, column) = Translate("Arbeitsplatz")
  If fillUpperHalf = True Then
    For i = 1 To dc
      For j = i + 1 To dc
        rt = GetRatingByDepartments(ArApp.departments(i).department, ArApp.departments(j).department)
        ActiveSheet.Cells(row + deltaStart + i, column + deltaStart + j) = rt.points
      Next
    Next
  Else
    For i = 1 To dc
      For j = i + 1 To dc
        rt = GetRatingByDepartments(ArApp.departments(i).department, ArApp.departments(j).department)
        ActiveSheet.Cells(row + deltaStart + j, column + deltaStart + i) = rt.points
      Next
    Next
  End If
  

  If showPoints = True Then
    ActiveSheet.Cells(row, column + deltaStart + dc + UBound(ratingObjects) + 1) = Translate("Punktebewertung")
    For i = 1 To UBound(ratingObjects)
      ActiveSheet.Cells(row, column + deltaStart + dc + i) = ratingObjects(i).type
      If showDescriptions = True Then
        ActiveSheet.Cells(row + deltaStart, column + deltaStart + dc + i) = ratingObjects(i).description
      End If
    Next
    
    For i = 1 To dc
      'Anzahl ermitteln
      For j = 1 To UBound(ratingObjects)
        ActiveSheet.Cells(row + deltaStart + i, column + deltaStart + dc + j).Formula = _
          "=CountIf(" & Range(Cells(row + deltaStart + i, column + deltaStart + 1), Cells(row + deltaStart + i, column + deltaStart + dc)).Address & "," & ActiveSheet.Cells(row, column + deltaStart + dc + j).Address & ")" & _
          "+CountIf(" & Range(Cells(row + deltaStart + 1, column + deltaStart + i), Cells(row + deltaStart + dc, column + deltaStart + i)).Address & "," & ActiveSheet.Cells(row, column + deltaStart + dc + j).Address & ")"
      Next
      
      'Punkte ermitteln
      s = ""
      For j = 1 To UBound(ratingObjects)
        s = s & "+(" & Str(ratingObjects(j).points) & ")*" & ActiveSheet.Cells(row + deltaStart + i, column + deltaStart + dc + j).Address
      Next
      If Len(s) > 0 Then ActiveSheet.Cells(row + deltaStart + i, column + deltaStart + dc + UBound(ratingObjects) + 1).Formula = "=" & right$(s, Len(s) - 1)
    
    Next
  End If
  
  
ExportMatrixPoints_Err:
  Application.ScreenUpdating = True
  Application.Cursor = xlDefault
  
End Sub



Sub ExportMatrixReasons(fillUpperHalf As Boolean, showDescriptions As Boolean)
Dim row As Integer
Dim column As Integer
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim rt As RatingType
Dim p1 As Integer
Dim p2 As Integer
Dim dc As Integer
Dim rc As Integer
Dim s As String
Dim deltaStart As Integer
Dim arr() As String
Dim code As Variant


On Error GoTo ExportMatrixReasons_Err

  Application.ScreenUpdating = False
  Application.Cursor = xlWait
  
  row = ActiveCell.row
  column = ActiveCell.column
  
  Call ReadListRatings
  rc = ListRatingsCount()
  dc = DepartmentsCount()
  
  If showDescriptions = True Then
    deltaStart = 1
  Else
    deltaStart = 0
  End If
  
  'Zellbereich löschen
  ActiveSheet.Range(Cells(row + deltaStart, column), Cells(row + deltaStart + dc, column + deltaStart + dc)).ClearContents
 
  For i = 1 To dc
    ActiveSheet.Cells(row + deltaStart + i, column) = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_DEPARTMENT)
    ActiveSheet.Cells(row, column + deltaStart + i) = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_DEPARTMENT)
    If showDescriptions = True Then
      ActiveSheet.Cells(row + deltaStart + i, column + deltaStart) = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_DEPARTMENT + 1)
      ActiveSheet.Cells(row + deltaStart, column + deltaStart + i) = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_DEPARTMENT + 1)
    End If
  Next
   

  ActiveSheet.Cells(row, column) = Translate("Arbeitsplatz")
  For i = 1 To rc
    rt = listRatings(i)
    If fillUpperHalf = True Then
      p1 = DepartmentPosition(rt.department1)
      p2 = DepartmentPosition(rt.department2)
    Else
      p1 = DepartmentPosition(rt.department2)
      p2 = DepartmentPosition(rt.department1)
    End If
    ActiveSheet.Cells(row + deltaStart + p1 + 1, column + deltaStart + p2 + 1) = rt.codes
  Next
  
  Call ReadReasonObjects

  For i = 1 To UBound(reasonObjects)
    ActiveSheet.Cells(row, column + deltaStart + dc + i) = reasonObjects(i).code
    If showDescriptions = True Then
      ActiveSheet.Cells(row + deltaStart, column + deltaStart + dc + i) = reasonObjects(i).description
    End If
  Next
  
  
  'Anzahl ermitteln
  For i = 1 To dc
    For j = 1 To dc
      s = ActiveSheet.Cells(row + deltaStart + i, column + deltaStart + j)
      If s <> "" Then
        arr = Split(s, ";")
        For Each code In arr
          k = ReasonCodePosition(CStr(code)) + 1
          If k > 0 Then
            ActiveSheet.Cells(row + deltaStart + i, column + deltaStart + dc + k).value = ActiveSheet.Cells(row + deltaStart + i, column + deltaStart + dc + k).value + 1
          End If
        Next
      End If
    Next
  Next
  
ExportMatrixReasons_Err:
  Application.ScreenUpdating = True
  Application.Cursor = xlDefault
End Sub

Sub ExportFromToTable(showDescriptions As Boolean, showCodes As Boolean)
Dim row As Integer
Dim column As Integer
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim p As Integer
Dim rt As RatingType
Dim p1 As Integer
Dim p2 As Integer
Dim dc As Integer
Dim rc As Integer
Dim s As String
Dim arr() As String
Dim code As Variant
  
On Error GoTo ExportFromToTable_Err
  
  Application.ScreenUpdating = False
  Application.Cursor = xlWait
  
  row = ActiveCell.row
  column = ActiveCell.column
  
  Call ReadListRatings
  rc = ListRatingsCount()
  dc = DepartmentsCount()
  
 
  Call ReadReasonObjects
  
  'Zellbereich löschen
  ActiveSheet.Range(Cells(row, column), Cells(row + rc, column * 3 + UBound(reasonObjects))).ClearContents
 
  ActiveSheet.Cells(row, column + 0) = Translate("Arbeitsplatz") & " 1"
  ActiveSheet.Cells(row, column + 1) = Translate("Arbeitsplatz") & " 2"
  ActiveSheet.Cells(row, column + 2) = Translate("Bewertungstyp")
  ActiveSheet.Cells(row, column + 3) = Translate("Bewertungsgrund")
  ActiveSheet.Cells(row, column + 4) = Translate("Bemerkung")
  
  k = 1
  If showDescriptions = True Then
    ActiveSheet.Cells(row, column + 4 + k) = Translate("Bezeichnung") & " " & Translate("Arbeitsplatz") & " 1"
    ActiveSheet.Cells(row, column + 4 + k + 1) = Translate("Bezeichnung") & " " & Translate("Arbeitsplatz") & " 2"
    ActiveSheet.Cells(row, column + 4 + k + 2) = Translate("Bezeichnung") & " " & Translate("Bewertungstyp")
    k = k + 3
  End If
  
  If showCodes = True Then
    For i = 1 To UBound(reasonObjects)
      If showDescriptions = True Then
        s = reasonObjects(i).code & " " & reasonObjects(i).description
      Else
        s = reasonObjects(i).code
      End If
      ActiveSheet.Cells(row, column + 4 + k + i - 1) = s
    Next
  End If
  
  Debug.Print rc
  For i = 1 To rc
    rt = listRatings(i)
    ActiveSheet.Cells(row + i, column + 0) = rt.department1
    ActiveSheet.Cells(row + i, column + 1) = rt.department2
    ActiveSheet.Cells(row + i, column + 2) = rt.type
    ActiveSheet.Cells(row + i, column + 3) = rt.codes
    ActiveSheet.Cells(row + i, column + 4) = rt.text
    k = 1
    If showDescriptions = True Then
      ActiveSheet.Cells(row + i, column + 4 + k + 0) = rt.description1
      ActiveSheet.Cells(row + i, column + 4 + k + 1) = rt.description2
      'If rt.type <> "" Then
        'ActiveSheet.Cells(row + i, column + 4 + k + 2) = Sheets(SHEET_INPUT).Cells(ROW_INPUT_START + RatingSymbolPosition(rt.type), COL_RATING_TYPE + 1)
        ActiveSheet.Cells(row + i, column + 4 + k + 2) = rt.points
      'End If
      k = k + 3
    End If
    
    If showCodes = True Then
      arr = Split(rt.codes, ";")
      For Each code In arr
        p = ReasonCodePosition(CStr(code))
        If p >= 0 Then
          ActiveSheet.Cells(row + i, column + 4 + k + p) = 1
        End If
        
      Next
    End If
    
  Next
  
  
ExportFromToTable_Err:
  Application.ScreenUpdating = True
  Application.Cursor = xlDefault
  
End Sub

