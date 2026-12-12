Attribute VB_Name = "ArcModul"
Option Explicit
Option Private Module


Global Const SHEET_ARC_NAME = "arc"
Global Const SHEET_INPUT = "AR Data" 'name of the worksheet
Global Const ARC_BEST_COUNT = 60



Enum ColumnTypes
  ArcColumn
  EditColumn
End Enum

Enum DataTypes
  departments
  reasons
  ratings
End Enum

Type SheetArcPositionType
  row As Integer
  col As Integer
  version As String
  cellName As String
End Type




  




Dim arcFrameThickness As Double

Function ArLargeItemsCountContinue(count As Long) As Boolean
On Error Resume Next

  ArLargeItemsCountContinue = True
  If count > ARC_BEST_COUNT Then ArLargeItemsCountContinue = QuestionDlg("Attention", "ArHoheAnzahl1", "ArHoheAnzahl2")
End Function

Function ROW_INPUT_START() As Long
On Error GoTo ROW_INPUT_START_Err
  
  ROW_INPUT_START = Sheets(SHEET_INPUT).Range("col_department").row + 1

  Exit Function
ROW_INPUT_START_Err:
  ROW_INPUT_START = 0
End Function


Function COL_DEPARTMENT() As Long
On Error GoTo COL_DEPARTMENT_Err
  
  COL_DEPARTMENT = Sheets(SHEET_INPUT).Range("col_department").column

  Exit Function
COL_DEPARTMENT_Err:
  COL_DEPARTMENT = 0
End Function


Function COL_RATING_TYPE() As Long
On Error GoTo COL_RATING_TYPE_Err
  
  COL_RATING_TYPE = Sheets(SHEET_INPUT).Range("col_rating_type").column

  Exit Function
COL_RATING_TYPE_Err:
  COL_RATING_TYPE = 0

End Function


Function COL_REASON_CODE() As Long
On Error GoTo COL_REASON_CODE_Err
  
  COL_REASON_CODE = Sheets(SHEET_INPUT).Range("col_reason_code").column

  Exit Function
COL_REASON_CODE_Err:
  COL_REASON_CODE = 0

End Function

Function COL_ARC_DATA() As Long
On Error GoTo COL_ARC_DATA_Err
  
  COL_ARC_DATA = Sheets(SHEET_INPUT).Range("col_arc_data").column

  Exit Function
COL_ARC_DATA_Err:
  COL_ARC_DATA = 0

End Function

Function COL_ARC_DATA_CODES() As Long
  COL_ARC_DATA_CODES = COL_ARC_DATA + 6
End Function


Function ArAddDepartment(code As String) As Boolean
Dim result As Boolean
Dim shData As Worksheet
Dim i As Integer
Dim s As String

On Error GoTo ArAddDepartment_Err

  ArAddDepartment = False

  If SheetExists(SHEET_INPUT) = False Then Exit Function
  
  Set shData = Sheets(SHEET_INPUT)
  result = False
  i = ROW_INPUT_START - 1
  Do
    i = i + 1
    s = shData.Cells(i, COL_DEPARTMENT)
    If code = s Then result = True
  Loop Until s = ""
  
    
  If result = False Then
    shData.Cells(i, COL_DEPARTMENT) = code
  End If
  
  ArAddDepartment = Not result
  Exit Function
  
ArAddDepartment_Err:

End Function



'Generation the Activity relationship chart
Sub CreateSheetARC(sheetName As String, topLeftCell As String, singleField As Boolean, showCaptions As Boolean)
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim si As String
Dim sj As String
Dim X As Integer
Dim Y As Integer
Dim xo As Integer
Dim xu As Integer
Dim shArc As Worksheet
Dim shData As Worksheet
Dim arcTop As Integer
Dim arcLeft As Integer
Dim rh As Double
Dim dc As Integer
Dim caption As String
Dim text As String
Dim textSideArc As String
Dim dlist() As DepartmentInsertType


On Error GoTo CreateArc_Err

  If InputSheetOk() = False Then Exit Sub
  If SheetExists(sheetName) = False Then Exit Sub
    

  arcFrameThickness = ReadWorkbookNameAsDouble(SHEET_INPUT, "arc_frame_thickness", 1)


  Set shArc = Sheets(sheetName)
  Set shData = Sheets(SHEET_INPUT)
  
  Application.ScreenUpdating = False
  Application.Cursor = xlWait
  
  rh = ReadWorkbookNameAsDouble(SHEET_INPUT, "arc_department_rowheight", 23.4)
  
  textSideArc = ReadWorkbookName(SHEET_INPUT, "arc_side_caption", "{{V1}}")
  
  'shArc.Rows(CStr(ROW_INPUT_START) & ":" & CStr(Rows.count)).Delete
  
  arcTop = Range(topLeftCell).row
  arcLeft = Range(topLeftCell).column
  
  ReDim dlist(0)
  j = 0
  For i = 1 To DepartmentsCount()
    If ArApp.departments(i).selected = True Then
      j = j + 1
      ReDim Preserve dlist(j)
      dlist(j) = ArApp.departments(i)
    End If
  Next
  
  dc = UBound(dlist)
  
  'Formate löschen
  With Range(Cells(arcTop, arcLeft), Cells(arcTop + dc * 2 - 1, arcLeft + dc * 2 + 1))
    .ClearFormats
    .ClearComments
    .ClearContents
  End With
  
  
  Call SetSheetArcData(arcTop, arcLeft)
  
  
  For i = 0 To dc - 1

    si = dlist(i + 1).department
    
    If showCaptions = True Then
      xo = arcLeft + 5 + i * 2
      xu = arcLeft + 3 + i * 2
      
      If i = dc - 2 Then xo = xo - 1
      If i = dc - 1 Then xu = xu - 1
      

      text = DepartmentCreateVariableString(textSideArc, dlist(i + 1))
      If text = "" Then text = dlist(i + 1).department
      
      If i < dc - 1 Then
        shArc.Cells(arcTop + i, xo) = DepartmentCreateVariableString(textSideArc, dlist(i + 2))
        Call AssignFont(shData.Range("arc_side_caption"), shArc.Cells(arcTop + i, xo))
        shArc.Cells(arcTop + i, xo).NumberFormat = "@"
      End If
      
      If i > 0 Then
        shArc.Cells(arcTop + dc * 2 - i, xu) = DepartmentCreateVariableString(textSideArc, dlist(dc - i))
        Call AssignFont(shData.Range("arc_side_caption"), shArc.Cells(arcTop + dc * 2 - i, xu))
        shArc.Cells(arcTop + dc * 2 - i, xu).NumberFormat = "@"
      End If
    Else
    End If

    
  
    shArc.Rows(arcTop + i * 2).RowHeight = rh
    
    shArc.Cells(arcTop + i * 2, arcLeft) = si
    Call AssignFont(shData.Cells(dlist(i + 1).sourceCellPosition.topCell, dlist(i + 1).sourceCellPosition.leftCell), shArc.Cells(arcTop + i * 2, arcLeft))
    
    Call DoBorder(shArc.Cells(arcTop + i * 2, arcLeft), xlEdgeTop, xlThick)
    Call DoBorder(shArc.Cells(arcTop + i * 2, arcLeft), xlEdgeLeft, xlThick)
    
    shArc.Cells(arcTop + i * 2 + 1, arcLeft) = dlist(i + 1).description
    Call AssignFont(shData.Cells(dlist(i + 1).sourceCellPosition.topCell, dlist(i + 1).sourceCellPosition.leftCell + 1), shArc.Cells(arcTop + i * 2 + 1, arcLeft))
    shArc.Rows(arcTop + i * 2 + 1).RowHeight = rh
    Call DoBorder(shArc.Cells(arcTop + i * 2 + 1, arcLeft), xlEdgeLeft, xlThick)
    Call DoBorder(shArc.Cells(arcTop + i * 2 + 1, arcLeft), xlEdgeBottom, xlThick)
    
    shArc.Cells(arcTop + i * 2, arcLeft + 1) = ""
    Call DoBorder(shArc.Cells(arcTop + i * 2, arcLeft + 1), xlDiagonalDown, xlThick)
    Call DoBorder(shArc.Cells(arcTop + i * 2 + 1, arcLeft + 1), xlDiagonalUp, xlThick)
    
    If i < dc - 1 Then
      j = i + 1
      For j = i + 1 To dc - 1
        Y = arcTop + i * 2 + j - i
        X = arcLeft + (j - i) * 2
        sj = dlist(j).department
        
        Call DoBorder(shArc.Cells(Y, X + 1), xlDiagonalDown, xlThick)
        Call DoBorder(shArc.Cells(Y + 1, X + 1), xlDiagonalUp, xlThick)
        
        If singleField = False Then
          Call DoBorder(Range(shArc.Cells(Y, X - 2), shArc.Cells(Y, X + 1)), xlEdgeBottom, xlThin)
          Range(shArc.Cells(Y, X - 2), shArc.Cells(Y, X + 1)).Borders(xlEdgeBottom).LineStyle = xlDash
        Else
          Range(shArc.Cells(Y, X - 2), shArc.Cells(Y, X + 1)).Borders(xlEdgeBottom).LineStyle = xlNone
        End If
         
        shArc.Cells(Y, X) = ""
        With shArc.Cells(Y, X)
          .HorizontalAlignment = xlCenter
          .VerticalAlignment = xlBottom
          .WrapText = False
        End With
  
        Call DoBorder(shArc.Cells(Y, X), xlEdgeTop, xlThick)

        shArc.Cells(Y + 1, X) = ""
        With shArc.Cells(Y + 1, X)
          .HorizontalAlignment = xlCenter
          .VerticalAlignment = xlTop
          .WrapText = False
        End With
  
        Call DoBorder(shArc.Cells(Y + 1, X), xlEdgeBottom, xlThick)

      Next

     End If
   Next

  
  Call SetArcColumWidth(sheetName, arcTop, arcLeft, ColumnTypes.ArcColumn, ReadWorkbookNameAsDouble(SHEET_INPUT, "arc_rating_colwidth", 6))
  
  
  shArc.Activate
  
CreateArc_Err:
  Application.Cursor = xlDefault
  Application.ScreenUpdating = True
  
End Sub


Function GetSheetArcData(sheetName As String) As SheetArcPositionType

On Error Resume Next

  If ReadWorkbookName(sheetName, SHEET_ARC_NAME, "not found") = "not found" Then
    GetSheetArcData.col = 0
    GetSheetArcData.row = 0
    GetSheetArcData.version = ""
    GetSheetArcData.cellName = ""
  Else
    GetSheetArcData.col = Sheets(sheetName).Range(SHEET_ARC_NAME).column
    GetSheetArcData.row = Sheets(sheetName).Range(SHEET_ARC_NAME).row
    GetSheetArcData.version = ""
    GetSheetArcData.cellName = Sheets(sheetName).Range(SHEET_ARC_NAME).Address
  End If
End Function


Sub SetSheetArcData(row As Integer, col As Integer)
  
On Error Resume Next
  
  'Lokalen Namen vergeben
  If IsWorkbookSheetName(ActiveWorkbook.name, ActiveSheet.name, SHEET_ARC_NAME) = True Then
    ActiveWorkbook.Names(ActiveSheet.name & "!" & SHEET_ARC_NAME).Delete
  End If
  
  ActiveWorkbook.ActiveSheet.Names.add name:=SHEET_ARC_NAME, RefersToR1C1:=ActiveSheet.Cells(row, col)
  
  
  'Kommentar mit Version wird aktuell nicht verwendet
  Exit Sub
  
  If Not ActiveSheet.Cells(row, col).comment Is Nothing Then
    Call ActiveSheet.Cells(row, col).ClearComments
  End If
  
  Call ActiveSheet.Cells(row, col).AddComment("Activity Relationship Chart:" _
    & vbNewLine & "row=" & CStr(row) _
    & vbNewLine & "col=" & CStr(col) _
    & vbNewLine & "version=" & APP_VERSION)
    
End Sub

'Show dialog to input relations one by one
Sub ShowDialogForm()
On Error Resume Next
  
  If InputSheetOk() = False Then Exit Sub
  ArArcDialogForm.show False
End Sub


'Set usally invisible value column to an editable width
Sub SetViewToEdit()
Dim sap As SheetArcPositionType
  
On Error Resume Next
  
  sap = GetSheetArcData(ActiveSheet.name)
  If sap.col = 0 Or sap.row = 0 Then
    Call ShowMsgBox("ArcNotFoundOnActiveSheetTitle", "ArcNotFoundOnActiveSheet", "ArcNotFoundOnActiveSheet2", "ok")
  Else
    Call SetArcColumWidth(ActiveSheet.name, sap.row, sap.col, ColumnTypes.EditColumn, ReadWorkbookNameAsDouble(SHEET_INPUT, "arc_value_edit_colwidth", 10))
  End If

End Sub


'Set value column back to nearly invisible small value
Sub SetViewToNormal()
Dim sap As SheetArcPositionType
  
On Error Resume Next
  
  sap = GetSheetArcData(ActiveSheet.name)
  If sap.col = 0 Or sap.row = 0 Then
    Call ShowMsgBox("ArcNotFoundOnActiveSheetTitle", "ArcNotFoundOnActiveSheet", "ArcNotFoundOnActiveSheet2", "ok")
  Else
    Call SetArcColumWidth(ActiveSheet.name, sap.row, sap.col, ColumnTypes.EditColumn, ReadWorkbookNameAsDouble(SHEET_INPUT, "arc_value_colwidth", 0.04))
  End If
End Sub



'---------------------------------------------------------------------------------------------------
'Helper functions


'Prepare input worksheet for new generated ARC
Sub UpdateReasonCodes(deleteAllRatings As Boolean)
Dim i As Integer
Dim shData As Worksheet

On Error Resume Next
  
  Set shData = Sheets(SHEET_INPUT)
  
  shData.Range(shData.Cells(ROW_INPUT_START - 1, COL_ARC_DATA_CODES + 2), shData.Cells(ROW_INPUT_START - 1, Columns.count)).ClearContents
  
  If deleteAllRatings = True Then
    shData.Range(shData.Cells(ROW_INPUT_START, COL_ARC_DATA), shData.Cells(Rows.count, Columns.count)).ClearContents
  End If
  
  Call ReadReasonObjects
  For i = 1 To UBound(reasonObjects)
    shData.Cells(ROW_INPUT_START - 1, COL_ARC_DATA_CODES + 1 + i) = Translate("Grund") & "-" & reasonObjects(i).code
  Next
  
End Sub


'Set the ARC columns to different widths
Sub SetArcColumWidth(sheetName As String, arcTop As Integer, arcLeft As Integer, columnType As ColumnTypes, columnWidth As Double)
Dim i As Integer
Dim j As Integer
Dim X As Integer
Dim Y As Integer
Dim shArc As Worksheet
Dim shData As Worksheet
Dim cw As Double

On Error GoTo SetArcColumWidth_Err

  If InputSheetOk() = False Then Exit Sub
  If SheetExists(sheetName) = False Then Exit Sub
  
  
  Application.ScreenUpdating = False

  Set shArc = Sheets(sheetName)
  Set shData = Sheets(SHEET_INPUT)
  cw = ReadWorkbookNameAsDouble(SHEET_INPUT, "arc_value_colwidth", 0.04)

  i = 0
  Do
    If shData.Cells(ROW_INPUT_START + i + 1, COL_DEPARTMENT) <> "" Then
      j = i + 1
      Do
        Y = arcTop + i * 2 + j - i
        X = arcLeft + (j - i) * 2
        If columnType = ColumnTypes.EditColumn Then
          shArc.Columns(X).columnWidth = columnWidth
        ElseIf columnType = ColumnTypes.ArcColumn Then
          shArc.Columns(X - 1).columnWidth = columnWidth
          shArc.Columns(X).columnWidth = cw
          shArc.Columns(X + 1).columnWidth = columnWidth
        End If
        j = j + 1
      Loop Until shData.Cells(ROW_INPUT_START + j, COL_DEPARTMENT) = ""
     End If
    i = i + 1
  Loop Until shData.Cells(ROW_INPUT_START + i, COL_DEPARTMENT) = ""
  
SetArcColumWidth_Err:
  Application.ScreenUpdating = True
End Sub


  

Function DepartmentPosition(department As String) As Integer
Dim i As Integer
Dim j As Integer
Dim p As Integer
Dim shData As Worksheet

On Error GoTo DepartmentPosition_Err

  Set shData = Sheets(SHEET_INPUT)

  DepartmentPosition = -1
  i = 0
  Do
    If shData.Cells(ROW_INPUT_START + i, COL_DEPARTMENT) = department Then
      DepartmentPosition = i
      Exit Function
    End If
    i = i + 1
    Loop Until shData.Cells(ROW_INPUT_START + i, COL_DEPARTMENT) = ""

DepartmentPosition_Err:

End Function


'Gets the rating data of the specified position from a sheet
Function GetRatingSheet(sheetName As String, position) As RatingType
Dim i As Integer
Dim j As Integer
Dim p As Integer
Dim shArc As Worksheet
Dim shData As Worksheet
Dim sap As SheetArcPositionType
Dim arcTop As Integer
Dim arcLeft As Integer

On Error GoTo GetRatingSheet_Err

  GetRatingSheet.type = ""
  GetRatingSheet.codes = ""
  GetRatingSheet.department1 = ""
  GetRatingSheet.department2 = ""
  GetRatingSheet.text = ""


  sap = GetSheetArcData(sheetName)
  If sap.col = 0 Or sap.row = 0 Then Exit Function
  arcTop = sap.row
  arcLeft = sap.col

  Set shArc = Sheets(sheetName)
  Set shData = Sheets(SHEET_INPUT)

  i = 0
  p = 0
  Do
    If shData.Cells(ROW_INPUT_START + i + 1, COL_DEPARTMENT) <> "" Then
      j = i + 1
      Do
        p = p + 1
        If p = position Then
          GetRatingSheet.type = shArc.Cells(arcTop + i * 2 + j - i, arcLeft + (j - i) * 2)
          GetRatingSheet.codes = shArc.Cells(arcTop + i * 2 + j - i + 1, arcLeft + (j - i) * 2)
          GetRatingSheet.department1 = shData.Cells(ROW_INPUT_START + i, COL_DEPARTMENT)
          GetRatingSheet.department2 = shData.Cells(ROW_INPUT_START + j, COL_DEPARTMENT)
          GetRatingSheet.description1 = shData.Cells(ROW_INPUT_START + i, COL_DEPARTMENT + 1)
          GetRatingSheet.description2 = shData.Cells(ROW_INPUT_START + j, COL_DEPARTMENT + 1)
          If shArc.Cells(arcTop + i * 2 + j - i, arcLeft + (j - i) * 2).comment Is Nothing Then
            GetRatingSheet.text = ""
          Else
            GetRatingSheet.text = shArc.Cells(arcTop + i * 2 + j - i, arcLeft + (j - i) * 2).comment.text
          End If
          Exit Function
        End If

        j = j + 1
      Loop Until shData.Cells(ROW_INPUT_START + j, COL_DEPARTMENT) = ""
     End If

    i = i + 1
  Loop Until shData.Cells(ROW_INPUT_START + i, COL_DEPARTMENT) = ""

  Exit Function

GetRatingSheet_Err:

End Function



'Sets the rating data to the specified position
Sub SetRatingSheet(sheetName As String, singleField As Boolean, useColor As Boolean, updateSingleRating As Boolean, singleRating As RatingType)
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim p As Integer
Dim c As Integer
Dim arr() As String
Dim code As Variant
Dim shArc As Worksheet
Dim shData As Worksheet
Dim sap As SheetArcPositionType
Dim arcTop As Integer
Dim arcLeft As Integer
Dim department As DepartmentInsertType
Dim departmentCount As Integer
Dim s1 As String
Dim s2 As String
Dim rt As RatingType
Dim output As Boolean

On Error GoTo SetRatingSheet_Err

  If InputSheetOk() = False Then Exit Sub
  If SheetExists(sheetName) = False Then Exit Sub

  
  sap = GetSheetArcData(sheetName)
  If sap.col = 0 Or sap.row = 0 Then Exit Sub
  arcTop = sap.row
  arcLeft = sap.col
  
  Set shArc = Sheets(sheetName)
  Set shData = Sheets(SHEET_INPUT)
  

  'Arbeitsplätze aus dem aktuellen Tabellen Chart einlesen
  'Call ReadDepartmentObjects
  departmentCount = 0
  i = 0
  Do
    If shArc.Cells(arcTop + i * 2, arcLeft) <> "" Then
      departmentCount = departmentCount + 1
    End If
    i = i + 1
  Loop Until shArc.Cells(arcTop + i * 2, arcLeft) = ""
  
  
  For i = 0 To departmentCount
    For j = i + 1 To departmentCount
      output = False
      s1 = shArc.Cells(arcTop + i * 2, arcLeft)
      s2 = shArc.Cells(arcTop + j * 2, arcLeft)
      
      If updateSingleRating = True Then
        If (singleRating.department1 = s1 And singleRating.department2 = s2) Or (singleRating.department1 = s2 And singleRating.department2 = s1) Then
          output = True
          rt = singleRating
        End If
      Else
        rt = GetRatingByDepartments(s1, s2)
        rt = IsVisibleRatingType(rt)
        output = True
      End If
      
      If output = True Then
        shArc.Cells(arcTop + i * 2 + j - i, arcLeft + (j - i) * 2) = rt.type
  
        If shArc.Cells(arcTop + i * 2 + j - i, arcLeft + (j - i) * 2).comment Is Nothing Then
        Else
           Call shArc.Cells(arcTop + i * 2 + j - i, arcLeft + (j - i) * 2).ClearComments
        End If
  
        If rt.text <> "" Then
          Call shArc.Cells(arcTop + i * 2 + j - i, arcLeft + (j - i) * 2).AddComment(rt.department1 & "-" & rt.department2 & ":" & vbNewLine & rt.text)
        End If
  
        If useColor = True Then
          Call AssignFont(shData.Cells(ROW_INPUT_START + RatingSymbolPosition(rt.type), COL_RATING_TYPE), shArc.Cells(arcTop + i * 2 + j - i, arcLeft + (j - i) * 2))
        End If
  
        If singleField = False Then
          shArc.Cells(arcTop + i * 2 + j - i + 1, arcLeft + (j - i) * 2).NumberFormat = "@"
          shArc.Cells(arcTop + i * 2 + j - i + 1, arcLeft + (j - i) * 2) = rt.codes
        End If
        
        If updateSingleRating = True Then Exit Sub

      End If
    Next
  Next
  
  
  Exit Sub
  
SetRatingSheet_Err:

End Sub



Function GetRatingPositionByDepartments(rt As RatingType) As Integer
Dim i As Integer
Dim j As Integer
Dim result As Integer

On Error GoTo GetRatingPositionByDepartments_Err

  result = 0
  For i = 1 To DepartmentsCount
    For j = i + 1 To DepartmentsCount
      result = result + 1
      If (rt.department1 = ArApp.departments(i).department And rt.department2 = ArApp.departments(j).department) _
      Or (rt.department2 = ArApp.departments(i).department And rt.department1 = ArApp.departments(j).department) Then
        GetRatingPositionByDepartments = result
        Exit Function
      End If
      
    Next
  Next
  
  
GetRatingPositionByDepartments_Err:

  GetRatingPositionByDepartments = result
End Function


Function GetRatingDepartmentsByPosition(position) As RatingType
'ReadDepartmentObjects muss vorher aufgerufen worden sein!
Dim i As Integer
Dim j As Integer
Dim p As Integer


On Error GoTo GetRatingDepartmentsByPosition_Err

  Call ReadDepartmentObjects
  GetRatingDepartmentsByPosition = ClearedRatingType
  p = 0
  For i = 1 To UBound(ArApp.departments)
    For j = i + 1 To UBound(ArApp.departments)
      p = p + 1
      If position = p Then
        GetRatingDepartmentsByPosition.department1 = ArApp.departments(i).department
        GetRatingDepartmentsByPosition.department2 = ArApp.departments(j).department
        Exit Function
      End If
    Next
  Next

  
GetRatingDepartmentsByPosition_Err:

End Function





Sub SelectPosition(sheetName As String, position As Integer)
Dim i As Integer
Dim j As Integer
Dim p As Integer
Dim c As Integer
Dim shArc As Worksheet
Dim shData As Worksheet
Dim sap As SheetArcPositionType
Dim arcTop As Integer
Dim arcLeft As Integer

On Error GoTo SelectPosition_Err

  sap = GetSheetArcData(sheetName)
  If sap.col = 0 Or sap.row = 0 Then Exit Sub
  arcTop = sap.row
  arcLeft = sap.col
  
  Set shArc = Sheets(sheetName)
  Set shData = Sheets(SHEET_INPUT)
  
  i = 0
  p = 0
  Do
    If shData.Cells(ROW_INPUT_START + i + 1, COL_DEPARTMENT) <> "" Then
      j = i + 1
      Do
        p = p + 1
        If p = position Then
          shArc.Cells(arcTop + i * 2 + j - i, arcLeft + (j - i) * 2).Select
          Exit Sub
        End If

        j = j + 1
      Loop Until shData.Cells(ROW_INPUT_START + j, COL_DEPARTMENT) = ""
     End If
     
    i = i + 1
  Loop Until shData.Cells(ROW_INPUT_START + i, COL_DEPARTMENT) = ""
  
  Exit Sub
  
SelectPosition_Err:

End Sub





Function RatingSymbolPosition(ratingSymbol As String) As Integer
Dim i As Integer
Dim j As Integer
Dim p As Integer
Dim shData As Worksheet

On Error GoTo RatingSymbolPosition_Err

  Set shData = Sheets(SHEET_INPUT)

  RatingSymbolPosition = -1
  i = 0
  Do
    If shData.Cells(ROW_INPUT_START + i, COL_RATING_TYPE) = ratingSymbol Then
      RatingSymbolPosition = i
      Exit Function
    End If
    i = i + 1
  Loop Until shData.Cells(ROW_INPUT_START + i, COL_RATING_TYPE) = ""


RatingSymbolPosition_Err:

End Function

Function ReasonCodePosition(reasonCode As String) As Integer
Dim i As Integer
Dim j As Integer
Dim p As Integer
Dim shData As Worksheet

On Error GoTo ReasonCodePosition_Err

  Set shData = Sheets(SHEET_INPUT)

  ReasonCodePosition = -1
  i = 0
  Do
    If shData.Cells(ROW_INPUT_START + i, COL_REASON_CODE) = reasonCode Then
      ReasonCodePosition = i
      Exit Function
    End If
    i = i + 1
  Loop Until shData.Cells(ROW_INPUT_START + i, COL_REASON_CODE) = ""

ReasonCodePosition_Err:

End Function

' Counts the amount of reasons
Function ReasonCodesCount() As Integer
Dim i As Integer
Dim shData As Worksheet

On Error GoTo ReasonCodesCount_Err

  Set shData = Sheets(SHEET_INPUT)

  ReasonCodesCount = 0
  i = 0
  Do
    i = i + 1
  Loop Until shData.Cells(ROW_INPUT_START + i, COL_REASON_CODE) = ""
  ReasonCodesCount = i
  Exit Function
  
ReasonCodesCount_Err:
  ReasonCodesCount = 0
End Function

' Counts the amount of rating types
Function RatingTypesCount() As Integer
Dim i As Integer
Dim shData As Worksheet

On Error GoTo RatingTypesCount_Err

  Set shData = Sheets(SHEET_INPUT)

  RatingTypesCount = 0
  i = 0
  Do
    i = i + 1
  Loop Until shData.Cells(ROW_INPUT_START + i, COL_RATING_TYPE) = ""
  RatingTypesCount = i
  Exit Function
  
RatingTypesCount_Err:
  RatingTypesCount = 0
End Function


Private Sub AssignFont(sourceCell As Range, destinationCell As Range)
On Error Resume Next

  destinationCell.Font.Bold = sourceCell.Font.Bold
  destinationCell.Font.Color = sourceCell.Font.Color
  destinationCell.Font.Italic = sourceCell.Font.Italic
  destinationCell.Font.Underline = sourceCell.Font.Underline
  destinationCell.Font.Size = sourceCell.Font.Size
  destinationCell.Font.name = sourceCell.Font.name
End Sub


Private Sub DoBorder(rng As Range, bi As XlBordersIndex, bw As Double)
Dim borderWidth As Double
  
'xlHairline
'xlThin
'xlMedium
'xlThick

On Error Resume Next

  'ConsoleLog (arcFrameThickness)
  If bw = xlThick Then
    If arcFrameThickness = 1 Then
      borderWidth = xlMedium
    ElseIf arcFrameThickness = 2 Then
      borderWidth = xlThin
    Else
      borderWidth = xlThick
    End If
      
  Else
    If arcFrameThickness = 2 Then
      borderWidth = xlHairline
    Else
      borderWidth = xlThin
    End If
  End If
    

  With rng.Borders(bi)
    .LineStyle = xlContinuous
    .ColorIndex = xlAutomatic
    .TintAndShade = 0
    .Weight = borderWidth
  End With
End Sub

Function InputSheetOk() As Boolean
  InputSheetOk = SheetExists(SHEET_INPUT)
End Function


Function CheckSetupOk(Optional dataMustExist = False) As Boolean
  
On Error GoTo CheckSetupOk_Err
  
  If SheetExists(SHEET_INPUT) = False Then
    Call ShowMsgBox("Attention", "InputNotOK1", "InputNotOK2", "ok")
    CheckSetupOk = False
  Else
    CheckSetupOk = True
    
    If ROW_INPUT_START() = 0 Or COL_DEPARTMENT() = 0 Or COL_RATING_TYPE() = 0 Or COL_REASON_CODE() = 0 Or COL_ARC_DATA() = 0 Then
      CheckSetupOk = False
      Call ShowMsgBox("SheetInputFehlerhaft", "SheetInputFehlerhaft1", "SheetInputFehlerhaft2", "ok", "", 0, paSetup)
      Exit Function
    End If
    
    If dataMustExist = True Then
      Call ReadDepartmentObjects
      Call ReadReasonObjects
      Call ReadRatingObjects
      
      If DepartmentsCount() < 2 Or RatingTypesCount() = 0 Or ReasonCodesCount() = 0 Then
        Call ShowMsgBox("Attention", "ZuwenigDaten1", "ZuwenigDaten2", "ok", "", 0, paSetup)
        CheckSetupOk = False
      End If
    End If
  End If
  Exit Function
  
  
CheckSetupOk_Err:
  CheckSetupOk = False
End Function

Sub CalcRatingValues()
Dim i As Integer
Dim j As Integer
Dim p As Integer
Dim shData As Worksheet

On Error GoTo CalcRatingValues_Err

  Set shData = Sheets(SHEET_INPUT)
  
  ReDim ratingValue(0)
  
  i = 0
  Do
    'check for rating type i
    ReDim Preserve ratingValue(i + 1)
    ratingValue(i + 1) = 0
    p = 0
    Do
      If shData.Cells(ROW_INPUT_START + p, COL_ARC_DATA + 3) = shData.Cells(ROW_INPUT_START + i, COL_RATING_TYPE) Then
        'rating type i gefunden
        ratingValue(i + 1) = ratingValue(i + 1) + 1
      End If
      
      p = p + 1
    Loop Until shData.Cells(ROW_INPUT_START + p, COL_ARC_DATA) = ""
    
    i = i + 1
  Loop Until shData.Cells(ROW_INPUT_START + i, COL_RATING_TYPE) = ""
    
    
CalcRatingValues_Err:

End Sub


Sub CalcReasonValues()
Dim i As Integer
Dim j As Integer
Dim p As Integer
Dim shData As Worksheet

On Error GoTo CalcReasonValues_Err

  Set shData = Sheets(SHEET_INPUT)
  
  i = 0
  j = ReasonCodesCount()
  ReDim reasonValue(j)
  
  For p = 0 To j
    reasonValue(p) = 0
  Next
  
  Do
    For p = 0 To j
      reasonValue(p) = reasonValue(p) + shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA_CODES + 1 + p).value
    Next
    
    i = i + 1
  Loop Until shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA) = ""
    
    
CalcReasonValues_Err:

End Sub


Sub ActivateSheet(sheetName As String, Optional cellTop As Integer = 0, Optional cellLeft As Integer = 0, Optional rangeStr As String = "")
On Error Resume Next

  If SheetExists(sheetName) = True Then
    Sheets(sheetName).Activate
    If cellTop = 0 Or cellLeft = 0 Then
    Else
      Sheets(sheetName).Cells(cellTop, cellLeft).Select
    End If
    If rangeStr <> "" Then
      Sheets(sheetName).Range(rangeStr).Select
    End If
    
  Else
    If sheetName = SHEET_INPUT Then
      Call ShowMsgBox("Attention", "InputNotOK1", "InputNotOK2", "ok")
    Else
      Call ShowMsgBox("Attention", "SheetNotFound", "*" & sheetName, "ok")
    End If
    'MsgBox Translate("NichtGefunden") & vbNewLine & sheetName, vbCritical, Translate("Attention")
  End If
End Sub



Function IsValidDepartment(department As String, strict As Boolean) As Boolean
Dim i As Integer
Dim s As String

On Error GoTo IsValidDepartment_Err

  IsValidDepartment = False
  If strict And department = "" Then Exit Function

  i = ROW_INPUT_START - 1
  Do
    i = i + 1
    s = Sheets(SHEET_INPUT).Cells(i, COL_DEPARTMENT)
    If LCase(s) = LCase(department) Then
      IsValidDepartment = True
      Exit Function
    End If
  Loop Until s = ""
  
IsValidDepartment_Err:

End Function

Function IsValidType(typ As String, strict As Boolean) As Boolean
Dim i As Integer
Dim s As String

On Error GoTo IsValidType_Err

  IsValidType = False
  If strict And typ = "" Then Exit Function

  i = ROW_INPUT_START - 1
  Do
    i = i + 1
    s = Sheets(SHEET_INPUT).Cells(i, COL_RATING_TYPE)
    If LCase(s) = LCase(typ) Then
      IsValidType = True
      Exit Function
    End If
  Loop Until s = ""
  
IsValidType_Err:

End Function

Function IsValidCode(code As String, strict As Boolean) As Boolean
Dim i As Integer
Dim s As String

On Error GoTo IsValidCode_Err

  IsValidCode = False
  If strict And code = "" Then Exit Function

  i = ROW_INPUT_START - 1
  Do
    i = i + 1
    s = Sheets(SHEET_INPUT).Cells(i, COL_REASON_CODE)
    If LCase(s) = LCase(code) Then
      IsValidCode = True
      Exit Function
    End If
  Loop Until s = ""
  
IsValidCode_Err:

End Function


Sub ReadRatingObjects()
Dim i As Integer
Dim s As String
Dim rtc As Integer

On Error Resume Next

  rtc = RatingTypesCount()
  ReDim ratingObjects(rtc)
  For i = 1 To rtc
    ratingObjects(i).type = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_RATING_TYPE)
    ratingObjects(i).description = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_RATING_TYPE + 1)
    ratingObjects(i).points = ToNumber(Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_RATING_TYPE + 5))
    ratingObjects(i).insertCaption = Translate("ardModul.InsertCaption1") & ratingObjects(i).type & Translate("ardModul.InsertCaption2") 'TODO
    ratingObjects(i).lineVisible = ToBoolean(Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_RATING_TYPE + 4))
  Next
  
End Sub


Function GetRatingObjectByName(ratingObjectTypeName As String) As RatingObjectType
Dim i As Integer

On Error Resume Next

  GetRatingObjectByName = ClearedRatingObjectType
  
  For i = 1 To UBound(ratingObjects)
    If ratingObjects(i).type = ratingObjectTypeName Then
      GetRatingObjectByName = ratingObjects(i)
      Exit Function
    End If
    
  Next
End Function

Sub ReadReasonObjects()
Dim i As Integer
Dim s As String
Dim rcc As Integer

On Error Resume Next

  rcc = ReasonCodesCount()
  ReDim reasonObjects(rcc)
  For i = 1 To rcc
    reasonObjects(i).code = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_REASON_CODE)
    reasonObjects(i).description = Sheets(SHEET_INPUT).Cells(i + ROW_INPUT_START - 1, COL_REASON_CODE + 1)
    reasonObjects(i).visible = True
  Next
  
End Sub

Function GetReasonObjectByName(reasonObjectTypeCode As String) As ReasonObjectsType
Dim i As Integer

On Error Resume Next

  GetReasonObjectByName = ClearedReasonObjectsType
  
  For i = 1 To UBound(reasonObjects)
    If reasonObjects(i).code = reasonObjectTypeCode Then
      GetReasonObjectByName = reasonObjects(i)
      Exit Function
    End If
    
  Next
End Function


Function GetRatingTypePoints(ratingCode As String) As Double
Dim i As Integer

On Error GoTo GetRatingTypePoints_Err

  GetRatingTypePoints = 0
  Call ReadRatingObjects
  For i = 1 To UBound(ratingObjects)
    If UCase(ratingObjects(i).type) = UCase(ratingCode) Then
      GetRatingTypePoints = ratingObjects(i).points
      Exit For
    End If
  Next
  
  
GetRatingTypePoints_Err:

End Function


'gibt den RatingType ohne Änderung zurück, wenn er ausgewählt wurde, sonst wird er gelöscht
Function IsVisibleRatingType(rt As RatingType) As RatingType
Dim i As Integer
Dim arr() As String
Dim code As Variant
Dim vis As Boolean

On Error GoTo IsVisibleRatingType_Err

  IsVisibleRatingType = rt
  
  If rt.codes = "" Then
    vis = True
  Else
    arr = Split(rt.codes, ";")
    vis = False
    For Each code In arr
      For i = 1 To UBound(reasonObjects)
        If CStr(code) = reasonObjects(i).code Then
          If reasonObjects(i).visible = True Then vis = True
        End If
      Next
    Next
  End If
  
  If vis = False Then
    IsVisibleRatingType = ClearedRatingType()
  End If


IsVisibleRatingType_Err:

End Function



'####################################################################################################################################
'ListRatings Objekt Funktionen


Function ListRatingsCount() As Integer
Dim result As Integer

On Error GoTo ListRatingsCount_Err

  ListRatingsCount = UBound(listRatings)
  Exit Function
  
ListRatingsCount_Err:
    Call ReadListRatings
    ListRatingsCount = UBound(listRatings)
End Function

Function ListRatingsMax(Optional onlySelected As Boolean = False) As Integer
On Error GoTo ListRatingsMax_Err

  ListRatingsMax = DepartmentsCount(onlySelected) * (DepartmentsCount(onlySelected) - 1) / 2
  Exit Function
  
ListRatingsMax_Err:
  ListRatingsMax = 0
End Function

Sub ReadListRatings()
Dim i As Integer
Dim j As Integer
Dim r As Integer
Dim found As Boolean
Dim shData As Worksheet
Dim description1 As String
Dim description2 As String

On Error GoTo ReadListRatings_Err

  Call ReadDepartmentObjects

  Set shData = Sheets(SHEET_INPUT)
  ReDim listRatings(0)

  r = 0
  i = 0
  Do
    If shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA + 1) <> "" Then
      
      'nur aufnehmen, wenn Arbeitsplätze bekannt sind
      found = False
      For j = 1 To UBound(ArApp.departments)
        If shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA + 1) = ArApp.departments(j).department Then
          found = True
          description1 = ArApp.departments(j).description
          Exit For
        End If
      Next
      
      If found = True Then
        found = False
        For j = 1 To UBound(ArApp.departments)
          If shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA + 2) = ArApp.departments(j).department Then
            found = True
            description2 = ArApp.departments(j).description
            Exit For
          End If
        Next
      
        If found = True Then
          r = r + 1
          ReDim Preserve listRatings(r)
          listRatings(r) = ClearedRatingType()
          listRatings(r).department1 = shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA + 1)
          listRatings(r).department2 = shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA + 2)
          listRatings(r).type = shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA + 3)
          listRatings(r).text = shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA + 4)
          listRatings(r).codes = shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA + 6)
          listRatings(r).foundAtPosition = i
          listRatings(r).description1 = description1
          listRatings(r).description2 = description2
          
          listRatings(r).points = GetRatingTypePoints(listRatings(r).type)
          If shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA + 5) <> listRatings(r).points Then
            shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA + 5) = listRatings(r).points
          End If
          
          
        End If
      End If
    End If
  
    i = i + 1
  Loop Until shData.Cells(ROW_INPUT_START + i, COL_ARC_DATA + 1) = ""


  'Debug.Print UBound(listRatings), LBound(listRatings)
  
'  For i = 1 To UBound(listRatings)
'    Debug.Print i, listRatings(i).department1, listRatings(i).description1, listRatings(i).department2, listRatings(i).type
'  Next

ReadListRatings_Err:

End Sub






Function GetRatingByDepartments(department1 As String, department2 As String) As RatingType
Dim i As Integer
Dim j As Integer
Dim d1 As String
Dim d2 As String

On Error GoTo GetRatingByDepartments_Err

  GetRatingByDepartments = ClearedRatingType
  GetRatingByDepartments.foundAtPosition = -1
  
  'Call ReadListRatings
  For i = 1 To ListRatingsCount
    If (listRatings(i).department1 = department1 And listRatings(i).department2 = department2) _
    Or (listRatings(i).department1 = department2 And listRatings(i).department2 = department1) Then
      GetRatingByDepartments = listRatings(i)
      
      GetRatingByDepartments.foundAtPosition = i
      Exit Function
    End If
    
  Next
  
  
GetRatingByDepartments_Err:

End Function

Sub UpdateAllRatingEvaluations(Optional showFinishMessage As Boolean = False)
Dim i As Integer

On Error GoTo UpdateAllRatingEvaluations_Err

  Call ReadListRatings
  For i = 1 To UBound(listRatings)
    Call SetRatingByDepartments(listRatings(i))
  Next
  
  If showFinishMessage = True Then
    Call ActivateSheet(SHEET_INPUT, ROW_INPUT_START, COL_ARC_DATA)
    Call ShowMsgBox("Information", "AuswertungenAktualisiert1", "AuswertungenAktualisiert2", "ok")
  End If
  
  Exit Sub
  
UpdateAllRatingEvaluations_Err:

End Sub

Sub SetRatingByDepartments(rating As RatingType)
Dim i As Integer
Dim j As Integer
Dim c As Integer
Dim d1 As String
Dim d2 As String
Dim arr() As String
Dim code As Variant
Dim shData As Worksheet
Dim found As Integer
Dim rowStart As Long
Dim colData As Long
Dim colDataCodes As Long
Dim colReason As Long

On Error GoTo SetRatingByDepartments_Err

  If rating.department1 = "" Or rating.department2 = "" Then Exit Sub
  
        
  Set shData = Sheets(SHEET_INPUT)
  rowStart = ROW_INPUT_START
  colData = COL_ARC_DATA
  colDataCodes = COL_ARC_DATA_CODES
  colReason = COL_REASON_CODE
  
  i = 0
  found = -1
  Do
    d1 = shData.Cells(rowStart + i, colData + 1)
    d2 = shData.Cells(rowStart + i, colData + 2)
    If d1 = "" Then found = i
    If (d1 = rating.department1 And d2 = rating.department2) Or (d1 = rating.department2 And d2 = rating.department1) Then found = i
     
    i = i + 1
  Loop Until shData.Cells(rowStart + i, colData + 1) = "" Or found > 0

  If found = -1 Then found = i
  shData.Cells(rowStart + found, colData) = found + 1
  shData.Cells(rowStart + found, colData + 1) = rating.department1
  shData.Cells(rowStart + found, colData + 2) = rating.department2
  shData.Cells(rowStart + found, colData + 3) = rating.type
  shData.Cells(rowStart + found, colData + 4) = rating.text
  shData.Cells(rowStart + found, colData + 5) = GetRatingTypePoints(rating.type)
  shData.Cells(rowStart + found, colDataCodes) = rating.codes
  
  If rating.codes = "" Then
    shData.Cells(rowStart + found, colDataCodes + 1) = 1
  Else
    shData.Cells(rowStart + found, colDataCodes + 1) = 0
  End If
  
  arr = Split(rating.codes, ";")
  c = rowStart
  Do
    shData.Cells(rowStart + found, colDataCodes + 1 + c - rowStart + 1) = 0
    For Each code In arr
      'Gibt es eine Überschrift?
      If shData.Cells(rowStart - 1, colDataCodes + 1 + c - rowStart + 1) = "" Then
        shData.Cells(rowStart - 1, colDataCodes + 1 + c - rowStart + 1) = Translate("Grund") & "-" & shData.Cells(c, colReason)
      End If
      
      If CStr(code) = shData.Cells(c, colReason) Then
        shData.Cells(rowStart + found, colDataCodes + 1 + c - rowStart + 1) = 1
      End If
    Next
  
    c = c + 1
  Loop Until shData.Cells(c, colReason) = ""
  
  
SetRatingByDepartments_Err:

End Sub




'####################################################################################################################################
'ArApp.departments Objekt Funktionen


' Counts the amount of department items
Function DepartmentsCount(Optional onlySelected As Boolean = False) As Integer
Dim result As Integer
Dim i As Integer

On Error GoTo DepartmentsCount_Err

  If onlySelected = True Then
    result = 0
    For i = 1 To UBound(ArApp.departments)
      If ArApp.departments(i).selected = True Then result = result + 1
    Next
    DepartmentsCount = result
  Else
    DepartmentsCount = UBound(ArApp.departments)
  End If
  Exit Function
  
DepartmentsCount_Err:
  Call ReadDepartmentObjects
  DepartmentsCount = UBound(ArApp.departments)
End Function





Sub ReadDepartmentObjects(Optional updateShapeInformationOnActiveSheet As Boolean = False, Optional shapesSheetName As String = "")
Dim i As Integer
Dim shData As Worksheet
Dim ris As Long
Dim cd As Integer
Dim shp As Shape

On Error GoTo ReadDepartmentObjects_Err

  ReDim Preserve ArApp.departments(0)
  HasDepartmentDefinedShapes = False
  
  If shapesSheetName = "" Then shapesSheetName = ActiveSheet.name

  Set shData = Sheets(SHEET_INPUT)
  ris = ROW_INPUT_START
  cd = COL_DEPARTMENT
  i = 0
  Do
    If shData.Cells(ris + i, cd) <> "" Then
      ReDim Preserve ArApp.departments(i + 1)
      ArApp.departments(i + 1).department = Sheets(SHEET_INPUT).Cells(i + ris, cd)
      ArApp.departments(i + 1).description = Sheets(SHEET_INPUT).Cells(i + ris, cd + 1)
      ArApp.departments(i + 1).descriptionShort = Sheets(SHEET_INPUT).Cells(i + ris, cd + 2)
      ArApp.departments(i + 1).insertStep = -1
      ArApp.departments(i + 1).width = ToNumber(Sheets(SHEET_INPUT).Cells(i + ris, cd + 3))
      ArApp.departments(i + 1).height = ToNumber(Sheets(SHEET_INPUT).Cells(i + ris, cd + 4))
      ArApp.departments(i + 1).depth = ToNumber(Sheets(SHEET_INPUT).Cells(i + ris, cd + 5))
      ArApp.departments(i + 1).sourceCellPosition.leftCell = cd
      ArApp.departments(i + 1).sourceCellPosition.topCell = i + ris
      ArApp.departments(i + 1).xPos = ToNumber(Sheets(SHEET_INPUT).Cells(i + ris, cd + 8))
      ArApp.departments(i + 1).ypos = ToNumber(Sheets(SHEET_INPUT).Cells(i + ris, cd + 9))
      ArApp.departments(i + 1).rotation = ToNumber(Sheets(SHEET_INPUT).Cells(i + ris, cd + 10))
      ArApp.departments(i + 1).definedShape = GetDefinedShapeTypeFromString(Sheets(SHEET_INPUT).Cells(i + ris, cd + 11))
      If ArApp.departments(i + 1).definedShape.shapeName <> "" Then HasDepartmentDefinedShapes = True
      
      If UCase(Sheets(SHEET_INPUT).Cells(i + ris, cd + 6)) = "X" Then
        ArApp.departments(i + 1).allowDimensionChange = True
      Else
        ArApp.departments(i + 1).allowDimensionChange = False
      End If
      
      If UCase(Sheets(SHEET_INPUT).Cells(i + ris, cd + 7)) = "X" Then
        ArApp.departments(i + 1).selected = False
      Else
        ArApp.departments(i + 1).selected = True
      End If
      
      
      ArApp.departments(i + 1).score = 0
      'Debug.Print ArApp.departments(i).department, ArApp.departments(i).depth
      If Sheets(SHEET_INPUT).Cells(i + ris, cd).Interior.ColorIndex = xlNone Then
        ArApp.departments(i + 1).backColor = xlNone
        ArApp.departments(i + 1).foreColor = xlNone
      Else
        ArApp.departments(i + 1).backColor = Sheets(SHEET_INPUT).Cells(i + ris, cd).Interior.Color
        ArApp.departments(i + 1).foreColor = Sheets(SHEET_INPUT).Cells(i + ris, cd).Font.Color
      End If
      
      'Arbeitsplatzform prüfen auf aktuellen Tabellenblatt
      If updateShapeInformationOnActiveSheet = True Then
        If ShapeExists(shapesSheetName, GetDepartmentShapename(ArApp.departments(i + 1).department)) = True Then
          Set shp = Sheets(shapesSheetName).Shapes(GetDepartmentShapename(ArApp.departments(i + 1).department))
          ArApp.departments(i + 1).currentShape.ShapeExists = True
          ArApp.departments(i + 1).currentShape.left = shp.left
          ArApp.departments(i + 1).currentShape.top = shp.top
          ArApp.departments(i + 1).currentShape.width = shp.width
          ArApp.departments(i + 1).currentShape.height = shp.height
          Set shp = Nothing
          'Debug.Print ArApp.departments(i + 1).department, ArApp.departments(i + 1).currentShape.left, ArApp.departments(i + 1).currentShape.top
        Else
          ArApp.departments(i + 1).currentShape.ShapeExists = False
        End If
      End If
    
    End If

    i = i + 1
    Loop Until shData.Cells(ris + i, cd) = ""
    
'    For i = 1 To UBound(ArApp.departments)
'      Debug.Print i, ArApp.departments(i).department
'    Next
  
  
ReadDepartmentObjects_Err:

End Sub

Function ArExistsDepartment(departmentCode As String) As Boolean
Dim i As Integer

On Error GoTo ArExistsDepartment_Err

  ArExistsDepartment = False
  For i = 1 To DepartmentsCount
    If ArApp.departments(i).department = departmentCode Then
      ArExistsDepartment = True
      Exit Function
    End If
  Next
  
ArExistsDepartment_Err:

End Function


Sub ArErrorTextAdd(errorText As String, errorArr() As String)
Dim i As Integer
Dim found As Boolean

On Error GoTo ArErrorTextAdd_Err

  found = False
  For i = LBound(errorArr) To UBound(errorArr)
    If errorArr(i) = errorText Then
      found = True
      Exit Sub
    End If
  Next
  
  ReDim errorArr(UBound(errorArr) + 1)
  errorArr(UBound(errorArr)) = errorText
  
  
ArErrorTextAdd_Err:

End Sub


Function ImportRatingToArc(rating As RatingType, errorArr() As String) As Boolean
Dim rt As RatingType
Dim p1 As Integer
Dim p2 As Integer
Dim arr1() As String
Dim arr2() As String
Dim validCodes As String
Dim v1 As Variant
Dim v2 As Variant
Dim found As Boolean
Dim importCommentOverwrite As Integer
Dim importReasonCodeOverwrite As Integer
Dim importRatingHigher As Integer
Dim doImport As Boolean
Dim i As Integer

On Error GoTo ImportRatingToArc_Err

  ImportRatingToArc = False


  'Prüfen, ob beide Arbeitsplätze vorhanden sind
  If ArExistsDepartment(rating.department1) = False Then
    Call ArErrorTextAdd(Translate("Arbeitsplatz") & " " & rating.department1 & " " & Translate("ist ungültig"), errorArr)
    Exit Function
  End If

  
  If ArExistsDepartment(rating.department2) = False Then
    Call ArErrorTextAdd(Translate("Arbeitsplatz") & " " & rating.department2 & " " & Translate("ist ungültig"), errorArr)
    Exit Function
  End If
  


  importCommentOverwrite = CInt(ReadWorkbookName(SHEET_INPUT, "import_comment_overwrite", 0))
  importReasonCodeOverwrite = CInt(ReadWorkbookName(SHEET_INPUT, "import_reasoncode_overwrite", 0))
  importRatingHigher = CInt(ReadWorkbookName(SHEET_INPUT, "import_rating_higher", 0))



  'prüfen, ob Bewertungstyp gültig ist
  p2 = RatingSymbolPosition(rating.type)
  If p2 = -1 Then
    Call ArErrorTextAdd(Translate("Bewertungstyp") & " " & rating.type & " " & Translate("ist ungültig"), errorArr)
    Exit Function
  End If

  doImport = False
  
  'prüfen, ob Rating bereits vorhanden ist
  rt = GetRatingByDepartments(rating.department1, rating.department2)
  If rt.foundAtPosition >= 0 Then
    'Rating bereits vorhanden
    
    p1 = RatingSymbolPosition(rt.type)
    If p1 = -1 Then
      'bisheriges Rating ist ungültig, neues übernehmen
      rt.type = rating.type
      doImport = True
    Else
      'nur höherwertige Bewertungen importieren?
      If importRatingHigher = 1 Then
        'Debug.Print "Rating höherwertig", rating.type, rt.type, GetRatingTypePoints(rating.type), GetRatingTypePoints(rt.type)
        'Debug.Print "", rt.department1, rt.department2
        'ist neue Bewertung höherwertig?
        If GetRatingTypePoints(rating.type) > GetRatingTypePoints(rt.type) Then
          doImport = True
          rt.type = rating.type 'neue Bewertung ist höher
        End If
      Else
        'immer Bewertungstype überschreiben
        rt.type = rating.type
        doImport = True
      End If
    End If
    
    If rt.department1 = "2341" And rt.department2 = "2518" Then Debug.Print rt.text
    
    If importCommentOverwrite = 1 Then
      'Bemerkung immer überschreiben oder löschen
      rt.text = rating.text
    Else
      'Bemerkung anfügen
      If rt.text <> rating.text And rating.text <> "" Then rt.text = rt.text & vbNewLine & rating.text
    End If
    
    
    'Bewertungsgründe auf Vorhandensein prüfen
    arr1 = Split(rating.codes, ";")
    validCodes = ""
    For Each v1 In arr1
      If IsValidCode(CStr(v1), True) = True Then
        validCodes = validCodes & CStr(v1) & ";"
      Else
        Call ArErrorTextAdd(Translate("Bewertungsgrund") & " " & CStr(v1) & " " & Translate("ist ungültig"), errorArr)
      End If
    Next
    If right$(validCodes, 1) = ";" Then validCodes = left$(validCodes, Len(validCodes) - 1)
    
    
    If importReasonCodeOverwrite = 1 Then
      'Codes immer überschreiben oder löschen
      rt.codes = validCodes
    Else
      'Codes anfügen
  
      'sind alle Bewertungsgründe bereits enthalten?
      arr1 = Split(validCodes, ";")
      arr2 = Split(rt.codes, ";")
      
      'arr1 ergänzen, wenn neue Codes
      For Each v2 In arr2
        found = False
        For Each v1 In arr1
          If v1 = v2 Then found = True
        Next
        If found = False Then
          ReDim Preserve arr1(UBound(arr1) + 1)
          arr1(UBound(arr1)) = CStr(v2)
          ImportRatingToArc = True
        End If
      Next
      
      Call BubbleSortArray(arr1)
      rt.codes = ""
      For Each v1 In arr1
        rt.codes = rt.codes & CStr(v1) & ";"
      Next
      If right$(rt.codes, 1) = ";" Then rt.codes = left$(rt.codes, Len(rt.codes) - 1)
      
    End If
    
    If doImport = True Then
      Call SetRatingByDepartments(rt)
      ImportRatingToArc = True
    End If
  Else
    'neues Rating
    Call SetRatingByDepartments(rating)
    ImportRatingToArc = True
  End If


ImportRatingToArc_Err:

End Function



