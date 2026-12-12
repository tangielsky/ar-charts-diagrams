Attribute VB_Name = "ArWorkbookFunctions"
Option Explicit
Option Private Module

Function ShapeExists(sheetName As String, shapeName As String) As Boolean
Dim shp As Shape

On Error GoTo ShapeExists_Err

  ShapeExists = True
  Set shp = Sheets(sheetName).Shapes(shapeName)
  Exit Function
  
ShapeExists_Err:
  
  ShapeExists = False
End Function


Function SheetExists(name As String, Optional workbookname As String = "") As Boolean
Dim result As Boolean
Dim ws As Worksheet

On Error GoTo SheetExists_Err

  If workbookname = "" Then workbookname = ActiveWorkbook.name
  
  result = False
  For Each ws In Workbooks(workbookname).Worksheets
    If UCase(name) = UCase(ws.name) Then
      result = True
      Exit For
    End If
  Next
  
SheetExists_Err:
  SheetExists = result
End Function

Sub WriteWorkbookNameAsVariant(sheetName As String, name As String, value As Variant)
On Error Resume Next

  Sheets(sheetName).Range(name) = value
End Sub


Function ReadWorkbookNamePosition(sheetName As String, workbookname As String, defaultTop As Double, defaultLeft As Double) As xyType
Dim result As xyType

On Error GoTo ReadWorkbookNamePosition_Err
  result.X = defaultLeft
  result.Y = defaultTop
  
  result.X = ActiveSheet.Range(workbookname).left
  result.Y = ActiveSheet.Range(workbookname).top

ReadWorkbookNamePosition_Err:
  ReadWorkbookNamePosition = result
End Function


Function ReadWorkbookName(sheetName As String, name As String, defaultValue As Variant, Optional wb As Workbook) As String
Dim result As String

On Error GoTo ReadWorkbookName_Err

  If wb Is Nothing Then Set wb = ActiveWorkbook
  result = defaultValue
  result = wb.Sheets(sheetName).Range(name)
  If result = "" Then result = defaultValue
  
ReadWorkbookName_Err:
  ReadWorkbookName = result
End Function

Function ReadWorkbookNameNumberFormat(sheetName As String, name As String, defaultValue As Variant, Optional wb As Workbook) As String
Dim result As String

On Error GoTo ReadWorkbookNameNumberFormat_Err

  If wb Is Nothing Then Set wb = ActiveWorkbook
  result = defaultValue
  result = wb.Sheets(sheetName).Range(name).NumberFormat
  If result = "" Then result = defaultValue
  
ReadWorkbookNameNumberFormat_Err:
  ReadWorkbookNameNumberFormat = result
End Function


Function ReadWorkbookNameAsBoolean(sheetName As String, name As String, defaultValue As Boolean, Optional wb As Workbook) As Boolean
Dim result As String

On Error GoTo ReadWorkbookNameAsBoolean_Err
  
  result = defaultValue
  
  If wb Is Nothing Then Set wb = ActiveWorkbook
  result = wb.Sheets(sheetName).Range(name)
  If UCase(result) = "X" Then
    result = True
  Else
    result = False
  End If
  
ReadWorkbookNameAsBoolean_Err:
  ReadWorkbookNameAsBoolean = result
End Function

Function GetNumberFormatFromWorkbookName(sheetName As String, name As String, Optional wb As Workbook) As String
Dim result As String

On Error GoTo GetNumberFormatFromWorkbookName_Err

  If wb Is Nothing Then Set wb = ActiveWorkbook
  result = ""
  result = wb.Sheets(sheetName).Range(name).NumberFormat
  
GetNumberFormatFromWorkbookName_Err:
  GetNumberFormatFromWorkbookName = result
End Function



Function ReadWorkbookNameAsDouble(sheetName As String, name As String, defaultValue As Double) As Double
Dim result As String

On Error GoTo ReadWorkbookNameAsDouble_Err

  result = defaultValue
  result = CDbl(Sheets(sheetName).Range(name))
  
ReadWorkbookNameAsDouble_Err:
  ReadWorkbookNameAsDouble = result
End Function

Function IsWorkbookSheetName(wb As String, sheetName As String, name As String) As Boolean
Dim result As Boolean
Dim n As name
Dim s As String

  
On Error GoTo IsWorkbookSheetName_Err

  s = Workbooks(wb).Sheets(sheetName).Names(name)
  
  IsWorkbookSheetName = True
  Exit Function

IsWorkbookSheetName_Err:
  IsWorkbookSheetName = False
End Function

Function IsNumber(v As Variant, Optional withoutZero As Boolean = True) As Boolean
Dim d As Double

On Error GoTo IsNumber_Err

  d = CDbl(v)
  If d = 0 And withoutZero = True Then
    IsNumber = False
  Else
    IsNumber = True
  End If
  
  Exit Function
  
IsNumber_Err:
  IsNumber = False
End Function

Function ToNumber(v As Variant) As Double
Dim d As Double

On Error GoTo ToNumber_Err
  
  'ToNumber = CDbl(Replace(v, Application.DecimalSeparator, "."))
  ToNumber = CDbl(v)
  
  Exit Function
  
ToNumber_Err:
  ToNumber = 0
End Function

Function ToBoolean(v As Variant) As Boolean
Dim d As Double

On Error GoTo ToBoolean_Err

  If UCase(v) = "X" Then v = 1
  ToBoolean = CBool(v)
  
  Exit Function
  
ToBoolean_Err:
  ToBoolean = False
End Function
