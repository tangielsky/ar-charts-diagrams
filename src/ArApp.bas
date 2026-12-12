Attribute VB_Name = "ArApp"
'Add-In: AR Charts+Diagrams
'        Activity Relationships Charts und Diagramme zur Blocklayoutanordnung
'
'Copyright 2024-2026 Thomas Angielsky
'
'https://techpluscode.de/optimierung-mit-office/ar-charts-diagrams/
'https://techpluscode.de/tag/ar-chartsdiagrams/


Option Explicit
Option Private Module

Public Const develop = True
Public Const internalHelp = True
 
Public Const APP_VERSION = "2.04.3"
Public Const SETUP_VERSION = "v2.00"

Public Const WEB_PAGE = "https://techpluscode.de/optimierung-mit-office/optimierung-mit-office-download-arcd/"
Public Const WEB_PAGE_OMO = "https://techpluscode.de/optimierung-mit-office/"
Public Const WEB_PAGE_ARCD_BLOGS = "https://techpluscode.de/tag/ar-chartsdiagrams/"

Public Const UPDATE_ADDRESS = WEB_PAGE

Public Const FormButtonHighlightColor = &H80000003
Public Const SHEET_SETUP = "Setup"
Public Const SHEET_SETUP_TEMPLATE = "SetupTemplate"
Public Const TEXT_SEPARATOR = ">||<"


Public Const PREFIX_DEPARTMENT = "D--"
Public Const PREFIX_RATINGLINE = "R--"
Public Const PREFIX_MATERIALFLOW = "M--"
Public Const PREFIX_AREA = "A--DiagramArea"
Public Const PREFIX_CIRCLE = "A--DiagramCircle"
Public Const PREFIX_SPECIALSHAPE = "S--"


Public Const DEPARTMENT_SEPARATOR = "--"
Public Const SHEETNAME_SEPARATOR = "\"
Public Const CONNECTOR_SEPARATOR = "-"

Public Const SPECIALFIELDS_STR = "ard_score;ard_area;ard_usage;mf_score;mf_length"

Public Const paSetup = 1
Public Const paDimensions = 2

Public QuestionDlgResult As Boolean




Enum HelpPageEnum
  none
  Updates
  Main
  AutoLayout
  NewDocument
  InsertSpecialField
  ExportArData
  GenerateArc
  ArDiagramInsert
  ImportArc
  ImportList
  ImportMatrix
  InsertSpecialShape
  LinkSpecialShapes
  ShapeProperties
  ShowRatinglines
  InsertLengthScale
  CorruptedInputSheet
  SetupSheet
  DialogRating
  InsertPlanningGrid
  ArcSetupFilter
  Language
  ExportDistances
  ExportAreas
  
End Enum

Enum PlusActionEnum
  none
  Setup
  Dimensions
  MfSheetnameMissing
  MfFromColumnMissing
  MfToColumnMissing
  MfFlowColumnMissing
  MfFlowTitleMissing
  
End Enum


Type xyType
  X As Double
  Y As Double
  z As Double
End Type

Type CellPositionType
  leftCell As Integer
  topCell As Integer
End Type

Type DepartmentPositionType
  top As Double
  left As Double
  width As Double
  height As Double
  ShapeExists As Boolean
End Type

Type RatingCountType
  ratingCount() As Integer
End Type

Type DefinedShapeType
  sheetName As String
  shapeName As String
  connectArd As Integer
  connectMfFrom As Integer
  connectMfTo As Integer
  doFormat As Boolean
End Type

Type DepartmentInsertType
  department As String
  description As String
  descriptionShort As String
  comment As String
  insertStep As Integer
  width As Double
  height As Double
  depth As Double
  score As Double
  backColor As Long
  foreColor As Long
  allowDimensionChange As Boolean
  selected As Boolean
  sourceCellPosition As CellPositionType
  xPos As Double
  ypos As Double
  rotation As Double
  currentShape As DepartmentPositionType
  definedShape As DefinedShapeType
End Type

Type DepartmentSortType
  department As String
  score As Double
  index As Integer
End Type

Type SpecialShapeType
  ID As Long
  name As String
  title As String
  comments As String
  typeName As String
  width As Double
  height As Double
  depth As Double
  area As Double
  shp As Shape
End Type

Type RatingType
  department1 As String
  department2 As String
  description1 As String
  description2 As String
  type As String
  codes As String
  text As String
  points As Double
  
  foundAtPosition As Integer
End Type

Type RatingObjectType
  type As String
  description As String
  points As Double
  insertCaption As String
  lineVisible As Boolean
End Type

Type ReasonObjectsType
  code As String
  description As String
  visible As Boolean
End Type


Public listRatings() As RatingType
Public departments() As DepartmentInsertType
Public departmentInsertList() As DepartmentInsertType
Public departmentInsertStep As Integer
Public departmentInsertArrows As Integer
Global ratingValue() As Integer
Global reasonValue() As Integer
Global ratingObjects() As RatingObjectType
Global reasonObjects() As ReasonObjectsType
Global HasDepartmentDefinedShapes As Boolean

'ggf dann später alt: --> entfernen
Public diagramStep As Integer
Public diagramSteps() As String

Function ClearedRatingObjectType() As RatingObjectType
  ClearedRatingObjectType.description = ""
  ClearedRatingObjectType.insertCaption = ""
  ClearedRatingObjectType.lineVisible = False
  ClearedRatingObjectType.points = 0
  ClearedRatingObjectType.type = ""
End Function


Function ClearedReasonObjectsType() As ReasonObjectsType
  ClearedReasonObjectsType.code = ""
  ClearedReasonObjectsType.description = ""
  ClearedReasonObjectsType.visible = False
End Function


Function ClearedRatingType() As RatingType
  ClearedRatingType.codes = ""
  ClearedRatingType.department1 = ""
  ClearedRatingType.department2 = ""
  ClearedRatingType.description1 = ""
  ClearedRatingType.description2 = ""
  ClearedRatingType.points = 0
  ClearedRatingType.text = ""
  ClearedRatingType.type = ""
  ClearedRatingType.foundAtPosition = -1
End Function

Function ClearedDefinedShapeType() As DefinedShapeType
  ClearedDefinedShapeType.shapeName = ""
  ClearedDefinedShapeType.connectArd = 0
  ClearedDefinedShapeType.connectMfFrom = 0
  ClearedDefinedShapeType.connectMfTo = 0
  ClearedDefinedShapeType.doFormat = False
End Function


'####################################################################################################################################

Function AssignDepartmentInsertType(aDepartmentInsertType As DepartmentInsertType) As DepartmentInsertType
  AssignDepartmentInsertType.department = aDepartmentInsertType.department
  AssignDepartmentInsertType.description = aDepartmentInsertType.description
  AssignDepartmentInsertType.descriptionShort = aDepartmentInsertType.descriptionShort
  AssignDepartmentInsertType.insertStep = aDepartmentInsertType.insertStep
  AssignDepartmentInsertType.width = aDepartmentInsertType.width
  AssignDepartmentInsertType.height = aDepartmentInsertType.height
  AssignDepartmentInsertType.depth = aDepartmentInsertType.depth
  AssignDepartmentInsertType.score = aDepartmentInsertType.score
  AssignDepartmentInsertType.comment = aDepartmentInsertType.comment
  AssignDepartmentInsertType.backColor = aDepartmentInsertType.backColor
  AssignDepartmentInsertType.foreColor = aDepartmentInsertType.foreColor
  AssignDepartmentInsertType.allowDimensionChange = aDepartmentInsertType.allowDimensionChange
  AssignDepartmentInsertType.selected = aDepartmentInsertType.selected
  AssignDepartmentInsertType.sourceCellPosition = aDepartmentInsertType.sourceCellPosition
  AssignDepartmentInsertType.xPos = aDepartmentInsertType.xPos
  AssignDepartmentInsertType.ypos = aDepartmentInsertType.ypos
  AssignDepartmentInsertType.rotation = aDepartmentInsertType.rotation
  AssignDepartmentInsertType.definedShape = aDepartmentInsertType.definedShape
  
  
End Function

Function ClearedDepartmentInsertType() As DepartmentInsertType
  ClearedDepartmentInsertType.department = ""
  ClearedDepartmentInsertType.description = ""
  ClearedDepartmentInsertType.descriptionShort = ""
  ClearedDepartmentInsertType.insertStep = 0
  ClearedDepartmentInsertType.width = 0
  ClearedDepartmentInsertType.height = 0
  ClearedDepartmentInsertType.depth = 0
  ClearedDepartmentInsertType.score = 0
  ClearedDepartmentInsertType.comment = ""
  ClearedDepartmentInsertType.backColor = xlNone
  ClearedDepartmentInsertType.foreColor = xlNone
  ClearedDepartmentInsertType.allowDimensionChange = False
  ClearedDepartmentInsertType.selected = True
  ClearedDepartmentInsertType.sourceCellPosition.leftCell = 0
  ClearedDepartmentInsertType.sourceCellPosition.topCell = 0
  ClearedDepartmentInsertType.xPos = 0
  ClearedDepartmentInsertType.ypos = 0
  ClearedDepartmentInsertType.rotation = 0
  ClearedDepartmentInsertType.definedShape = ClearedDefinedShapeType
  
  
End Function

Function GetDepartmentInsertTypeByDepartmentCode(departmentCode As String) As DepartmentInsertType
Dim i As Integer

  GetDepartmentInsertTypeByDepartmentCode = ClearedDepartmentInsertType
  
  For i = 1 To UBound(ArApp.departments)
    If ArApp.departments(i).department = departmentCode Then
      'Debug.Print ArApp.departments(i).department, ArApp.departments(i).depth
      GetDepartmentInsertTypeByDepartmentCode = ArApp.departments(i)
      Exit Function
    End If
  Next
  
End Function


Function DepartmentCreateVariableString(variableString As String, department As DepartmentInsertType) As String
Dim result As String

  result = variableString

  result = Replace(result, "{{V1}}", department.department)
  result = Replace(result, "{{V2}}", department.description)
  result = Replace(result, "{{V3}}", department.descriptionShort)
  result = Replace(result, "{{V4}}", Format(department.width, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")))
  result = Replace(result, "{{V5}}", Format(department.height, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")))
  result = Replace(result, "{{V6}}", Format(department.depth, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")))
  result = Replace(result, "{{V45}}", Format(department.width * department.height, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_area", "0")))
  result = Replace(result, "{{SD1}}", ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", ""))
  
  DepartmentCreateVariableString = result

End Function

Function DepartmentCreateAlternativeText(dit As DepartmentInsertType) As String
Dim result As String
Dim s As String

  result = Trim(dit.department)
  
  s = Trim(dit.description)
  If s <> "" Then result = result & " " & s
       
  s = Trim(dit.descriptionShort)
  If s <> "" Then result = result & vbNewLine & s
  
  If dit.width <> 0 And dit.height <> 0 Then
    result = result & vbNewLine & Format(dit.width, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")) & " " & ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "") & " x " _
        & Format(dit.height, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")) & " " & ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "") & " " _
        & vbNewLine & Format(dit.width * dit.height, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")) & " " & ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "") & "²"
  End If
  
  DepartmentCreateAlternativeText = result
End Function


Function GetDepartmentByName(department As String) As DepartmentInsertType
Dim i As Integer

  GetDepartmentByName = ClearedDepartmentInsertType
  For i = 1 To DepartmentsCount
    If departments(i).department = department Then
      GetDepartmentByName = departments(i)
      Exit For
    End If
  Next
  
End Function


Function DepartmentInsertListMaxSteps() As Integer
Dim i As Integer
Dim m As Integer

On Error GoTo DepartmentInsertListMaxSteps_Err
 
  m = 0
  For i = 1 To UBound(departmentInsertList)
    If departmentInsertList(i).insertStep > m Then m = departmentInsertList(i).insertStep
  Next
  
  DepartmentInsertListMaxSteps = m
  Exit Function
  
DepartmentInsertListMaxSteps_Err:
  DepartmentInsertListMaxSteps = 0
  
End Function

Function GetSpecialShapeType(shp As Shape) As SpecialShapeType
Dim h As Double
Dim w As Double

  If shp Is Nothing Then
    GetSpecialShapeType.ID = 0
    GetSpecialShapeType.name = Translate("keines ausgewählt")
    GetSpecialShapeType.comments = ""
    GetSpecialShapeType.title = ""
    GetSpecialShapeType.typeName = ""
    Exit Function
  End If
  
  GetSpecialShapeType.ID = shp.ID
  GetSpecialShapeType.name = shp.name
  GetSpecialShapeType.comments = shp.alternativeText
  GetSpecialShapeType.title = GetShapeText(shp)
  GetSpecialShapeType.typeName = typeName(Selection)
  If typeName(Selection) = "Line" Then
    GetSpecialShapeType.width = -1
    GetSpecialShapeType.area = -1
    h = ConvertPixelToLengthUnit(shp.Line.Weight)
  Else
    w = ConvertPixelToLengthUnit(shp.width)
    h = ConvertPixelToLengthUnit(shp.height)
    GetSpecialShapeType.width = w
    GetSpecialShapeType.area = w * h
  End If
  
  GetSpecialShapeType.height = h
End Function

Function LicenseIsValid(licenseStr As String) As Boolean
  LicenseIsValid = True
End Function

Function LicenseGetName(licenseStr As String) As String
  LicenseGetName = "Name"
End Function

Private Function CalcRatingCodeFromFactors(value As Double, factorA As Double, factorE As Double, factorI As Double, factorO As Double) As String
  CalcRatingCodeFromFactors = ""
  If (value >= factorA) Then
    CalcRatingCodeFromFactors = "A"
  ElseIf (value >= factorE) And (value < factorA) Then
    CalcRatingCodeFromFactors = "E"
  ElseIf (value >= factorI) And (value < factorE) Then
    CalcRatingCodeFromFactors = "I"
  ElseIf (value >= factorO) And (value < factorI) Then
    CalcRatingCodeFromFactors = "O"
  Else
    CalcRatingCodeFromFactors = "U"
  End If
End Function


Function ConvertLengthUnitToPixel(lengthUnit As Double) As Double
  'ConvertLengthUnitToPixel = lengthUnit
  ConvertLengthUnitToPixel = 0
  If ShapeExists(ActiveSheet.name, "DiagramLengthScale") = True Then
    ConvertLengthUnitToPixel = lengthUnit * ActiveSheet.Shapes("DiagramLengthScale").width / ReadWorkbookNameAsDouble(SHEET_INPUT, "diagram_length_scale", 0)
  End If
End Function


Function ConvertPixelToLengthUnit(px As Double, Optional sheetName As String = "") As Double
  ConvertPixelToLengthUnit = 0
  If sheetName = "" Then sheetName = ActiveSheet.name
  If ShapeExists(sheetName, "DiagramLengthScale") = True Then
    ConvertPixelToLengthUnit = px / Sheets(sheetName).Shapes("DiagramLengthScale").width * ReadWorkbookNameAsDouble(SHEET_INPUT, "diagram_length_scale", 0)
  End If
End Function

Function GetSelectedShape() As Shape
Dim oShapes As ShapeRange
  
  Set GetSelectedShape = Nothing
  
On Error GoTo GetSelectedShape_Err

  
  'If (typeName(Selection) = "Rectangle" Or typeName(Selection) = "Line" Or typeName(Selection) = "Drawing") Then
  
    Set oShapes = Selection.ShapeRange
    If oShapes.count <> 1 Then
    
      MsgBox "Selection is not a single shape" & CStr(oShapes.count)
      Exit Function
    End If

    Set GetSelectedShape = oShapes(1)
  'End If
  
  Exit Function
  
GetSelectedShape_Err:
  

End Function


Function GetSelectedShape2() As String
Dim oShapes As ShapeRange
  
On Error GoTo GetSelectedShape2_Err
   
  GetSelectedShape2 = ""
  Set oShapes = Selection.ShapeRange
  GetSelectedShape2 = oShapes(1).name
  
  Exit Function
  
GetSelectedShape2_Err:

End Function

Function GetShapeText(shp As Shape) As String
On Error GoTo GetShapeText_Err

  GetShapeText = shp.TextFrame2.TextRange.Characters.text

  Exit Function
  
GetShapeText_Err:
  GetShapeText = ""

End Function

Sub SetShapeText(shp As Shape, txt As String)
On Error GoTo SetShapeText_Err

  shp.TextFrame2.TextRange.Characters.text = txt

  Exit Sub
  
SetShapeText_Err:

End Sub

Sub Textbox_SetReadOnly(aTextbox As MSForms.TextBox, value As Boolean)
  aTextbox.Locked = value
  If value = True Then
    aTextbox.BorderColor = &H8000000B
    aTextbox.foreColor = &H80000011
  Else
    aTextbox.BorderColor = &H8000000A
    aTextbox.foreColor = &H80000008
  End If
End Sub

Function RoundValueToStr(d As Double) As String
Dim s As String
  s = GetNumberFormatFromWorkbookName(SHEET_INPUT, "diagram_length_scale")
  
  If s <> "General" Then
    RoundValueToStr = Format(d, s)
  Else
    RoundValueToStr = CStr(d)
  End If
  
End Function

Function ShapeNodeCount(shp As Shape, connectorNumber As Integer) As Integer
Dim result As Integer
Dim nodesCount As Integer
'  nodesCount = 4
'
'  result = connectorNumber
'  If shp.type = msoFreeform Or shp.type = msoAutoShape Then
'    If shp.Nodes.count > 0 Then nodesCount = shp.Nodes.count - 1
'    If connectorNumber > shp.Nodes.count Then result = nodesCount
'  End If
'
'  If connectorNumber = 0 Then result = nodesCount
'  If result < 0 Then result = 1

  
  result = connectorNumber
  If result = 0 Then result = 9
  If result > shp.Nodes.count Then result = shp.Nodes.count
  
  
  ShapeNodeCount = result
End Function


Sub BubbleSortArray(arr As Variant)
  Dim i As Long
  Dim j As Long
  Dim temp As Variant
  Dim swapped As Boolean
  Dim lowerBound As Long
  Dim upperBound As Long

  On Error Resume Next
  lowerBound = LBound(arr)
  upperBound = UBound(arr)
  On Error GoTo 0

  If IsEmpty(arr) Then Exit Sub 'Leeres Array

  For i = lowerBound To upperBound - 1
    swapped = False
    For j = lowerBound To upperBound - i - 1
      If arr(j) > arr(j + 1) Then
        temp = arr(j)
        arr(j) = arr(j + 1)
        arr(j + 1) = temp
        swapped = True
      End If
    Next j
    If Not swapped Then Exit For 'Keine Vertauschungen mehr, Array ist sortiert
  Next i
End Sub



Sub ListboxSelectAll(lb As MSForms.ListBox, doSelect As Boolean)
Dim i As Integer
  For i = 0 To lb.ListCount - 1
    lb.selected(i) = doSelect
  Next
End Sub


Function ArExistsLengthScale(Optional sheetName As String = "", Optional showMessage As Boolean) As Boolean
Dim sn As String
Dim result As Boolean

  If sheetName = "" Then
    sn = ActiveSheet.name
  ElseIf LCase(sheetName) = LCase(SHEET_INPUT) Then
    ArExistsLengthScale = False
    Exit Function
  Else
    sn = sheetName
  End If
  
  result = ShapeExists(sn, "DiagramLengthScale")
  If result = False And showMessage = True Then
    Call ShowMsgBox("Attention", "LengthScaleNotFound1", "LengthScaleNotFound2", "ok")
  End If
  
  ArExistsLengthScale = result
End Function




Sub QuicksortStringArray(ByRef arr As Variant)
Dim lowerBound As Long
Dim upperBound As Long
    
  On Error Resume Next
    
    ' Überprüfen, ob das Array existiert und Elemente enthält
    If Not IsArray(arr) Then Exit Sub
    
    lowerBound = LBound(arr)
    upperBound = UBound(arr)
    On Error GoTo 0
    
    If upperBound < lowerBound Then Exit Sub ' Array ist leer oder hat nur ein Element
    
    Call QuickSort(arr, lowerBound, upperBound)
End Sub


Private Sub QuickSort(ByRef arr As Variant, ByVal left As Long, ByVal right As Long)
Dim pivot As String
Dim i As Long
Dim j As Long
Dim temp As String
    
  i = left
  j = right
  
  pivot = arr((left + right) \ 2)
  
  Do While i <= j
    Do While arr(i) < pivot
      i = i + 1
    Loop
    Do While arr(j) > pivot
      j = j - 1
    Loop
    
    If i <= j Then
      temp = arr(i)
      arr(i) = arr(j)
      arr(j) = temp
      i = i + 1
      j = j - 1
    End If
  Loop
  
  If left < j Then
    Call QuickSort(arr, left, j)
  End If
  
  If i < right Then
    Call QuickSort(arr, i, right)
  End If
End Sub


Sub ArStoreValueToAlternativeText(shp As Shape, section As String, valueNew As String)
Dim value As String

On Error GoTo ArStoreValueToAlternativeText_Err

  value = ArReadValueFromAlternativeText(shp, section)
  If value = "" Then
    shp.alternativeText = shp.alternativeText & vbNewLine & "{{" & section & ":" & valueNew & "}}"
  Else
    shp.alternativeText = Replace(shp.alternativeText, "{{" & section & ":" & value, "{{" & section & ":" & valueNew)
  End If

ArStoreValueToAlternativeText_Err:

End Sub

Sub ArRemoveSectionFromAlternativeText(shp As Shape, section As String)
Dim value As String

On Error GoTo ArRemoveSectionFromAlternativeText_Err

  value = ArReadValueFromAlternativeText(shp, section)
  If value <> "" Then
    shp.alternativeText = Replace(shp.alternativeText, "{{" & section & ":" & value & "}}", "")
  End If

ArRemoveSectionFromAlternativeText_Err:

End Sub



Function ArReadValueFromAlternativeText(shp As Shape, section As String) As String
Dim text As String
Dim pStart As Long
Dim pEnd As Long
Dim s As String
Dim result As String

On Error GoTo ArReadValueFromAlternativeText_Err

  result = ""
  text = shp.alternativeText
  
  'ist section bereits vorhanden
  pStart = InStr(text, "{{" & section & ":")
  If pStart > 0 Then
    'suchen nach Ende
    s = right$(text, Len(text) - pStart - Len(section) - 2)
    pEnd = InStr(s, "}}")
    If pEnd > 0 Then
      result = left$(s, pEnd - 1)
    End If
  End If
  ArReadValueFromAlternativeText = result

  Exit Function
  
ArReadValueFromAlternativeText_Err:
  ArReadValueFromAlternativeText = ""
End Function


Function GetDefinedShapeTypeFromString(s As String) As DefinedShapeType
Dim arr() As String
Dim sheetName As String
Dim shapeName As String
Dim connectorStr As String

On Error GoTo GetDefinedShapeTypeFromString_Err

  GetDefinedShapeTypeFromString = ClearedDefinedShapeType
  
  arr = Split(s, SHEETNAME_SEPARATOR)
  
  

  If UBound(arr) = 2 Then 'alle 3 Werte sind vorhanden, ok
    sheetName = Trim(arr(0))
    shapeName = Trim(arr(1))
    connectorStr = Trim(arr(2))
    
    If ShapeExists(sheetName, shapeName) = True Then 'gibt es die Tabelle und das Shape?
      GetDefinedShapeTypeFromString.shapeName = shapeName
      GetDefinedShapeTypeFromString.sheetName = sheetName
      arr = Split(connectorStr, CONNECTOR_SEPARATOR)
      If UBound(arr) >= 2 Then 'alle 3 oder 4 Werte sind vorhanden, ok
        GetDefinedShapeTypeFromString.connectArd = ToNumber(arr(0))
        GetDefinedShapeTypeFromString.connectMfFrom = ToNumber(arr(1))
        GetDefinedShapeTypeFromString.connectMfTo = ToNumber(arr(2))
        GetDefinedShapeTypeFromString.doFormat = False
        If UBound(arr) = 3 And UCase(arr(3)) = "F" Then GetDefinedShapeTypeFromString.doFormat = True
      End If
    End If
    
  End If
  
  
  Exit Function
  
GetDefinedShapeTypeFromString_Err:

End Function




