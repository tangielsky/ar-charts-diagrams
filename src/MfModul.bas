Attribute VB_Name = "MfModul"
Option Explicit
Option Private Module

Global Const arHighlightColor = 255


Global mfDepartmentslist() As String
Global mfMatrixFlow() As Double
Global mfMatrixDistance() As Double

Dim flowMax As Double
Dim flowMin As Double
Dim rowStart As Integer
Dim sheetFlow As String
Dim ColumnFrom As Integer
Dim ColumnTo As Integer
Dim columnFlow As Integer
Dim titleFrom As String





Private Function MfFindStartRow(sheetName As String, column As Integer, caption As String) As Integer
Dim result As String
Dim r As Integer

On Error GoTo MfFindStartRow_Err

  result = 0
  r = 0
  Do
    r = r + 1
    If Sheets(sheetName).Cells(r, column) = caption Then result = r + 1
  Loop Until r > 100 Or Sheets(sheetName).Cells(r, column) = caption
  
  MfFindStartRow = result
  Exit Function
  
MfFindStartRow_Err:
  MfFindStartRow = 0
  
End Function

Private Function GetColumnIndex(columnStr As String) As Integer
On Error GoTo GetColumnIndex_Err
  
  GetColumnIndex = Columns(columnStr).column
  Exit Function

GetColumnIndex_Err:
  GetColumnIndex = 0
End Function


Function MfCheckSetup(Optional showWaringDialog As Boolean = True) As Boolean
Dim r As Long

On Error GoTo MfCheckSetup_Err

  MfCheckSetup = False

  sheetFlow = ReadWorkbookName(SHEET_INPUT, "flow_sheetname", "")
  If sheetFlow = "" Then Exit Function
  
  If SheetExists(sheetFlow) = False Then
    If showWaringDialog = True Then Call ShowMsgBox("Attention", "SheetNotFound", "*" & sheetFlow, "ok", , , PlusActionEnum.MfSheetnameMissing)
    Exit Function
  End If
  
  ColumnFrom = GetColumnIndex(ReadWorkbookName(SHEET_INPUT, "flow_from_column", ""))
  If ColumnFrom = 0 Then
    If showWaringDialog = True Then Call ShowMsgBox("Attention", "ColumnNotFound", "*" & ReadWorkbookName(SHEET_INPUT, "flow_from_column", ""), "ok", , , PlusActionEnum.MfFromColumnMissing)
    Exit Function
  End If
  
  ColumnTo = GetColumnIndex(ReadWorkbookName(SHEET_INPUT, "flow_to_column", ""))
  If ColumnTo = 0 Then
    If showWaringDialog = True Then Call ShowMsgBox("Attention", "ColumnNotFound", "*" & ReadWorkbookName(SHEET_INPUT, "flow_to_column", ""), "ok", , , PlusActionEnum.MfToColumnMissing)
    Exit Function
  End If
  
  columnFlow = GetColumnIndex(ReadWorkbookName(SHEET_INPUT, "flow_flow_column", ""))
  If columnFlow = 0 Then
    If showWaringDialog = True Then Call ShowMsgBox("Attention", "ColumnNotFound", "*" & ReadWorkbookName(SHEET_INPUT, "flow_flow_column", ""), "ok", , , PlusActionEnum.MfFlowColumnMissing)
    Exit Function
  End If
  
  titleFrom = ReadWorkbookName(SHEET_INPUT, "flow_from_caption", "")
  
  If titleFrom = "" Then
    rowStart = 1
  Else
    rowStart = MfFindStartRow(sheetFlow, ColumnFrom, titleFrom)
    If rowStart = 0 Then
      If showWaringDialog = True Then Call ShowMsgBox("Attention", "MfFromTitleNotFound", "*" & titleFrom, "ok", , , PlusActionEnum.MfFlowTitleMissing)
      Exit Function
    End If
  End If


  MfCheckSetup = True
  
MfCheckSetup_Err:

End Function

Private Function ArGetDepartmentIndex(department As String) As Integer
Dim i As Integer
  
On Error GoTo ArGetDepartmentIndex_Err

  ArGetDepartmentIndex = 0
  
  For i = 1 To DepartmentsCount
    If UCase(ArApp.departments(i).department) = UCase(department) Then
      ArGetDepartmentIndex = i
      Exit Function
    End If
  Next
  
ArGetDepartmentIndex_Err:

End Function

Private Function MfMatrixEmpty() As Boolean
'wird aktuell nicht verwendet
Dim i As Long

On Error GoTo MfMatrixEmpty_Err

  i = UBound(mfMatrixFlow, 1)
  MfMatrixEmpty = False
  Exit Function
  
MfMatrixEmpty_Err:
  MfMatrixEmpty = True
End Function


Function MfUpdateMatrixFlow(Optional useArcData As Boolean = False) As Boolean
Dim r As Long
Dim i As Integer
Dim j As Integer
Dim flowValue As Double
Dim indexFrom As Integer
Dim indexTo As Integer

  
On Error GoTo MfUpdateMatrixFlow_Err
  
  MfUpdateMatrixFlow = False
  
  If useArcData = False Then
    If MfCheckSetup(False) = False Then Exit Function
  End If
  
  'Achtung Basis ist hier die Departmentslist nicht die MfDepartmentslist!
  
  Call ReadDepartmentObjects
  
  ReDim mfMatrixFlow(DepartmentsCount, DepartmentsCount)
  For i = 1 To DepartmentsCount
    For j = 1 To DepartmentsCount
      mfMatrixFlow(i, j) = 0
    Next
  Next
  
  flowMax = 0
  flowMin = -1
  
  If useArcData = False Then
    'Materialflussdaten einlesen
    r = rowStart
    Do
      indexFrom = ArGetDepartmentIndex(Sheets(sheetFlow).Cells(r, ColumnFrom))
      indexTo = ArGetDepartmentIndex(Sheets(sheetFlow).Cells(r, ColumnTo))
      
      If indexFrom > 0 And indexTo > 0 Then
        flowValue = ToNumber(Sheets(sheetFlow).Cells(r, columnFlow))
        mfMatrixFlow(indexFrom, indexTo) = flowValue
        
        If flowValue > flowMax Then flowMax = flowValue
        If flowValue < flowMin Or flowMin = -1 Then flowMin = flowValue
      End If
      
      r = r + 1
    Loop Until Sheets(sheetFlow).Cells(r, ColumnFrom) = ""
  Else
  
    'ARC Daten umwandeln in Materialfluss
    Call UpdateAllRatingEvaluations
    For i = 1 To DepartmentsCount
      For j = i + 1 To DepartmentsCount
        mfMatrixFlow(i, j) = GetRatingByDepartments(ArApp.departments(i).department, ArApp.departments(j).department).points
        If mfMatrixFlow(i, j) > flowMax Then flowMax = mfMatrixFlow(i, j)
        If mfMatrixFlow(i, j) < flowMin Or flowMin = -1 Then flowMin = mfMatrixFlow(i, j)
      Next
    Next
  
  End If
  
  
 
'  Debug.Print "Matrix fertig: ", flowMin, flowMax
'  For i = 1 To DepartmentsCount
'    For j = 1 To DepartmentsCount
'      Debug.Print mfMatrixFlow(i, j) & ", ";
'    Next
'    Debug.Print
'  Next
  
  MfUpdateMatrixFlow = True
  
MfUpdateMatrixFlow_Err:

End Function


Private Function MfUpdateMatrixDistance(Optional sheetName As String = "") As Boolean
Dim i As Integer
Dim j As Integer
Dim method As String
'Dim shp1 As Shape
'Dim shp2 As Shape
Dim shp1 As DepartmentPositionType
Dim shp2 As DepartmentPositionType


On Error GoTo MfUpdateMatrixDistance_Err

  MfUpdateMatrixDistance = False
  If sheetName = "" Then sheetName = ActiveSheet.name
  
  If SheetExists(sheetName) = False Then Exit Function

  method = UCase(ReadWorkbookName(SHEET_INPUT, "diagram_length_calc_method", "0"))


  'Achtung Basis ist hier die Departmentslist nicht die MfDepartmentslist!
  
  'TRUE einmalig vorhandene Arbeitsplatzformen einlesen (zur besseren Geschwindigkeit)
  Call ReadDepartmentObjects(True, sheetName)
  
  ReDim mfMatrixDistance(DepartmentsCount, DepartmentsCount)
  For i = 1 To DepartmentsCount
    For j = 1 To DepartmentsCount
      mfMatrixDistance(i, j) = 0
    Next
  Next
    
  For i = 1 To DepartmentsCount
    If ArApp.departments(i).currentShape.ShapeExists = True Then
      shp1 = ArApp.departments(i).currentShape
      For j = 1 To DepartmentsCount
        If ArApp.departments(j).currentShape.ShapeExists = True Then
          shp2 = ArApp.departments(j).currentShape
          If method = "1" Then '1 = Manhatten
            mfMatrixDistance(i, j) = Abs((shp1.left + shp1.width / 2) - (shp2.left + shp2.width / 2)) + Abs((shp1.top + shp1.height / 2) - (shp2.top + shp2.height / 2))
          Else '0=Euklid
            mfMatrixDistance(i, j) = Sqr(WorksheetFunction.Power((shp1.left + shp1.width / 2) - (shp2.left + shp2.width / 2), 2) + WorksheetFunction.Power((shp1.top + shp1.height / 2) - (shp2.top + shp2.height / 2), 2))
          End If
        End If
      Next
    End If
  Next
  
'  Debug.Print "MatrixDistance fertig: "
'  For i = 1 To DepartmentsCount
'    For j = 1 To DepartmentsCount
'      Debug.Print mfMatrixDistance(i, j) & ", ";
'    Next
'    Debug.Print
'  Next
  
  MfUpdateMatrixDistance = True
  Exit Function
  
  
MfUpdateMatrixDistance_Err:
  MfUpdateMatrixDistance = False

End Function

Sub MfUpdateDepartmentslist(Optional showWaringDialogs As Boolean = True)
Dim i As Integer
Dim r As Integer
Dim found As Boolean

On Error GoTo MfUpdateDepartmentslist_Err

  ReDim mfDepartmentslist(0)
  
  If MfCheckSetup(showWaringDialogs) = False Then Exit Sub

  ReDim mfDepartmentslist(1)
  mfDepartmentslist(1) = Sheets(sheetFlow).Cells(rowStart, ColumnFrom)
  r = rowStart
  Do
    'neue Abteilung?
    found = False
    For i = 1 To UBound(mfDepartmentslist)
      If mfDepartmentslist(i) = Sheets(sheetFlow).Cells(r, ColumnFrom) Then
        found = True
        Exit For
      End If
    Next
    
    If found = False Then
      ReDim Preserve mfDepartmentslist(UBound(mfDepartmentslist) + 1)
      mfDepartmentslist(UBound(mfDepartmentslist)) = Sheets(sheetFlow).Cells(r, ColumnFrom)
    End If
      
    found = False
    For i = 1 To UBound(mfDepartmentslist)
      If mfDepartmentslist(i) = Sheets(sheetFlow).Cells(r, ColumnTo) Then
        found = True
        Exit For
      End If
    Next
    
    If found = False Then
      ReDim Preserve mfDepartmentslist(UBound(mfDepartmentslist) + 1)
      mfDepartmentslist(UBound(mfDepartmentslist)) = Sheets(sheetFlow).Cells(r, ColumnTo)
    End If
  
    r = r + 1
  Loop Until Sheets(sheetFlow).Cells(r, ColumnFrom) = ""

MfUpdateDepartmentslist_Err:

End Sub



Sub MfDrawArrows()
Dim i As Integer
Dim j As Integer
Dim useColor As Boolean
Dim s As String
Dim connectorType As msoConnectorType
Dim connectorNumber As Integer
Dim connectorNumber2 As Integer
Dim dep1 As DepartmentInsertType
Dim dep2 As DepartmentInsertType
Dim connect1 As Integer
Dim connect2 As Integer

 
On Error GoTo MfDrawArrows_Err

  If MfCheckSetup = False Then Exit Sub
  If MfUpdateMatrixFlow = False Then Exit Sub
  
  If ShapeExists(SHEET_INPUT, "FlowArrowMin") = False Or ShapeExists(SHEET_INPUT, "FlowArrowMax") = False Then Exit Sub
  
  
  Application.Cursor = xlWait
  Application.ScreenUpdating = False
  
  Call MfDeleteArrows
  
  
  s = ReadWorkbookName(SHEET_INPUT, "flow_connector", "0")
  If s = "1" Then
    connectorType = msoConnectorCurve
  ElseIf s = "2" Then
    connectorType = msoConnectorElbow
  Else
    connectorType = msoConnectorStraight
  End If
  
  connectorNumber = CInt(ReadWorkbookNameAsDouble(SHEET_INPUT, "mf_department_connectornode", 0))
  connectorNumber2 = CInt(ReadWorkbookNameAsDouble(SHEET_INPUT, "mf_department_connectornode2", 0))
  
  s = ReadWorkbookName(SHEET_INPUT, "flow_arrow_usecolor", "0")
  If s = "1" Then
    useColor = True
  Else
    useColor = False
  End If
  
  Call ReadDepartmentObjects(True, ActiveSheet.name)
  'Fluss zeichnen
  
  If HasDepartmentDefinedShapes = True Then
    'MIT Abfragen auf DefinedShapes
    For i = 1 To DepartmentsCount
      For j = 1 To DepartmentsCount
        If mfMatrixFlow(i, j) > 0 Then
          If ArApp.departments(i).currentShape.ShapeExists = True And ArApp.departments(j).currentShape.ShapeExists = True Then
            
            If ArApp.departments(i).definedShape.shapeName <> "" Then
              connect1 = ArApp.departments(i).definedShape.connectMfFrom
            Else
              connect1 = connectorNumber
            End If
            
            If ArApp.departments(j).definedShape.shapeName <> "" Then
              connect2 = ArApp.departments(j).definedShape.connectMfTo
            Else
              connect2 = connectorNumber2
            End If
            
            Call MfDrawArrow(ArApp.departments(i).department, ArApp.departments(j).department, mfMatrixFlow(i, j), useColor, connectorType, connect1, connect2, False)
            DoEvents
          End If
        End If
      Next
    Next
  Else
    'Standard Fluss, ohne Abfragen auf DefinedShapes
    For i = 1 To DepartmentsCount
      For j = 1 To DepartmentsCount
        If mfMatrixFlow(i, j) > 0 Then
          If ArApp.departments(i).currentShape.ShapeExists = True And ArApp.departments(j).currentShape.ShapeExists = True Then
            Call MfDrawArrow(ArApp.departments(i).department, ArApp.departments(j).department, mfMatrixFlow(i, j), useColor, connectorType, connectorNumber, connectorNumber2, False)
            DoEvents
          End If
        End If
      Next
    Next
  End If

  'Arbeitsplätze in den Vordergrund bringen
  For i = 1 To DepartmentsCount
    If ArApp.departments(i).currentShape.ShapeExists = True Then
      ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department)).ZOrder msoBringToFront
    End If
  Next
  
  Call MfCalcScore(False)
  
MfDrawArrows_Err:
  Application.Cursor = xlDefault
  Application.ScreenUpdating = True

End Sub



Sub MfDeleteArrows()
Dim shp As Shape
Dim s As Variant

On Error Resume Next

  For Each s In ActiveSheet.Shapes
    Set shp = s
    If left$(shp.name, Len(PREFIX_MATERIALFLOW)) = PREFIX_MATERIALFLOW Then shp.Delete
  Next
  
End Sub



Sub MfDrawArrow(shapeFrom As String, shapeTo As String, flow As Double, useColor As Boolean, connectorType As msoConnectorType, connectorNumber As Integer, connectorNumber2 As Integer, Optional checkExistingShapes As Boolean = True)
Dim shp As Shape
Dim shpMin As Shape
Dim shpMax As Shape
Dim t As Double
Dim arrowColor As Long
Dim cn As Integer

On Error GoTo MfDrawArrow_Err

  If checkExistingShapes = True Then
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(shapeFrom)) = False Or ShapeExists(ActiveSheet.name, GetDepartmentShapename(shapeTo)) = False Then Exit Sub
  
    If ShapeExists(SHEET_INPUT, "FlowArrowMin") = False Or ShapeExists(SHEET_INPUT, "FlowArrowMax") = False Then Exit Sub
  End If
    
    
  Set shpMin = Sheets(SHEET_INPUT).Shapes("FlowArrowMin")
  Set shpMax = Sheets(SHEET_INPUT).Shapes("FlowArrowMax")
      
      
      
  Set shp = ActiveSheet.Shapes.AddConnector(connectorType, 0, 0, 100, 100)
  shp.name = PREFIX_MATERIALFLOW & shapeFrom & "-" & shapeTo
      
  'shp.alternativeText = shapeFrom & "->" & shapeTo & ": " & flow
  shp.alternativeText = shapeFrom & ChrW$(8594) & shapeTo & ": " & flow
  
  
  shp.ConnectorFormat.BeginConnect ActiveSheet.Shapes(GetDepartmentShapename(shapeFrom)), ShapeNodeCount(ActiveSheet.Shapes(GetDepartmentShapename(shapeFrom)), connectorNumber)
  shp.ConnectorFormat.EndConnect ActiveSheet.Shapes(GetDepartmentShapename(shapeTo)), ShapeNodeCount(ActiveSheet.Shapes(GetDepartmentShapename(shapeTo)), connectorNumber2)
  Sheets(SHEET_INPUT).Shapes("FlowArrowMax").PickUp
  shp.Apply
  
  'Pfeildicke
  t = (shpMax.Line.Weight - shpMin.Line.Weight) / (flowMax - flowMin) * flow + shpMin.Line.Weight
  shp.Line.Weight = t
  
  'Pfeilfarbe
  If useColor = True Then
    If flow < flowMax * Sheets(SHEET_INPUT).Range("flow_arrow_percent_min") Then
      arrowColor = Sheets(SHEET_INPUT).Range("flow_arrow_color_min").Interior.Color
    ElseIf flow >= flowMax * Sheets(SHEET_INPUT).Range("flow_arrow_percent_mid") Then
      arrowColor = Sheets(SHEET_INPUT).Range("flow_arrow_color_max").Interior.Color
    Else
      arrowColor = Sheets(SHEET_INPUT).Range("flow_arrow_color_mid").Interior.Color
    End If
    shp.Line.foreColor.RGB = arrowColor
  End If
 

  Exit Sub
  
MfDrawArrow_Err:
  ConsoleLog ("Error: " & shapeFrom & " --> " & shapeTo & " = " & flow)
End Sub


Sub MfCalcScore(Optional sheetName As String = "", Optional showHourglass As Boolean = True)
Dim method As String
Dim score As Double
Dim distance As Double
Dim shp1 As Shape
Dim shp2 As Shape
Dim p As Double
Dim r As Integer
Dim i As Integer
Dim j As Integer

On Error GoTo MfCalcScore_Err

  If MfCheckSetup = False Then Exit Sub
  If MfUpdateMatrixFlow = False Then Exit Sub
  
  If showHourglass = True Then
    Application.Cursor = xlWait
  End If
  
  If sheetName = "" Then sheetName = ActiveSheet.name
  'Debug.Print sheetName
  
  score = 0

  Call MfUpdateMatrixDistance(sheetName)

  'Debug.Print "Matrix", DepartmentsCount
  For i = 1 To DepartmentsCount
    For j = 1 To DepartmentsCount
      If mfMatrixFlow(i, j) > 0 And mfMatrixDistance(i, j) > 0 Then score = score + mfMatrixDistance(i, j) * mfMatrixFlow(i, j)
    Next
  Next
  
  Call WriteWorkbookNameAsVariant(ActiveSheet.name, "mf_score", score)
  Call WriteWorkbookNameAsVariant(ActiveSheet.name, "mf_length", ConvertPixelToLengthUnit(score))
  'ConsoleLog "Score:" & CStr(score)
  
  
MfCalcScore_Err:

  If showHourglass = True Then
    Application.Cursor = xlDefault
  End If
  
End Sub




Sub MfExportList(sourceSheetName As String, destinationSheetName As String, startCell As CellPositionType)
Dim i As Integer
Dim j As Integer
Dim sh As Worksheet
Dim value As Double
Dim r As Long


On Error GoTo MfExportList_Err

  If MfCheckSetup = False Then Exit Sub
  If MfUpdateMatrixFlow = False Then Exit Sub
  
  If SheetExists(sourceSheetName) = False Then Exit Sub
  If SheetExists(destinationSheetName) = False Then Exit Sub
  
  
  'Call MfUpdateMatrixDistance(sourceSheetName)
  Call MfCalcScore(sourceSheetName)
  
  Set sh = Sheets(destinationSheetName)

  r = 0
  sh.Cells(startCell.topCell, startCell.leftCell + 0) = Translate("VonListe")
  sh.Cells(startCell.topCell, startCell.leftCell + 1) = Translate("NachListe")
  sh.Cells(startCell.topCell, startCell.leftCell + 2) = Translate("Entfernung") & " [pixel]"
  sh.Cells(startCell.topCell, startCell.leftCell + 3) = Translate("Entfernung") & " [" & ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "") & "]"
  sh.Cells(startCell.topCell, startCell.leftCell + 4) = Translate("Fluss")
  'sh.Cells(startCell.topCell, startCell.leftCell + 5) = Translate("Entfernung") & " [pixel] * " & Translate("Fluss")
  'sh.Cells(startCell.topCell, startCell.leftCell + 6) = Translate("Entfernung") & " [" & ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "") & "] * " & Translate("Fluss")
  
  
  For i = 1 To DepartmentsCount
    For j = 1 To DepartmentsCount
      If ArApp.departments(i).department <> ArApp.departments(j).department Then
        r = r + 1
        sh.Cells(startCell.topCell + r, startCell.leftCell + 0) = ArApp.departments(i).department
        sh.Cells(startCell.topCell + r, startCell.leftCell + 1) = ArApp.departments(j).department
        sh.Cells(startCell.topCell + r, startCell.leftCell + 2) = mfMatrixDistance(i, j)
        sh.Cells(startCell.topCell + r, startCell.leftCell + 3) = ConvertPixelToLengthUnit(mfMatrixDistance(i, j), sourceSheetName)
        sh.Cells(startCell.topCell + r, startCell.leftCell + 4) = mfMatrixFlow(i, j)
        'sh.Cells(startCell.topCell + r, startCell.leftCell + 5) = mfMatrixDistance(i, j) * mfMatrixFlow(i, j)
        'sh.Cells(startCell.topCell + r, startCell.leftCell + 6) = ConvertPixelToLengthUnit(mfMatrixDistance(i, j), sourceSheetName) * mfMatrixFlow(i, j)
      End If
    Next
  Next
  
  
MfExportList_Err:

End Sub



Sub MfExportDepartmentsToArc()
Dim i As Integer
Dim j As Integer
Dim found As Boolean

On Error GoTo MfExportDepartmentsToArc_Err

  If QuestionDlg("MfExportDepartmentsToArc", "MfExportDepartmentsToArc1", "MfExportDepartmentsToArc2") = False Then Exit Sub
  
 
  Call ReadDepartmentObjects
  Call MfUpdateDepartmentslist
  
  j = 0
  For i = 1 To UBound(mfDepartmentslist)
    If ArAddDepartment(mfDepartmentslist(i)) = True Then j = j + 1
  Next
  
  If j > 0 Then
    Call ShowMsgBox("Information", "MfExportDepartmentsToArc3", "*" & CStr(j) & " " & Translate("Arbeitsplätze"), "ok")
  End If


MfExportDepartmentsToArc_Err:

End Sub



Sub MfCalcMaterialflowScorePerDepartment()
Dim i As Integer
Dim r As Integer

On Error GoTo MfCalcMaterialflowScorePerDepartment_Err

  For i = 1 To UBound(mfDepartmentslist)
    departmentInsertList(i).score = 0
    r = rowStart
    Do
      If Sheets(sheetFlow).Cells(r, ColumnFrom) = departmentInsertList(i).department Or _
        Sheets(sheetFlow).Cells(r, ColumnTo) = departmentInsertList(i).department Then
        departmentInsertList(i).score = departmentInsertList(i).score + ToNumber(Sheets(sheetFlow).Cells(r, columnFlow))
      End If
        
      r = r + 1
    Loop Until Sheets(sheetFlow).Cells(r, ColumnFrom) = ""
      
  Next

MfCalcMaterialflowScorePerDepartment_Err:

End Sub


Sub InsertMfLegendShape(useColor As Boolean)
Dim shData As Worksheet
Dim shp As Shape
Dim i As Integer
Dim left As Double
Dim top As Double
Dim theight As Double
Dim twidth As Double
Dim lwidth As Double
Dim firstShape As Boolean
Dim shpName As String
Dim shpMax As Shape
Dim shpMin As Shape
Dim arrowNames(3) As String
Dim arrowFlow(3) As Double
Dim r As Long
Dim arrowColor As Long
Dim t As Double
Dim th As Double

On Error GoTo InsertMfLegendShape_Err
 
  If MfCheckSetup = False Then Exit Sub
  
  If ShapeExists(SHEET_INPUT, "FlowArrowMax") = True Then
    Set shpMax = Sheets(SHEET_INPUT).Shapes("FlowArrowMax")
  Else
    Exit Sub
  End If
  
  If ShapeExists(SHEET_INPUT, "FlowArrowMin") = True Then
    Set shpMin = Sheets(SHEET_INPUT).Shapes("FlowArrowMin")
  Else
    Exit Sub
  End If
  
  
  
 
  Call MfUpdateMatrixFlow
  
  shpName = "MaterialFlowLegend"
  
  theight = Sheets(SHEET_INPUT).Shapes("DiagramLegendText").height
  twidth = Sheets(SHEET_INPUT).Shapes("DiagramLegendText").width
  lwidth = 60
  
  
  arrowFlow(1) = flowMin
  arrowFlow(2) = flowMax / 2
  arrowFlow(3) = flowMax
  
  arrowNames(1) = Format(arrowFlow(1), "#,##0") & " - " & Translate("min") & " " & Translate("Fluss")
  arrowNames(2) = Format(arrowFlow(2), "#,##0") & " - " & Translate("med") & " " & Translate("Fluss")
  arrowNames(3) = Format(arrowFlow(3), "#,##0") & " - " & Translate("max") & " " & Translate("Fluss")
  
  
  left = ActiveCell.left
  top = ActiveCell.top
  Set shData = Sheets(SHEET_INPUT)
  
  firstShape = True
  
  For i = 1 To 3
      
    'Pfeildicke
    t = (shpMax.Line.Weight - shpMin.Line.Weight) / (flowMax - flowMin) * arrowFlow(i) + shpMin.Line.Weight
  
    th = theight
    If i > 1 Then
      If t > theight / 2 Then th = theight + t - theight / 2
      'Debug.Print th, theight, t
    End If
     
    top = top + th
  
    Set shp = ActiveSheet.Shapes.AddLine(left + lwidth, top + theight / 2, left, top + theight / 2)
    shpMax.PickUp
    shp.Apply
      
    shp.Line.Weight = t
      
    'Pfeilfarbe
    If useColor = True Then
      If arrowFlow(i) < flowMax * Sheets(SHEET_INPUT).Range("flow_arrow_percent_min") Then
        arrowColor = Sheets(SHEET_INPUT).Range("flow_arrow_color_min").Interior.Color
      ElseIf arrowFlow(i) >= flowMax * Sheets(SHEET_INPUT).Range("flow_arrow_percent_mid") Then
        arrowColor = Sheets(SHEET_INPUT).Range("flow_arrow_color_max").Interior.Color
      Else
        arrowColor = Sheets(SHEET_INPUT).Range("flow_arrow_color_mid").Interior.Color
      End If
      shp.Line.foreColor.RGB = arrowColor
    End If
      
      
      
      
      
    shp.Select firstShape
    If firstShape = True Then firstShape = False
    
    
    Set shp = ActiveSheet.Shapes.AddTextbox(msoTextOrientationHorizontal, left + lwidth * 1.1, top, twidth, theight)
    shp.TextFrame2.TextRange.Characters.text = arrowNames(i)
    Sheets(SHEET_INPUT).Shapes("DiagramLegendText").PickUp
    shp.Apply
    shp.Select firstShape
    If firstShape = True Then firstShape = False
     
    
  Next
  
  Selection.ShapeRange.Group.Select
  Selection.name = shpName

InsertMfLegendShape_Err:

End Sub


Sub ArHighlightDepartmentRelations(highlight As Boolean, shapeName As String, Optional activeSheetname As String = "")
Dim shp As Shape
Dim shpDepartment As Shape
Dim shpConnected As Shape
Dim found As Boolean
Dim isAlreadyHighlighted As Boolean

'On Error GoTo ArHighlightDepartmentRelations_Err

On Error Resume Next

  If activeSheetname = "" Then activeSheetname = ActiveSheet.name
  

  If shapeName = "*" Then
    'ausgewähltes Element ermitteln
    shapeName = GetSelectedShape2
    If shapeName = "" Then Exit Sub
  End If
  
  If ShapeExists(activeSheetname, shapeName) = False Then Exit Sub

  Set shpDepartment = Sheets(activeSheetname).Shapes(shapeName)
  
  For Each shp In Sheets(activeSheetname).Shapes
    If shp.name <> shapeName Then
     found = False
     If shp.ConnectorFormat.Parent.Connector Then
       If shp.ConnectorFormat.BeginConnected Then
         Set shpConnected = shp.ConnectorFormat.BeginConnectedShape
         If Not shpConnected Is Nothing Then
           If shpConnected.name = shpDepartment.name Then
             found = True
             'Debug.Print "Start", shp.name
           End If
         End If
       End If
     End If
     
    If shp.ConnectorFormat.EndConnected Then
      Set shpConnected = shp.ConnectorFormat.EndConnectedShape
      If Not shpConnected Is Nothing Then
        If shpConnected.name = shpDepartment.name Then
           If shpConnected.name = shpDepartment.name Then
             found = True
             'Debug.Print "End", shp.name
           End If
        End If
      End If
     End If
     
     If found = True Then
       'Highlight or Unhighlight
       If highlight = True Then
         'ist bereits highlighted?
         isAlreadyHighlighted = False
         If Len(shp.title) > 0 Then
           If left$(shp.title, 1) = "*" Then isAlreadyHighlighted = True
         End If
         
         If isAlreadyHighlighted = False Then
           shp.title = "*" & CStr(shp.Line.foreColor.RGB) 'bisherige Farbe
           shp.Line.foreColor.RGB = Sheets(SHEET_INPUT).Range("ar_highlight_color").Interior.Color
         End If
       Else
         If shp.title <> "" Then
           shp.Line.foreColor.RGB = CLng(ToNumber(right$(shp.title, Len(shp.title) - 1)))
           shp.title = ""
         End If
       End If
     End If
    End If
  Next
  
  
  
  
ArHighlightDepartmentRelations_Err:
End Sub




Function MfGetDepartmentIndexWithMaxRelations(departmentListArr() As DepartmentSortType) As Integer
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim max As Double
Dim found As Boolean


  MfGetDepartmentIndexWithMaxRelations = -1
  
  max = 0
  For i = 1 To UBound(departmentListArr)
    For j = 1 To DepartmentsCount
      If mfMatrixFlow(departmentListArr(i).index, j) + mfMatrixFlow(j, departmentListArr(i).index) > max Then
        'nur wenn j nicht schon in Liste enthalten
        found = False
        For k = 1 To UBound(departmentListArr)
          If departmentListArr(k).index = j Then found = True
        Next
        If found = False Then
          max = mfMatrixFlow(departmentListArr(i).index, j) + mfMatrixFlow(j, departmentListArr(i).index)
          MfGetDepartmentIndexWithMaxRelations = j
        End If
      End If
    Next
  Next
  
  

End Function

