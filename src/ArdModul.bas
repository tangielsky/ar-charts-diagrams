Attribute VB_Name = "ArdModul"
Option Explicit
Option Private Module


Public matrixDepartmentRatingtype() As String
Public matrixDepartmentsRating() As RatingCountType

Public diagramUseSizedShapes As Boolean


Function GetDepartmentShapename(department As String) As String
  GetDepartmentShapename = PREFIX_DEPARTMENT & department
End Function


Function ExistsLengthScaleShape(sheetName As String, showMessage As Boolean) As Boolean
Dim result As Boolean

  result = ShapeExists(sheetName, "DiagramLengthScale")
  ExistsLengthScaleShape = result
  
  If result = False And showMessage = True Then
    Call ShowMsgBox("Attention", "LengthScaleNotFound1", "LengthScaleNotFound2", "ok", "", HelpPageEnum.InsertLengthScale)
  End If
End Function


Sub CalcDepartmentScores()
'vorher muss ReadRatingObjects() und ReadDepartmentsObjects() aufgerufen worden sein und listRatings() befüllt sein
Dim i As Integer
Dim j As Integer

On Error Resume Next

  For i = 1 To UBound(ArApp.departments)
    ArApp.departments(i).score = 0
    For j = 1 To UBound(listRatings)
      If listRatings(j).department1 = ArApp.departments(i).department Or listRatings(j).department2 = ArApp.departments(i).department Then
        'Punkte berechnen
         ArApp.departments(i).score = ArApp.departments(i).score + listRatings(j).points
      End If
    Next
    'Debug.Print departments(i).department, departments(i).score
  Next
 
     
End Sub





Private Function HasRelationToListRatings(department As String, insertStep As Integer) As Boolean
Dim i As Integer
Dim j As Integer
Dim rt As RatingType
Dim relationTo As String

On Error GoTo HasRelationToListRatings_Err

  HasRelationToListRatings = False
  
  For i = 1 To UBound(listRatings)
    If department = listRatings(i).department1 Or department = listRatings(i).department2 Then
      If department = listRatings(i).department1 Then
        relationTo = listRatings(i).department2
      Else
        relationTo = listRatings(i).department1
      End If
    
      'Beziehung vorhanden?
      For j = 1 To UBound(ArApp.departments)
        If ArApp.departments(j).department = relationTo And ArApp.departments(j).insertStep > 0 And ArApp.departments(j).insertStep <= insertStep Then
          HasRelationToListRatings = True
          Exit Function
        End If
      Next
    End If
  Next
  
HasRelationToListRatings_Err:

End Function



'Private
Sub BringToFrontDepartments()
Dim i As Integer

On Error GoTo BringToFrontDepartments_Err

  For i = 1 To UBound(ArApp.departments)
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ArApp.departments(i).department)) = True Then
      ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department)).ZOrder msoBringToFront
    End If
  Next
  
  Exit Sub
  
BringToFrontDepartments_Err:
  Call ReadDepartmentObjects
  For i = 1 To UBound(ArApp.departments)
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ArApp.departments(i).department)) = True Then
      ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department)).ZOrder msoBringToFront
    End If
  Next
  
  
End Sub

Sub AddCanvasConnector(left As Double, top As Double, width As Double, height As Double)
Dim shp As Shape
Dim ffb As FreeformBuilder

On Error GoTo AddCanvasConnector_Err

  Set ffb = ActiveSheet.Shapes.BuildFreeform(msoEditingCorner, left, top)
  
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left + width, top
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left + width, top + height
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top + height
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top
  
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left + width / 2, top + height / 2
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left + width / 2, top + height / 2
  
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top
  
  Set shp = ffb.ConvertToShape
  shp.Nodes.Delete (shp.Nodes.count)
  
AddCanvasConnector_Err:

End Sub


Function AddDepartmentShape(left As Double, top As Double, width As Double, height As Double, ds As DefinedShapeType) As Shape
Dim shpSource As Shape
Dim shp As Shape
Dim existsDefinedShape As Boolean

On Error GoTo AddDepartmentShape_Err
  
  If ShapeExists(ds.sheetName, ds.shapeName) = True Then
    Set shpSource = Sheets(ds.sheetName).Shapes(ds.shapeName)
    existsDefinedShape = True
  Else
    Set shpSource = Sheets(SHEET_INPUT).Shapes("LayoutDepartment")
    'Set shp = Sheets(SHEET_INPUT).Shapes("LayoutDepartment").Duplicate
    existsDefinedShape = False
  End If
  
  shpSource.Copy
  ActiveSheet.Paste
  
  Set shp = GetSelectedShape
  
  If Not shp Is Nothing Then
    shp.left = left
    shp.top = top
    If existsDefinedShape = False Then
      shp.width = width
      shp.height = height
    End If
    Set AddDepartmentShape = shp
  Else
    Set AddDepartmentShape = Nothing
  End If
  
  Exit Function
  
AddDepartmentShape_Err:
  Set AddDepartmentShape = Nothing
End Function



Sub InsertLengthScaleShape()
On Error Resume Next

  If LCase(ActiveSheet.name) = LCase(SHEET_INPUT) Then
    Call ShowMsgBox("Attention", "ScaleInsertNotPossible1", "ArcInsertNotPossible2", "Ok")
    Exit Sub
  End If
  
  If ShapeExists(ActiveSheet.name, "DiagramLengthScale") = True Then
    ActiveSheet.Shapes("DiagramLengthScale").Select
  Else
    Sheets(SHEET_INPUT).Shapes("DiagramLengthScale").Copy
    ActiveSheet.Paste
    If ShapeExists(ActiveSheet.name, "DiagramLengthScale") = True Then
      ActiveSheet.Shapes("DiagramLengthScale").TextFrame2.TextRange.Characters.text = ReadWorkbookName(SHEET_INPUT, "diagram_length_scale", "?") & " " & ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "?")
    End If
  End If
End Sub

Sub InsertDiagramLegendShape(withLines As Boolean)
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

On Error GoTo InsertDiagramLegendShape_Err

  If LCase(ActiveSheet.name) = LCase(SHEET_INPUT) Then
    Call ShowMsgBox("Attention", "LegendInsertNotPossible1", "ArcInsertNotPossible2", "Ok")
    Exit Sub
  End If


'DiagramLegendText?
  If withLines = True Then
    shpName = "DiagramLegendLines"
  Else
    shpName = "DiagramLegend"
  End If


  If ShapeExists(ActiveSheet.name, shpName) = True Then
    ActiveSheet.Shapes(shpName).Select
  Else
    Set shData = Sheets(SHEET_INPUT)
    i = ROW_INPUT_START
    left = ActiveCell.left
    top = ActiveCell.top
    theight = Sheets(SHEET_INPUT).Shapes("DiagramLegendText").height
    twidth = Sheets(SHEET_INPUT).Shapes("DiagramLegendText").width
    lwidth = 60
    firstShape = True
    Do
      If withLines = True Then
        If ShapeExists(SHEET_INPUT, "LayoutLinestyle-" & CStr(i - ROW_INPUT_START + 1)) = True Then
          Set shp = ActiveSheet.Shapes.AddLine(left, top + theight / 2, left + lwidth, top + theight / 2)
          Sheets(SHEET_INPUT).Shapes("LayoutLinestyle-" & CStr(i - ROW_INPUT_START + 1)).PickUp
          shp.Apply
          shp.Select firstShape
          If firstShape = True Then firstShape = False
        End If
      End If
      
      
      'DiagramLegendText
      
      If withLines = True Then
        Set shp = ActiveSheet.Shapes.AddTextbox(msoTextOrientationHorizontal, left + lwidth * 1.1, top, twidth, theight)
      Else
        Set shp = ActiveSheet.Shapes.AddTextbox(msoTextOrientationHorizontal, left, top, twidth, theight)
      End If
      shp.TextFrame2.TextRange.Characters.text = shData.Cells(i, COL_RATING_TYPE) & " - " & shData.Cells(i, COL_RATING_TYPE + 1)
      Sheets(SHEET_INPUT).Shapes("DiagramLegendText").PickUp
      shp.Apply
      shp.Select firstShape
      If firstShape = True Then firstShape = False
      
      top = top + theight
    
      i = i + 1
    Loop Until shData.Cells(i, COL_RATING_TYPE) = ""
    Selection.ShapeRange.Group.Select
    Selection.name = shpName
    
  End If


InsertDiagramLegendShape_Err:

End Sub


Sub InsertDiagramLegendReasonsShape()
Dim shData As Worksheet
Dim shp As Shape
Dim i As Integer
Dim left As Double
Dim top As Double
Dim theight As Double
Dim twidth As Double
Dim firstShape As Boolean

On Error GoTo InsertDiagramLegendReasonsShape_Err

  If LCase(ActiveSheet.name) = LCase(SHEET_INPUT) Then
    Call ShowMsgBox("Attention", "LegendInsertNotPossible1", "ArcInsertNotPossible2", "Ok")
    Exit Sub
  End If


'DiagramLegendText?

  If ShapeExists(ActiveSheet.name, "ArcLegendReasons") = True Then
    ActiveSheet.Shapes("ArcLegendReasons").Select
  Else
    Set shData = Sheets(SHEET_INPUT)
    i = ROW_INPUT_START
    left = ActiveCell.left
    top = ActiveCell.top
    theight = Sheets(SHEET_INPUT).Shapes("DiagramLegendText").height
    twidth = Sheets(SHEET_INPUT).Shapes("DiagramLegendText").width
    firstShape = True
    Do
      Set shp = ActiveSheet.Shapes.AddTextbox(msoTextOrientationHorizontal, left, top, twidth, theight)
      shp.TextFrame2.TextRange.Characters.text = shData.Cells(i, COL_REASON_CODE) & " - " & shData.Cells(i, COL_REASON_CODE + 1)
      Sheets(SHEET_INPUT).Shapes("DiagramLegendText").PickUp
      shp.Apply
      shp.Select firstShape
      If firstShape = True Then firstShape = False
      
      top = top + theight
    
      i = i + 1
    Loop Until shData.Cells(i, COL_REASON_CODE) = ""
    Selection.ShapeRange.Group.Select
    Selection.name = "ArcLegendReasons"
  End If
  
InsertDiagramLegendReasonsShape_Err:

End Sub


Private Function HasDepartmentsDimensions() As Boolean
Dim i As Integer
Dim s As String
Dim result As Boolean

On Error GoTo HasDepartmentsDimensions_Err

  HasDepartmentsDimensions = True
  i = ROW_INPUT_START
  Do
    If IsNumber(Sheets(SHEET_INPUT).Cells(i, COL_DEPARTMENT + 3)) = False Or IsNumber(Sheets(SHEET_INPUT).Cells(i, COL_DEPARTMENT + 4)) = False Then
      HasDepartmentsDimensions = False
      Exit Function
    End If
    i = i + 1
  Loop Until Sheets(SHEET_INPUT).Cells(i, COL_DEPARTMENT) = ""
  
HasDepartmentsDimensions_Err:

End Function



Sub ChangeDiagramToSized(changeToSizedShapes As Boolean)
Dim i As Integer
Dim sw As Double
Dim sh As Double
Dim smt As Double
Dim sml As Double
Dim dlc As Double
Dim shData As Worksheet

On Error GoTo ChangeDiagramToSized_Err

  If changeToSizedShapes = True Then
    'prüfen, ob alles dafür vorhanden ist
    'Längenmaßstab vorhanden?
    If ExistsLengthScaleShape(ActiveSheet.name, True) = False Then Exit Sub
    
    'Größeninformationen vorhanden?
    If HasDepartmentsDimensions() = False Then
      Call ShowMsgBox("Attention", "DimensionsNotFound1", "DimensionsNotFound2", "ok", "", 0, paDimensions)
      Exit Sub
    End If
  Else
    If ShapeExists(SHEET_INPUT, "LayoutDepartment") = False Then
      Call ShowMsgBox("Attention", "LayoutDepartmentShapeNotFound1", "LayoutDepartmentShapeNotFound2", "ok") ', "", HelpPageEnum.CorruptedInputSheet)
      Exit Sub
    End If
  
  End If

  Set shData = Sheets(SHEET_INPUT)
  dlc = ReadWorkbookNameAsDouble(SHEET_INPUT, "diagram_length_scale", 0)
  Call ReadDepartmentObjects
  For i = 1 To DepartmentsCount()
    If changeToSizedShapes = True Then
      'sw = ToNumber(shData.Cells(ROW_INPUT_START + i - 1, COL_DEPARTMENT + 3)) / dlc * ActiveSheet.Shapes("DiagramLengthScale").width
      'sh = ToNumber(shData.Cells(ROW_INPUT_START + i - 1, COL_DEPARTMENT + 4)) / dlc * ActiveSheet.Shapes("DiagramLengthScale").width
      
      sw = ArApp.departments(i).width / dlc * ActiveSheet.Shapes("DiagramLengthScale").width
      sh = ArApp.departments(i).height / dlc * ActiveSheet.Shapes("DiagramLengthScale").width
    Else
      sw = Sheets(SHEET_INPUT).Shapes("LayoutDepartment").width
      sh = Sheets(SHEET_INPUT).Shapes("LayoutDepartment").height
    End If
    
    'If ShapeExists(ActiveSheet.name, PREFIX_DEPARTMENT & shData.Cells(ROW_INPUT_START + i - 1, COL_DEPARTMENT)) = True Then
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ArApp.departments(i).department)) = True Then
      'bisherige Shape-Mitte
      sml = ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department)).left + ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department)).width / 2
      smt = ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department)).top + ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department)).height / 2
      

      'neue Abmessungen
      ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department)).width = sw
      ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department)).height = sh
      
      'neue Position, Mitte bleibt gleich
      ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department)).left = sml - sw / 2
      ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department)).top = smt - sh / 2
      
      
      'ActiveSheet.Shapes(PREFIX_DEPARTMENT & shData.Cells(ROW_INPUT_START + i - 1, COL_DEPARTMENT)).width = sw
      'ActiveSheet.Shapes(PREFIX_DEPARTMENT & shData.Cells(ROW_INPUT_START + i - 1, COL_DEPARTMENT)).height = sh
    End If
  
  
  Next


ChangeDiagramToSized_Err:

End Sub

Sub ArdDeleteRatinglines()
Dim shp As Shape

On Error Resume Next

  For Each shp In ActiveSheet.Shapes
    If left$(shp.name, Len(PREFIX_RATINGLINE)) = PREFIX_RATINGLINE Then shp.Delete
  Next

End Sub


Sub ArdInsertRatinglines()
Dim i As Integer
Dim rt As RatingType
Dim connectorNumber As Integer

On Error GoTo ArdInsertRatinglines_Err

  connectorNumber = CInt(ReadWorkbookNameAsDouble(SHEET_INPUT, "ard_department_connectornode", 0))
  Call ReadDepartmentObjects
  Call ReadRatingObjects
  Call ReadListRatings
  For i = 1 To ListRatingsCount()
    'rt = GetRating(i)
    rt = listRatings(i)
    Call AddRatingline(rt.department1, rt.department2, rt.type, rt.text, rt.codes, connectorNumber)
  Next
  
  Call BringToFrontDepartments
  
  Exit Sub
  
ArdInsertRatinglines_Err:
  
End Sub

Private Function GetRatinglineShapename(department1 As String, department2 As String) As String
  GetRatinglineShapename = PREFIX_RATINGLINE & department1 & "-" & department2
End Function



Sub AddRatingline(department1 As String, department2 As String, ratingCode As String, ratingText As String, reasonCodes As String, Optional connectorNumber As Integer = 0)
Dim shpName As String
'Dim k As Integer
Dim s As String
Dim i As Integer
Dim shp As Shape
Dim ratingIndex As Integer
Dim cn As Integer
Dim connect1 As Integer
Dim connect2 As Integer
Dim dep1 As DepartmentInsertType
Dim dep2 As DepartmentInsertType

On Error GoTo AddRatingline_Err

  'Call ReadRatingObjects
  ratingIndex = -1
  For i = 1 To UBound(ratingObjects)
    If ratingCode = ratingObjects(i).type Then
      ratingIndex = i
      If ratingObjects(ratingIndex).lineVisible = False Then Exit Sub
      Exit For
    End If
  Next
  
  If ratingIndex = -1 Then Exit Sub
  
  shpName = GetRatinglineShapename(department1, department2)

  If ShapeExists(ActiveSheet.name, GetDepartmentShapename(department1)) = True And ShapeExists(ActiveSheet.name, GetDepartmentShapename(department2)) = True Then
    'k = RatingSymbolPosition(ratingCode)
    
    If ShapeExists(SHEET_INPUT, "LayoutLinestyle-" & CStr(ratingIndex)) = True Then
    
      If ShapeExists(ActiveSheet.name, shpName) = True Then
        Set shp = ActiveSheet.Shapes(shpName)
      Else
        Set shp = ActiveSheet.Shapes.AddConnector(msoConnectorStraight, 0, 0, 100, 100)
        shp.name = shpName
        
      
        If ratingIndex > 0 Then
          s = " " & ratingObjects(ratingIndex).description
        Else
          s = ""
        End If
        
        shp.alternativeText = department1 & "-" & department2 & ":" & vbNewLine & _
          ratingCode & s & vbNewLine & _
          reasonCodes & vbNewLine & ratingText
        
      End If
      
      
      dep1 = GetDepartmentByName(department1)
      dep2 = GetDepartmentByName(department2)
      
      If dep1.definedShape.shapeName <> "" Then
        connect1 = 1 'dep1.definedShape.connectArd
      Else
        connect1 = ShapeNodeCount(ActiveSheet.Shapes(GetDepartmentShapename(department1)), connectorNumber)
      End If
      
      If dep2.definedShape.shapeName <> "" Then
        connect2 = 1 'dep2.definedShape.connectArd
      Else
        connect2 = ShapeNodeCount(ActiveSheet.Shapes(GetDepartmentShapename(department2)), connectorNumber)
      End If
      
      shp.ConnectorFormat.BeginConnect ActiveSheet.Shapes(GetDepartmentShapename(department1)), connect1
      shp.ConnectorFormat.EndConnect ActiveSheet.Shapes(GetDepartmentShapename(department2)), connect2
      Sheets(SHEET_INPUT).Shapes("LayoutLinestyle-" & CStr(ratingIndex)).PickUp
      shp.Apply
    End If
  End If
  
  
AddRatingline_Err:

End Sub


Sub ArdCalcScore()
Dim method As String
Dim score As Double
Dim i As Integer
Dim j As Integer
Dim rt As RatingType
Dim distance As Double
Dim shpName As String
Dim shp As Shape
Dim p As Double

On Error GoTo ArdCalcScore_Err

  score = 0
  method = ReadWorkbookName(SHEET_INPUT, "diagram_length_calc_method", "0")
  
  Call ReadRatingObjects
  
  
  For i = 1 To ListRatingsCount()
    rt = listRatings(i)
    shpName = GetRatinglineShapename(rt.department1, rt.department2)
    If ShapeExists(ActiveSheet.name, shpName) = True Then
      Set shp = ActiveSheet.Shapes(shpName)
      If method = "1" Then '1 = Manhatten
        distance = Abs(shp.width) + Abs(shp.height)
      Else '0=Euklid
        distance = Sqr(WorksheetFunction.Power((shp.width), 2) + WorksheetFunction.Power((shp.height), 2))
      End If
      
      p = 0
      For j = 1 To UBound(ratingObjects)
        If ratingObjects(j).type = rt.type Then
          p = ratingObjects(j).points
          Exit For
        End If
      Next
      
      score = score + p * distance

    End If
  Next
  
  Call WriteWorkbookNameAsVariant(ActiveSheet.name, "ard_score", score)
  
ArdCalcScore_Err:

End Sub


Sub ArdTotalDiagramBackgroundShape()
Dim i As Integer
Dim shpName As String
Dim x1 As Double
Dim y1 As Double
Dim x2 As Double
Dim y2 As Double
Dim shp As Shape
Dim shpArea As Shape
Dim shpSource As Shape
Dim first As Boolean
Dim departmentArea As Double
Dim area As Double
Dim usage As Double
Dim areaText As String
Dim areaUnit As String
Dim areaW As Double
Dim areaH As Double
Dim dit As DepartmentInsertType
Dim s As String

On Error GoTo ArdTotalDiagramBackgroundShape_Err

  Call ReadDepartmentObjects
  
  departmentArea = 0
  
  If ShapeExists(ActiveSheet.name, PREFIX_AREA) = True Then
    'Diagrammfläche schon vorhanden, dann nur Abmessung übernehmen
    
    'ActiveSheet.Shapes(PREFIX_AREA).Delete
    Set shpArea = ActiveSheet.Shapes(PREFIX_AREA)
    
    For i = 1 To UBound(ArApp.departments)
      shpName = GetDepartmentShapename(ArApp.departments(i).department)
      If ShapeExists(ActiveSheet.name, shpName) = True Then
        Set shp = ActiveSheet.Shapes(shpName)
        departmentArea = departmentArea + shp.width * shp.height
      End If
    Next

  Else
    first = True
    For i = 1 To UBound(ArApp.departments)
      shpName = GetDepartmentShapename(ArApp.departments(i).department)
      If ShapeExists(ActiveSheet.name, shpName) = True Then
        Set shp = ActiveSheet.Shapes(shpName)
        departmentArea = departmentArea + shp.width * shp.height
        shp.Select first
        If first = True Then first = False
      End If
    Next
  
  
    If first = True Then Exit Sub 'wenn kein Element zum Gruppieren gefunden, dann Ende
    Set shp = Selection.ShapeRange.Group
    Set shpArea = ActiveSheet.Shapes.AddShape(msoShapeRectangle, shp.left, shp.top, shp.width, shp.height)
    shp.Ungroup
  
  End If

  
  areaUnit = ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "pixel")
  If ShapeExists(ActiveSheet.name, "DiagramLengthScale") = True Then
    areaW = ConvertPixelToLengthUnit(shpArea.width)
    areaH = ConvertPixelToLengthUnit(shpArea.height)
    area = areaW * areaH
    'areaText = Format(areaW, "0") & " " & areaUnit & " x " & Format(areaH, "0") & " " & areaUnit & " = " & Format(area, "0") & " " & areaUnit & "²"
  Else
    area = shpArea.width * shpArea.height
    'areaText = Format(area, "0") & " " & areaUnit & "²"
  End If
  
  usage = departmentArea / (shpArea.width * shpArea.height)
  
  
  'shpArea.TextFrame2.TextRange.Characters.text = areaText & vbNewLine & Translate("*Flächennutzung") & " " & Format(usage, "0.00%")


  shpArea.TextFrame2.TextRange.Characters.text = ""
  
  shpArea.name = PREFIX_AREA
  If ShapeExists(SHEET_INPUT, "DiagramArea") = True Then
    Set shpSource = Sheets(SHEET_INPUT).Shapes("DiagramArea")
    shpSource.PickUp
    shpArea.Apply
    s = shpSource.TextFrame2.TextRange.Characters.text
    
    s = Replace(s, "{{V4}}", Format(areaW, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")))
    s = Replace(s, "{{V5}}", Format(areaH, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")))
    s = Replace(s, "{{V45}}", Format(area, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_area", "0")))
    s = Replace(s, "{{V7}}", Format(usage, "0.00%")) 'Translate("*Flächennutzung") & " " & Format(usage, "0.00%"))
    s = Replace(s, "{{SD1}}", areaUnit)
    shpArea.TextFrame2.TextRange.Characters.text = s
    
    
  End If
  shpArea.ZOrder msoSendToBack
  'Score pro Fläche berechnen
  
  Call WriteWorkbookNameAsVariant(ActiveSheet.name, "ard_area", area)
  Call WriteWorkbookNameAsVariant(ActiveSheet.name, "ard_usage", usage)
  
  
ArdTotalDiagramBackgroundShape_Err:
End Sub


Sub ArdUpdateAllDepartments()
Dim i As Integer
Dim j As Integer
Dim shp As Shape
Dim shpSource As Shape
Dim shpTemplate As Shape
Dim arr() As String
Dim ds As DefinedShapeType

On Error GoTo ArdUpdateAllDepartments_Err

  Call ReadDepartmentObjects

  ReDim arr(0)
  For i = 1 To ActiveSheet.Shapes.count
    Set shp = ActiveSheet.Shapes(i)
    If left$(shp.name, Len(PREFIX_DEPARTMENT)) = PREFIX_DEPARTMENT Then
      ReDim Preserve arr(UBound(arr) + 1)
      arr(UBound(arr)) = shp.name
    End If
  Next
  
  For i = 1 To UBound(arr)
    Set shpSource = ActiveSheet.Shapes(arr(i))
  
    'prüfen, ob in Departments enthalten
    ds = ClearedDefinedShapeType
    For j = 1 To DepartmentsCount
      If GetDepartmentShapename(ArApp.departments(j).department) = arr(i) Then
        'gefunden
        ds = ArApp.departments(j).definedShape
        Exit For
      End If
    Next
  
    If ShapeExists(ds.sheetName, ds.shapeName) = True Then
      Set shpTemplate = Sheets(ds.sheetName).Shapes(ds.shapeName)
      shpTemplate.Copy
      ActiveSheet.Paste
      Set shp = ActiveSheet.Shapes(ActiveSheet.Shapes.count)
      shp.name = arr(i)
      If ds.doFormat = True Then
        Call UpdateDepartmentShape(shp, shpSource.name, shpSource.TextFrame2.TextRange.Characters.text, shpSource.alternativeText, _
          shpSource.Fill.foreColor.RGB, shpSource.TextFrame2.TextRange.Font.Fill.foreColor.RGB)
      End If
    Else
      Set shpTemplate = Sheets(SHEET_INPUT).Shapes("LayoutDepartment")
      Set shp = AddDepartmentShape(shpSource.left, shpSource.top, shpSource.width, shpSource.height, ds)
      shpTemplate.PickUp
      shp.Apply
      ds = ClearedDefinedShapeType 'sicherer, da Shape nicht gefunden
      Call UpdateDepartmentShape(shp, shpSource.name, shpSource.TextFrame2.TextRange.Characters.text, shpSource.alternativeText, _
        shpSource.Fill.foreColor.RGB, shpSource.TextFrame2.TextRange.Font.Fill.foreColor.RGB)
    End If
    
    
    If shp Is Nothing Then
      ConsoleLog ("Aktualisierung: Shape nicht gefunden!")
    Else
      shp.left = shpSource.left
      shp.top = shpSource.top
      shp.width = shpSource.width
      shp.height = shpSource.height
      shp.rotation = shpSource.rotation
      
      shpSource.Delete
    End If
  Next
  Exit Sub
  
ArdUpdateAllDepartments_Err:
  MsgBox "Error: ArdUpdateAllDepartments"
End Sub


Sub UpdateDepartmentShape(shp As Shape, name As String, txt As String, altText As String, backColor As Long, foreColor As Long)
On Error Resume Next
  
  shp.name = name
  shp.TextFrame2.TextRange.Characters.text = txt
  shp.alternativeText = altText
  
  If backColor <> xlNone Then
     shp.Fill.foreColor.RGB = backColor
     shp.TextFrame2.TextRange.Font.Fill.foreColor.RGB = foreColor
  End If

End Sub


Sub ArDepartmentsZOrder(msoZOrder As MsoZOrderCmd)
Dim i As Integer
Dim shp As Shape

On Error Resume Next

  For i = 1 To ActiveSheet.Shapes.count
    Set shp = ActiveSheet.Shapes(i)
    If left$(shp.name, Len(PREFIX_DEPARTMENT)) = PREFIX_DEPARTMENT Then
      shp.ZOrder msoZOrder
    End If
  Next
End Sub

Sub ArdUpdateAllDepartmentsOnlyFormats()
Dim i As Integer
Dim shp As Shape
Dim shpTemplate As Shape
Dim text As String
Dim altText As String

On Error GoTo ArdUpdateAllDepartmentsOnlyFormats_Err


  If ShapeExists(SHEET_INPUT, "LayoutDepartment") = False Then Exit Sub

  Call ReadDepartmentObjects
  
  For i = 1 To UBound(ArApp.departments)
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ArApp.departments(i).department)) = True Then
    
      If ArApp.departments(i).definedShape.shapeName = "" Or ArApp.departments(i).definedShape.doFormat = True Then 'nur wenn kein Template-Shape verwendet wird formatieren
        Set shp = ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department))
        Set shpTemplate = Sheets(SHEET_INPUT).Shapes("LayoutDepartment")
        shpTemplate.PickUp
        shp.Apply
      
        'Text neu erstellen
        text = Sheets(SHEET_INPUT).Shapes("LayoutDepartment").TextFrame2.TextRange.Characters.text
        If text = "" Then text = ArApp.departments(i).department
        text = DepartmentCreateVariableString(text, ArApp.departments(i))
        altText = DepartmentCreateAlternativeText(ArApp.departments(i))

      
        Call UpdateDepartmentShape(shp, shp.name, text, altText, ArApp.departments(i).backColor, ArApp.departments(i).foreColor)
      End If
      
    End If
  Next
  Set shp = Nothing
  Set shpTemplate = Nothing
  
  Exit Sub
  
ArdUpdateAllDepartmentsOnlyFormats_Err:
  
End Sub

Sub ArdUpdateAllDepartmentsOnlyCaptions()
Dim i As Integer
Dim shp As Shape
Dim text As String
Dim altText As String

On Error GoTo ArdUpdateAllDepartmentsOnlyCaptions_Err


  If ShapeExists(SHEET_INPUT, "LayoutDepartment") = False Then Exit Sub

  Call ReadDepartmentObjects
  
  For i = 1 To UBound(ArApp.departments)
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ArApp.departments(i).department)) = True Then
    
      If ArApp.departments(i).definedShape.shapeName = "" Or ArApp.departments(i).definedShape.doFormat = True Then 'nur wenn kein Template-Shape verwendet wird formatieren
        Set shp = ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department))
        'Text neu erstellen
        text = Sheets(SHEET_INPUT).Shapes("LayoutDepartment").TextFrame2.TextRange.Characters.text
        If text = "" Then text = ArApp.departments(i).department
        text = DepartmentCreateVariableString(text, ArApp.departments(i))
        altText = DepartmentCreateAlternativeText(ArApp.departments(i))

      
        Call UpdateDepartmentShape(shp, shp.name, text, altText, xlNone, xlNone)
      End If
      
    End If
  Next
  Set shp = Nothing
  
  Exit Sub
  
ArdUpdateAllDepartmentsOnlyCaptions_Err:
End Sub
