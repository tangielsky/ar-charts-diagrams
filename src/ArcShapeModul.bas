Attribute VB_Name = "ArcShapeModul"
Option Explicit
Option Private Module


Function GetSpecialShapeMaxNumber() As Integer
Dim shp As Variant
Dim n As Integer
Dim i As Integer

On Error GoTo GetSpecialShapeMaxNumber_Err

  n = 0

  For Each shp In ActiveSheet.Shapes
    If left$(shp.name, Len(PREFIX_SPECIALSHAPE)) = PREFIX_SPECIALSHAPE Then
      i = CInt(right$(shp.name, Len(shp.name) - Len(PREFIX_SPECIALSHAPE)))
      If i > n Then n = i
    End If
  Next
  
GetSpecialShapeMaxNumber_Err:

  GetSpecialShapeMaxNumber = n

End Function

Sub InsertArcAdditionalCaptionShape(caption As String, left As Double, top As Double, sheetData As Worksheet, sheetDestination As Worksheet)
Dim shp As Shape

On Error GoTo InsertArcAdditionalCaptionShape_Err

  Set shp = sheetDestination.Shapes.AddTextbox(msoTextOrientationHorizontal, left, top - sheetData.Shapes("ArcCaption").height / 2, sheetData.Shapes("ArcCaption").width, sheetData.Shapes("ArcCaption").height)
  shp.TextFrame2.TextRange.Characters.text = caption
  sheetData.Shapes("ArcCaption").PickUp
  shp.Apply
  shp.Select False
  
InsertArcAdditionalCaptionShape_Err:

End Sub

Sub InsertArcCaptionShape(caption As String, altTxt As String, left As Double, top As Double, width As Double, height As Double, arrowWidth As Double, selectShape As Boolean, sheetData As Worksheet, sheetDestination As Worksheet)
Dim shp As Shape
Dim ffb As FreeformBuilder

On Error GoTo InsertArcCaptionShape_Err

  Set ffb = sheetDestination.Shapes.BuildFreeform(msoEditingCorner, left, top)
  
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top + height
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left + width - arrowWidth, top + height
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left + width, top + height / 2
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left + width - arrowWidth, top
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top
  ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top
  
  Set shp = ffb.ConvertToShape
  shp.TextFrame2.VerticalAnchor = msoAnchorMiddle
  shp.alternativeText = altTxt
 
  
  shp.TextFrame2.TextRange.Characters.text = caption
  shp.Nodes.Delete (shp.Nodes.count)
  
  sheetData.Shapes("ArcDepartment").PickUp
  shp.Apply
  
  
  shp.Select selectShape

InsertArcCaptionShape_Err:

End Sub

Sub InsertArcRationShape(captionTop As String, captionBottom As String, altText As String, altText1 As String, altText2 As String, left As Double, top As Double, width As Double, height As Double, _
  arrowWidth As Double, sheetData As Worksheet, sheetDestination As Worksheet, showRatings As Boolean, singleField As Boolean, useColor As Boolean, useBackcolor As Boolean)
Dim shp As Shape
Dim ffb As FreeformBuilder
Dim col As Long
Dim bcol As Long

On Error GoTo InsertArcRationShape_Err

  bcol = sheetData.Cells(ROW_INPUT_START + RatingSymbolPosition(captionTop), COL_RATING_TYPE + 3).Interior.Color
  col = sheetData.Cells(ROW_INPUT_START + RatingSymbolPosition(captionTop), COL_RATING_TYPE + 3).Font.Color
  
  If singleField = True Then
    Set ffb = sheetDestination.Shapes.BuildFreeform(msoEditingAuto, left, top)
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left + width / 2, top + height / 2
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top + height
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left - width / 2, top + height / 2
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top
    Set shp = ffb.ConvertToShape
    
    shp.Nodes.Delete (shp.Nodes.count)
    shp.TextFrame2.VerticalAnchor = msoAnchorBottom
    shp.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    shp.TextFrame2.TextRange.Characters.text = captionTop
    shp.alternativeText = altText
    sheetData.Shapes("ArcRatingSymbol").PickUp
    shp.Apply
    If captionTop <> "" Then
      If useColor = True Then shp.TextFrame2.TextRange.Font.Fill.foreColor.RGB = col
      If useBackcolor = True Then shp.Fill.foreColor.RGB = bcol
    End If
    shp.Select False
  
  Else
    Set ffb = sheetDestination.Shapes.BuildFreeform(msoEditingAuto, left, top)
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left + width / 2, top + height / 2
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left - width / 2, top + height / 2
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top
    Set shp = ffb.ConvertToShape
    shp.Nodes.Delete (shp.Nodes.count)
    shp.TextFrame2.VerticalAnchor = msoAnchorBottom
    shp.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    If showRatings = True Then shp.TextFrame2.TextRange.Characters.text = captionTop
    sheetData.Shapes("ArcRatingSymbol").PickUp
    shp.Apply
    If captionTop <> "" Then
      If useColor = True Then shp.TextFrame2.TextRange.Font.Fill.foreColor.RGB = col
      If useBackcolor = True Then shp.Fill.foreColor.RGB = bcol
    End If
    shp.alternativeText = altText1
    shp.Select False
  
    
    Set ffb = sheetDestination.Shapes.BuildFreeform(msoEditingAuto, left, top + height)
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left + width / 2, top + height / 2
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left - width / 2, top + height / 2
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top + height
    ffb.AddNodes msoSegmentLine, msoEditingAuto, left, top + height
    Set shp = ffb.ConvertToShape
    shp.Nodes.Delete (shp.Nodes.count)
    shp.TextFrame2.VerticalAnchor = msoAnchorTop
    shp.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    If showRatings = True Then shp.TextFrame2.TextRange.Characters.text = captionBottom
    sheetData.Shapes("ArcRatingReason").PickUp
    shp.alternativeText = altText2
    shp.Apply
    If captionTop <> "" Then
      If useColor = True Then shp.TextFrame2.TextRange.Font.Fill.foreColor.RGB = col
      If useBackcolor = True Then shp.Fill.foreColor.RGB = bcol
    End If
    shp.Select False
  End If
  
InsertArcRationShape_Err:
  
End Sub


  
Sub CreateShapeARC(showRatings As Boolean, singleField As Boolean, useColor As Boolean, useBackcolor As Boolean, showCaptions As Boolean)
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim p As Integer
Dim shArc As Worksheet
Dim shData As Worksheet

Dim arcLeft As Double
Dim arcTop As Double
Dim arcItemHeight As Double
Dim arcRatingWidth As Double
Dim arcCaptionWidth As Double
Dim firstShape As Boolean
Dim text As String
Dim rating As RatingType
Dim dc As Integer
Dim vis As Boolean
Dim arr() As String
Dim code As Variant
Dim dlist() As DepartmentInsertType
Dim altTxt As String
Dim altTxt1 As String
Dim altTxt2 As String
Dim s As String


On Error GoTo CreateShapeARC_Err


  Application.Cursor = xlWait
  Application.ScreenUpdating = False

  arcTop = 50
  arcLeft = 20
  
  Set shArc = ActiveSheet 'Sheets(SHEET_OUTPUT_ARC)
  Set shData = Sheets(SHEET_INPUT)
  
  arcItemHeight = shData.Shapes("ArcRatingSymbol").height * 2
  arcCaptionWidth = shData.Shapes("ArcDepartment").width
  arcRatingWidth = shData.Shapes("ArcRatingSymbol").width
  
  'Größen anpassen im Setup der Reason
  shData.Shapes("ArcRatingReason").width = shData.Shapes("ArcRatingSymbol").width
  shData.Shapes("ArcRatingReason").height = shData.Shapes("ArcRatingSymbol").height
  shData.Shapes("ArcRatingReason").left = shData.Shapes("ArcRatingSymbol").left
  shData.Shapes("ArcRatingReason").top = shData.Shapes("ArcRatingSymbol").top + shData.Shapes("ArcRatingReason").height + 5
  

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
  'dc = DepartmentsCount()
  firstShape = True
  p = 0
  For i = 0 To dc - 1
    
    text = shData.Shapes("ArcDepartment").TextFrame2.TextRange.Characters.text
    If text = "" Then text = shData.Cells(ROW_INPUT_START + i, COL_DEPARTMENT)
    If text = "" Then text = dlist(i + 1).department
    
    
    text = DepartmentCreateVariableString(text, dlist(i + 1))
    altTxt = Trim(dlist(i + 1).department & " " & dlist(i + 1).description)
      
    Call InsertArcCaptionShape(text, altTxt, arcLeft, arcTop + arcItemHeight * i, arcCaptionWidth, arcItemHeight, arcRatingWidth / 2, firstShape, shData, shArc)
    If firstShape = True Then firstShape = False

    'If shData.Cells(ROW_INPUT_START + i + 1, COL_DEPARTMENT) <> "" Then
    If i < dc - 1 Then
      'j = i + 1
      'Do
      For j = i + 1 To dc - 1
        p = p + 1
        
        
        'rating = GetRating(p)
        rating = GetRatingByDepartments(dlist(i + 1).department, dlist(j + 1).department)
        
        'nur ausgewählte Bewertungscodes anzeigen
        rating = IsVisibleRatingType(rating)
        
        'Codes Texte finden
        arr = Split(rating.codes, ";")
        s = ""
        For Each code In arr
          For k = 1 To UBound(reasonObjects)
            If CStr(code) = reasonObjects(k).code Then
              s = s & CStr(code) & " " & reasonObjects(k).description & vbNewLine
            End If
          Next
        Next
        If right$(s, Len(vbNewLine)) = vbNewLine Then s = left$(s, Len(s) - Len(vbNewLine))
        
        altTxt1 = rating.type & " " & GetRatingObjectByName(rating.type).description & vbNewLine & rating.department1 & DEPARTMENT_SEPARATOR & rating.department2 & vbNewLine & rating.text
        altTxt2 = s
        altTxt = altTxt1 & vbNewLine & altTxt2
        
        Call InsertArcRationShape(rating.type, rating.codes, altTxt, altTxt1, altTxt2, _
          arcLeft + arcCaptionWidth + (j - i - 1) * arcRatingWidth / 2, _
          arcTop + (i * 2 + j - i) * arcItemHeight / 2, _
          arcRatingWidth, _
          arcItemHeight, _
          arcItemHeight / 2, shData, shArc, showRatings, singleField, useColor, useBackcolor)
          
       Next
     End If
    
  Next
  
  If showCaptions = True Then
    For i = 0 To dc - 1
      'obere Beschriftung
      'alt: text = shData.Cells(ROW_INPUT_START + i, COL_DEPARTMENT + 2)
      
      If ShapeExists(shData.name, "ArcCaption") = True Then
        text = shData.Shapes("ArcCaption").TextFrame2.TextRange.Characters.text
      Else
        text = ""
      End If
      
      text = DepartmentCreateVariableString(text, dlist(i + 1))
      If text = "" Then text = dlist(i + 1).department
      If i > 0 Then
        Call InsertArcAdditionalCaptionShape(text, _
          arcLeft + arcCaptionWidth + arcRatingWidth / 4 + arcRatingWidth / 2 * (i - 1), _
          arcTop + arcItemHeight / 2 + arcItemHeight / 2 * (i - 1), shData, shArc)
      End If
    
      'untere Beschriftung
      If i < dc - 1 Then
        Call InsertArcAdditionalCaptionShape(text, _
          arcLeft + arcCaptionWidth + arcRatingWidth / 4 + arcRatingWidth / 2 * (dc - i - 2), _
          arcTop + arcItemHeight + arcItemHeight / 2 * (i - 1) + dc * arcItemHeight / 2, shData, shArc)
      End If
    Next
  End If
  
  
  Selection.ShapeRange.Group.Select
  Selection.name = "ShapeGroup"
  
  
CreateShapeARC_Err:
    Application.Cursor = xlDefault
    Application.ScreenUpdating = True
    
End Sub
