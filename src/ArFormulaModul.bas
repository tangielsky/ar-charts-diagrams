Attribute VB_Name = "ArFormulaModul"
Option Explicit


Function ARSHAPEPROPERTY(shapeName As String, property As String, Optional sheetName As String = "") As Variant
Dim sh As Worksheet
Dim shp As Shape

On Error GoTo ARSHAPEPROPERTY_Err

  ARSHAPEPROPERTY = 0

  If sheetName = "" Then
    Set sh = ActiveSheet
  Else
    Set sh = Sheets(sheetName)
  End If
  
  Set shp = sh.Shapes(shapeName)
  If LCase(property) = "length" Then
     ARSHAPEPROPERTY = ConvertPixelToLengthUnit(shp.width, sh.name)
  ElseIf LCase(property) = "width" Then
     ARSHAPEPROPERTY = ConvertPixelToLengthUnit(shp.height, sh.name)
  ElseIf LCase(property) = "area" Then
    ARSHAPEPROPERTY = ConvertPixelToLengthUnit(shp.width, sh.name) * ConvertPixelToLengthUnit(shp.height, sh.name)
  ElseIf LCase(property) = "x" Then
    ARSHAPEPROPERTY = ConvertPixelToLengthUnit(shp.left, sh.name)
  ElseIf LCase(property) = "y" Then
    ARSHAPEPROPERTY = ConvertPixelToLengthUnit(shp.top, sh.name)
  ElseIf LCase(property) = "xc" Then
    ARSHAPEPROPERTY = ConvertPixelToLengthUnit(shp.left + shp.width / 2, sh.name)
  ElseIf LCase(property) = "yc" Then
    ARSHAPEPROPERTY = ConvertPixelToLengthUnit(shp.top + shp.height / 2, sh.name)
  ElseIf LCase(property) = "caption" Then
    ARSHAPEPROPERTY = shp.TextFrame2.TextRange.text
  ElseIf LCase(property) = "alttext" Then
    ARSHAPEPROPERTY = shp.alternativeText
  End If
  
  
  Exit Function
  
ARSHAPEPROPERTY_Err:
  ARSHAPEPROPERTY = 0

End Function



Function ARSHAPEDISTANCE(shapeName1 As String, shapeName2 As String, method As String, Optional sheetName As String = "") As Double
Dim sh As Worksheet
Dim shp1 As Shape
Dim shp2 As Shape

On Error GoTo ARSHAPEDISTANCE_Err

  ARSHAPEDISTANCE = 0
  
  If sheetName = "" Then
    Set sh = ActiveSheet
  Else
    Set sh = Sheets(sheetName)
  End If
  
  
  Set shp1 = sh.Shapes(shapeName1)
  Set shp2 = sh.Shapes(shapeName2)
  
  If method = "1" Then '1 = Manhatten
    ARSHAPEDISTANCE = ConvertPixelToLengthUnit(Abs((shp1.left + shp1.width / 2) - (shp2.left + shp2.width / 2)) + Abs((shp1.top + shp1.height / 2) - (shp2.top + shp2.height / 2)), sh.name)
  Else '0=Euklid
    ARSHAPEDISTANCE = ConvertPixelToLengthUnit(Sqr(WorksheetFunction.Power((shp1.left + shp1.width / 2) - (shp2.left + shp2.width / 2), 2) + WorksheetFunction.Power((shp1.top + shp1.height / 2) - (shp2.top + shp2.height / 2), 2)), sh.name)
  End If
    
    
  Exit Function
  
ARSHAPEDISTANCE_Err:
  ARSHAPEDISTANCE = 0

End Function
