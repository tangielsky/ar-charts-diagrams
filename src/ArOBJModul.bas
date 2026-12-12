Attribute VB_Name = "ArOBJModul"
Option Explicit

Sub ArSaveToOBJ()
Dim filename As Variant

On Error Resume Next
  
  filename = Application.GetSaveAsFilename( _
    InitialFileName:="SRD.obj", _
    FileFilter:="3D-OBJ " & Translate("Datei") & " (*.obj), *.obj", _
    title:=Translate("buttonArDiagramExportDepartmentsToObj"))

  If filename = False Then
    Exit Sub
  Else
    Call ArCreateFileOBJ(CStr(filename))
    If Dir(filename) = True Then
      If QuestionDlg("DateiÖffnen", "ObjErzeugt", "DateiÖffnen2") = True Then
        ActiveSheet.Shapes.Add3DModel(filename).Select
      End If
    End If
  End If
End Sub


Private Function PunktDrehen(drehpunkt As xyType, winkel As Double, punkt As xyType) As xyType
Dim radWinkel As Double
Dim xNeu As Double
Dim yNeu As Double

On Error Resume Next

  radWinkel = winkel * WorksheetFunction.Pi / 180

  xNeu = drehpunkt.X + (punkt.X - drehpunkt.X) * Cos(radWinkel) - (punkt.Y - drehpunkt.Y) * Sin(radWinkel)
  yNeu = drehpunkt.Y + (punkt.X - drehpunkt.X) * Sin(radWinkel) + (punkt.Y - drehpunkt.Y) * Cos(radWinkel)

  PunktDrehen.X = xNeu
  PunktDrehen.Y = yNeu
End Function



Private Function IsValidObjShape(shp As Shape) As Boolean
    
On Error GoTo IsValidObjShape_Err

  IsValidObjShape = False
    
  If left$(shp.name, Len(PREFIX_DEPARTMENT)) = PREFIX_DEPARTMENT _
  Or left$(shp.name, Len(PREFIX_SPECIALSHAPE)) = PREFIX_SPECIALSHAPE _
  Or shp.name = "A--DiagramArea" Then IsValidObjShape = True

IsValidObjShape_Err:

End Function



Private Sub ArCreateFileOBJ(filename As String, Optional useTransparency As Boolean = False)

Dim file1 As Integer
Dim file2 As Integer
Dim i As Integer
Dim j As Integer
Dim f As Integer
Dim depth As Double
Dim maxY As Double
Dim v As Variant
Dim shp As Shape
Dim dep As DepartmentInsertType
Dim pMiddle As xyType
Dim p(8) As xyType
Dim d As Double
Dim ID As Integer
Dim msgText As String
Dim maxC As Long
Dim c As Long

On Error GoTo ArCreateFileOBJ_Err

  msgText = "Export 3D-OBJ Modell"
  Call ArStatusBarProgress(msgText, 0)

  'Prüfung, ob Längenmaßstab vorhanden ist
  If ExistsLengthScaleShape(ActiveSheet.name, True) = False Then Exit Sub
  
  Call ReadDepartmentObjects

  'Dateiname festlegen ohne Erweiterung
  If UCase(right$(filename, 4)) = ".OBJ" Then filename = left$(filename, Len(filename) - 4)
  
  ID = 0
  file1 = FreeFile
  Open filename & ".mtl" For Output As #file1
  For Each v In ActiveSheet.Shapes
    Set shp = v
    If IsValidObjShape(shp) = True Then
      ID = ID + 1
      Print #file1, "newmtl Mat_" & CStr(shp.name) & "_" & CStr(ID)
      'Farbe
      Print #file1, "Kd " & ConvertToObjValueStr((shp.Fill.foreColor.RGB Mod 256) / 256) & " " & ConvertToObjValueStr(((shp.Fill.foreColor.RGB \ 256) Mod 256) / 256) & " " & ConvertToObjValueStr(((shp.Fill.foreColor.RGB \ 65536) Mod 256) / 256)
      
      If useTransparency = True Then
        'Transparenz: 0.0 = voll transparent, 1.0 = voll opak
        Print #file1, "d " & ConvertToObjValueStr(1 - shp.Fill.Transparency)
      End If
      
    End If
  Next
  Close #file1
 
  Open filename & ".obj" For Output As #file1
  Print #file1, "mtllib " & filename & ".mtl"
  
  f = 0
  ID = 0
  'erst MaxY finden
  maxY = 0
  maxC = 0
  For Each v In ActiveSheet.Shapes
    Set shp = v

    If IsValidObjShape(shp) = True Then
      maxC = maxC + 1
      If shp.top + shp.height > maxY Then maxY = shp.top + shp.height
    End If
  Next
  
  
  For Each v In ActiveSheet.Shapes
    Set shp = v

    If IsValidObjShape(shp) = True Then
      If maxC <> 0 Then
        Call ArStatusBarProgress(msgText, ID / maxC)
      End If
    
      ID = ID + 1
      dep = GetDepartmentInsertTypeByDepartmentCode(right$(shp.name, Len(shp.name) - Len(PREFIX_DEPARTMENT)))
      
      depth = 0.01
      If left$(shp.name, Len(PREFIX_SPECIALSHAPE)) = PREFIX_SPECIALSHAPE Or shp.name = "A--DiagramArea" Then
        depth = ToNumber(ArReadValueFromAlternativeText(shp, "Height"))
      End If
      If dep.depth <> 0 Then depth = dep.depth
      If ToNumber(ArReadValueFromAlternativeText(shp, "Height")) > 0 Then depth = ToNumber(ArReadValueFromAlternativeText(shp, "Height"))
      
      
      pMiddle.X = shp.left + shp.width / 2
      pMiddle.Y = shp.top + shp.height / 2
      pMiddle.z = 0
      
      p(1).X = shp.left
      p(1).Y = shp.top
      p(1).z = 0
      
      p(4).X = shp.left + shp.width
      p(4).Y = shp.top
      p(4).z = 0

      p(5).X = shp.left
      p(5).Y = shp.top + shp.height
      p(5).z = 0
      
      p(8).X = shp.left + shp.width
      p(8).Y = shp.top + shp.height
      p(8).z = 0
      
      If shp.rotation <> 0 Then
        p(1) = PunktDrehen(pMiddle, shp.rotation, p(1))
        p(4) = PunktDrehen(pMiddle, shp.rotation, p(4))
        p(5) = PunktDrehen(pMiddle, shp.rotation, p(5))
        p(8) = PunktDrehen(pMiddle, shp.rotation, p(8))
      End If
      
      
      p(2).X = p(1).X
      p(2).Y = p(1).Y
      p(2).z = depth
      
      p(3).X = p(4).X
      p(3).Y = p(4).Y
      p(3).z = depth

      p(6).X = p(5).X
      p(6).Y = p(5).Y
      p(6).z = depth
      
      p(7).X = p(8).X
      p(7).Y = p(8).Y
      p(7).z = depth
      
      Print #file1, "o " & shp.name & "_" & CStr(ID)
      Print #file1, "usemtl Mat_" & shp.name & "_" & CStr(ID)
      
      For j = 1 To 8
        p(j).Y = ConvertPixelToLengthUnit(maxY - p(j).Y)
        p(j).X = ConvertPixelToLengthUnit(p(j).X)
        p(j).z = p(j).z
        Print #file1, "v " & ConvertToObjValueStr(p(j).X) & " " & ConvertToObjValueStr(p(j).Y) & " " & ConvertToObjValueStr(p(j).z)
      Next
      
      Print #file1, "f " & (f + 1) & " " & (f + 2) & " " & (f + 3) & " " & (f + 4)
      Print #file1, "f " & (f + 1) & " " & (f + 2) & " " & (f + 6) & " " & (f + 5)
      Print #file1, "f " & (f + 5) & " " & (f + 6) & " " & (f + 7) & " " & (f + 8)
      Print #file1, "f " & (f + 2) & " " & (f + 6) & " " & (f + 7) & " " & (f + 3)
      Print #file1, "f " & (f + 4) & " " & (f + 3) & " " & (f + 7) & " " & (f + 8)
      Print #file1, "f " & (f + 1) & " " & (f + 5) & " " & (f + 8) & " " & (f + 4)
      
      f = f + 8
    End If
  Next

  Close #file1
  
  Call ArStatusBarProgress("", 0)
  Exit Sub
  
  
ArCreateFileOBJ_Err:
  Close #file1
  
  Call ShowMsgBox("Fehler beim Speichern", "", "", "ok")

End Sub



Private Function ConvertToObjValueStr(d As Double) As String

  ConvertToObjValueStr = Replace(Format(d, "0.00000"), ",", ".")

End Function


Private Function ConvertToObjValue(d As String) As Double

  ConvertToObjValue = ToNumber(Replace(d, ",", "."))

End Function





