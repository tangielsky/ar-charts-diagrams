Attribute VB_Name = "ArLayoutModul"
Option Explicit

Type AutoLayoutDepartmentType
  department As String
  departmentIndex As Integer
  departmentIndexOld As Integer
  width As Double
  height As Double
  X As Double
  Y As Double
  oldX As Double
  oldY As Double
  row As Integer ' 1 oder 2 für die jeweilige Reihe
End Type


Private Function ArStoreDepartmentCoordinateAndConvert(department As String, X As Double, Y As Double, factor As Double) As Boolean
Dim i As Integer
Dim shp As Shape
Dim shData As Worksheet
Dim ris As Long
Dim d As String
Dim cd As Integer
Dim unitW As Double
Dim unitH As Double

'nur für den Import aus Zwischenablage


On Error GoTo ArStoreDepartmentCoordinateAndConvert_Err

  ArStoreDepartmentCoordinateAndConvert = False


  Set shData = Sheets(SHEET_INPUT)

  ris = ROW_INPUT_START
  cd = COL_DEPARTMENT
  i = 0
  Do
    If shData.Cells(ris + i, cd) <> "" Then
      d = Sheets(SHEET_INPUT).Cells(i + ris, cd)
      If d = department Then
        shData.Cells(i + ris, cd + 8) = X * factor
        shData.Cells(i + ris, cd + 9) = Y * factor
        ArStoreDepartmentCoordinateAndConvert = True
        Exit Function
      End If
    End If

    i = i + 1
  Loop Until shData.Cells(ris + i, cd) = ""
  
  Exit Function
  
ArStoreDepartmentCoordinateAndConvert_Err:

End Function



Sub ArArrangeDepartmentsByPosition()
Dim i As Integer
Dim shp As Shape
Dim control As IRibbonControl

On Error GoTo ArArrangeDepartmentsByPosition_Err

  'nur mit Längenmaßstab
  If ShapeExists(ActiveSheet.name, "DiagramLengthScale") = False Then Exit Sub
  
  Call ReadDepartmentObjects
  For i = 1 To DepartmentsCount()
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ArApp.departments(i).department)) = True Then
      Set shp = ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department))
      shp.left = ConvertLengthUnitToPixel(ArApp.departments(i).xPos)
      shp.top = ConvertLengthUnitToPixel(ArApp.departments(i).ypos)
      shp.rotation = ArApp.departments(i).rotation
    End If
  Next
  
  Call onRibbonArCalcScore(control)
  
  Exit Sub
  
ArArrangeDepartmentsByPosition_Err:

End Sub



Sub ArExportDepartmentCoordinates(sheetNameLayout As String, startDepartmentCode As String, sheetNameExport As String, startCell As String)
Dim i As Integer
Dim shpStart As Shape
Dim shpDepartment As Shape
Dim start As xyType
Dim curr As xyType
Dim posi As xyType
Dim dest As xyType
Dim dlcShp As Double
Dim p As Integer
Dim withUnits As Boolean
Dim unit As String

On Error GoTo ArExportDepartmentCoordinates_Err

  If SheetExists(sheetNameExport) = False Then Exit Sub
  If ShapeExists(sheetNameLayout, GetDepartmentShapename(startDepartmentCode)) = False Then Exit Sub
  
  withUnits = ShapeExists(sheetNameLayout, "DiagramLengthScale")

  Set shpStart = Sheets(sheetNameLayout).Shapes(GetDepartmentShapename(startDepartmentCode))
  'Mitte berechnen
  start.X = shpStart.left + shpStart.width / 2
  start.Y = shpStart.top + shpStart.height / 2
  
  'Überschriften
  dest.X = Range(startCell).column
  dest.Y = Range(startCell).row
  Sheets(sheetNameExport).Cells(dest.Y, dest.X) = Translate("Arbeitsplatz")
  If withUnits = True Then
    dlcShp = ActiveSheet.Shapes("DiagramLengthScale").width
    unit = ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "")
    Sheets(sheetNameExport).Cells(dest.Y, dest.X + 1) = "X [" & unit & "]"
    Sheets(sheetNameExport).Cells(dest.Y, dest.X + 2) = "Y [" & unit & "]"
  Else
    Sheets(sheetNameExport).Cells(dest.Y, dest.X + 1) = "X [pixel]"
    Sheets(sheetNameExport).Cells(dest.Y, dest.X + 2) = "Y [pixel]"
  End If
  
  
  p = 0
  Call ReadDepartmentObjects
  For i = 1 To DepartmentsCount()
    If ShapeExists(sheetNameLayout, GetDepartmentShapename(ArApp.departments(i).department)) = True Then
      p = p + 1
      Sheets(sheetNameExport).Cells(dest.Y + p, dest.X) = ArApp.departments(i).department
      Set shpDepartment = Sheets(sheetNameLayout).Shapes(GetDepartmentShapename(ArApp.departments(i).department))
       
      'Mitte berechnen
      curr.X = shpDepartment.left + shpDepartment.width / 2
      curr.Y = shpDepartment.top + shpDepartment.height / 2
       
      'Position berechnen
      posi.X = curr.X - start.X
      posi.Y = curr.Y - start.Y
      
       
      Sheets(sheetNameExport).Cells(dest.Y + p, dest.X + 1) = ConvertPixelToLengthUnit(posi.X)
      Sheets(sheetNameExport).Cells(dest.Y + p, dest.X + 2) = ConvertPixelToLengthUnit(posi.Y)
       
    End If
     
   
  Next

  Exit Sub
  
ArExportDepartmentCoordinates_Err:

End Sub






Sub ArImportCoordinatesFromClipboard()
Dim clipboardText As String
Dim dataObj As MSForms.DataObject
Dim arr() As String
Dim coord() As String
Dim i As Integer
Dim j As Integer
Dim X As Double
Dim Y As Double
Dim minX As Double
Dim minY As Double
Dim factor As Double
Dim w As Double
Dim h As Double
Dim result As Boolean

On Error GoTo ArImportCoordinatesFromClipboard_Err

  result = False
  
  Call ReadDepartmentObjects
  
  factor = 0
  
  Set dataObj = New MSForms.DataObject
  dataObj.GetFromClipboard

  clipboardText = dataObj.GetText
  arr = Split(clipboardText, vbNewLine)
  
  If arr(0) <> "code,x,y,w,h" Then Exit Sub
  
  minX = -1
  minY = -1
  For i = 1 To UBound(arr)
    If arr(i) <> "" Then
      coord = Split(arr(i), Chr$(9))
      If LBound(coord) = 0 And UBound(coord) = 4 Then
        w = ToNumber(coord(3)) / 100
        h = ToNumber(coord(4)) / 100
        X = ToNumber(coord(1)) / 100
        Y = ToNumber(coord(2)) / 100
        If minX = -1 Or X < minX Then minX = X
        If minY = -1 Or Y < minY Then minY = Y
      End If
    End If
  Next
  
  For i = 1 To UBound(arr)
    If arr(i) <> "" Then
      coord = Split(arr(i), Chr$(9))
      If LBound(coord) = 0 And UBound(coord) = 4 Then
        
        w = ToNumber(coord(3)) / 100
        h = ToNumber(coord(4)) / 100
        X = ToNumber(coord(1)) / 100 - minX
        Y = ToNumber(coord(2)) / 100 - minY
        
        If i = 1 Then
          'Faktor ermitteln
          If w > 0 Then
            For j = 1 To DepartmentsCount()
              If ArApp.departments(j).department = coord(0) Then
                factor = ArApp.departments(j).width / w
              End If
            Next
          End If
        End If
        
        If factor <> 0 Then
          result = result Or ArStoreDepartmentCoordinateAndConvert(coord(0), X, Y, factor)
        End If
      End If
    End If
  Next
  
  
  Set dataObj = Nothing
  
  If result = True Then
    Call ShowMsgBox("Attention", "ImportFDGErfolg1", "", "ok")
  Else
    Call ShowMsgBox("Attention", "FehlerImportFDG1", "FehlerImportFDG2", "ok")
  End If
  
  
  Exit Sub
  
ArImportCoordinatesFromClipboard_Err:

End Sub


Sub ArSaveToFDG()
Dim filename As Variant

On Error Resume Next
  
  filename = Application.GetSaveAsFilename( _
    InitialFileName:="FDG.html", _
    FileFilter:="HTML " & Translate("Datei") & " (*.html), *.html", _
    title:=Translate("buttonArDiagramExportFDG"))

  If filename = False Then
    Exit Sub
  Else
    Call ArCreateForceDirectedGraph(CStr(filename))
    If Dir(filename) = True Then
      ActiveWorkbook.FollowHyperlink filename, , True
    End If
  End If
End Sub

Private Function ArrowsExists(ByVal arr As Variant, value As String) As Boolean
Dim i As Integer
  ArrowsExists = False
  For i = 1 To UBound(arr)
    If arr(i) = value Then
      ArrowsExists = True
      Exit Function
    End If
  Next
  
End Function


Private Sub ArCreateForceDirectedGraph(filename As String)
Dim shp As Shape
Dim constWorkcenters As String
Dim constFlow As String
Dim constX As String
Dim i As Integer
Dim j As Integer
Dim s As String
Dim txt As String
Dim arrows() As String
Dim hasFlow As Boolean
Dim msgText As String
Dim p As Double
Dim rt As RatingType

On Error Resume Next

  Application.Cursor = xlWait
  msgText = "Export Force-Directed-Graph"
  
  Call ArStatusBarProgress(msgText, 0)

  Call MfUpdateMatrixFlow

'alle Arbeitsplatzshapes übernehmen
  Call ReadListRatings
  Call ReadDepartmentObjects(True)

  constWorkcenters = ""
  For i = 1 To DepartmentsCount()
   'If ArApp.departments(i).department = "UCV" Then Debug.Print ArApp.departments(i).currentShape.ShapeExists
    If ArApp.departments(i).currentShape.ShapeExists = True Then
   '   hasFlow = False
   '   For j = 1 To DepartmentsCount()
   '     If mfMatrixFlow(i, j) > 0 Then
   '       hasFlow = True
   '     End If
   '   Next
      ArApp.departments(i).currentShape.ShapeExists = IstShapeVerbunden(GetDepartmentShapename(ArApp.departments(i).department))
    
      If ArApp.departments(i).currentShape.ShapeExists = True Then
        Set shp = ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department))
        constWorkcenters = constWorkcenters & "    { " & _
          "id: " & Chr$(34) & ArApp.departments(i).department & Chr$(34) & ", " & _
          "description: " & Chr$(34) & TextToHTML(shp.TextFrame2.TextRange.Characters.text) & Chr$(34) & ", " & _
          "color: " & Chr$(34) & HexColor(shp.Fill.foreColor.RGB) & Chr$(34) & ", " & _
          "width: " & Replace(CStr(shp.width), ",", ".") & ", " & _
          "height: " & Replace(CStr(shp.height), ",", ".") & " }," & vbNewLine
        Set shp = Nothing
      End If
    End If
  Next
  
  
  Call ArStatusBarProgress(msgText, 0.2)
  ReDim arrows(0)
  For i = 1 To DepartmentsCount()
    If ArApp.departments(i).currentShape.ShapeExists = True Then
      For j = 1 To DepartmentsCount()
        If ArApp.departments(j).currentShape.ShapeExists = True And mfMatrixFlow(i, j) > 0 Then
          s = PREFIX_MATERIALFLOW & ArApp.departments(i).department & "-" & ArApp.departments(j).department
          If ShapeExists(ActiveSheet.name, s) = True Then
            ReDim Preserve arrows(UBound(arrows) + 1)
            arrows(UBound(arrows)) = s
          End If
        End If
      Next
    End If
  Next
  
  Call ArStatusBarProgress(msgText, 0.5)
  p = 0
  'alle Materialflüsse zwischen den Arbeitsplätzen suchen
  constFlow = ""
  constX = ""
  For i = 1 To DepartmentsCount()
    For j = 1 To DepartmentsCount()
      If i <> j And ArApp.departments(i).currentShape.ShapeExists = True And ArApp.departments(j).currentShape.ShapeExists = True Then
        p = i / DepartmentsCount() / 2
        Call ArStatusBarProgress(msgText, 0.5 + p)
       
        DoEvents
        s = PREFIX_MATERIALFLOW & ArApp.departments(i).department & "-" & ArApp.departments(j).department
        
        If ArrowsExists(arrows, s) = True Then
        'If ShapeExists(ActiveSheet.name, s) = True Then
          Set shp = ActiveSheet.Shapes(s)
          constFlow = constFlow & "    { " & _
            "source: " & Chr$(34) & ArApp.departments(i).department & Chr$(34) & ", " & _
            "target: " & Chr$(34) & ArApp.departments(j).department & Chr$(34) & ", " & _
            "color: " & Chr$(34) & HexColor(shp.Line.foreColor.RGB) & Chr$(34) & ", " & _
            "thickness: " & Replace(CStr(shp.Line.Weight), ",", ".") & " }," & vbNewLine
        Else
          s = PREFIX_RATINGLINE & ArApp.departments(i).department & "-" & ArApp.departments(j).department
          If ShapeExists(ActiveSheet.name, s) = True Then
            DoEvents
            Set shp = ActiveSheet.Shapes(s)
            'ARC=X?
            rt = GetRatingByDepartments(ArApp.departments(i).department, ArApp.departments(j).department)
            If rt.type = "X" Then
              constX = constX & "    { " & _
                "source: " & Chr$(34) & ArApp.departments(i).department & Chr$(34) & ", " & _
                "target: " & Chr$(34) & ArApp.departments(j).department & Chr$(34) & ", " & _
                "color: " & Chr$(34) & HexColor(shp.Line.foreColor.RGB) & Chr$(34) & ", " & _
                "distance: 100 }," & vbNewLine
            Else
              constFlow = constFlow & "    { " & _
                "source: " & Chr$(34) & ArApp.departments(i).department & Chr$(34) & ", " & _
                "target: " & Chr$(34) & ArApp.departments(j).department & Chr$(34) & ", " & _
                "color: " & Chr$(34) & HexColor(shp.Line.foreColor.RGB) & Chr$(34) & ", " & _
                "thickness: " & Replace(CStr(shp.Line.Weight), ",", ".") & " }," & vbNewLine
            End If
          End If
        End If
      End If
    Next
  Next
  
  If right$(constWorkcenters, Len("," & vbNewLine)) = "," & vbNewLine Then constWorkcenters = left$(constWorkcenters, Len(constWorkcenters) - Len("," & vbNewLine))
  If right$(constFlow, Len("," & vbNewLine)) = "," & vbNewLine Then constFlow = left$(constFlow, Len(constFlow) - Len("," & vbNewLine))
  If right$(constX, Len("," & vbNewLine)) = "," & vbNewLine Then constX = left$(constX, Len(constX) - Len("," & vbNewLine))
  
  s = "const inputWorkcenters = [" & vbNewLine
  s = s & constWorkcenters & vbNewLine
  s = s & "    ];" & vbNewLine
  s = s & "" & vbNewLine
  
  s = s & "const inputFlow = [" & vbNewLine
  s = s & constFlow & vbNewLine
  s = s & "    ];" & vbNewLine
  
  s = s & "const inputXRelations = [" & vbNewLine
  s = s & constX & vbNewLine
  s = s & "    ];" & vbNewLine
    
    
  txt = ThisWorkbook.Sheets(SHEET_SETUP).Shapes("code_fdg").TextFrame2.TextRange.Characters.text
  txt = Replace(txt, "{{code_const}}", s)
  txt = Replace(txt, Chr$(11), " ")
  
  Call SaveTextAsUTF8WithOpen(filename, txt)
  
  Call ArStatusBarProgress("", 0)
  
  Application.Cursor = xlDefault
  
End Sub



Private Function HexColor(rgbColor As Long) As String
    Dim r As Long
    Dim G As Long
    Dim B As Long
    r = rgbColor Mod 256            ' Roter Anteil
    G = (rgbColor \ 256) Mod 256    ' Grüner Anteil
    B = (rgbColor \ 256 \ 256) Mod 256 ' Blauer Anteil
    
    HexColor = "#" & right("0" & Hex(r), 2) & _
                 right("0" & Hex(G), 2) & _
                 right("0" & Hex(B), 2)

End Function

Private Function TextToHTML(InputText As String) As String
    ' Funktion zum Konvertieren von Text in HTML-kompatibles Format
    Dim result As String
    
    ' Eingabetext bereinigen
    result = InputText
    
    ' Sonderzeichen für HTML ersetzen
    result = Replace(result, "&", "&amp;")
    result = Replace(result, "<", "&lt;")
    result = Replace(result, ">", "&gt;")
    result = Replace(result, """", "&quot;")
    result = Replace(result, "'", "&#39;")
    
    ' Deutsche Umlaute und Sonderzeichen ersetzen
'    Result = Replace(Result, "Ä", "&Auml;")
'    Result = Replace(Result, "ä", "&auml;")
'    Result = Replace(Result, "Ö", "&Ouml;")
'    Result = Replace(Result, "ö", "&ouml;")
'    Result = Replace(Result, "Ü", "&Uuml;")
'    Result = Replace(Result, "ü", "&uuml;")
'    Result = Replace(Result, "ß", "&szlig;")
    
    ' Zeilenumbrüche in HTML-Breaks umwandeln
    result = Replace(result, Chr$(11), " ")
    result = Replace(result, vbNewLine, " ")
    result = Replace(result, vbCrLf, " ")
    result = Replace(result, vbLf, " ")
    result = Replace(result, vbCr, " ")
    
    
    ' Leerzeichen und Tabulatoren behandeln
    result = Replace(result, "  ", "&nbsp;&nbsp;")
    result = Replace(result, vbTab, "&nbsp;&nbsp;&nbsp;&nbsp;")
    
    TextToHTML = result
End Function




Private Sub SaveTextAsUTF8WithOpen(filePath As String, TextContent As String, Optional IncludeBOM As Boolean = False)
    ' Speichert den angegebenen Text in einer Datei mit UTF-8 Codierung unter Verwendung des Open-Befehls
    Dim FileNum As Integer
    Dim ByteArray() As Byte
    Dim Stream As Object
    
    ' ADODB.Stream verwenden, um Text in UTF-8 Bytes zu konvertieren
    Set Stream = CreateObject("ADODB.Stream")
    With Stream
        .type = 2 ' Text-Modus
        .Charset = "utf-8"
        .Open
        .WriteText TextContent
        .position = 0
        .type = 1 ' Binärmodus
        .position = IIf(IncludeBOM, 0, 3) ' BOM überspringen, wenn nicht gewünscht
        ByteArray = .read
        .Close
    End With
    Set Stream = Nothing
    
    ' Datei im Binärmodus öffnen und schreiben
    FileNum = FreeFile
    Open filePath For Binary Access Write As #FileNum
    Put #FileNum, , ByteArray
    Close #FileNum
End Sub

Private Function IstShapeVerbunden(targetShapeName As String) As Boolean
Dim shp As Shape
Dim connectedShape As Shape
Dim targetShape As Shape
    
On Error Resume Next

  Set targetShape = ActiveSheet.Shapes(targetShapeName)
  For Each shp In ActiveSheet.Shapes
    ' Konnektoren haben eine 'ConnectorFormat' Eigenschaft
    With shp.ConnectorFormat
        ' Prüfen, ob das Ende des Konnektors verbunden ist
      If .Parent.Connector Then 'Stellt sicher, dass es sich um ein Verbindungsobjekt handelt
          ' Prüfen, ob der Start des Konnektors am Ziel-Shape angedockt ist
        If .BeginConnected Then
          Set connectedShape = .BeginConnectedShape
          If Not connectedShape Is Nothing Then
            If connectedShape.name = targetShape.name Then
              IstShapeVerbunden = True
              Exit Function ' Verbindung gefunden, Funktion beenden
            End If
          End If
        End If
        
        ' Prüfen, ob das Ende des Konnektors am Ziel-Shape angedockt ist
        If .EndConnected Then
          Set connectedShape = .EndConnectedShape
          If Not connectedShape Is Nothing Then
            If connectedShape.name = targetShape.name Then
              IstShapeVerbunden = True
              Exit Function ' Verbindung gefunden, Funktion beenden
            End If
          End If
        End If
      End If
    End With
  Next
    
  IstShapeVerbunden = False
End Function


Sub ArStatusBarProgress(msgText As String, progress As Double)
Dim i As Integer
Dim d As Double
Dim s As String


  If msgText = "" Then
    Application.StatusBar = ""
    Exit Sub
  End If
  
  d = progress
  If d > 1 Then d = 1
  If d < 0 Then d = 0
  
  s = ""
  For i = 1 To CInt(d * 10)
    s = s & ChrW(9608)
  Next
  
  For i = 1 To 10 - Len(s)
    s = s & ChrW(9617)
  Next
  
  Application.StatusBar = s & "  " & msgText
End Sub
