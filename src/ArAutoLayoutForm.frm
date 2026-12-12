VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArAutoLayoutForm 
   Caption         =   "UserForm1"
   ClientHeight    =   5670
   ClientLeft      =   230
   ClientTop       =   870
   ClientWidth     =   7870
   OleObjectBlob   =   "ArAutoLayoutForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArAutoLayoutForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass
Private NumTextBox1 As New NumTextBox
Private NumTextBox2 As New NumTextBox
Private NumTextBox3 As New NumTextBox
Private NumTextBox4 As New NumTextBox

Private onlyNull As Boolean
Private autoLayoutDepartment() As AutoLayoutDepartmentType
Private cancelProcess As Boolean
Private Const DRLP_MAX_ROWS = 2


Private Const MAX_ITERATIONS = 32000

Private Sub ComboBoxMethod_Click()
  Call UpdateParameters
End Sub



Private Sub CommandButtonCancel_Click()
  cancelProcess = True
  Unload Me
End Sub


Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.AutoLayout)
End Sub

Private Sub CommandButtonOk_Click()
Dim aisleWidth As Double
Dim minDistanceBetweenDepartments As Double
Dim iterations As Long
Dim useArcData As Boolean
Dim numberFirstRow As Long

On Error Resume Next

  If IsNull(ComboBoxMethod) Then Exit Sub
  
  aisleWidth = NumTextBox3.valueDouble
  minDistanceBetweenDepartments = NumTextBox2.valueDouble
  iterations = NumTextBox1.ValueLong
  numberFirstRow = NumTextBox4.ValueLong
  
  If ComboBoxMethod.ListIndex = 0 Then
    If onlyNull = True Then
      Call ShowMsgBox("Attention", "KeineDaten", "*" & ComboBoxMethod.value, "ok")
    Else
      Call ArArrangeDepartmentsByPosition
    End If
  Else
    If IsNull(ComboBoxDatasource) Then Exit Sub
    
    If ComboBoxDatasource.ListIndex = 0 Then
      useArcData = True
    Else
      useArcData = False
    End If
    
    'ARC? oder MF? überhaupt vorhanden
    If (ComboBoxDatasource.ListIndex = 0 And DepartmentsCount() = 0) Or _
       (ComboBoxDatasource.ListIndex = 1 And UBound(mfDepartmentslist) = 0) Then
      Call ShowMsgBox("Attention", "KeineDaten", "*" & ComboBoxDatasource.value, "ok")
      Exit Sub
    End If
    
    CommandButtonOk.Enabled = False
    
    If ComboBoxMethod.ListIndex = 1 Then
      'If SingleRowLayout(useArcData, iterations, minDistanceBetweenDepartments) = True Then Call ArArrangeDepartmentsByPosition
      If DoubleRowLayout(useArcData, iterations, minDistanceBetweenDepartments, 0, 0) = True Then Call ArArrangeDepartmentsByPosition
    ElseIf ComboBoxMethod.ListIndex = 2 Then
      If DoubleRowLayout(useArcData, iterations, minDistanceBetweenDepartments, aisleWidth, numberFirstRow) = True Then Call ArArrangeDepartmentsByPosition
    End If
  End If
  
  CommandButtonOk.Enabled = True
  cancelProcess = True
  Unload Me
End Sub




Private Sub UpdateParameters()
Dim B As Boolean
  
On Error Resume Next

  B = ComboBoxMethod.ListIndex > 0
  ComboBoxDatasource.Enabled = B
  Call Textbox_SetReadOnly(TextBox1, Not B)
  Call Textbox_SetReadOnly(TextBox2, Not B)
  Call Textbox_SetReadOnly(TextBox3, Not B)
  Call Textbox_SetReadOnly(TextBox4, Not B)

  Label4.Enabled = B
  Label5.Enabled = B
  Label6.Enabled = B
  LabelTb4.Enabled = B
  
End Sub


Private Sub TextBox1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
On Error Resume Next

  'TextBox1.value = CLng(ToNumber(TextBox1.value))
  If NumTextBox1.ValueLong > MAX_ITERATIONS Then TextBox1.value = MAX_ITERATIONS
  If NumTextBox1.ValueLong < 1 Then TextBox1.value = 1
End Sub

Private Sub TextBox2_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
On Error Resume Next

  'TextBox2.value = ToNumber(TextBox2.value)
  If NumTextBox2.valueDouble < 0 Then NumTextBox2.valueDouble = 0
End Sub

Private Sub TextBox3_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
On Error Resume Next

  'TextBox3.value = ToNumber(TextBox3.value)
  If NumTextBox3.valueDouble < 0 Then NumTextBox3.valueDouble = 0
End Sub

Private Sub TextBox4_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
Dim h As Integer

On Error Resume Next

  h = NumTextBox4.ValueLong
  
  If h < 0 Then
    NumTextBox4.valueDouble = 0
  ElseIf h > CInt(DepartmentsCount() / 2) Then
    NumTextBox4.valueDouble = CInt(DepartmentsCount() / 2)
  Else
    NumTextBox4.valueDouble = h
  End If
  
End Sub


Private Sub UserForm_Activate()
Dim unit As String
Dim shapesExists As Boolean
Dim i As Integer

On Error Resume Next

  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  Set ImageTitle.Picture = Application.CommandBars.GetImageMso("ObjectsRegroup", 48, 48)
  
  unit = ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "")
  
  Me.caption = Translate("buttonArAutoLayout")
  Label1.caption = Translate(Me.name & ".Label1")
  Label2.caption = Translate(Me.name & ".Label2")
  Label3.caption = Translate(Me.name & ".Label3")
  Label4.caption = Translate(Me.name & ".Label4")
  Label5.caption = Translate(Me.name & ".Label5") & " [" & unit & "]"
  Label6.caption = Translate(Me.name & ".Label6") & " [" & unit & "]"
  LabelTb4.caption = Translate(Me.name & ".LabelTb4")
  
  
  ComboBoxMethod.Clear
  For i = 1 To 3
    ComboBoxMethod.AddItem Translate(Me.name & ".OptionButton" & CStr(i))
  Next
  ComboBoxMethod.ListIndex = 0
  
  Label7.caption = Translate("Datenquelle")
  ComboBoxDatasource.Clear
  ComboBoxDatasource.AddItem Translate("Activity Relationship Chart")
  ComboBoxDatasource.AddItem Translate("Materialfluss") & " " & Translate("Von-Nach Tabelle")
  ComboBoxDatasource.ListIndex = 0
  
  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic("Anordnen", "AcceptInvitation", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonCancel
  Call PlusButton2.SetNameAndPic("Cancel", "WindowClose", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
    
  'CommandButtonHelp.visible = False
  
  Set NumTextBox1.TextBox = TextBox1
  Set NumTextBox2.TextBox = TextBox2
  Set NumTextBox3.TextBox = TextBox3
  Set NumTextBox4.TextBox = TextBox4
  
  NumTextBox1.AllowDecimalSeparator = False
  NumTextBox2.AllowDecimalSeparator = True
  NumTextBox3.AllowDecimalSeparator = True
  
  Call ReadDepartmentObjects
  onlyNull = True
  shapesExists = False
  For i = 1 To DepartmentsCount()
    If ArApp.departments(i).xPos > 0 Or ArApp.departments(i).ypos > 0 Then onlyNull = False
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ArApp.departments(i).department)) = True Then shapesExists = True
  Next
  
  
  If shapesExists = False Then
    Call ShowMsgBox("Attention", "KeineArbeitsplatzformen1", "KeineArbeitsplatzformen2", "ok")
    Unload Me
  End If
  
  Call UpdateParameters
  
  NumTextBox1.valueDouble = 1000
  NumTextBox2.valueDouble = 0
  NumTextBox3.valueDouble = 3
  NumTextBox4.valueDouble = CInt(DepartmentsCount() / 2)
  
  
  Call MfUpdateDepartmentslist(False)
  
End Sub


Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub



Private Function SingleRowLayout(useArcData As Boolean, iterations As Long, Optional minDistanceBetweenDepartments As Double = 0) As Boolean
Dim m As Integer
Dim i As Long
Dim j As Long
Dim shData As Worksheet
Dim dp As Integer
Dim bestCost As Double
Dim currentCost As Double
Dim bestLayout() As AutoLayoutDepartmentType
Dim oldLayout() As AutoLayoutDepartmentType
Dim xPos As Double
Dim maxBreite As Double
Dim temp As Double
Dim indexDepartment1 As Integer
Dim indexDepartment2 As Integer
Dim infoEach As Long
Dim baseXY As xyType

On Error Resume Next
 
  SingleRowLayout = False
  
  If iterations < 1 Or iterations > MAX_ITERATIONS Then Exit Function
  
  infoEach = CLng(iterations / 20)
  If infoEach = 0 Then infoEach = 1
  cancelProcess = False
  

  If MfUpdateMatrixFlow(useArcData) = False Then Exit Function
  
  baseXY = ArFindMinShapeCoordinates
  dp = DepartmentsCount()
  
  ReDim autoLayoutDepartment(dp)
  ReDim bestLayout(dp)
  ReDim oldLayout(dp)

  ' Lese Arbeitsplätze
  For i = 1 To dp
    autoLayoutDepartment(i).department = ArApp.departments(i).department
    autoLayoutDepartment(i).departmentIndex = i 'dp - i + 1
    If ArApp.departments(i).width = 0 Then
      autoLayoutDepartment(i).width = 1
    Else
      autoLayoutDepartment(i).width = ArApp.departments(i).width
    End If
    autoLayoutDepartment(i).height = ArApp.departments(i).height
    autoLayoutDepartment(i).row = 1
    autoLayoutDepartment(i).X = 0
    autoLayoutDepartment(i).Y = 0
  Next



  ' Initiale x-Koordinaten (naive Platzierung)
  Call SingleRowPlaceDepartments(minDistanceBetweenDepartments)

  bestCost = SingleRowCalculateCost()
  bestLayout = autoLayoutDepartment
  'Debug.Print "Startkosten:", bestCost
  
  Randomize Timer
  For i = 1 To iterations
    If i Mod infoEach = 0 Then
      CommandButtonOk.caption = Translate("Optimieren") & " " & Format(i / iterations, "0%")
      DoEvents
    End If
    If cancelProcess = True Then Exit For
  
    indexDepartment1 = Int((dp * Rnd) + 1)
    indexDepartment2 = Int((dp * Rnd) + 1)
    
    ' Tausche zwei Arbeitsplätze zufällig
    If indexDepartment1 <> indexDepartment2 Then
      'alte Positition sichern
      oldLayout = autoLayoutDepartment
      
      ' Tausche  Positionen
      j = autoLayoutDepartment(indexDepartment1).departmentIndex
      autoLayoutDepartment(indexDepartment1).departmentIndex = autoLayoutDepartment(indexDepartment2).departmentIndex
      autoLayoutDepartment(indexDepartment2).departmentIndex = j
      
      ' Neu platzieren
      Call SingleRowPlaceDepartments(minDistanceBetweenDepartments)
      currentCost = SingleRowCalculateCost
      
      DoEvents
      
      If currentCost <= bestCost Then '<= gleich ist wichtig, dass auch andere gleichwertige Lösungen weiter untersucht werden
        'Behalte bessere Lösung
        bestCost = currentCost
        bestLayout = autoLayoutDepartment
        'Debug.Print i, bestCost
      Else
        'Rückgängig machen
         autoLayoutDepartment = oldLayout
      End If
    End If
  Next
    
  
  If cancelProcess = False Then
    'Schreibe Ergebnisse zurück
    
    Set shData = Sheets(SHEET_INPUT) ' Arbeitsplätze
    For i = 1 To dp
      shData.Cells(ROW_INPUT_START + i - 1, COL_DEPARTMENT + 8).value = ConvertPixelToLengthUnit(baseXY.X) + bestLayout(i).X
      shData.Cells(ROW_INPUT_START + i - 1, COL_DEPARTMENT + 9).value = ConvertPixelToLengthUnit(baseXY.Y) + bestLayout(i).Y
    Next
    
    SingleRowLayout = True
  End If
End Function


' Funktion zur Berechnung der Kosten (gewichtete Distanzen)
Private Function SingleRowCalculateCost() '(Flussmatrix() As AutoLayoutMaterialFlowType, m As Integer) As Double
Dim result As Double
Dim i As Integer
Dim j As Integer
Dim distance As Double
Dim method As String

On Error Resume Next

  result = 0

  method = UCase(ReadWorkbookName(SHEET_INPUT, "diagram_length_calc_method", "0"))

  'alle Materiaflüsse durchlaufen
  For i = 1 To DepartmentsCount()
    For j = 1 To DepartmentsCount()
      If mfMatrixFlow(i, j) > 0 Then
        If method = "1" Then '1 = Manhatten
          distance = Abs((autoLayoutDepartment(i).X + autoLayoutDepartment(i).width / 2) - (autoLayoutDepartment(j).X + autoLayoutDepartment(j).width / 2)) + _
             Abs((autoLayoutDepartment(i).Y + autoLayoutDepartment(i).height / 2) - (autoLayoutDepartment(j).Y + autoLayoutDepartment(j).height / 2))
        Else '0=Euklid
          distance = Sqr(WorksheetFunction.Power((autoLayoutDepartment(i).X + autoLayoutDepartment(i).width / 2) - (autoLayoutDepartment(j).X + autoLayoutDepartment(j).width / 2), 2) + _
            WorksheetFunction.Power((autoLayoutDepartment(i).Y + autoLayoutDepartment(i).height / 2) - (autoLayoutDepartment(j).Y + autoLayoutDepartment(j).height / 2), 2))
        End If
      
        result = result + mfMatrixFlow(i, j) * distance
      End If
    Next
  Next
    
  SingleRowCalculateCost = result
End Function



Private Sub SingleRowPlaceDepartments(minDistanceBetweenDepartments As Double)
Dim i As Integer
Dim j As Integer
Dim xPos As Double
Dim arr() As AutoLayoutDepartmentType
Dim diff As Double

On Error Resume Next

  'alles übernehmen in Hilfsarray
  ReDim arr(DepartmentsCount())
  For i = 1 To DepartmentsCount()
    arr(i).department = autoLayoutDepartment(i).department
    arr(i).departmentIndex = autoLayoutDepartment(i).departmentIndex
    arr(i).X = 0
    arr(i).width = autoLayoutDepartment(i).width
  Next
  
  
  ' sortieren nach X-Position
  Call BubbleSortDepartmentsIndex(arr)
  
  
  'Positionen berechnen
  xPos = 0
  For i = 1 To DepartmentsCount()
    arr(i).X = xPos
    xPos = xPos + arr(i).width + minDistanceBetweenDepartments
  Next
  
  
  'Geänderte X-Position Arbeitsplatz wieder zuweisen
  For i = 1 To DepartmentsCount()
    For j = 1 To DepartmentsCount()
      If autoLayoutDepartment(i).department = arr(j).department Then
        autoLayoutDepartment(i).X = arr(j).X
      End If
    Next
  Next
    
End Sub


Private Sub BubbleSortDepartmentsIndex(ByRef arr() As AutoLayoutDepartmentType)
Dim i As Long
Dim j As Long
Dim temp As AutoLayoutDepartmentType
Dim upperBound As Long

On Error Resume Next
  
  upperBound = UBound(arr)
  If UBound(arr) = 0 Then Exit Sub 'Leeres Array

  For i = 1 To upperBound - 1
    For j = i + 1 To upperBound
      If arr(i).departmentIndex > arr(j).departmentIndex Then
        temp = arr(j)
        arr(j) = arr(i)
        arr(i) = temp
      End If
    Next
  Next
End Sub

Private Sub BubbleSortDepartmentsX(ByRef arr() As AutoLayoutDepartmentType)
Dim i As Long
Dim j As Long
Dim temp As AutoLayoutDepartmentType
Dim upperBound As Long

On Error Resume Next
  
  upperBound = UBound(arr)
  If UBound(arr) = 0 Then Exit Sub 'Leeres Array
 
  For i = 1 To upperBound - 1
    For j = i + 1 To upperBound
      If arr(i).X > arr(j).X Then
        temp = arr(j)
        arr(j) = arr(i)
        arr(i) = temp
      End If
    Next
  Next
End Sub




'##################################################################################################
'Double row layout problem


Private Function DoubleRowLayout(useArcData As Boolean, iterations As Long, minDistanceBetweenDepartments As Double, aisleWidth As Double, numberFirstRow As Long) As Boolean
'Dim numberFirstRow As Integer
Dim nfr As Integer
Dim m As Integer
Dim i As Long
Dim j As Long
Dim shData As Worksheet
Dim dp As Integer
Dim bestCost As Double
Dim currentCost As Double
Dim bestLayout() As AutoLayoutDepartmentType
Dim oldLayout() As AutoLayoutDepartmentType
Dim xPos As Double
Dim maxBreite As Double
Dim temp As Double
Dim indexDepartment1 As Integer
Dim indexDepartment2 As Integer
Dim infoEach As Long
Dim baseXY As xyType

On Error Resume Next

  
  DoubleRowLayout = False
 
  If iterations < 1 Or iterations > MAX_ITERATIONS Then Exit Function
  
  infoEach = CLng(iterations / 20)
  If infoEach = 0 Then infoEach = 1
  cancelProcess = False
  

  If MfUpdateMatrixFlow(useArcData) = False Then Exit Function
  
  
  baseXY = ArFindMinShapeCoordinates
  'Debug.Print "Base ", baseXY.x, baseXY.y
  
  dp = DepartmentsCount()
  'numberFirstRow = CInt(dp / 2)
  
  ReDim autoLayoutDepartment(dp)
  ReDim bestLayout(dp)
  ReDim oldLayout(dp)

  xPos = 0 'xpos ist noch egal, hauptsache aufsteigend
  
  ' Lese Arbeitsplätze
  nfr = 0
  For i = 1 To dp
    autoLayoutDepartment(i).department = ArApp.departments(i).department
    If ArApp.departments(i).width = 0 Then
      autoLayoutDepartment(i).width = 1
    Else
      autoLayoutDepartment(i).width = ArApp.departments(i).width
    End If
    autoLayoutDepartment(i).height = ArApp.departments(i).height
    
    nfr = nfr + 1
    If nfr <= numberFirstRow Then
      autoLayoutDepartment(i).row = 1 '(i Mod 2) + 1 ' Initial: abwechselnd Reihe 1 und 2
    Else
      autoLayoutDepartment(i).row = 2
    End If
    
    'y ist egal, wird später immer neu berechnet über .row
    
    autoLayoutDepartment(i).X = xPos
    xPos = xPos + autoLayoutDepartment(i).width + minDistanceBetweenDepartments
  Next

  ' Initiale x-Koordinaten (naive Platzierung)
  Call DoubleRowPlaceDepartments(minDistanceBetweenDepartments, aisleWidth)

  bestCost = SingleRowCalculateCost()
  bestLayout = autoLayoutDepartment
  'Debug.Print "Startkosten:", bestCost
  
  Randomize Timer
  For i = 1 To iterations
    If i Mod infoEach = 0 Then
      CommandButtonOk.caption = Translate("Optimieren") & " " & Format(i / iterations, "0%")
      DoEvents
    End If
    If cancelProcess = True Then Exit For
  
    indexDepartment1 = Int((dp * Rnd) + 1)
    indexDepartment2 = Int((dp * Rnd) + 1)
    
    ' Tausche zwei Arbeitsplätze zufällig
    If indexDepartment1 <> indexDepartment2 Then
      'alte Positition sichern
      oldLayout = autoLayoutDepartment
      
      ' Tausche Reihen
      j = autoLayoutDepartment(indexDepartment1).row
      autoLayoutDepartment(indexDepartment1).row = autoLayoutDepartment(indexDepartment2).row
      autoLayoutDepartment(indexDepartment2).row = j
      
      'Tausche X Position
      temp = autoLayoutDepartment(indexDepartment1).X
      autoLayoutDepartment(indexDepartment1).X = autoLayoutDepartment(indexDepartment2).X
      autoLayoutDepartment(indexDepartment2).X = temp
      
      
      ' Neu platzieren
      Call DoubleRowPlaceDepartments(minDistanceBetweenDepartments, aisleWidth)
      currentCost = SingleRowCalculateCost()
      
      DoEvents
      
      If currentCost <= bestCost Then '<= gleich ist wichtig, dass auch andere gleichwertige Lösungen weiter untersucht werden
        'Behalte bessere Lösung
        bestCost = currentCost
        bestLayout = autoLayoutDepartment
        'Debug.Print i, bestCost
      Else
        'Rückgängig machen
         autoLayoutDepartment = oldLayout
      End If
    End If
    
    
  Next
    
  
  If cancelProcess = False Then
    'Schreibe Ergebnisse zurück
    
    Set shData = Sheets(SHEET_INPUT) ' Arbeitsplätze
    For i = 1 To dp
      shData.Cells(ROW_INPUT_START + i - 1, COL_DEPARTMENT + 8).value = ConvertPixelToLengthUnit(baseXY.X) + bestLayout(i).X
      shData.Cells(ROW_INPUT_START + i - 1, COL_DEPARTMENT + 9).value = ConvertPixelToLengthUnit(baseXY.Y) + bestLayout(i).Y
    Next
    Debug.Print "DoubleRowLayout ready", bestCost
    DoubleRowLayout = True
  End If

End Function


Private Sub DoubleRowPlaceDepartments(minDistanceBetweenDepartments As Double, aisleWidth As Double)
Dim i As Integer
Dim j As Integer
Dim xPos As Double
Dim arr() As AutoLayoutDepartmentType
Dim diff As Double
Dim currentRow As Integer
Dim maxHeight As Double

On Error Resume Next
  'alles übernehmen in Hilfsarray
  'Debug.Print "Neues Array", currentRow
  
  For currentRow = 1 To DRLP_MAX_ROWS
  
    ReDim arr(0)
  
    'xPos = 0
    For i = 1 To UBound(autoLayoutDepartment)
      If currentRow = autoLayoutDepartment(i).row Then
        j = UBound(arr) + 1
        ReDim Preserve arr(j)
        arr(j).department = autoLayoutDepartment(i).department
        'arr(j).departmentIndex = autoLayoutDepartment(i).departmentIndex
        'arr(j).row = autoLayoutDepartment(i).row
        'arr(j).y = autoLayoutDepartment(i).y    --> y ist egal, wird am Ende berechnet
        arr(j).width = autoLayoutDepartment(i).width
        arr(j).X = autoLayoutDepartment(i).X
        'xPos = xPos + autoLayoutDepartment(i).width + minDistanceBetweenDepartments
      End If
    Next
    
    
    '
'    Debug.Print
'    Debug.Print "VORHER:"
'    For j = 1 To UBound(arr)
'      Debug.Print arr(j).x & " ";
'    Next
'    Debug.Print
'
    
     'sortieren nach X
    Call BubbleSortDepartmentsX(arr)
    
'    Debug.Print
'    Debug.Print "NACHH.:"
'    For j = 1 To UBound(arr)
'      Debug.Print arr(j).x & " ";
'    Next
'    Debug.Print
'    Debug.Print
    
    
    'X neu berechnen, je Reihe, anfangen bei 0
    xPos = 0
    For j = 1 To UBound(arr)
      arr(j).X = xPos
      xPos = xPos + arr(j).width + minDistanceBetweenDepartments
    Next
    
  
    
    'Geänderte X-Position Arbeitsplatz wieder zuweisen
    For j = 1 To UBound(arr)
      For i = 1 To UBound(autoLayoutDepartment)
        If arr(j).department = autoLayoutDepartment(i).department Then
          autoLayoutDepartment(i).X = arr(j).X
        End If
      Next
    Next
    
  Next currentRow
    
    
  'y Positionen anpassen
    
  'max Breite finden in Reihe 1
  maxHeight = 0
  For j = 1 To UBound(autoLayoutDepartment)
    If autoLayoutDepartment(j).row = 1 And maxHeight < autoLayoutDepartment(j).height Then maxHeight = autoLayoutDepartment(j).height
  Next
  
  'Reihen anpassen, ausgerichtet am Weg
  For j = 1 To UBound(autoLayoutDepartment)
    If autoLayoutDepartment(j).row = 1 Then
      autoLayoutDepartment(j).Y = maxHeight - autoLayoutDepartment(j).height
    Else
      autoLayoutDepartment(j).Y = maxHeight + aisleWidth
    End If
  Next
    
    
End Sub


Private Function ArFindMinShapeCoordinates() As xyType
Dim X As Double
Dim Y As Double
Dim i As Integer
Dim shp As Shape

On Error GoTo ArFindMinShapeCoordinates_Err

  X = -1
  Y = -1
  
  ArFindMinShapeCoordinates.X = X
  ArFindMinShapeCoordinates.Y = Y
  
  For i = 1 To DepartmentsCount()
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ArApp.departments(i).department)) = True Then
      Set shp = ActiveSheet.Shapes(GetDepartmentShapename(ArApp.departments(i).department))
      If shp.left < X Or X = -1 Then X = shp.left
      If shp.top < Y Or Y = -1 Then Y = shp.top
    End If
  Next
  
  ArFindMinShapeCoordinates.X = X
  ArFindMinShapeCoordinates.Y = Y
  
  Exit Function
  
ArFindMinShapeCoordinates_Err:

End Function




