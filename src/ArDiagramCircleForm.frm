VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArDiagramCircleForm 
   Caption         =   "Relationship Diagram entwickeln"
   ClientHeight    =   6010
   ClientLeft      =   110
   ClientTop       =   390
   ClientWidth     =   3940
   OleObjectBlob   =   "ArDiagramCircleForm.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'Fenstermitte
End
Attribute VB_Name = "ArDiagramCircleForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass
Private PlusButton4 As New PlusButtonClass
Private PlusButton5 As New PlusButtonClass
Private PlusButton6 As New PlusButtonClass
Private PlusButton7 As New PlusButtonClass
Private PlusButton8 As New PlusButtonClass

Private circleSheetname As String



Private Function changesAllowed(Optional showMessage As Boolean = True) As Boolean
  If ActiveSheet.name = circleSheetname Then
    changesAllowed = True
  Else
    changesAllowed = False
    If showMessage = True Then
      Call ShowMsgBox("Attention", "ArDiagramCircleForm.Error1.1", "ArDiagramCircleForm.Error1.2", "ok")
    End If
  End If
  
  
End Function

Private Sub CommandButton1_Click()
'neu zeichnen
  Call CircleDiagramUpdate
End Sub

Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub



Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.ArDiagramInsert)
End Sub




Private Sub CommandButtonMoveAllCounterClockwise_Click()
Dim i As Integer
Dim s As String
  
On Error Resume Next

  If changesAllowed = False Then Exit Sub

  s = ListBox1.List(0)
  For i = 0 To ListBox1.ListCount - 2
    ListBox1.List(i) = ListBox1.List(i + 1)
  Next
  ListBox1.List(ListBox1.ListCount - 1) = s
  
  Call CircleDiagramUpdate
  
End Sub

Private Sub CommandButtonMoveAllClockwise_Click()
Dim i As Integer
Dim s As String

On Error Resume Next

  If changesAllowed = False Then Exit Sub
  
  s = ListBox1.List(ListBox1.ListCount - 1)
  For i = ListBox1.ListCount - 1 To 1 Step -1
    ListBox1.List(i) = ListBox1.List(i - 1)
  Next
  ListBox1.List(0) = s
  
  Call CircleDiagramUpdate

End Sub

Private Sub CommandButtonMoveClockwise_Click()
Dim index As Integer
Dim sTemp As String

On Error Resume Next

  If ListBox1.ListIndex < 0 Then Exit Sub
  
  If changesAllowed = False Then Exit Sub
  
  sTemp = ListBox1.List(ListBox1.ListIndex)
  
  If ListBox1.ListIndex >= ListBox1.ListCount - 1 Then
    ListBox1.List(ListBox1.ListIndex) = ListBox1.List(0)
    ListBox1.List(0) = sTemp
    ListBox1.ListIndex = 0
  Else
    ListBox1.List(ListBox1.ListIndex) = ListBox1.List(ListBox1.ListIndex + 1)
    ListBox1.List(ListBox1.ListIndex + 1) = sTemp
    ListBox1.ListIndex = ListBox1.ListIndex + 1
  End If
  
  Call CircleDiagramUpdate
End Sub

Private Sub CommandButtonMoveCounterClockwise_Click()
Dim index As Integer
Dim sTemp As String
 
On Error Resume Next

  If ListBox1.ListIndex < 0 Then Exit Sub

  If changesAllowed = False Then Exit Sub

  sTemp = ListBox1.List(ListBox1.ListIndex)
  
  If ListBox1.ListIndex = 0 Then
    ListBox1.List(ListBox1.ListIndex) = ListBox1.List(ListBox1.ListCount - 1)
    ListBox1.List(ListBox1.ListCount - 1) = sTemp
    ListBox1.ListIndex = ListBox1.ListCount - 1
  Else
    ListBox1.List(ListBox1.ListIndex) = ListBox1.List(ListBox1.ListIndex - 1)
    ListBox1.List(ListBox1.ListIndex - 1) = sTemp
    ListBox1.ListIndex = ListBox1.ListIndex - 1
  End If

  Call CircleDiagramUpdate
End Sub

Private Sub Frame1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call UserForm_MouseMove(Button, Shift, X, Y)
End Sub



Private Sub ListBox1_Click()
Dim i As Integer

On Error Resume Next
  
  If changesAllowed = False Then Exit Sub

  For i = 0 To ListBox1.ListCount - 1
    If ListBox1.selected(i) = True Then
      If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ListBox1.List(i))) = True Then
        ActiveSheet.Shapes(GetDepartmentShapename(ListBox1.List(i))).Select
        Exit For
      End If
    End If
  Next

End Sub

Private Sub UserForm_Activate()
'
End Sub

Private Sub UserForm_Initialize()
Dim i As Integer
Dim j As Integer
Dim top As Double
Dim left As Double
Dim count As Integer
Dim shp As Shape
Dim shpTemplate As Shape
Dim dlc As Double
Dim w As Double
Dim h As Double
Dim sw As Double
Dim sh As Double
Dim dt As Double
Dim s As String
Dim s2 As String
Dim text As String
Dim xy As xyType
Dim arr() As String
Dim hasValidCircleDiagram As Boolean
Dim dit As DepartmentInsertType
Dim ds As DefinedShapeType

On Error Resume Next

  circleSheetname = ActiveSheet.name

  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  Me.caption = Translate(Me.name & ".Caption") & ": " & circleSheetname
  Label1.caption = Translate("Arbeitsplätze")
  LabelMoveOne.caption = Translate("NurAusgewählter")
  LabelMoveAll.caption = Translate("Alle")
  
  
  Set PlusButton2.PlusButton = CommandButtonCancel
  Call PlusButton2.SetNameAndPic("Close", "WindowClose", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
  
  Set PlusButton4.PlusButton = CommandButtonMoveCounterClockwise
  Call PlusButton4.SetNameAndPic("", "_3DTiltRightClassic", 32, 32)
  CommandButtonMoveCounterClockwise.ControlTipText = Translate("KreisdiagrammObjektGegenUhrzeiger")
  
  Set PlusButton5.PlusButton = CommandButtonMoveClockwise
  Call PlusButton5.SetNameAndPic("", "_3DTiltLeftClassic", 32, 32)
  CommandButtonMoveClockwise.ControlTipText = Translate("KreisdiagrammObjektUhrzeiger")
  
  Set PlusButton6.PlusButton = CommandButtonMoveAllCounterClockwise
  Call PlusButton6.SetNameAndPic("", "_3DTiltRightClassic", 32, 32)
  CommandButtonMoveAllCounterClockwise.ControlTipText = Translate("KreisdiagrammAlleGegenUhrzeiger")
  
  Set PlusButton7.PlusButton = CommandButtonMoveAllClockwise
  Call PlusButton7.SetNameAndPic("", "_3DTiltLeftClassic", 32, 32)
  CommandButtonMoveAllClockwise.ControlTipText = Translate("KreisdiagrammAlleUhrzeiger")
  
  Set PlusButton8.PlusButton = CommandButton1
  Call PlusButton8.SetNameAndPic("", "Repeat", 32, 32)
  CommandButton1.ControlTipText = Translate("KreisdiagrammNeuzeichnen")
  
  
  'Arbeitsplätze einfügen
  dlc = ReadWorkbookNameAsDouble(SHEET_INPUT, "diagram_length_scale", 0)
  
  
  top = 10
  left = 200
  xy = ReadWorkbookNamePosition(ActiveSheet.name, "department_insert_position", 10, 200)
  top = xy.Y
  left = xy.X
  

  count = 0
  
  
  'hat das aktuelle Tabellenblatt ein Kreisdiagramm?
  hasValidCircleDiagram = False
  If ShapeExists(ActiveSheet.name, "A--DiagramCircle") = True Then
    s = ActiveSheet.Shapes("A--DiagramCircle").title
    arr = Split(s, TEXT_SEPARATOR)
    ReDim Preserve arr(UBound(arr) + 1)
    For i = UBound(arr) To 1 Step -1
      arr(i) = arr(i - 1)
    Next
    If UBound(arr) > 0 Then
      'departmentInsertlist anpassen an gefundene Shapes
      ReDim departmentInsertList(0)
      For i = 1 To UBound(arr)
        If ShapeExists(ActiveSheet.name, GetDepartmentShapename(arr(i))) = True Then
          dit = GetDepartmentByName(arr(i))
          If dit.department <> "" Then
            ReDim Preserve departmentInsertList(UBound(departmentInsertList) + 1)
            departmentInsertList(UBound(departmentInsertList)) = dit
          End If
        End If
      Next
    
      hasValidCircleDiagram = True
    End If
    
    
  End If
  
  
  ListBox1.Clear
  For i = 1 To UBound(departmentInsertList)
    ListBox1.AddItem departmentInsertList(i).department
  
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(departmentInsertList(i).department)) = False Then
    
      ds = departmentInsertList(i).definedShape
      If ShapeExists(ds.sheetName, ds.shapeName) = True Then
        Set shpTemplate = Sheets(ds.sheetName).Shapes(ds.shapeName)
      Else
        Set shpTemplate = Sheets(SHEET_INPUT).Shapes("LayoutDepartment")
      End If
      
      w = 0
      h = 0
      
      If departmentInsertArrows = 1 Then 'ARD-Fluss
        w = departmentInsertList(i).width
        h = departmentInsertList(i).height
        
      Else 'Materialfluss
        'Arbeitsplatz suchen in ARC
        For j = 1 To UBound(ArApp.departments)
          If departmentInsertList(i).department = ArApp.departments(j).department Then
            'gefunden
            w = ArApp.departments(j).width
            h = ArApp.departments(j).height
            departmentInsertList(i).description = ArApp.departments(j).description
            ConsoleLog ArApp.departments(j).department & " " & CStr(w) & " " & CStr(h)
            ds = ArApp.departments(j).definedShape
            Exit For
          End If
        Next
      End If
      
      
      If diagramUseSizedShapes = True And dlc <> 0 And w <> 0 And h <> 0 Then
        sw = w / dlc * ActiveSheet.Shapes("DiagramLengthScale").width
        sh = h / dlc * ActiveSheet.Shapes("DiagramLengthScale").width
      Else
        sw = shpTemplate.width
        sh = shpTemplate.height
      End If
      
      If count Mod 2 = 0 Then
        dt = top
      Else
        dt = top * 1.2
      End If
         
      If ShapeExists(ds.sheetName, ds.shapeName) = True Then
        left = left + sw * 1.2
        shpTemplate.Copy
        ActiveSheet.Paste
        Set shp = ActiveSheet.Shapes(ActiveSheet.Shapes.count)
        shp.name = GetDepartmentShapename(departmentInsertList(i).department)
      Else
        left = left + sw * 1.2
        Set shp = AddDepartmentShape(left, dt, sw, sh, ds)
        If shp Is Nothing Then
          ConsoleLog ("Diagramm: kein Shape gefunden!")
        Else

          shpTemplate.PickUp
          shp.Apply
        
          s = Trim(departmentInsertList(i).description)
          If s <> "" Then s = " " & s
          
          s2 = Trim(departmentInsertList(i).descriptionShort)
          If s2 <> "" Then s2 = " (" & s2 & ")"
          s = departmentInsertList(i).department & s & s2
          
          
          text = Sheets(SHEET_INPUT).Shapes("LayoutDepartment").TextFrame2.TextRange.Characters.text
          If text = "" Then text = departmentInsertList(i).department
    
          text = DepartmentCreateVariableString(text, departmentInsertList(i))
                    
          Call UpdateDepartmentShape(shp, GetDepartmentShapename(departmentInsertList(i).department), text, s, _
            departmentInsertList(i).backColor, departmentInsertList(i).foreColor)
        End If
      End If
      count = count + 1
    End If

  Next


  Call CircleDiagramUpdate
  
  
  'Pfeile einzeichnen
  
  If departmentInsertArrows = 1 Then 'ARC-Fluss
    Call ArdDeleteRatinglines
    Call ArdInsertRatinglines
  Else 'Materialfluss
    Call MfDrawArrows
  End If
  
  
  If hasValidCircleDiagram = False Then
    ConsoleLog "neues Diagramm"
  Else
    ConsoleLog "vorhandene Daten: " & s
    Call ShowMsgBox("Attention", "ArDiagramCircleForm.ExistingData1", "ArDiagramCircleForm.ExistingData2", "ok")
  End If
  

End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
  Call PlusButton4.StandardColor
  Call PlusButton5.StandardColor
  Call PlusButton6.StandardColor
  Call PlusButton7.StandardColor
  Call PlusButton8.StandardColor
End Sub

Sub CircleDiagramUpdate()
Dim i As Integer
Dim circleDiameterWidth As Double
Dim circleDiameterHeight As Double
Dim circleLeft As Double
Dim circleTop As Double
Dim X As Double
Dim Y As Double
Dim ws As Double
Dim w As Double
Dim circleTemplateShp As Shape
Dim circleShp As Shape
Dim shp As Shape
Dim control As IRibbonControl
Dim s As String

On Error Resume Next
  
  circleDiameterWidth = ReadWorkbookNameAsDouble(SHEET_INPUT, "circle_diagram_diameter", 600)
  circleDiameterHeight = circleDiameterWidth
  
  circleLeft = 180 + circleDiameterWidth / 2
  circleTop = 80 + circleDiameterHeight / 2

  If ShapeExists(Sheets(SHEET_INPUT).name, "CircleDiagramCircle") = False Then Exit Sub
  
  Set circleTemplateShp = Sheets(SHEET_INPUT).Shapes("CircleDiagramCircle")

  If ShapeExists(ActiveSheet.name, PREFIX_CIRCLE) = False Then
    'Kreis zeichnen
    Set circleShp = ActiveSheet.Shapes.AddShape(msoShapeOval, circleLeft - circleDiameterWidth / 2, circleTop - circleDiameterWidth / 2, circleDiameterWidth, circleDiameterHeight)
    circleShp.name = PREFIX_CIRCLE
    
    circleTemplateShp.PickUp
    circleShp.Apply
    
  Else
    'Kreis Größe und Position anpassen
    Set circleShp = ActiveSheet.Shapes(PREFIX_CIRCLE)
    circleDiameterWidth = circleShp.width
    circleDiameterHeight = circleShp.height
    circleLeft = circleShp.left + circleDiameterWidth / 2
    circleTop = circleShp.top + circleDiameterHeight / 2
    
    circleTemplateShp.PickUp
    circleShp.Apply
  End If
  
  
  'Arbeitsplätze anordnen
  s = ""
  w = 0
  ws = 360 / ListBox1.ListCount
  For i = 0 To ListBox1.ListCount - 1
    X = Cos(w / 180 * Atn(1) * 4) * circleDiameterWidth / 2 + circleLeft
    Y = Sin(w / 180 * Atn(1) * 4) * circleDiameterHeight / 2 + circleTop
    w = w + ws
      
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ListBox1.List(i))) = True Then
      Set shp = ActiveSheet.Shapes(GetDepartmentShapename(ListBox1.List(i)))
      shp.top = Y - shp.height / 2
      shp.left = X - shp.width / 2
      s = s & ListBox1.List(i) & TEXT_SEPARATOR
    End If
    
  Next
  
 'Positionen speichern in shape.title
 If right$(s, Len(TEXT_SEPARATOR)) = TEXT_SEPARATOR Then s = left$(s, Len(s) - Len(TEXT_SEPARATOR))
 circleShp.title = s
  
  
  For i = 0 To ListBox1.ListCount - 1
    If ListBox1.selected(i) = True Then
      If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ListBox1.List(i))) = True Then
        ActiveSheet.Shapes(GetDepartmentShapename(ListBox1.List(i))).Select
        Exit For
      End If
    End If
  Next
  
  
  
  Call onRibbonArCalcScore(control)
End Sub

