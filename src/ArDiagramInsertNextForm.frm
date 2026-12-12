VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArDiagramInsertNextForm 
   Caption         =   "Relationship Diagram entwickeln"
   ClientHeight    =   2280
   ClientLeft      =   70
   ClientTop       =   240
   ClientWidth     =   5680
   OleObjectBlob   =   "ArDiagramInsertNextForm.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'Fenstermitte
End
Attribute VB_Name = "ArDiagramInsertNextForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass


Private Sub CommandButtonCancel_Click()
  If QuestionDlg("Cancel", "ProzessAbbrechen?1", "ProzessAbbrechen?2") = False Then Exit Sub
  Unload Me
End Sub


Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.ArDiagramInsert)
End Sub



Private Sub CommandButtonOk_Click()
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

On Error Resume Next

  'Arbeitsplätze einfügen
  dlc = ReadWorkbookNameAsDouble(SHEET_INPUT, "diagram_length_scale", 0)
  
  
  top = 10
  left = 200
  xy = ReadWorkbookNamePosition(ActiveSheet.name, "department_insert_position", 10, 200)
  top = xy.Y
  left = xy.X
  

  count = 0
  For i = 1 To UBound(departmentInsertList)
    If departmentInsertList(i).insertStep = departmentInsertStep Then
      If ShapeExists(ActiveSheet.name, GetDepartmentShapename(departmentInsertList(i).department)) = False Then
      
        Set shpTemplate = Sheets(SHEET_INPUT).Shapes("LayoutDepartment")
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
        
        Set shp = AddDepartmentShape(left, dt, sw, sh, departmentInsertList(i).definedShape)

        
        If shp Is Nothing Then
          ConsoleLog ("Diagramm: kein Shape gefunden!")
        Else
          
          left = left + sw * 1.2
        
          shpTemplate.PickUp
          shp.Apply
          
'          s = Trim(departmentInsertList(i).description)
'          If s <> "" Then s = " " & s
'
'          s2 = Trim(departmentInsertList(i).descriptionShort)
'          If s2 <> "" Then s2 = " (" & s2 & ")"
'          s = departmentInsertList(i).department & s & s2
'          If departmentInsertList(i).width <> 0 And departmentInsertList(i).height <> 0 Then
'            s = s & vbNewLine & Format(departmentInsertList(i).width, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")) & " " & ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "") & " x " _
'              & Format(departmentInsertList(i).height, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")) & " " & ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "") & " " _
'              & vbNewLine & Format(departmentInsertList(i).width * departmentInsertList(i).height, ReadWorkbookNameNumberFormat(SHEET_INPUT, "diagram_formatcode_length", "0")) & " " & ReadWorkbookName(SHEET_INPUT, "diagram_length_unit", "") & "²"
'          End If
          
          
          text = Sheets(SHEET_INPUT).Shapes("LayoutDepartment").TextFrame2.TextRange.Characters.text
          If text = "" Then text = departmentInsertList(i).department
    
          text = DepartmentCreateVariableString(text, departmentInsertList(i))
          s = DepartmentCreateAlternativeText(departmentInsertList(i))
                    
          Call UpdateDepartmentShape(shp, GetDepartmentShapename(departmentInsertList(i).department), text, _
            s, departmentInsertList(i).backColor, departmentInsertList(i).foreColor)
                 
          count = count + 1
        End If
      End If
    End If
  Next
  
    
  
  
  
  
  
  
  'Pfeile einzeichnen
  
  If departmentInsertArrows = 1 Then 'ARC-Fluss
    Call ArdDeleteRatinglines
    Call ArdInsertRatinglines
  Else 'Materialfluss
    Call MfDrawArrows
  End If
  
  
  'nächsten Schritt vorbereiten
  Call NextDepartment
  
  
End Sub


Private Sub Frame1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call UserForm_MouseMove(Button, Shift, X, Y)
End Sub



Private Sub UserForm_Activate()
  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  Set Image1.Picture = Application.CommandBars.GetImageMso("ErrorChecking", 48, 48)
 
  Me.caption = Translate(Me.name & ".Caption")
  
  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic(Me.name & ".CommandButtonNext", "MoviePlay", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonCancel
  Call PlusButton2.SetNameAndPic("Cancel", "WindowClose", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
  
End Sub

Private Sub UserForm_Initialize()

  Call NextDepartment

End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub


Private Sub NextDepartment()
Dim i As Integer
Dim m As Integer
Dim total As Integer
Dim s As String

On Error Resume Next

  total = DepartmentInsertListMaxSteps

  departmentInsertStep = departmentInsertStep + 1
  
  m = 0
  s = ""
  For i = 1 To UBound(departmentInsertList)
    If departmentInsertList(i).insertStep = departmentInsertStep Then
      m = m + 1
      s = s & departmentInsertList(i).department & ", "
    End If
  Next
  If right$(s, 2) = ", " Then s = left$(s, Len(s) - 2)
  
  
  If departmentInsertStep > total Or m = 0 Then
    'fertig
    Call ShowMsgBox("Information", "ProzessBeendet1", "ProzessBeendet2", "ok")
    Unload Me
    Exit Sub
  End If
  
  If m > 1 Then
    Label1.caption = Translate("MehrereArbeitsplätze")
    Label2.caption = s
  Else
    Label1.caption = departmentInsertList(departmentInsertStep).department
    Label2.caption = departmentInsertList(departmentInsertStep).description
  End If
  
  FrameCurrentPosition.width = FramePosition.width / total * departmentInsertStep
  Label3.caption = Translate(Me.name & ".Label3") & " (" & CStr(departmentInsertStep) & "/" & CStr(total) & ")"

End Sub
