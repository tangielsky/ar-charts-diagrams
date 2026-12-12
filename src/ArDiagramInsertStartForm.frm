VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArDiagramInsertStartForm 
   Caption         =   "Activity Relationship Diagram oder Space Relationship Diagram beginnen"
   ClientHeight    =   5740
   ClientLeft      =   110
   ClientTop       =   390
   ClientWidth     =   9460.001
   OleObjectBlob   =   "ArDiagramInsertStartForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArDiagramInsertStartForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass
Private PlusButton4 As New PlusButtonClass


Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub


Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.ArDiagramInsert)
End Sub

Private Sub CommandButtonOk_Click()

On Error Resume Next


  diagramUseSizedShapes = OptionButton2.value = True
  
  If OptionButton3.value = True Then
    departmentInsertArrows = 1
  Else
    departmentInsertArrows = 2
  End If
  

  departmentInsertStep = 0
  
  Unload Me
    
  
  If OptionButton0.value = True Then
    ArDiagramCircleForm.show
  Else
    ArDiagramInsertNextForm.show
  End If
  
  
End Sub


Private Sub Frame1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call UserForm_MouseMove(Button, Shift, X, Y)
End Sub

Private Sub ListBoxInsertMethod_Click()
On Error Resume Next

  If IsNull(ListBoxInsertMethod) Then Exit Sub
  
  LabelInsertMethodDescription.caption = ""
  If ListBoxInsertMethod = "1" Or ListBoxInsertMethod = "2" Or ListBoxInsertMethod = "3" Or ListBoxInsertMethod = "4" Then
    LabelInsertMethodDescription.caption = Translate("ArDiagramInsertStartForm.InsertMethod.Description-" & ListBoxInsertMethod)
    Call GenerateSequence
  End If
  
End Sub

Private Sub OptionButton0_Click()
  Call GenerateSequence
End Sub

Private Sub OptionButton1_Click()
  Call GenerateSequence
End Sub

Private Sub OptionButton2_Click()
  Call GenerateSequence
End Sub

Private Sub OptionButton3_Change()
  Call GenerateSequence
End Sub

Private Sub OptionButton4_Change()
  Call GenerateSequence
End Sub



Private Sub UserForm_Activate()
Dim i As Integer

On Error Resume Next

  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  Set Image1.Picture = Application.CommandBars.GetImageMso("ErrorChecking", 48, 48)
  
  Set Image2.Picture = Application.CommandBars.GetImageMso("Risks", 16, 16) 'HighImportance
  Set Image3.Picture = Application.CommandBars.GetImageMso("Risks", 16, 16) 'HighImportance
  Set Image4.Picture = Application.CommandBars.GetImageMso("Risks", 16, 16) 'HighImportance
  
  Image2.ControlTipText = Translate("LengthScaleNotFound1")
  Image3.ControlTipText = Translate("KeineElementeVorhanden")
  Image4.ControlTipText = Image3.ControlTipText
  
  Me.caption = Translate(Me.name & ".Caption")
  Label1.caption = Translate("Diagrammtyp")
  OptionButton0.caption = Translate("Kreisdiagramm") & " (" & Translate("ohne") & " " & Translate("Maßstab") & ")"
  OptionButton1.caption = Translate("Activity Relationship Diagram") & " (" & Translate("ohne") & " " & Translate("Maßstab") & ")"
  OptionButton2.caption = Translate("Space Relationship Diagram") & " (" & Translate("mit") & " " & Translate("Maßstab") & ")"
  
  Label2.caption = Translate("Datenquelle")
  OptionButton3.caption = Translate("Activity Relationship Chart")
  OptionButton4.caption = Translate("Materialfluss") & " " & Translate("Von-Nach Tabelle")
  
  Label3.caption = Translate("Einfügemodus")
  'OptionButton5.caption = Translate("Einzeln nach Wichtigkeit")
  'OptionButton6.caption = Translate("Gesamt nach Bewertungstyp")
  'OptionButton7.caption = Translate("Alle Arbeitsplätze auf einmal")
  
  ListBoxInsertMethod.Clear
  
  For i = 1 To 4
    ListBoxInsertMethod.AddItem CStr(i)
    ListBoxInsertMethod.List(ListBoxInsertMethod.ListCount - 1, 1) = Translate("ArDiagramInsertStartForm.InsertMethod.Option-" & CStr(i))
  Next
  ListBoxInsertMethod = "1"
  
  
  Label4.caption = Translate("Reihenfolge")
  Label5.caption = Translate("DiagrammLegende")
  
  
  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic("Start", "MoviePlay", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonCancel
  Call PlusButton2.SetNameAndPic("Cancel", "WindowClose", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
  
  OptionButton1.value = True
  OptionButton3.value = True
'  OptionButton5.value = True
  
  If ArExistsLengthScale() = False Then
    OptionButton2.Enabled = False
    Image2.visible = True
  Else
    OptionButton2.Enabled = True
    Image2.visible = False
  End If
  
  If DepartmentsCount() = 0 Then
    OptionButton3.Enabled = False
    OptionButton3.value = False
    Image3.visible = True
  Else
    OptionButton3.Enabled = True
    Image3.visible = False
  End If
  
  Call MfUpdateDepartmentslist(False)
  If UBound(mfDepartmentslist) = 0 Then
    OptionButton4.Enabled = False
    Image4.visible = True
  Else
    OptionButton3.Enabled = True
    Image4.visible = False
  End If
  

  Call GenerateSequence

End Sub

Private Sub UserForm_Initialize()
 
 On Error Resume Next
 
  Call ReadDepartmentObjects
  Call ReadRatingObjects
  Call ReadListRatings
  Call CalcDepartmentScores
  
  
  Call MfUpdateDepartmentslist
  
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub



Private Sub GenerateSequence()
Dim i As Integer
Dim j As Integer
Dim formatStr As String
Dim s As String
Dim s2 As String

On Error Resume Next
 
  If OptionButton3.value = True Then 'Arbeitsplätze aus ARC
    Call GenerateSequenceOfArcData
  Else
    Call GenerateSequenceOfMfData
  End If
  
  
  formatStr = ""
  For i = 1 To Len(CStr(UBound(departmentInsertList)))
    formatStr = formatStr & "0"
  Next
  
  ListBox1.Clear
  For i = 1 To UBound(departmentInsertList)
    If departmentInsertList(i).comment <> "" Then
      s = " (" & CStr(departmentInsertList(i).comment) & ")"
    Else
      s = ""
    End If
    
    s2 = ChrW$(9632)
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(departmentInsertList(i).department)) = True Then s2 = ChrW$(9633)
    
    ListBox1.AddItem s2 & " " & Format(departmentInsertList(i).insertStep, formatStr) & ": " & departmentInsertList(i).department & s
    
  Next
  
  

  If ListBox1.ListCount = 0 Then
    ListBox1.AddItem Translate("KeineElemente")
    CommandButtonOk.Enabled = False
  Else
    CommandButtonOk.Enabled = True
  End If
  
  Label4.caption = Translate("Reihenfolge") & ": " & CStr(DepartmentInsertListMaxSteps) & " " & Translate("Schritt(e)")
  

End Sub


Sub GenerateSequenceOfArcData()
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim swapped As Boolean
Dim temp As DepartmentInsertType


On Error GoTo GenerateSequenceOfArcData_Err

  Application.Cursor = xlWait
  
  ReDim departmentInsertList(UBound(ArApp.departments))
 
 
  Call CalcDepartmentScores
  For i = 1 To UBound(ArApp.departments)
    departmentInsertList(i) = AssignDepartmentInsertType(ArApp.departments(i))
    departmentInsertList(i).insertStep = -1
    departmentInsertList(i).comment = ""
  Next
 
 
  If ListBoxInsertMethod = "1" Then
    'alle auf einmal
    For i = 1 To UBound(ArApp.departments)
      departmentInsertList(i).insertStep = 1
    Next
 
  ElseIf ListBoxInsertMethod = "2" Then
    'Reihenfolge nach Sortierung: Punkte absteigend, Reihenfolge in Arbeitsplatzliste aufsteigend

    Do
      swapped = False
      For i = 2 To UBound(departmentInsertList)
        If departmentInsertList(i - 1).score < departmentInsertList(i).score Then
          temp = AssignDepartmentInsertType(departmentInsertList(i - 1))
          departmentInsertList(i - 1) = AssignDepartmentInsertType(departmentInsertList(i))
          departmentInsertList(i) = AssignDepartmentInsertType(temp)
          swapped = True
        End If
      Next
    Loop Until swapped = False
    
    'Nummerierung
    j = 0
    For i = 1 To UBound(departmentInsertList)
      If departmentInsertList(i).score = 0 Then
        departmentInsertList(i).insertStep = -1
      Else
        departmentInsertList(i).insertStep = k
        k = k + 1
      End If
    Next
    Call DeleteDepartmentsWithoutInsertStep

    For i = 1 To UBound(departmentInsertList)
      departmentInsertList(i).insertStep = i
      departmentInsertList(i).comment = "Score " & CStr(departmentInsertList(i).score)
    Next
    
  
  ElseIf ListBoxInsertMethod = "3" Then
    'nach Bewertungstyp
    For i = 1 To UBound(ArApp.departmentInsertList)
      ArApp.departmentInsertList(i).insertStep = -1
    Next
    
    For k = 1 To UBound(ratingObjects) 'k := Einfügeschritt
      For i = 1 To UBound(listRatings)
        If listRatings(i).type = ratingObjects(k).type Then
        For j = 1 To UBound(ArApp.departments)
          If (listRatings(i).department1 = departmentInsertList(j).department Or listRatings(i).department2 = departmentInsertList(j).department) _
          And departmentInsertList(j).insertStep = -1 Then
            departmentInsertList(j).insertStep = k
            departmentInsertList(j).comment = Translate("Typ") & " " & ratingObjects(k).type
          End If
        Next
        End If
      Next
    Next
    
    'höchsten Einfügeschritt finden
'    j = 0
'    For i = 1 To UBound(departmentInsertList)
'      If departmentInsertList(i).insertStep > j Then j = departmentInsertList(i).insertStep
'    Next
    
    Call DeleteDepartmentsWithoutInsertStep
    
    'alle offenen Einfügeschritte auf nächsten setzen
'    For i = 1 To UBound(departmentInsertList)
'      If departmentInsertList(i).insertStep = -1 Then departmentInsertList(i).insertStep = j + 1
'    Next
    
    'Sortierung nach Einfügeschritt
    Do
      swapped = False
      For i = 2 To UBound(departmentInsertList)
        If departmentInsertList(i - 1).insertStep > departmentInsertList(i).insertStep Then
          temp = AssignDepartmentInsertType(departmentInsertList(i - 1))
          departmentInsertList(i - 1) = AssignDepartmentInsertType(departmentInsertList(i))
          departmentInsertList(i) = AssignDepartmentInsertType(temp)
          swapped = True
        End If
      Next
    Loop Until swapped = False
    
    'neu nummerieren
    k = 0
    j = 0
    For i = 1 To UBound(departmentInsertList)
      If departmentInsertList(i).insertStep <> j Then
        j = departmentInsertList(i).insertStep
        k = k + 1
      End If
      departmentInsertList(i).insertStep = k
    Next
    
    
  
  ElseIf ListBoxInsertMethod = "4" Then 'Schmigalla
    Call SequenceSchmigalla(True)
  
  End If
  
  Application.Cursor = xlDefault
  Exit Sub
  
GenerateSequenceOfArcData_Err:
  Application.Cursor = xlDefault

End Sub

Sub GenerateSequenceOfMfData()
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim swapped As Boolean
Dim temp As DepartmentInsertType

On Error GoTo GenerateSequenceOfMfData_Err

  If MfCheckSetup = False Then Exit Sub


  Application.Cursor = xlWait

  ReDim departmentInsertList(0)
  k = 0
  For i = 1 To UBound(mfDepartmentslist)
    'prüfen ob Arbeitsplatz auch in Arbeitsplatzliste vorhanden ist
    If GetDepartmentByName(mfDepartmentslist(i)).department <> "" Then
      k = k + 1
      ReDim Preserve departmentInsertList(k)
      departmentInsertList(k) = GetDepartmentInsertTypeByDepartmentCode(mfDepartmentslist(i)) 'ClearedDepartmentInsertType()
      departmentInsertList(k).department = mfDepartmentslist(i)
      departmentInsertList(k).insertStep = -1
    End If
  Next

  If ListBoxInsertMethod = "1" Then
  'alle auf einmal
    For i = 1 To UBound(departmentInsertList)
      departmentInsertList(i).insertStep = 1
    Next


  ElseIf ListBoxInsertMethod = "2" Then
    'Reihenfolge nach Sortierung: Punkte absteigend, Reihenfolge in Areitsplatzliste aufsteigend
    
    'Materialflüsse aufsummieren
    Call MfCalcMaterialflowScorePerDepartment

    Do
      swapped = False
      For i = 2 To UBound(departmentInsertList)
        If departmentInsertList(i - 1).score < departmentInsertList(i).score Then
          temp = AssignDepartmentInsertType(departmentInsertList(i - 1))
          departmentInsertList(i - 1) = AssignDepartmentInsertType(departmentInsertList(i))
          departmentInsertList(i) = AssignDepartmentInsertType(temp)
          swapped = True
        End If
      Next
    Loop Until swapped = False

    For i = 1 To UBound(departmentInsertList)
      departmentInsertList(i).insertStep = i
      departmentInsertList(i).comment = Translate("Materialfluss") & " " & CStr(departmentInsertList(i).score)
    Next
  
  ElseIf ListBoxInsertMethod = "3" Then 'nach Bewertungstyp: gibt es hier nicht
    Call DeleteDepartmentsWithoutInsertStep
  
  ElseIf ListBoxInsertMethod = "4" Then 'Schmigalla
    Call SequenceSchmigalla(False)
  End If
  

  Application.Cursor = xlDefault
  Exit Sub
  
GenerateSequenceOfMfData_Err:
  Application.Cursor = xlDefault

End Sub


Private Sub DeleteDepartmentsWithoutInsertStep()
Dim i As Integer
Dim tempDepartmentInsertList() As DepartmentInsertType

On Error Resume Next
    
  'alle Elemente mit Einfügeschritt -1 entfernen
  ReDim tempDepartmentInsertList(0)
  For i = 1 To UBound(departmentInsertList)
    If departmentInsertList(i).insertStep <> -1 Then
      ReDim Preserve tempDepartmentInsertList(UBound(tempDepartmentInsertList) + 1)
      tempDepartmentInsertList(UBound(tempDepartmentInsertList)) = departmentInsertList(i)
    End If
  Next
  ReDim departmentInsertList(0)
  For i = 1 To UBound(tempDepartmentInsertList)
    ReDim Preserve departmentInsertList(UBound(departmentInsertList) + 1)
    departmentInsertList(UBound(departmentInsertList)) = tempDepartmentInsertList(i)
  Next
End Sub



Sub SequenceSchmigalla(useArcData As Boolean)
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim lst() As DepartmentSortType
Dim swapped As Boolean
Dim temp As DepartmentSortType
Dim dep() As DepartmentSortType
Dim index As Integer
Dim found As Integer
Dim temp2 As DepartmentInsertType
    
On Error GoTo SequenceSchmigalla_Err
    
  Call MfUpdateMatrixFlow(useArcData)
  
  ReDim lst(DepartmentsCount)
 
  'Gesamtfluss aufsummieren
  For i = 1 To DepartmentsCount
    lst(i).department = ArApp.departments(i).department
    lst(i).index = i
    lst(i).score = 0
    'Spaltensumme
    For j = 1 To DepartmentsCount
      lst(i).score = lst(i).score + mfMatrixFlow(i, j)
    Next
    'Zeilensumme
    For j = 1 To DepartmentsCount
      lst(i).score = lst(i).score + mfMatrixFlow(j, i)
    Next
  Next
  
  
  'absteigend sortieren
  Do
    swapped = False
    For i = 2 To UBound(lst)
      If lst(i - 1).score < lst(i).score Then
        temp = lst(i - 1)
        lst(i - 1) = lst(i)
        lst(i) = temp
        swapped = True
      End If
    Next
  Loop Until swapped = False
  
  
  'ersten Eintrag nehmen als ersten Arbeitsplatz
  ReDim dep(1)
  dep(1).department = lst(1).department
  dep(1).index = lst(1).index
  dep(1).score = 1
  
  k = 1
  'Arbeitsplatz mit dem größten Fluss suchen
  For i = 1 To DepartmentsCount
    index = MfGetDepartmentIndexWithMaxRelations(dep)
    If index > -1 Then
      k = k + 1
      'Debug.Print j, UBound(dep)
      ReDim Preserve dep(UBound(dep) + 1)
      dep(UBound(dep)).index = index
      dep(UBound(dep)).score = k
      dep(UBound(dep)).department = ArApp.departments(index).department
    End If
  Next
  
 
  For i = 1 To UBound(departmentInsertList)
    found = 0
    For j = 1 To UBound(dep)
      If departmentInsertList(i).department = dep(j).department Then found = j
    Next
    
    If found > 0 Then
      departmentInsertList(i).insertStep = dep(found).score
    Else
      k = k + 1
      departmentInsertList(i).insertStep = k
    End If
  
    
    found = 0
    For j = 1 To UBound(lst)
      If departmentInsertList(i).department = lst(j).department Then found = j
    Next
    
    
    If found > 0 Then
      departmentInsertList(i).comment = Translate("Materialfluss") & " " & CStr(lst(found).score)
      departmentInsertList(i).score = lst(found).score
    Else
      departmentInsertList(i).comment = Translate("Materialfluss") & " " & CStr(departmentInsertList(i).score)
      departmentInsertList(i).score = departmentInsertList(i).score
    End If
  Next

    Do
      swapped = False
      For i = 2 To UBound(departmentInsertList)
        If departmentInsertList(i - 1).insertStep > departmentInsertList(i).insertStep Then
          temp2 = AssignDepartmentInsertType(departmentInsertList(i - 1))
          departmentInsertList(i - 1) = AssignDepartmentInsertType(departmentInsertList(i))
          departmentInsertList(i) = AssignDepartmentInsertType(temp2)
          swapped = True
        End If
      Next
    Loop Until swapped = False
    
    
    
    
  For i = 1 To UBound(departmentInsertList)
    If departmentInsertList(i).score = 0 Then departmentInsertList(i).insertStep = -1
  Next
  Call DeleteDepartmentsWithoutInsertStep
  
  
SequenceSchmigalla_Err:
End Sub


