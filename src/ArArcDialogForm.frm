VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArArcDialogForm 
   Caption         =   "Activity relationship chart"
   ClientHeight    =   7210
   ClientLeft      =   130
   ClientTop       =   540
   ClientWidth     =   11860
   OleObjectBlob   =   "ArArcDialogForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
   WhatsThisHelp   =   -1  'True
End
Attribute VB_Name = "ArArcDialogForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim position As Integer
Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass
Private PlusButton4 As New PlusButtonClass
Private sap As SheetArcPositionType

Private currentRating As RatingType

Private showAllDepartments As Boolean


Private dlist() As DepartmentInsertType


Private Sub ComboBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
Dim i As Integer
Dim found As Boolean

On Error Resume Next

  found = False
  For i = 0 To ComboBox1.ListCount - 1
    If ComboBox1.value = ComboBox1.List(i) Then
      found = True
      Exit For
    End If
  Next
  
  If found = False Then
    ComboBox1.ListIndex = position - 1
  End If
  
End Sub


Private Sub ComboBox1_Change()
Dim d1 As String
Dim d2 As String
Dim p As Integer
Dim s As String
Dim i As Integer
Dim j As Integer
Dim found As Boolean
'Dim rating As RatingType

On Error Resume Next

  If ComboBox1.ListIndex >= 0 Then
    
    Call Save
    
    
    'Arbeitsplätze aus Text zerlegen
    s = ComboBox1.List(ComboBox1.ListIndex)
    p = InStr(s, DEPARTMENT_SEPARATOR)
    d1 = left$(s, p - 1)
    d2 = right$(s, Len(s) - p - Len(DEPARTMENT_SEPARATOR) + 1)
    'Debug.Print d1, d2
    'Position finden
    p = 0
    position = 1 'falls keine Position gefunden wird
    found = False
    For i = 1 To UBound(dlist)
      For j = i + 1 To UBound(dlist)
        p = p + 1
        If ((dlist(i).department = d1 And dlist(j).department = d2) Or (dlist(i).department = d2 And dlist(j).department = d1)) And found = False Then
          'Position gefunden
          'Debug.Print "Position:", p
          position = p
          found = True
          Exit For
        End If
      Next
    Next
    
    'Rating finden
    'rating = GetRatingByDepartments(d1, d2)
    'If rating.foundAtPosition < 0 Then Exit Sub
    'currentRating = rating
          
    Call UpdateView
  End If
End Sub

Private Sub CommandButton1_Click()
  ListBoxSymbol.ListIndex = -1
End Sub

Private Sub CommandButton2_Click()
Dim i As Integer
  
On Error Resume Next
  
  For i = 0 To ListBoxCodes.ListCount - 1
    ListBoxCodes.selected(i) = False
  Next
End Sub

Private Sub CommandButton3_Click()
  TextBoxText.text = ""
End Sub



Private Sub FrameForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call UserForm_MouseMove(Button, Shift, X, Y)
End Sub


Private Sub UserForm_Initialize()
Dim rt As RatingType
Dim i As Integer
Dim j As Integer
Dim addThisItem As Boolean
Dim arr() As String

On Error Resume Next

  sap = GetSheetArcData(ActiveSheet.name)

  FrameForm.width = Me.InsideWidth
  FrameForm.BorderColor = &H80000005
  
  Set PlusButton1.PlusButton = CommandButtonFirst
  Call PlusButton1.SetNameAndPic("", "MailMergeGoToFirstRecord", 32, 32)

  Set PlusButton2.PlusButton = CommandButtonPrev
  Call PlusButton2.SetNameAndPic("DialogForm.CommandButtonPrev", "MailMergeGoToPreviousRecord", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonNext
  Call PlusButton3.SetNameAndPic("DialogForm.CommandButtonNext", "MailMergeGoToNextRecord", 32, 32)

  Set PlusButton4.PlusButton = CommandButtonLast
  Call PlusButton4.SetNameAndPic("", "MailMergeGotToLastRecord", 32, 32)
  
   

  Me.caption = Translate("DialogForm.Caption")
  Label1.caption = Translate("DialogForm.Label1")
  Label3.caption = Translate("DialogForm.Label3")
  Label4.caption = Translate("DialogForm.Label4")
  Label5.caption = Translate("DialogForm.Label5")
  Label6.caption = Translate("DialogForm.Label6")
  Label7.caption = Translate("DialogForm.Label7")
  
  Frame1.caption = Translate("Arbeitsplatz") & " 1"
  Frame2.caption = Translate("Arbeitsplatz") & " 2"

  Application.Cursor = xlWait
  Application.ScreenUpdating = False
  
  Call ReadReasonObjects
  
  'Combobox füllen
  ComboBox1.Clear
  Call ReadListRatings
  
  showAllDepartments = ReadWorkbookNameAsBoolean(SHEET_INPUT, "arc_rate_all_departments", True)
  
  ReDim arr(0)
  ReDim dlist(0)
  For i = 1 To DepartmentsCount
  
    DoEvents
    
    'Arbeitsplatzliste erstellen
    addThisItem = False
    If showAllDepartments = False Then
      If ArApp.departments(i).selected = True Then addThisItem = True
    Else
      addThisItem = True
    End If
    If addThisItem = True Then
      ReDim Preserve dlist(UBound(dlist) + 1)
      dlist(UBound(dlist)) = ArApp.departments(i)
    End If
    
    For j = i + 1 To DepartmentsCount
      'Suchliste erstellen
      addThisItem = False
      If showAllDepartments = False Then
        If ArApp.departments(i).selected = True And ArApp.departments(j).selected = True Then addThisItem = True
      Else
        addThisItem = True
      End If
      If addThisItem = True Then
        ReDim Preserve arr(UBound(arr) + 2)
        arr(UBound(arr) - 1) = ArApp.departments(i).department & DEPARTMENT_SEPARATOR & ArApp.departments(j).department
        arr(UBound(arr)) = ArApp.departments(j).department & DEPARTMENT_SEPARATOR & ArApp.departments(i).department
      End If
    Next
  Next
  
  'Call BubbleSortArray(arr)
  Call QuicksortStringArray(arr)
  For i = 1 To UBound(arr)
    ComboBox1.AddItem arr(i)
  Next
  
  
  position = 1
  
  Call UpdateView
  
  ListBoxSymbol.height = ListBoxCodes.height
  TextBoxText.height = ListBoxSymbol.height

  Application.Cursor = xlDefault
  Application.ScreenUpdating = True

End Sub


Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  CommandButtonFirst.backColor = &H8000000F
  CommandButtonPrev.backColor = &H8000000F
  CommandButtonNext.backColor = &H8000000F
  CommandButtonLast.backColor = &H8000000F
End Sub


  
Private Sub Save()
Dim rating As RatingType
Dim i As Integer
Dim s As String

On Error Resume Next

  rating = ClearedRatingType

  rating.department1 = currentRating.department1
  rating.department2 = currentRating.department2

  For i = 0 To ListBoxSymbol.ListCount - 1
    If ListBoxSymbol.selected(i) = True Then
      rating.type = Sheets(SHEET_INPUT).Cells(ROW_INPUT_START + i, COL_RATING_TYPE)
    End If
  Next
  
  s = ""
  For i = 0 To ListBoxCodes.ListCount - 1
    If ListBoxCodes.selected(i) = True Then
      s = s & Sheets(SHEET_INPUT).Cells(ROW_INPUT_START + i, COL_REASON_CODE) & ";"
    End If
  Next
  If right$(s, 1) = ";" Then s = left$(s, Len(s) - 1)
  rating.codes = s
  
  rating.text = TextBoxText.text
  
  Call SetRatingByDepartments(rating)
  
  'ARC aktualisieren, falls sheet ARC vorhanden?
  Call SetRatingSheet(ActiveSheet.name, False, True, True, rating)
  
End Sub


Private Sub CommandButtonFirst_Click()
On Error Resume Next
  
  Call Save
  position = 1
  Call UpdateView
End Sub

Private Sub CommandButtonNext_Click()
On Error Resume Next
  
  Call Save
  If position = ListRatingsMax(Not showAllDepartments) Then Exit Sub
  position = position + 1
  Call UpdateView
End Sub

Private Sub CommandButtonPrev_Click()
On Error Resume Next
  
  Call Save
  If position = 1 Then Exit Sub
  position = position - 1
  Call UpdateView
End Sub

Private Sub CommandButtonLast_Click()
On Error Resume Next
  
  Call Save
  position = ListRatingsMax(Not showAllDepartments)
  Call UpdateView
End Sub



Private Sub UpdateView()
Dim i As Integer
Dim j As Integer
Dim p As Integer
Dim arr() As String
Dim code As Variant
Dim text As String
Dim rating As RatingType

On Error Resume Next

  Call ReadListRatings
  
  'Position finden
  rating = ClearedRatingType()
  p = 0
  For i = 1 To UBound(dlist)
    For j = i + 1 To UBound(dlist)
      p = p + 1
      If p = position Then
        rating = GetRatingByDepartments(dlist(i).department, dlist(j).department)
        If rating.foundAtPosition < 0 Then 'kein Rating vorhanden, nur Arbeitsplätze übernehmen
          rating.department1 = dlist(i).department
          rating.department2 = dlist(j).department
        End If
        Exit For
      End If
    Next
  Next
  
 
  currentRating = rating
  
  text = ReadWorkbookName(SHEET_INPUT, "arc_rating_caption", "{{V1}} {{V2}}")
  LabelDepartment1.caption = DepartmentCreateVariableString(text, GetDepartmentByName(currentRating.department1))
  LabelDepartment2.caption = DepartmentCreateVariableString(text, GetDepartmentByName(currentRating.department2))

 
  TextBoxText.text = currentRating.text
  
  Call UpdateRatingListbox
  
  For i = 0 To ListBoxSymbol.ListCount - 1
    ListBoxSymbol.selected(i) = False
  Next
  
  For i = 0 To ListBoxSymbol.ListCount - 1
    If ListBoxSymbol.List(i) = currentRating.type Then
      ListBoxSymbol.selected(i) = True
      Exit For
    End If
  Next
  
  
  Call UpdateReasonListbox
  arr = Split(currentRating.codes, ";")
  
  For i = 0 To ListBoxCodes.ListCount - 1
    ListBoxCodes.selected(i) = False
    For Each code In arr
      If ListBoxCodes.List(i) = code Then
        ListBoxCodes.selected(i) = True
      End If
    Next
  Next
  
  FrameCurrentPosition.width = FramePosition.width / ListRatingsMax(Not showAllDepartments) * position
  
  LabelPosition.caption = CStr(position) & " " & Translate("von") & " " & CStr(ListRatingsMax(Not showAllDepartments))
End Sub



Private Sub UpdateReasonListbox()
Dim i As Integer
Dim k As Integer
Dim shData As Worksheet
Dim c As Integer

On Error Resume Next

  Set shData = Sheets(SHEET_INPUT)

  Call CalcReasonValues
  c = ReasonCodesCount()
  
  ListBoxCodes.Clear
  i = ROW_INPUT_START
  Do
    ListBoxCodes.AddItem shData.Cells(i, COL_REASON_CODE)
    ListBoxCodes.List(ListBoxCodes.ListCount - 1, 1) = shData.Cells(i, COL_REASON_CODE + 1) & " (" & CStr(reasonValue(i - ROW_INPUT_START + 1)) & ")"
    i = i + 1
  Loop Until shData.Cells(i, COL_REASON_CODE) = ""
  
End Sub

Private Sub UpdateRatingListbox()
Dim i As Integer
Dim k As Integer
Dim shData As Worksheet
Dim c As Integer
Dim share As Integer

On Error Resume Next

  Set shData = Sheets(SHEET_INPUT)
  
  Call CalcRatingValues
  c = UBound(ArApp.listRatings)
  
  ListBoxSymbol.Clear
  i = ROW_INPUT_START
  Do
    If c = 0 Then
      share = 0
    Else
      share = CInt(ratingValue(i - ROW_INPUT_START + 1) / c * 100)
    End If
    'ListBoxSymbol.AddItem (shData.Cells(i, COL_RATING_TYPE) & " " & shData.Cells(i, COL_RATING_TYPE + 1)) & " (" & CStr(ratingValue(i - ROW_INPUT_START + 1) & " / " & CStr(share) & "%)")
    ListBoxSymbol.AddItem shData.Cells(i, COL_RATING_TYPE)
    ListBoxSymbol.List(ListBoxSymbol.ListCount - 1, 1) = shData.Cells(i, COL_RATING_TYPE + 1) & " (" & CStr(ratingValue(i - ROW_INPUT_START + 1)) & " / " & CStr(share) & "%)"

    i = i + 1
  Loop Until shData.Cells(i, COL_RATING_TYPE) = ""
End Sub

Private Sub UserForm_Terminate()
  Call Save
End Sub
