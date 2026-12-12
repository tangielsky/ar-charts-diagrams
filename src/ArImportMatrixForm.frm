VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArImportMatrixForm 
   Caption         =   "UserForm1"
   ClientHeight    =   5920
   ClientLeft      =   190
   ClientTop       =   720
   ClientWidth     =   9240.001
   OleObjectBlob   =   "ArImportMatrixForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArImportMatrixForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass


'Dim startCell As Range

Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub


Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.ImportMatrix)
End Sub

Private Sub CommandButtonOk_Click()
  If ImportMatrixData = False Then Exit Sub
  Unload Me
End Sub



'Private Sub SpinButton1_Change()
'  Range(startCell, Cells(startCell.row + SpinButton1.Value - 1, startCell.column + SpinButton1.Value - 1)).Select
'End Sub

Private Sub UserForm_Activate()
Dim sap As SheetArcPositionType
Dim i As Integer

On Error Resume Next

'  Set startCell = ActiveCell
'  SpinButton1.Value = 3
'  Call SpinButton1_Change
  
  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  Set Image1.Picture = Application.CommandBars.GetImageMso("ImportTextFile", 48, 48)
  
  Me.caption = Translate("ImportMatrixForm.Title")
  LabelText.caption = Translate("ImportMatrixForm.Text")
  Label1.caption = Translate("ImportMatrixForm.Label1")
  Label5.caption = Translate("ImportMatrixForm.Label5")
  Label6.caption = Translate("ImportMatrixForm.Label6")
  OptionButton1.caption = Translate("ImportMatrixForm.OptionButton1")
  OptionButton2.caption = Translate("ImportMatrixForm.OptionButton2")
  
  Call ReadReasonObjects
  ComboBox1.Clear
  For i = 1 To UBound(reasonObjects)
    ComboBox1.AddItem (reasonObjects(i).code)
    ComboBox1.List(ComboBox1.ListCount - 1, 1) = reasonObjects(i).description
  Next
  
  
  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic("Import", "AcceptInvitation", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonCancel
  Call PlusButton2.SetNameAndPic("Close", "WindowClose", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
    
  'CommandButtonHelp.visible = False
End Sub


Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub


Function ImportMatrixData() As Boolean
Dim rng As Range
Dim i As Integer
Dim j As Integer
Dim rating As RatingType
Dim count As Integer
Dim errorArr() As String

On Error Resume Next

  ImportMatrixData = False
  
  ReDim errorArr(0)
  
  If RefEdit1.value = "" Then
    Call ShowMsgBox("Attention", "KeinZellbereichMarkiert1", "KeinZellbereichMarkiert2", "ok")
    Exit Function
  End If
  
  Call ReadListRatings

  'es müssen mindestens 3x3 Zellen markiert werden
  Set rng = Range(RefEdit1.value)
  If (rng.Columns.count < 3 Or rng.Rows.count < 3) Or (rng.Columns.count <> rng.Rows.count) Then
    Call ShowMsgBox("Attention", "ZuwenigZellenMarkiert1", "ZuwenigZellenMarkiert2", "ok")
    Exit Function
  End If
  
  'Code muss ausgewählt sein
  If ComboBox1.text = "" Then
    Call ShowMsgBox("Attention", "KeinCodeAusgewählt1", "KeinCodeAusgewählt2", "ok")
    Exit Function
  End If
  
  count = 0
  
  If OptionButton1.value = True Then
   'obere Hälfte als Wert verwenden
    For i = 2 To rng.Rows.count
      For j = i + 1 To rng.Columns.count
        rating = ClearedRatingType()
        rating.department1 = rng.Cells(i, 1)
        rating.department2 = rng.Cells(1, j)
        rating.type = rng.Cells(i, j)
        rating.codes = ComboBox1.text
        If ImportRatingToArc(rating, errorArr) = True Then count = count + 1
      Next
    Next
  Else
   'untere Hälfte als Wert verwenden
    For i = 3 To rng.Rows.count
      For j = 2 To rng.Columns.count - (rng.Rows.count - i + 1)
        rating = ClearedRatingType()
        rating.department1 = rng.Cells(i, 1)
        rating.department2 = rng.Cells(1, j)
        rating.type = rng.Cells(i, j)
        rating.codes = ComboBox1.text
        If ImportRatingToArc(rating, errorArr) = True Then count = count + 1
      Next
    Next
  End If

  If count = 0 Then
    Call ShowMsgBox("Attention", "ImportKeine0", "ImportKeine1", "ok")
  Else
    Call ShowMsgBox("Attention", "ImportErfolg", "*" & CStr(count) & " " & Translate("ElementeImportiert"), "ok", "MailMergeAutoCheckForErrors")
  End If
  
  ImportMatrixData = True

End Function

