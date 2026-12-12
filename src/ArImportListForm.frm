VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArImportListForm 
   Caption         =   "UserForm1"
   ClientHeight    =   5640
   ClientLeft      =   200
   ClientTop       =   720
   ClientWidth     =   9170.001
   OleObjectBlob   =   "ArImportListForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArImportListForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass


Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub


Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.ImportList)
End Sub

Private Sub CommandButtonOk_Click()
  If ImportListData = False Then Exit Sub
  Unload Me
End Sub



Private Sub UserForm_Activate()
Dim sap As SheetArcPositionType
Dim i As Integer
  
On Error Resume Next

  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  
  Set Image1.Picture = Application.CommandBars.GetImageMso("ImportTextFile", 48, 48)
  
  Me.caption = Translate("ImportListForm.Title")
  LabelText.caption = Translate("ImportListForm.Text")
  Label1.caption = Translate("ImportListForm.Label1")
  Label7.caption = Translate("ImportListForm.Label7")
  
 
  TextBox1.text = "1. " & Translate("Arbeitsplatz") & " 1" & vbNewLine & _
    "2. " & Translate("Arbeitsplatz") & " 2" & vbNewLine & _
    "3. " & Translate("Bewertungstyp") & vbNewLine & _
    "(4. " & Translate("Bewertungsgrund") & ")" & vbNewLine & _
    "(5. " & Translate("Bemerkung") & ")"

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


Function ImportListData() As Boolean
Dim rng As Range
Dim i As Integer
Dim j As Integer
Dim p1 As Integer
Dim p2 As Integer
Dim rating As RatingType
Dim rt As RatingType
Dim count As Integer
Dim arr1() As String
Dim arr2() As String
Dim v1 As Variant
Dim v2 As Variant
Dim found As Boolean
Dim errorArr() As String

On Error Resume Next

  ImportListData = False
  
  ReDim errorArr(0)
  
  If RefEdit1.value = "" Then
    Call ShowMsgBox("Attention", "ImportListMarkierungUngültig1", "ImportListMarkierungUngültig2", "ok")
    Exit Function
  End If

  Call ReadListRatings
  
  'es müssen mindestens 3x3 Zellen markiert werden
  Set rng = Range(RefEdit1.value)
  If rng.Columns.count < 3 Or rng.Columns.count > 5 Then
    Call ShowMsgBox("Attention", "ImportListMarkierungUngültig1", "ImportListMarkierungUngültig2", "ok")
    Exit Function
  End If
  
  count = 0
  For i = 1 To rng.Rows.count
    rating.department1 = rng.Cells(i, 1)
    rating.department2 = rng.Cells(i, 2)
    rating.type = rng.Cells(i, 3)
    
    rating.codes = ""
    rating.text = ""
    
    If rng.Columns.count > 3 Then
      rating.codes = rng.Cells(i, 4)
      If rng.Columns.count > 4 Then
        rating.text = rng.Cells(i, 5)
      End If
    End If
    
    If ImportRatingToArc(rating, errorArr) = True Then count = count + 1

  Next
    
  If count = 0 Then
    Call ShowMsgBox("Attention", "ImportKeine0", "ImportKeine1", "ok")
  Else
    Call ShowMsgBox("Attention", "ImportErfolg", "*" & CStr(count) & " " & Translate("ElementeImportiert"), "ok", "MailMergeAutoCheckForErrors")
  End If
  
  ImportListData = True

End Function

