VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArShowRatinglinesForm 
   Caption         =   "Activity relationship chart"
   ClientHeight    =   5240
   ClientLeft      =   70
   ClientTop       =   240
   ClientWidth     =   8350.001
   OleObjectBlob   =   "ArShowRatinglinesForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArShowRatinglinesForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass



Private Sub CommandButton1_Click()
  Call SelectAll(ListBoxType, False)
End Sub

Private Sub CommandButton2_Click()
  Call SelectAll(ListBoxReason, False)
End Sub


Private Function IsInSelection(lb As MSForms.ListBox, s As String) As Boolean
Dim i As Integer

On Error Resume Next

  IsInSelection = False
  For i = 0 To lb.ListCount - 1
    If lb.List(i, 0) = s And lb.selected(i) = True Then
      IsInSelection = True
      Exit Function
    End If
  Next
End Function

Private Sub CommandButtonApply_Click()
Dim i As Integer
Dim j As Integer
Dim rt As RatingType
Dim code As Variant
Dim arr() As String
Dim show As Boolean

On Error GoTo ArdInsertRatinglines_Err

  
  Call ArdDeleteRatinglines

  For i = 1 To ListRatingsCount()
    show = False
    rt = listRatings(i)
    If IsInSelection(ListBoxType, rt.type) = True Then
    
      If rt.codes = "" Then
        show = True
      Else
        arr = Split(rt.codes, ";")
        For Each code In arr
          If IsInSelection(ListBoxReason, CStr(code)) = True Then
            show = True
            Exit For
          End If
        Next
      End If
    End If
    
    If show = True Then
      Call ReadRatingObjects
      Call AddRatingline(rt.department1, rt.department2, rt.type, rt.text, rt.codes)
    End If
  Next
  
  Call BringToFrontDepartments
  
  'Diagramm-Prozess, wenn aktiv abbrechen
  diagramStep = 0

  Exit Sub
  
ArdInsertRatinglines_Err:
  
  
End Sub

Private Sub CommandButtonClose_Click()
  Unload Me
End Sub

Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.ShowRatinglines)
End Sub

Private Sub FrameForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call UserForm_MouseMove(Button, Shift, X, Y)
End Sub

Private Sub UserForm_Initialize()
Dim i As Integer

On Error Resume Next

  FrameForm.width = Me.InsideWidth
  FrameForm.BorderColor = &H80000005
  
  Set PlusButton1.PlusButton = CommandButtonApply
  Call PlusButton1.SetNameAndPic("Apply", "AcceptInvitation", 32, 32)

  Set PlusButton2.PlusButton = CommandButtonClose
  Call PlusButton2.SetNameAndPic("Close", "WindowClose", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp


  Me.caption = Translate("ShowRatinglinesForm.Caption")
  Label1.caption = Translate("ShowRatinglinesForm.Label1")
  Label2.caption = Translate("DialogForm.Label3")
  Label3.caption = Translate("DialogForm.Label4")
 

 
  Call ReadRatingObjects
  ListBoxType.Clear
  For i = 1 To UBound(ratingObjects)
    ListBoxType.AddItem ratingObjects(i).type
    ListBoxType.List(ListBoxType.ListCount - 1, 1) = ratingObjects(i).description
  Next

  Call ReadReasonObjects
  ListBoxReason.Clear
  For i = 1 To UBound(reasonObjects)
    ListBoxReason.AddItem reasonObjects(i).code
    ListBoxReason.List(ListBoxReason.ListCount - 1, 1) = reasonObjects(i).description
  Next
  
  Call SelectAll(ListBoxType, True)
  Call SelectAll(ListBoxReason, True)
  
  ListBoxType.height = ListBoxReason.height

End Sub

Private Sub SelectAll(lb As MSForms.ListBox, doSelect As Boolean)
Dim i As Integer
  
On Error Resume Next
  
  For i = 0 To lb.ListCount - 1
    lb.selected(i) = doSelect
  Next
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
End Sub


