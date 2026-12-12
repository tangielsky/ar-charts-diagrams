VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArImportArcForm 
   Caption         =   "UserForm1"
   ClientHeight    =   5360
   ClientLeft      =   190
   ClientTop       =   690
   ClientWidth     =   7350
   OleObjectBlob   =   "ArImportArcForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArImportArcForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private PlusButton1 As New PlusButtonClass
Private PlusButton2 As New PlusButtonClass
Private PlusButton3 As New PlusButtonClass
Private PlusButton4 As New PlusButtonClass
Private arcTop As Integer
Private arcLeft As Integer



Private Sub CommandButton1_Click()
  Call ActivateSheet(SHEET_INPUT, 0, 0, "import_rating_higher")
  Call CommandButtonCancel_Click
End Sub

Private Sub CommandButtonCancel_Click()
  Unload Me
End Sub

Private Sub CommandButtonHelp_Click()
  Call OpenHelpPage(HelpPageEnum.ImportArc)
End Sub

Private Sub CommandButtonOk_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  CommandButtonOk.backColor = FormButtonHighlightColor
End Sub

Private Sub CommandButtonOk_Click()
  Call ImportDataFromArc
  
  'Unload Me
End Sub

Private Sub UserForm_Activate()
Dim sap As SheetArcPositionType
  
On Error Resume Next

  Frame1.width = Me.InsideWidth
  Frame1.BorderColor = &H80000005
  
  Set Image1.Picture = Application.CommandBars.GetImageMso("ImportTextFile", 48, 48)
  
  Me.caption = Translate("ImportDataTitle-arc")
  
  Set PlusButton1.PlusButton = CommandButtonOk
  Call PlusButton1.SetNameAndPic("Import", "AcceptInvitation", 32, 32)
  
  Set PlusButton2.PlusButton = CommandButtonCancel
  Call PlusButton2.SetNameAndPic("Close", "WindowClose", 32, 32)

  Set PlusButton3.PlusButton = CommandButtonHelp
  Call PlusButton3.SetNameAndPic("", "Help", 32, 32)
  CommandButtonHelp.visible = internalHelp
  
  
  Set PlusButton4.PlusButton = CommandButton1
  Call PlusButton4.SetNameAndPic("", "OmsOptions", 32, 32)
  
   
  CommandButtonOk.Enabled = True
  
  sap = GetSheetArcData(ActiveSheet.name)
  If sap.col = 0 Or sap.row = 0 Then
    CommandButtonOk.Enabled = False
    LabelText.caption = Translate("ArcNotFoundOnActiveSheet")
    TextBoxText.value = Translate("ArcNotFoundOnActiveSheet2")
  Else
    LabelText.caption = Translate("ArcFoundOnActiveSheet")
    TextBoxText.value = Translate("ArcFoundOnActiveSheet2")
  End If
  arcTop = sap.row
  arcLeft = sap.col
  
  'CommandButtonHelp.visible = False
End Sub


Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  Call PlusButton1.StandardColor
  Call PlusButton2.StandardColor
  Call PlusButton3.StandardColor
  Call PlusButton4.StandardColor
End Sub


Private Sub ImportDataFromArc()
Dim rt As RatingType
Dim i As Integer
Dim j As Integer
Dim errorArr() As String
Dim dCount As Integer
  
On Error Resume Next

  ReDim errorArr(0)
  
  Call ReadDepartmentObjects
  Call ReadListRatings

  If arcTop = 0 Or arcLeft = 0 Then Exit Sub
    
  'Arbeitsplatzanzahl aus Tabellen Chart lesen
  dCount = 0
  Do
    dCount = dCount + 1
  Loop Until ActiveSheet.Cells(arcTop + dCount * 2, arcLeft) = ""

  'alle Bewertungen des Tabellen Chart durchlaufen

  For i = 1 To dCount - 1
    For j = i + 1 To dCount

      rt.department1 = ActiveSheet.Cells(arcTop + (i - 1) * 2, arcLeft)
      rt.department2 = ActiveSheet.Cells(arcTop + (j - 1) * 2, arcLeft)
      rt.type = ActiveSheet.Cells(arcTop + (i - 1) * 2 + j - i, arcLeft + (j - i) * 2)
      rt.codes = ActiveSheet.Cells(arcTop + (i - 1) * 2 + j - i + 1, arcLeft + (j - i) * 2)
      
      If ActiveSheet.Cells(arcTop + (i - 1) * 2 + j - i, arcLeft + (j - i) * 2).comment Is Nothing Then
        rt.text = ""
      Else
        rt.text = ActiveSheet.Cells(arcTop + (i - 1) * 2 + j - i, arcLeft + (j - i) * 2).comment.text
      End If
      
      rt.points = GetRatingTypePoints(rt.type)
      
      Call ImportRatingToArc(rt, errorArr)
      
    Next
    
  Next
  
  
  

  If UBound(errorArr) - LBound(errorArr) = 0 Then
    LabelText.caption = Translate("ImportDataFromChartSuccess1")
    TextBoxText.value = Translate("ImportDataFromChartSuccess2")
    CommandButtonOk.Enabled = False

  Else
    LabelText.caption = Translate("ImportDataFromChartFailure1")
    CommandButtonOk.Enabled = False
    TextBoxText.value = ""
    
    For i = LBound(errorArr) To UBound(errorArr)
      If errorArr(i) <> "" Then TextBoxText.value = TextBoxText.value & errorArr(i) & vbNewLine
    Next

  End If
  
  
End Sub


