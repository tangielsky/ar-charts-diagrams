Attribute VB_Name = "ArRibbonModul"
Option Explicit
Option Private Module

'Callbacks f¸r die Ribbon-Buttons


Private ribbonUI As IRibbonUI

Sub onRibbonArLoad(ribbon As IRibbonUI)
  Set ribbonUI = ribbon
End Sub

Sub UpdateRibbonItem(itemName As String)
On Error GoTo UpdateRibbonItem_Err

  ribbonUI.InvalidateControl (itemName)
  Exit Sub
  
UpdateRibbonItem_Err:
  'Call ShowMessage(miRibbonNotAssigned)
End Sub


Sub GetLabelAr(control As IRibbonControl, ByRef returnedVal)
  returnedVal = ArLanguageModul.Translate(control.ID)
End Sub

Sub GetScreentipAr(control As IRibbonControl, ByRef screentip)
  screentip = Translate(control.ID)
End Sub

Sub GetSupertipAr(control As IRibbonControl, ByRef returnedVal)
Dim s As String
  s = Translate(control.ID & "-T")
  If left$(s, 1) = "$" Then s = ""
  returnedVal = s
End Sub


Sub GetTextAr(control As IRibbonControl, ByRef returnedVal)
On Error Resume Next

  returnedVal = ""
  
End Sub

Sub GetEnabledAr(control As IRibbonControl, ByRef returnedVal)
  returnedVal = True
  
End Sub



'-----------------------------------------------------------------------------------------------------------
'Ribbon: Activity Relationship Dokument

Sub onRibbonArNew(control As IRibbonControl)
On Error Resume Next

  If SheetExists(SHEET_INPUT) = True Then
    Call ShowMsgBox("AlreadyARDocumentTitle", "AlreadyARDocument1", "AlreadyARDocument2", "ok", "AcceptInvitation", HelpPageEnum.NewDocument, paSetup)
  Else
    ArNewDocumentForm.show
    If QuestionDlgResult = True Then
      Call ShowMsgBox("NewDocumentTitle", "NewDocument1", "NewDocument2", "ok")
    End If
  End If
End Sub

Sub onRibbonArUpdates(control As IRibbonControl)
  Call OpenHelpPage(Updates)
End Sub

Sub onRibbonArDocumentation(control As IRibbonControl)
  Call OpenHelpPage(Main)
End Sub

Sub onRibbonArLanguage(control As IRibbonControl)
On Error Resume Next
  ArLanguageForm.show
End Sub


Sub onRibbonArInputDepartments(control As IRibbonControl)
  Call ActivateSheet(SHEET_INPUT, ROW_INPUT_START, COL_DEPARTMENT)
End Sub

Sub onRibbonArInputRatings(control As IRibbonControl)
  Call ActivateSheet(SHEET_INPUT, ROW_INPUT_START, COL_RATING_TYPE)
End Sub

Sub onRibbonArInputReasons(control As IRibbonControl)
  Call ActivateSheet(SHEET_INPUT, ROW_INPUT_START, COL_REASON_CODE)
End Sub


Sub onRibbonArAutoFillEvaluations(control As IRibbonControl)
Dim i As Integer
Dim j As Integer
Dim p As Integer
Dim rating As RatingType
Dim activeSheetname As String

On Error Resume Next

  activeSheetname = ActiveSheet.name
  Sheets(SHEET_INPUT).Activate
  If QuestionDlg("ArcGenerateAllRatingsInSetupSheet", "ArcGenerateAllRatingsInSetupSheet1", "ArcGenerateAllRatingsInSetupSheet2") = False Then
    Sheets(activeSheetname).Activate
    Exit Sub
  End If

  Call ReadListRatings
  p = 0
  For i = 1 To DepartmentsCount()
    For j = i + 1 To DepartmentsCount()
      rating = GetRatingByDepartments(ArApp.departments(i).department, ArApp.departments(j).department)
      
      If rating.foundAtPosition = -1 Then
        rating.department1 = ArApp.departments(i).department
        rating.department2 = ArApp.departments(j).department
        
        Call SetRatingByDepartments(rating)
        p = p + 1
      End If
    Next
  Next
  
  If p > 0 Then
    Call ShowMsgBox("Attention", "ArcGenerateAllRatingsInSetupSheet", "*" & Replace(Translate("ArcGenerateAllRatingsInSetupSheetOk"), "{{value}}", CStr(p)), "ok")
  Else
    Call ShowMsgBox("Attention", "ArcGenerateAllRatingsInSetupSheet", "ArcGenerateAllRatingsInSetupSheetOk0", "ok")
    Sheets(activeSheetname).Activate
  End If
End Sub

Sub onRibbonArInputUpdateEvaluations(control As IRibbonControl)
  Call UpdateAllRatingEvaluations(True)
End Sub

Sub onRibbonArInputDocumentation(control As IRibbonControl)
  Call OpenHelpPage(SetupSheet)
End Sub


Sub onRibbonArInsertSpecialField(control As IRibbonControl)
On Error Resume Next
  
  If ActiveSheet.name = SHEET_INPUT Then
    Call ShowMsgBox("Attention", "ArcInsertNotPossible1", "ArcInsertNotPossible2", "ok")
    Exit Sub
  End If

  ArInsertSpecialFieldForm.show
End Sub

Sub onRibbonArLinkSpecialFields(control As IRibbonControl)
On Error Resume Next
  
  If UCase(ActiveSheet.name) = UCase(SHEET_INPUT) Then
    Call ShowMsgBox("Attention", "ArcInsertNotPossible1", "ArcInsertNotPossible2", "ok")
    Exit Sub
  End If
  
  ArLinkSpecialFieldsForm.show
End Sub


Sub onRibbonArImportFromArc(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  ArImportArcForm.show
End Sub

Sub onRibbonArImportFromMatrix(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  ArImportMatrixForm.show
End Sub

Sub onRibbonArImportFromList(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  ArImportListForm.show
End Sub


Sub onRibbonArImportFDG(control As IRibbonControl)
On Error Resume Next
  
  Call ArImportCoordinatesFromClipboard
  
End Sub


Sub onRibbonMfImport(control As IRibbonControl)
On Error Resume Next
  
  Call MfExportDepartmentsToArc
End Sub

Sub onRibbonArImportDimensions(control As IRibbonControl)
On Error Resume Next

  If ArHasDepartmentShapes() = False Then
    Call ShowMsgBox("Attention", "KeineArbeitsplatzformen1", "KeineArbeitsplatzformen2", "ok")
    Exit Sub
  End If
  
  If QuestionDlg("Import", "ImportAbmessungen1", "ImportAbmessungen2") = True Then
    Call ArStoreDepartmentDimensions
  End If
End Sub

Sub onRibbonArImportCoordinates(control As IRibbonControl)
On Error Resume Next

  If ArHasDepartmentShapes() = False Then
    Call ShowMsgBox("Attention", "KeineArbeitsplatzformen1", "KeineArbeitsplatzformen2", "ok")
    Exit Sub
  End If
  
  If QuestionDlg("Import", "ImportKoordinaten1", "ImportKoordinaten2") = True Then
    Call ArStoreDepartmentCoordinates
  End If
End Sub



Sub onRibbonArExportMenu(control As IRibbonControl)
On Error Resume Next
  
  If ActiveSheet.name = SHEET_INPUT Then
    Call ShowMsgBox("Attention", "ArcInsertNotPossible1", "ArcInsertNotPossible2", "ok")
    Exit Sub
  End If
  
  If CheckSetupOk() = False Then Exit Sub
  ArExportMenuForm.show
End Sub


Sub onRibbonArExportDistances(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  
  ArExportDistanceForm.show
End Sub

Sub onRibbonArExportAreas(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  
  ArExportAreasForm.show
End Sub


'Sub onRibbonArExportDepartmentCoordinates(control As IRibbonControl)
'On Error Resume Next
'
'  If ActiveSheet.name = SHEET_INPUT Then
'    Call ShowMsgBox("Attention", "ArcInsertNotPossible1", "ArcInsertNotPossible2", "ok")
'    Exit Sub
'  End If
'
'  If QuestionDlg("ExportDepartmentCoordinates", "ExportDepartmentCoordinates1", "ExportDepartmentCoordinates2") = False Then Exit Sub
'
'
'End Sub


Sub onRibbonArDiagramExportFDG(control As IRibbonControl)
On Error Resume Next
  
  If ActiveSheet.name = SHEET_INPUT Then
    Call ShowMsgBox("Attention", "ArcInsertNotPossible1", "ArcInsertNotPossible2", "ok")
    Exit Sub
  End If
  
  Call ArSaveToFDG
  
End Sub



Sub InputDataSelect(Data As DataTypes)
Dim rng As Range
Dim i As Integer
Dim m As Long

On Error Resume Next

  If CheckSetupOk() = False Then Exit Sub
  Call ReadDepartmentObjects
  Call ReadReasonObjects
  Call ReadRatingObjects
  
  Sheets(SHEET_INPUT).Select
  
  If Data = DataTypes.ratings Then
    'letzte Zeile finden
    m = 0
    For i = COL_ARC_DATA To COL_ARC_DATA + 6 + ReasonCodesCount()
      Set rng = Cells(Rows.count, i).End(xlUp)
      If Not IsEmpty(rng) Then
        If m < rng.row Then m = rng.row
      End If
    Next
    
    Range(Cells(ROW_INPUT_START, COL_ARC_DATA), Cells(m, COL_ARC_DATA + 7 + ReasonCodesCount())).Select
  End If
  
  If Data = DataTypes.departments Then
    If DepartmentsCount() = 0 Then Exit Sub
    
    Range(Cells(ROW_INPUT_START, COL_DEPARTMENT), Cells(ROW_INPUT_START + DepartmentsCount() - 1, COL_DEPARTMENT + 11)).Select
  End If
  
  If Data = DataTypes.reasons Then
    If ReasonCodesCount() = 0 Then Exit Sub
    Range(Cells(ROW_INPUT_START, COL_REASON_CODE), Cells(ROW_INPUT_START + ReasonCodesCount() - 1, COL_REASON_CODE + 1)).Select
  End If
  
End Sub

Sub onRibbonArDeleteRatings(control As IRibbonControl)
Dim aSheet As String
Dim aCell As Range

  
On Error Resume Next

  If CheckSetupOk() = False Then Exit Sub

  aSheet = ActiveSheet.name
  Set aCell = ActiveCell
  
  Call InputDataSelect(DataTypes.ratings)
   
  If QuestionDlg("DeleteTitle", "DeleteRatings1", "DeleteNoUndo") = False Then
    Range(ROW_INPUT_START, COL_ARC_DATA).Select
    Sheets(aSheet).Select
    aCell.Select
    Exit Sub
  End If
  
  Selection.ClearContents
    
End Sub


Sub onRibbonArDeleteReasons(control As IRibbonControl)
Dim aSheet As String
Dim aCell As Range

On Error Resume Next

  If CheckSetupOk() = False Then Exit Sub
  
  aSheet = ActiveSheet.name
  Set aCell = ActiveCell
  
  Call InputDataSelect(DataTypes.reasons)
  
  If QuestionDlg("DeleteTitle", "DeleteReasons1", "DeleteNoUndo") = False Then
    Range(ROW_INPUT_START, COL_REASON_CODE).Select
    Sheets(aSheet).Select
    aCell.Select
    Exit Sub
  End If
  
  Selection.ClearContents

End Sub

Sub onRibbonArDeleteDepartments(control As IRibbonControl)
Dim aSheet As String
Dim aCell As Range
  
On Error Resume Next

  If CheckSetupOk() = False Then Exit Sub
  
  aSheet = ActiveSheet.name
  Set aCell = ActiveCell
  
  Call InputDataSelect(DataTypes.departments)
  
  If QuestionDlg("DeleteTitle", "DeleteDepartments1", "DeleteNoUndo") = False Then
    Range(ROW_INPUT_START, COL_DEPARTMENT).Select
    Sheets(aSheet).Select
    aCell.Select
    Exit Sub
  End If
  
  Selection.ClearContents

End Sub


Sub onRibbonArDeleteAll(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  If QuestionDlg("DeleteTitle", "DeleteAll1", "DeleteAll2") = False Then Exit Sub
  
  Call InputDataSelect(DataTypes.ratings)
  Selection.ClearContents
  Call InputDataSelect(DataTypes.departments)
  Selection.ClearContents
  Call InputDataSelect(DataTypes.reasons)
  Selection.ClearContents
    
  Call ActivateSheet(SHEET_INPUT, ROW_INPUT_START, COL_DEPARTMENT)
  Call ShowMsgBox("DeleteTitle", "AllDeleted1", "AllDeleted2", "ok", "AccessRecycleBin")
End Sub



Sub onRibbonArInfo(control As IRibbonControl)
On Error Resume Next
  
  ArInfoForm.show
End Sub




Sub onRibbonArInsertTemplateGrid(control As IRibbonControl)
On Error Resume Next
  
  ArInsertPlanningGridForm.show
  
  Call WriteWorkbookNameAsVariant(ActiveSheet.name, "ard_score", Translate("NichtBerechnet"))
  Call WriteWorkbookNameAsVariant(ActiveSheet.name, "ard_area", Translate("NichtBerechnet"))
  Call WriteWorkbookNameAsVariant(ActiveSheet.name, "ard_usage", Translate("NichtBerechnet"))
  Call WriteWorkbookNameAsVariant(ActiveSheet.name, "mf_score", Translate("NichtBerechnet"))
  Call WriteWorkbookNameAsVariant(ActiveSheet.name, "mf_length", Translate("NichtBerechnet"))
End Sub

'-----------------------------------------------------------------------------------------------------------
'Ribbon: Activity Relationship Chart

Sub onRibbonArCreateChart(control As IRibbonControl)
  
  'ist data sheet ausgew‰hlt?
  If CheckSetupOk(True) = False Then Exit Sub
  
  If LCase(ActiveSheet.name) = LCase(SHEET_INPUT) Then
    Call ShowMsgBox("Attention", "ArcInsertNotPossible1", "ArcInsertNotPossible2", "Ok")
    Exit Sub
  End If
  
  Call ReadDepartmentObjects
  If ArLargeItemsCountContinue(DepartmentsCount()) = False Then Exit Sub
  
  ArArcGenerateForm.show
End Sub

Sub onRibbonArStartRating(control As IRibbonControl)
On Error Resume Next

  If CheckSetupOk(True) = False Then Exit Sub
  
  Call ReadDepartmentObjects
  If ArLargeItemsCountContinue(DepartmentsCount()) = False Then Exit Sub
  
  Call ShowDialogForm
End Sub

Sub onRibbonArEditArc(control As IRibbonControl)
On Error Resume Next

  Call ActivateSheet(ActiveSheet.name)
  Call SetViewToEdit
End Sub

Sub onRibbonArViewArc(control As IRibbonControl)
On Error Resume Next

  Call ActivateSheet(ActiveSheet.name)
  Call SetViewToNormal
End Sub


Sub onRibbonArSetupArc(control As IRibbonControl)
On Error Resume Next
  ArArcSetupForm.show
End Sub


'-----------------------------------------------------------------------------------------------------------
'Ribbon: Diagramm-Entwicklung

Sub onRibbonArDiagramStart(control As IRibbonControl)
On Error Resume Next
  
  If UCase(ActiveSheet.name) = UCase(SHEET_INPUT) Then
    Call ShowMsgBox("Attention", "ArcInsertNotPossible1", "ArcInsertNotPossible2", "ok")
    Exit Sub
  End If
  
  If CheckSetupOk(True) = False Then Exit Sub
  
  ArDiagramInsertStartForm.show
End Sub





Sub onRibbonArArcFormatShapes(control As IRibbonControl)
On Error Resume Next
  
  Call ActivateSheet(SHEET_INPUT, 0, 0, "format_arc_shapes")
  ActiveSheet.Shapes("ArcDepartment").Select
  Application.CommandBars.ExecuteMso "ObjectFormatDialog"
End Sub

'Sub onRibbonArArcProperties(control As IRibbonControl)
'  Call ActivateSheet(SHEET_INPUT, 0, 0, "format_arc_properties")
'End Sub


Sub onRibbonArDiagramFormatLines(control As IRibbonControl)
On Error Resume Next
  
  Call ActivateSheet(SHEET_INPUT, ROW_INPUT_START, COL_RATING_TYPE + 2)
  If ShapeExists(SHEET_INPUT, "LayoutLinestyle-1") = True Then
    ActiveSheet.Shapes("LayoutLinestyle-1").Select
    Application.CommandBars.ExecuteMso "ObjectFormatDialog"
  End If
End Sub

Sub onRibbonArDiagramFormatShapes(control As IRibbonControl)
On Error Resume Next
  
  Call ActivateSheet(SHEET_INPUT, 0, 0, "format_diagram_shape")
  ActiveSheet.Shapes("LayoutDepartment").Select
  Application.CommandBars.ExecuteMso "ObjectFormatDialog"
End Sub

Sub onRibbonArDiagramFormatScale(control As IRibbonControl)
On Error Resume Next
  
  Call ActivateSheet(SHEET_INPUT, 0, 0, "diagram_length_calc_method")
  ActiveSheet.Shapes("DiagramLengthScale").Select
  Application.CommandBars.ExecuteMso "ObjectFormatDialog"
End Sub

Sub onRibbonArDiagramFormatArea(control As IRibbonControl)
On Error Resume Next
  
  Call ActivateSheet(SHEET_INPUT, 0, 0, "diagram_length_calc_method")
  ActiveSheet.Shapes("DiagramArea").Select
  Application.CommandBars.ExecuteMso "ObjectFormatDialog"
End Sub

Sub onRibbonArDiagramFormatLegend(control As IRibbonControl)
On Error Resume Next
  
  Call ActivateSheet(SHEET_INPUT, 0, 0, "diagram_length_calc_method")
  ActiveSheet.Shapes("DiagramLegendText").Select
  Application.CommandBars.ExecuteMso "ObjectFormatDialog"
End Sub



Sub onRibbonArDiagramChangeUnsized(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  If QuestionDlg("ChangeToTitle", "ChangeToUnsized1", "ChangeToUnsized2") = False Then Exit Sub
  Call ChangeDiagramToSized(False)
End Sub

Sub onRibbonArDiagramChangeSized(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  If QuestionDlg("ChangeToTitle", "ChangeToSized1", "ChangeToSized2") = False Then Exit Sub
  Call ChangeDiagramToSized(True)
End Sub

Sub onRibbonArAutoLayout(control As IRibbonControl)
Dim shapesExists As Boolean
Dim i As Integer

On Error Resume Next

  If UCase(ActiveSheet.name) = UCase(SHEET_INPUT) Then
    Call ShowMsgBox("Attention", "ArcInsertNotPossible1", "ArcInsertNotPossible2", "ok")
    Exit Sub
  End If
  
  If ArExistsLengthScale("", True) = False Then Exit Sub


  Call ReadDepartmentObjects
  shapesExists = False
  For i = 1 To DepartmentsCount()
    If ShapeExists(ActiveSheet.name, GetDepartmentShapename(ArApp.departments(i).department)) = True Then shapesExists = True
  Next
  
  If shapesExists = False Then
    Call ShowMsgBox("Attention", "KeineArbeitsplatzformen1", "KeineArbeitsplatzformen2", "ok")
    Exit Sub
  End If


  ArAutoLayoutForm.show

End Sub




Sub onRibbonArInsertLegend(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  Call InsertDiagramLegendShape(False)
End Sub

Sub onRibbonArInsertLegendLines(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  Call InsertDiagramLegendShape(True)
End Sub

Sub onRibbonArInsertLegendReasons(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  Call InsertDiagramLegendReasonsShape
End Sub

Sub onRibbonMfInsertLegendFlow(control As IRibbonControl)
On Error Resume Next
  
  Call InsertMfLegendShape(True)
End Sub



Sub onRibbonArInsertLengthScale(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  Call InsertLengthScaleShape
End Sub


Sub onRibbonArHighlightDepartmentTrue(control As IRibbonControl)
  Call ArHighlightDepartmentRelations(True, "*")
End Sub


Sub onRibbonArHighlightDepartmentFalse(control As IRibbonControl)
  Call ArHighlightDepartmentRelations(False, "*")
End Sub

Sub onRibbonArCalcScore(control As IRibbonControl)
On Error Resume Next

  If CheckSetupOk() = False Then Exit Sub
  Call ArdCalcScore
  Call MfCalcScore
  
  'wenn Diagrammfl‰che vorhanden ist:
  If ShapeExists(ActiveSheet.name, PREFIX_AREA) = True Then
    Call ArdTotalDiagramBackgroundShape
  Else
    Call WriteWorkbookNameAsVariant(ActiveSheet.name, "ard_area", Translate("NichtBerechnet"))
    Call WriteWorkbookNameAsVariant(ActiveSheet.name, "ard_usage", Translate("NichtBerechnet"))
  End If
  
End Sub


Sub onRibbonArInsertDiagramArea(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  Call ArdTotalDiagramBackgroundShape
End Sub

Sub onRibbonArInsertSpecialShape(control As IRibbonControl)
On Error Resume Next
  
  If ExistsLengthScaleShape(ActiveSheet.name, True) = True Then
    ArInsetSpecialShapeForm.show
  End If
End Sub

Sub onRibbonArDiagramShapeProperties(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  ArShapePropertiesForm.show
End Sub

Sub onRibbonArUpdateAllDepartments(control As IRibbonControl)
On Error Resume Next
  
  If QuestionDlg("UpdateShapes", "UpdateShapes1", "UpdateShapes2") = False Then Exit Sub
  
  Call ArdDeleteRatinglines
  Call MfDeleteArrows
  Call ArdUpdateAllDepartments
 
End Sub

Sub onRibbonArUpdateAllDepartmentsOnlyFormats(control As IRibbonControl)
On Error Resume Next
  
  If QuestionDlg("UpdateShapes", "UpdateShapesOnlyFormats1", "UpdateShapesOnlyFormats2") = False Then Exit Sub
  
  Call ArdUpdateAllDepartmentsOnlyFormats

End Sub

Sub onRibbonArUpdateAllDepartmentsOnlyCaptions(control As IRibbonControl)
On Error Resume Next
  
  If QuestionDlg("UpdateShapes", "UpdateShapesOnlyCaptions1", "UpdateShapesOnlyCaptions2") = False Then Exit Sub
  
  Call ArdUpdateAllDepartmentsOnlyCaptions

End Sub


Sub onRibbonArDepartmentsBringToFront(control As IRibbonControl)
  Call ArDepartmentsZOrder(msoBringToFront)
End Sub

Sub onRibbonArDepartmentsSendToBack(control As IRibbonControl)
  Call ArDepartmentsZOrder(msoSendToBack)
End Sub


Sub onRibbonArDiagramExportDepartmentsToObj(control As IRibbonControl)
  Call ArSaveToOBJ
End Sub


Sub onRibbonArDiagramFormatSetup(control As IRibbonControl)
  Call ActivateSheet(SHEET_INPUT, 0, 0, "ard_department_connectornode")
End Sub

Sub onRibbonArArdSrdSetup(control As IRibbonControl)
  Call ActivateSheet(SHEET_INPUT, 0, 0, "diagram_length_unit")
End Sub

Sub onRibbonArcSetup(control As IRibbonControl)
  Call ActivateSheet(SHEET_INPUT, 0, 0, "arc_rating_colwidth")
End Sub



'-----------------------------------------------------------------------------------------------------------
'Ribbon: Activity+Space Relationship Diagram

Sub onRibbonArDiagramInsertRatings(control As IRibbonControl)
On Error Resume Next

  If CheckSetupOk() = False Then Exit Sub
  Call ArdInsertRatinglines
End Sub

Sub onRibbonArDiagramDeleteRatings(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  Call ArdDeleteRatinglines
End Sub

Sub onRibbonArDiagramInsertRatingsFree(control As IRibbonControl)
On Error Resume Next
  
  If CheckSetupOk() = False Then Exit Sub
  ArShowRatinglinesForm.show
End Sub




'-----------------------------------------------------------------------------------------------------------
'Ribbon: Materialfluss

Sub onRibbonArMfArrowsInsert(control As IRibbonControl)
On Error Resume Next
  
  Call MfDrawArrows
End Sub

Sub onRibbonArMfArrowsRemove(control As IRibbonControl)
On Error Resume Next
  
  Call MfDeleteArrows
End Sub


Sub onRibbonArMfFormatLines(control As IRibbonControl)
On Error Resume Next
  
  Call ActivateSheet(SHEET_INPUT, 0, 0, "flow_sheetname")
  ActiveSheet.Shapes("FlowArrowMax").Select
  'SendKeys "^1"
  Application.CommandBars.ExecuteMso "ObjectFormatDialog"
End Sub

Sub onRibbonArMfSetup(control As IRibbonControl)
  Call ActivateSheet(SHEET_INPUT, 0, 0, "flow_sheetname")
End Sub



'-----------------------------------------------------------------------------------------------------------
'Ribbon: Tools




Private Function ArHasDepartmentShapes(Optional sheetName As String = "") As Boolean
Dim i As Integer
Dim count As Integer
Dim shp As Shape

On Error GoTo ArHasDepartmentShapes_Err


  ArHasDepartmentShapes = False
  
  If sheetName = "" Then sheetName = ActiveSheet.name
  
  count = 0
  For i = 1 To DepartmentsCount()
    If ShapeExists(sheetName, GetDepartmentShapename(ArApp.departments(i).department)) = True Then
      count = count + 1
    End If
  Next
  
  If count > 0 Then ArHasDepartmentShapes = True
  
  Exit Function
  
ArHasDepartmentShapes_Err:

  
End Function



Private Sub ArStoreDepartmentDimensions()
Dim i As Integer
Dim shp As Shape
Dim shData As Worksheet
Dim ris As Long
Dim d As String
Dim cd As Integer
Dim result As Boolean

On Error GoTo ArStoreDepartmentDimensions_Err

  result = False


  'nur mit L‰ngenmaﬂstab
  If ShapeExists(ActiveSheet.name, "DiagramLengthScale") = False Then Exit Sub

  Set shData = Sheets(SHEET_INPUT)

  ris = ROW_INPUT_START
  cd = COL_DEPARTMENT
  i = 0
  Do
    If shData.Cells(ris + i, cd) <> "" Then
      d = Sheets(SHEET_INPUT).Cells(i + ris, cd)
      If ShapeExists(ActiveSheet.name, GetDepartmentShapename(d)) = True Then
        Set shp = ActiveSheet.Shapes(GetDepartmentShapename(d))
        shData.Cells(i + ris, cd + 3) = ConvertPixelToLengthUnit(shp.width)
        shData.Cells(i + ris, cd + 4) = ConvertPixelToLengthUnit(shp.height)
      End If
    
    End If

    i = i + 1
  Loop Until shData.Cells(ris + i, cd) = ""
  
  result = True
  Exit Sub
  
ArStoreDepartmentDimensions_Err:

End Sub

Private Function ArStoreDepartmentCoordinates() As Boolean
Dim i As Integer
Dim shp As Shape
Dim shData As Worksheet
Dim ris As Long
Dim d As String
Dim cd As Integer

On Error GoTo ArStoreDepartmentCoordinates_Err

  ArStoreDepartmentCoordinates = False


  'nur mit L‰ngenmaﬂstab
  If ShapeExists(ActiveSheet.name, "DiagramLengthScale") = False Then Exit Function

  Set shData = Sheets(SHEET_INPUT)

  ris = ROW_INPUT_START
  cd = COL_DEPARTMENT
  i = 0
  Do
    If shData.Cells(ris + i, cd) <> "" Then
      d = Sheets(SHEET_INPUT).Cells(i + ris, cd)
      If ShapeExists(ActiveSheet.name, GetDepartmentShapename(d)) = True Then
        Set shp = ActiveSheet.Shapes(GetDepartmentShapename(d))
        shData.Cells(i + ris, cd + 8) = ConvertPixelToLengthUnit(shp.left)
        shData.Cells(i + ris, cd + 9) = ConvertPixelToLengthUnit(shp.top)
        shData.Cells(i + ris, cd + 10) = shp.rotation
      End If
    
    End If

    i = i + 1
  Loop Until shData.Cells(ris + i, cd) = ""
  
  ArStoreDepartmentCoordinates = True
  Exit Function
  
ArStoreDepartmentCoordinates_Err:

End Function
