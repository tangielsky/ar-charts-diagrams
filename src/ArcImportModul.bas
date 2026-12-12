Attribute VB_Name = "ArcImportModul"
Option Explicit
Option Private Module

Type FlowType
  departmentFrom As String
  departmentTo As String
  flow As Double
End Type

Type ArcRatingType
  department1 As String
  department2 As String
  flow As Double
  RatingType As String
End Type


Private departmentsStr() As String


Sub ArcImportFromToList(sheetName As String, flowReasonCode As String)
'Von-Nach Liste einlesen
'Aufbau Import Tabelle:
'Von   Nach  Fluss-Zahl


Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim flow() As FlowType
Dim arcRatings() As ArcRatingType
Dim found As Boolean
Dim rt As RatingType
Dim flowMax As Double
Dim ratingLimits(6) As Double
Dim ratingLimitsType(6) As String

On Error GoTo ArcImportFromToList_Err

  ratingLimits(1) = 1: ratingLimitsType(1) = "A"
  ratingLimits(2) = 0.75: ratingLimitsType(2) = "E"
  ratingLimits(3) = 0.5: ratingLimitsType(3) = "I"
  ratingLimits(4) = 0.25: ratingLimitsType(4) = "O"
  ratingLimits(5) = 0.05: ratingLimitsType(5) = "U"
  ratingLimits(6) = 0: ratingLimitsType(6) = ""
  

  i = 1
  Do
    ReDim Preserve flow(i)
    flow(i).departmentFrom = Sheets(sheetName).Cells(i + 1, 1)
    flow(i).departmentTo = Sheets(sheetName).Cells(i + 1, 2)
    flow(i).flow = Sheets(sheetName).Cells(i + 1, 3)
  
    i = i + 1
  Loop Until Sheets(sheetName).Cells(i + 2, 1) = ""
  
  
  'alle Arbeitsplätze finden
  ReDim departmentsStr(0)
  For i = 1 To UBound(flow)
    'Debug.Print flow(j).departmentFrom, flow(j).departmentTo, flow(j).flow
    Call InsertDepartment(flow(i).departmentFrom)
    Call InsertDepartment(flow(i).departmentTo)
  Next
  
  'Fluss-Zahlen addieren
  ReDim arcRatings(0)
  For i = 1 To UBound(flow)
    'neuer Fluss?
    found = False
    For j = 1 To UBound(arcRatings)
      If (flow(i).departmentFrom = arcRatings(j).department1 And flow(i).departmentTo = arcRatings(j).department2) Or _
         (flow(i).departmentFrom = arcRatings(j).department2 And flow(i).departmentTo = arcRatings(j).department1) Then
        found = True
        'Fluss erhöhen
        arcRatings(j).flow = arcRatings(j).flow + flow(i).flow
       End If
    Next
    If found = False Then
      ReDim Preserve arcRatings(UBound(arcRatings) + 1)
      arcRatings(UBound(arcRatings)).department1 = flow(i).departmentFrom
      arcRatings(UBound(arcRatings)).department2 = flow(i).departmentTo
      arcRatings(UBound(arcRatings)).flow = flow(i).flow
    End If
  Next
  
  
  'Max. Fluss-Zahl berechnen
  flowMax = 0
  For i = 1 To UBound(arcRatings)
    If arcRatings(i).flow > flowMax Then flowMax = arcRatings(i).flow
  Next
  
  
  
  'Arbeitsplätze in ARC einfügen
  For i = 1 To UBound(departmentsStr)
    Sheets(SHEET_INPUT).Cells(ROW_INPUT_START + i - 1, COL_DEPARTMENT) = departmentsStr(i)
  Next
  Sheets(SHEET_INPUT).Cells(ROW_INPUT_START + i - 1, COL_DEPARTMENT) = ""
  
  'ARC generieren
  Call CreateSheetARC("Import", "B4", False, False)
  
  'Ratings aus Fluss berechnen
  'flowReasonCode
  For i = 1 To ListRatingsCount()
    rt = listRatings(i)
    rt.codes = flowReasonCode
    'flow suchen
    found = False
    For j = 1 To UBound(arcRatings)
      If (rt.department1 = arcRatings(j).department1 And rt.department2 = arcRatings(j).department2) Or _
         (rt.department1 = arcRatings(j).department2 And rt.department2 = arcRatings(j).department1) Then
        found = True
        rt.type = ""
        For k = 1 To 5
          If arcRatings(j).flow / flowMax <= ratingLimits(k) And arcRatings(j).flow / flowMax > ratingLimits(k + 1) Then
            rt.type = ratingLimitsType(k)
            arcRatings(j).RatingType = ratingLimitsType(k)
          End If
        Next
      End If
    Next
    
    If found = True Then Call SetRatingByDepartments(rt) 'Call SetRating(i, rt)
  Next
  
  
  'arcratings ausgeben
  Sheets(sheetName).Cells(1, 5) = "Arbeitsplatz1"
  Sheets(sheetName).Cells(1, 6) = "Arbeitsplatz2"
  Sheets(sheetName).Cells(1, 7) = "Fluss-Zahl"
  Sheets(sheetName).Cells(1, 8) = "Bewertung"
  For i = 1 To UBound(arcRatings)
    Sheets(sheetName).Cells(i + 1, 5) = arcRatings(i).department1
    Sheets(sheetName).Cells(i + 1, 6) = arcRatings(i).department2
    Sheets(sheetName).Cells(i + 1, 7) = arcRatings(i).flow
    Sheets(sheetName).Cells(i + 1, 8) = arcRatings(i).RatingType
    
  Next
  
  
  
'  Debug.Print UBound(arcRatings), UBound(flow)
'
'  For i = 1 To UBound(arcRatings)
'    Debug.Print arcRatings(i).department1, arcRatings(i).department2, arcRatings(i).flow
'  Next

'  For i = 1 To UBound(departments)
'    Debug.Print departments(i)
'  Next

ArcImportFromToList_Err:

End Sub


Private Sub InsertDepartment(department As String)
Dim i As Integer
Dim found As Boolean

On Error GoTo InsertDepartment_Err

  found = False
  For i = 1 To UBound(departmentsStr)
    If department = departmentsStr(i) Then
      found = True
      Exit For
    End If
  Next
  
  If found = False Then
    ReDim Preserve departmentsStr(UBound(departmentsStr) + 1)
    departmentsStr(UBound(departmentsStr)) = department
  End If
  
  
InsertDepartment_Err:

End Sub



