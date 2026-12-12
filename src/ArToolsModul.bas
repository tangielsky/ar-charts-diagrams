Attribute VB_Name = "ArToolsModul"
Option Explicit
Option Private Module

Private Sub BidirectionalFlowReduction(rng As Range)
Dim r As Integer
Dim r2 As Integer
Dim fromToStr As String

Const grouped = "aggregiert"


On Error Resume Next

  For r = 1 To rng.Rows.count
    rng.Cells(r, 4) = ""
    rng.Cells(r, 5) = ""
    rng.Cells(r, 6) = ""
  Next
  
  For r = 1 To rng.Rows.count
    fromToStr = rng.Cells(r, 1) & rng.Cells(r, 2)
    
    If rng.Cells(r, 5) = "" Then
      rng.Cells(r, 5) = grouped
      rng.Cells(r, 4) = rng.Cells(r, 3)
      rng.Cells(r, 6) = rng.Cells(r, 1) & " -> " & rng.Cells(r, 2) & " = " & rng.Cells(r, 3)
      For r2 = 2 To rng.Rows.count
        If rng.Cells(r2, 5) = "" And (fromToStr = rng.Cells(r2, 1) & rng.Cells(r2, 2) Or fromToStr = rng.Cells(r2, 2) & rng.Cells(r2, 1)) Then
          'aggregieren
          rng.Cells(r, 4) = rng.Cells(r, 4) + rng.Cells(r, 3)
          rng.Cells(r, 5) = grouped
          rng.Cells(r, 6) = rng.Cells(r, 6) & ", " & rng.Cells(r, 1) & " -> " & rng.Cells(r, 2) & " = " & rng.Cells(r, 3)
          rng.Cells(r2, 5) = "löschen"
        End If
      Next
    End If
  Next
  
  rng.Select
  ActiveSheet.Sort.SortFields.Clear
  ActiveSheet.Sort.SortFields.Add2 Key:=Range(rng.Cells(1, 5), Cells(rng.Rows.count, 5)), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
  ActiveSheet.Sort.SortFields.Add2 Key:=Range(rng.Cells(1, 1), Cells(rng.Rows.count, 1)), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
  ActiveSheet.Sort.SortFields.Add2 Key:=Range(rng.Cells(1, 2), Cells(rng.Rows.count, 2)), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
  With ActiveSheet.Sort
        .SetRange rng
        .Header = xlGuess
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
  End With
  rng.Cells(1, 1).Select
  

End Sub

Function ArFolderExists(folder As String) As Boolean
On Error GoTo ArFolderExists_Err

  ArFolderExists = False
  If (GetAttr(folder) And vbDirectory) = vbDirectory Then ArFolderExists = True
  
  Exit Function

ArFolderExists_Err:
  
End Function

Function ArFileExists(file As String) As Boolean
On Error Resume Next

  ArFileExists = ((GetAttr(file) And vbDirectory) <> vbDirectory)

End Function

