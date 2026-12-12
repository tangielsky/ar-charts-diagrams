Attribute VB_Name = "ArPlanningGridModul"
Option Explicit
Option Private Module



Private Function ArCalcColumnWidth(factor As Double, destinationWidth As Double) As Double
Dim d As Double
On Error GoTo ArCalcColumnWidth_Err

  ArCalcColumnWidth = factor * destinationWidth
  Exit Function
  
ArCalcColumnWidth_Err:
  ArCalcColumnWidth = 0
  
End Function


Sub ArCreatePlanningGridOnSheet(sheetName As String, startCellColumn As Long, startCellRow As Long, columnWidthNew As Double, rowHeightNew As Double, maxColumns As Long, maxRows As Long)
Dim i As Integer
Dim r As Long
Dim c As Long
Dim diff As Double
Dim diffBest As Double
Dim current As Double
Dim target As Double
Dim destination As Double
Dim factor As Double


  'Debug.Print columnWidthNew, rowHeightNew, maxColumns, maxRows
  
  
  'Spalten annähern
  Debug.Print "Spalten:"
  factor = Sheets(sheetName).Columns(1).columnWidth / Sheets(sheetName).Columns(1).width
  target = maxColumns * ConvertLengthUnitToPixel(columnWidthNew)
  destination = ConvertLengthUnitToPixel(columnWidthNew)
  diffBest = 9999
  
  For c = startCellColumn To startCellColumn + maxColumns - 1
    Sheets(sheetName).Columns(c).columnWidth = destination * factor
  Next
  
  For i = 1 To 10
    current = 0
    For c = startCellColumn To startCellColumn + maxColumns - 1
      current = current + Sheets(sheetName).Columns(c).width
    Next

    diff = target - current
    destination = destination + (diff / maxColumns)
    If diff < diffBest Then
      diffBest = diff

      For c = startCellColumn To startCellColumn + maxColumns - 1
        Sheets(sheetName).Columns(c).columnWidth = destination * factor
      Next
      Debug.Print i, target, current, diff, destination, destination * factor
    End If
   
  Next
  
  'Zeilen annähern
  'Debug.Print "Zeilen:"
  target = maxRows * ConvertLengthUnitToPixel(rowHeightNew)
  destination = ConvertLengthUnitToPixel(rowHeightNew)
  diffBest = 9999
  factor = Sheets(sheetName).Rows(1).RowHeight / Sheets(sheetName).Rows(1).height
  For r = startCellRow To startCellRow + maxRows - 1
    Sheets(sheetName).Rows(r).RowHeight = destination * factor
  Next
  For i = 1 To 10
    current = 0
    For r = startCellRow To startCellRow + maxRows - 1
      current = current + Sheets(sheetName).Rows(r).RowHeight
    Next

    diff = target - current
    destination = destination + (diff / maxColumns)
    
    For r = startCellRow To startCellRow + maxRows - 1
      Sheets(sheetName).Rows(r).RowHeight = destination * factor
    Next
    'Debug.Print i, target, current, diff, destination, destination * factor
      
  Next
  


End Sub


Sub ArSetOnAlignToGrid()
  On Error Resume Next
  CommandBars.FindControl(ID:=549).Execute
End Sub
