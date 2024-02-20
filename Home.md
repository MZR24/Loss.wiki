Sub ApplyFormula()
    Dim lastRow As Long
    Dim lastCol44 As Long
    Dim lastCol42 As Long
    Dim ws As Worksheet
    Dim col2Value As Variant
    
    ' Set the worksheet where your data is located
    Set ws = ThisWorkbook.Sheets("Sheet1") ' Replace "Sheet1" with your actual sheet name
    
    ' Find the last row with data in column 56 (col56)
    lastRow = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row ' Assuming column F is col56
    
    ' Loop through unique values in col2
    For Each col2Value In GetUniqueValues(ws.Range("B2:B" & lastRow))
        ' Find the last row with the specific col2 value in col2
        Dim lastRowCol2 As Long
        lastRowCol2 = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
        Do While lastRowCol2 > 1 And ws.Cells(lastRowCol2, 2).Value <> col2Value
            lastRowCol2 = lastRowCol2 - 1
        Loop
        
        If lastRowCol2 > 1 Then ' Only proceed if a match is found
            ' Find the last non-empty column for col44 (assuming it starts from column D)
            lastCol44 = ws.Cells(lastRowCol2, ws.Columns.Count).End(xlToLeft).Column
            
            ' Find the last non-empty column for col42 (assuming it starts from column C)
            lastCol42 = ws.Cells(lastRowCol2, ws.Columns.Count - 1).End(xlToLeft).Column
            
            ' Apply the formula to col58 in the corresponding row
            ws.Cells(lastRowCol2, 7).Value = ws.Cells(lastRowCol2, 6).Value - (ws.Cells(lastRowCol2, lastCol44).Value - ws.Cells(lastRowCol2, lastCol42).Value)
            ' 7 corresponds to column G, where col58 is located
        End If
    Next col2Value
End Sub

Function GetUniqueValues(rng As Range) As Collection
    ' Returns a collection of unique values in a range
    Dim cell As Range
    Dim uniqueValues As New Collection
    
    On Error Resume Next
    For Each cell In rng
        uniqueValues.Add cell.Value, CStr(cell.Value)
    Next cell
    On Error GoTo 0
    
    Set GetUniqueValues = uniqueValues
End Function

