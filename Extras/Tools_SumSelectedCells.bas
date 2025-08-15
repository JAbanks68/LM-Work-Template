Sub SumSelectedCells()
 
    Dim selectedRange             As Range
    Dim cell                      As Range
    Dim total                     As Double
   
    ' Prompt user to select a range of cells
    On Error Resume Next
    Set selectedRange = Application.InputBox("Select the cells to sum", Type:=8)
    On Error GoTo 0
   
    ' Exit if no range is selected
    If selectedRange Is Nothing Then
        MsgBox "No range selected. Exiting macro."
        Exit Sub
    End If
   
    ' Initialise total
    total = 0
   
    ' Loop through each cell in the selected range
    For Each cell In selectedRange
        ' Add the value of the cell to the total (only if it's a number)
        If IsNumeric(cell.Value) Then
            total = total + cell.Value
        End If
    Next cell
   
    ' Display the result
    MsgBox "The sum of the selected cells is: " & total, vbInformation
End Sub