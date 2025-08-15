Sub FillUsedCellsWithRandomText()

    Dim ws                  As Worksheet
    Dim cell                As Range
    Dim randomText          As String
   
    ' Set reference to the active worksheet
    Set ws = ActiveSheet
   
    ' Loop through all used cells
    For Each cell In ws.UsedRange
        ' Only process non-empty cells
        If Len(cell.Value) > 0 Then
            ' Generate random text of the same length as the current text in the cell
            randomText = GetRandomString(Len(cell.Value))
           
            ' Assign random text to the cell
            cell.Value = randomText
        End If
    Next cell
End Sub
 
Function GetRandomString(length As Integer) As String
    Dim chars As String
    Dim i As Integer
    Dim randomIndex As Integer
    Dim randomString As String
   
    ' Define characters that will be used in the random text
    chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"
   
    randomString = ""
   
    ' Generate random string of specified length
    For i = 1 To length
        randomIndex = Int((Len(chars) * Rnd) + 1)
        randomString = randomString & Mid(chars, randomIndex, 1)
    Next i
   
    ' Return the generated random string
    GetRandomString = randomString
End Function