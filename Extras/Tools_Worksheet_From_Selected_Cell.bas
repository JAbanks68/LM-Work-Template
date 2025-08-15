Sub WorksheetNameFromSelectedCell()
 
    Dim sheetName                               As String
    Dim selectedCell                            As Range
    Dim originalSheet                           As Worksheet
   
    ' Store the reference to the original sheet
    Set originalSheet = ActiveSheet
   
    ' Get the value of the selected cell
    Set selectedCell = Selection
    sheetName = selectedCell.Value
   
    ' Check if the selected cell has a value
    If sheetName <> "" Then
        ' Check if the sheet name already exists
        On Error Resume Next
        If Not WorksheetExists(sheetName) Then
            ' Create a new sheet with the name from the selected cell
            Sheets.Add(After:=Sheets(Sheets.Count)).Name = sheetName
        Else
            MsgBox "Sheet name already exists!", vbExclamation
        End If
        On Error GoTo 0
       
        ' Return to the original sheet
        originalSheet.Activate
    Else
        MsgBox "Please select a cell with a valid name.", vbExclamation
    End If
End Sub
 
' Function to check if the sheet already exists
Function WorksheetExists(sheetName As String) As Boolean
    On Error Resume Next
    WorksheetExists = Not Worksheets(sheetName) Is Nothing
    On Error GoTo 0
End Function