Option Explicit
Private Sub FixedFont(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Format Font as Fixed Width
    ' Last Modified: 05 Aug 2024 20:46:40
    ' ===============================================================

    Dim myCell                    As Range
    Dim LastRow                   As Double
    Dim ChosenColumn              As String
    Dim cell                      As Range
    Dim myTitle                   As String

    On Error GoTo ErrHandler
    myTitle = "Fixed Width Font - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox ("The Worksheet is Protected!" & vbcr & "Please unlock the Worksheet and try again."), vbCritical, myTitle
        Exit Sub
    End If
    
    ' check worksheet not empty
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation + vbOKOnly, myTitle
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
User:
    On Error Resume Next
    ' Get required column
    Set myCell = Application.InputBox("Select any cell within the column to be formatted.", myTitle, , , , , , 8)
    
    ' Turn OFF screen updating
    Application.ScreenUpdating = False
    
    If Err.Number = 424 Then
        GoTo ExitHere
    End If
    On Error GoTo 0
    
    ' Find the last row
    LastRow = Cells(Rows.Count, 1).End(xlUp).Row
    
    ' Find column letter e.g. 'C' from the input box range
    ChosenColumn = Split(myCell.Address, "$")(1)
    
    ' Fill the vlookup formula down the column
    Range(ChosenColumn & "2", ChosenColumn & LastRow).Select
    
    With Selection
        .Font.name = "Aptos Mono"
        .Font.Size = "10"
    End With
    
    ' Format the row height
    With Selection
        .EntireRow.Autofit
    End With
    
    Range(ChosenColumn & 1).Select
    
    ' Format the columns width
    With Selection
        .ColumnWidth = 50
        .Columns.Resize.Autofit
    End With
    
    ' Fix column width to 50
    For Each cell In ActiveSheet.UsedRange.Rows(1).Cells
        If cell.EntireColumn.ColumnWidth > 50 Then _
           cell.EntireColumn.ColumnWidth = 50
    Next cell
    
ExitHere:
    ' Select a cell to clear selection
    Range("a1").Select
    
    ' Turn ON screen updating
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    ErrorHandler (myTitle)
End Sub

Sub ErrorHandler(byRef myTitle)

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    MsgBox "An Error has occurred." & vbCr & Err.Number & "-" & Err.Description & vbCr & "Contact john.a.banks@global.lmco.com.", vbCritical, myTitle
    Exit Sub
End Sub

