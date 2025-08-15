Option Explicit
Private Sub RowsDelete(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Delete rows based on input value
    ' Last Modified: 03 Aug 2024 18:06:05
    ' ===============================================================

    Dim RowCount                  As Integer
    Dim NumberRowsDelete          As Integer
    Dim selRange                  As Range
    Dim myAnswer                  As String
    Dim myTitle                   As String

    On Error GoTo ErrHandler
    myTitle = "Delete Rows - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    ' Check if worksheet is empty
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is Empty.", vbInformation, myTitle
        Exit Sub
    End If
    
    Set selRange = Selection
    
    ' Catches one-cell selection
    If selRange.Rows.Count = 1 Then
        MsgBox "You've selected a single cell." & vbCr & "Select multiple contiguous rows in a single column.", vbOKOnly + vbInformation, myTitle
        Exit Sub
    End If
    
    ' Catches multiple-column selection
    If selRange.Columns.Count > 1 Then
        MsgBox "You've selected multiple columns." & vbCr & "Select a Single-Column range.", vbOKOnly + vbInformation, myTitle
        Exit Sub
    End If
    
    ' All input will be treated as a string, regardless of intent
    myAnswer = InputBox("Enter Keyword for deletion.")
    
    If myAnswer = vbNullString Then
        Exit Sub
    End If
    
    ' Cycle through rows in Range and delete entire row when equals the value
    NumberRowsDelete = 0
    For RowCount = selRange.Rows.Count To 1 Step -1
        If myAnswer = selRange.Cells(RowCount, 1).Value Then
            selRange.Cells(RowCount, 1).EntireRow.Delete
            NumberRowsDelete = NumberRowsDelete + 1
        End If
    Next RowCount
    
    Range("A1").Select
    
    If NumberRowsDelete > 0 Then
        MsgBox NumberRowsDelete & " rows have been deleted.", vbOKOnly, myTitle
    Else
        MsgBox "No Rows deleted, Keyword " & myAnswer & " was not found.", vbOKOnly, myTitle
    End If
    Exit Sub

ErrHandler:
    ErrorHandler (myTitle)
End Sub

Sub ErrorHandler(ByRef myTitle)

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    MsgBox "An Error has occurred." & vbCr & Err.Number & "-" & Err.Description & vbCr & "Contact john.a.banks@global.lmco.com.", vbCritical, myTitle
    Exit Sub
End Sub
