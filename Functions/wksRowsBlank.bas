Option Explicit
Private Sub RowsBlankDelete(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author: John Banks
    ' Description: Delete Blank Rows
    ' Last Modified: 03 Aug 2024 08:19:54
    ' ===============================================================

    Dim BlankRows                 As Long
    Dim myResponse                As Integer
    Dim myTitle                   As String
    Dim NumberOfBlankRows         As Long
    
    On Error GoTo ErrHandler
    myTitle = "Delete Blank Rows - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbcr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation, myTitle
        Exit Sub
    End If

    ' Turn OFF screen updating
    Application.ScreenUpdating = False
    
    myResponse = MsgBox("Do you want to Delete ALL Blank Rows?", vbYesNo + vbDefaultButton2 + vbQuestion, myTitle)
    
    If myResponse = vbNo Then
        GoTo ExitHere
    Else
        NumberOfBlankRows = 0
        With ActiveSheet
            For BlankRows = .Cells.SpecialCells(xlCellTypeLastCell).Row _
                To 1 Step -1
                If WorksheetFunction.CountA(.Rows(BlankRows)) = 0 Then
                    ActiveSheet.Rows(BlankRows).Delete
                    NumberOfBlankRows = NumberOfBlankRows + 1
                End If
            Next
        End With
    End If
    Range("A2").Select
    
    ' Turn ON screen updating
    Application.ScreenUpdating = True
    
    If NumberOfBlankRows > 0 Then
        MsgBox NumberOfBlankRows & " blank Row(s) have been deleted.", vbInformation, myTitle
    Else
        MsgBox "No Blank Rows were found.", vbInformation, myTitle
    End If
    Exit Sub
    
ExitHere:
    Range("A2").Select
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

