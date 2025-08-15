Option Explicit
Private Sub WorksheetAutofit(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Autofit Columns and Rows
    ' Last Modified: 03 Aug 2024 18:28:05
    ' ===============================================================

    Dim MyTitle                     As String
    Dim cell                        As Range

    On Error GoTo ErrHandler
    MyTitle = "Autofit - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, MyTitle
        Exit Sub
    End If
    
    ' Check if worksheet is empty
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is Empty.", vbInformation, MyTitle
        Exit Sub
    End If
    
    ' Turn OFF screen updating
    Application.ScreenUpdating = False
    
    ' remove grid lines
    With ActiveWindow
        .DisplayGridlines = False
    End With
    
    ' Autofit based on widest text in column
    For Each cell In ActiveSheet.UsedRange.Rows(1).Cells
        cell.EntireColumn.ColumnWidth = 100
        cell.EntireColumn.AutoFit
        
        ' Restrict the width to 50 points
        If cell.EntireColumn.ColumnWidth > 50 Then _
            cell.EntireColumn.ColumnWidth = 50
    Next cell
    
    ' ActiveSheet.Activate
    ActiveSheet.UsedRange.Select
    
    ' Format the row height
    With Selection
        .EntireRow.AutoFit
    End With
    
    Range("A1").Select
    
ExitHere:
    ' Turn ON screen updating
    Application.ScreenUpdating = True
    Exit Sub
    
ErrHandler:
    ErrorHandler (MyTitle)
End Sub

Sub ErrorHandler(ByRef MyTitle)

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    MsgBox "An Error has occurred." & vbCr & Err.Number & "-" & Err.Description & vbCr & "Contact john.a.banks@global.lmco.com.", vbCritical, MyTitle
    Exit Sub
End Sub

