Option Explicit
Private Sub HighlightRed(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Fills the current cell Red
    ' Last Modified: 03 Aug 2025 19:31:59
    ' ===============================================================

    Dim myTitle                     As String
    Dim cell                        As Range
    Dim originalCol                 As Long
    Dim originalCell                As Range
    Dim CurrentRow                  As Long 

    On Error GoTo ErrHandler
    myTitle = "Fill Red - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    ' Turn OFF screen updating
    Application.ScreenUpdating = False
    
    With Selection
        Set originalCell = .Cells(1, 1)
        originalCol = originalCell.Column
        CurrentRow = .row
        .Cells.Cells.Interior.Color = RGB(255, 0, 0)
        .Font.Bold = True
    End With
    
    ' Reselect equivalent cell in the new row
    Cells(CurrentRow, originalCol).Select
    
    ' Select the used range on the Worksheet
    ActiveSheet.UsedRange.Select
    
    ' Format the columns width
    With Selection
        .ColumnWidth = 50
        .Columns.Resize.AutoFit
    End With
    
    ' Fix column width to 50
    For Each cell In ActiveSheet.UsedRange.Rows(1).Cells
        If cell.EntireColumn.ColumnWidth > 50 Then _
            cell.EntireColumn.ColumnWidth = 50
    Next cell
    
    ' Format the row height
    With Selection
        .EntireRow.AutoFit
    End With
    
    ' Reselect cell
    Cells(CurrentRow, originalCol).Select
    
    ' Turn ON screen updating
    Application.ScreenUpdating = True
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