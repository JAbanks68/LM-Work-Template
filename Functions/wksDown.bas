Option Explicit
Private Sub rowDown(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Move Row Down
    ' Last Modified: 03 Aug 2024 08:11:09
    ' ===============================================================

    Dim CurrentRow                  As Integer
    Dim LastRow                     As Integer
    Dim myTitle                     As String
    Dim LastColumn                  As Integer

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    myTitle = "Row Down - Developed by J Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbcr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    LastRow = Cells(Rows.Count, 1).End(xlUp).Row
    LastColumn = Cells(1, Columns.Count).End(xlToLeft).Column
    
    With Selection
        CurrentRow = .Row
        If CurrentRow = LastRow Then
            MsgBox "You are at the Bottom of the formatted text.", vbInformation, myTitle
            Exit Sub
        Else
            Rows(CurrentRow).Select
            Selection.Cut
            Selection.Offset(.Rows.Count + 1).Insert
            .Select
        End If
    End With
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
