Option Explicit
Private Sub rowUp(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Move Row Up
    ' Last Modified: 03 Aug 2024 08:22:55
    ' ===============================================================

    Dim myRow                       As Integer
    Dim lrow                        As Integer
    Dim lcol                        As Integer
    Dim myTitle                     As String

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    myTitle = "Row Up - Developed by J Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    lrow = Cells(Rows.Count, 1).End(xlUp).Row
    lcol = Cells(1, Columns.Count).End(xlToLeft).Column
    
    With Selection
        myRow = .Row
        If myRow = 1 Then
            MsgBox "You are on Row 1, nowhere to go!", vbExclamation, myTitle
            Exit Sub
        Else
            Rows(myRow).Select
            Selection.Cut
            Selection.Offset(.Rows.Count - 2).Insert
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
