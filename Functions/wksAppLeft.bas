Option Explicit
Private Sub AppendLeft(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Append data to the left of a selected data-set
    ' Last Modified: 03 Aug 2024 08:08:01
    ' ===============================================================

    Dim Rng                       As Range
    Dim myAnswer                  As String
    Dim myTitle                   As String

    On Error GoTo ErrHandler
    myTitle = "Append Left - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbcr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        GoTo ExitHere
    End If
    
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is Empty.", vbInformation, myTitle
        GoTo ExitHere
    End If

    ' Turn OFF screen updating
    Application.ScreenUpdating = False
    
    ' Enter the required text'
    myAnswer = InputBox("Enter Required Text." & vbcr & "Use ']' if you want to add a Line Break.", myTitle)
    
    ' Handle if user cancels
    If StrPtr(myAnswer) = 0 Then
        GoTo ExitHere
        
        ' Handle if user does not enter anything
    ElseIf myAnswer = vbNullString Then
        MsgBox "You did not enter anything.", vbInformation, myTitle
        GoTo ExitHere
    Else
        ' If cell value is not empty add data to the selected data
        For Each Rng In Selection
            If Rng.Value <> vbNullString Then Rng.Value = myAnswer & vbNullString & Rng.Value
        Next
    End If
    
    ' Turn OFF automatic calculations
    Application.Calculation = xlCalculationManual
    
    With Selection
        .Replace What:="]", Replacement:=Chr(10), LookAt:= _
                 xlPart, SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, _
                 ReplaceFormat:=False
        .Rows.Autofit
        .Columns.Autofit
    End With
    
    ' Turn on automatic calculations
    Application.Calculation = xlCalculationAutomatic
    
ExitHere:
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