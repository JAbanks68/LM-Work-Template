Option Explicit
Private Sub RemoveLineBreaks(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Remove Line Breaks from an Excel selection
    ' Last Modified: 03 Aug 2024 20:11:11
    ' ===============================================================

    Dim Rng                         As Range
    Dim myResponse                  As Integer
    Dim myTitle                     As String
    Dim cell                        As Variant

    On Error GoTo ErrHandler
    myTitle = "Line Break Remove - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation, myTitle
        Exit Sub
    End If
    
    ' Turn OFF screen updating
    Application.ScreenUpdating = False
    
    If Selection.Address = Cells.Address Then
        MsgBox "You selected the entire WorkSheet!" & vbCr & "ONLY select the cells required.", vbInformation + vbOKOnly, myTitle
        Exit Sub
    End If
    
    myResponse = MsgBox("Do you want to Remove ALL Carriage Returns" & vbCr & "and Line Breaks from the Current Selection?", vbYesNo + vbDefaultButton2 + vbQuestion, myTitle)
    
    If myResponse = vbNo Then
        Exit Sub
    Else
        ' Turn OFF automatic calculations
        Application.Calculation = xlCalculationManual
        
        ' display message whilst running
        Application.StatusBar = "Updating Document... please wait."
        
        With Selection
            .Replace What:=Chr(10), Replacement:=" ", LookAt:= _
                      xlPart, SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, _
                      ReplaceFormat:=False
        End With
        
        With Selection
            .Replace What:=Chr(13), Replacement:=" ", LookAt:= _
                      xlPart, SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, _
                      ReplaceFormat:=False
        End With
        
        Set Rng = Selection
        For Each cell In Rng
            cell.Value = LTrim(cell)
        Next cell
    End If
    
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
    
    Range("A1").Select
    
    ' Turn ON screen updating
    Application.ScreenUpdating = True
    
    MsgBox "Line Breaks have been removed", vbInformation, myTitle
    
    ' Turn status bar off
    Application.StatusBar = vbNullString
    
    ' Turn ON automatic calculations
    Application.Calculation = xlCalculationAutomatic
    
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