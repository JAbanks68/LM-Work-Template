Option Explicit
Private Sub MergeCell(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Merges a selection of data to a cell via delimiter
    ' Last Modified: 03 Aug 2024 08:15:27
    ' ===============================================================

    Dim Rng                         As Range
    Dim SelectedRange               As Range
    Dim Separator                   As String
    Dim myTitle                     As String
    Dim myAnswer                    As Integer
    Dim TextOutput                  As Variant
    Dim BlankRows                   As Long
    Dim NumberOfBlankRows           As Long

    On Error GoTo ErrHandler
    myTitle = "Merge Cells - Developed by J A Banks"
    
    Application.ScreenUpdating = False
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbcr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    ' Check to see if there is any data on the sheet
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation, myTitle
        Exit Sub
    End If
    
    If Selection.Cells.Count < 2 Then
        MsgBox "Select 2 cells and try again.", vbExclamation, myTitle
        Exit Sub
    End If
    
    ' Configure input box for range
    Set SelectedRange = Application.Selection
    Set SelectedRange = Application.InputBox("Range", "Merge Selected Data", SelectedRange.Address, Type:=8)
    
ErrorStart:
    ' Turn off alerts ref merging
    Application.DisplayAlerts = False
    
    ' Configure input box for separator
    Separator = InputBox("Symbol for separator?" & vbcr & "Use ']' if you want to add a Line Break.", myTitle)
    
    ' Check if user presses Cancel
    If StrPtr(Separator) = 0 Then
        Exit Sub
    End If
    
    TextOutput = vbNullString
    
    ' Add the sign to each value
    For Each Rng In SelectedRange
        TextOutput = TextOutput & Rng.Value & Separator
    Next
    
    ' Merge all the data in one cell and align it top and auto-fit column
    With SelectedRange
        .Merge
        .Value = VBA.Left(TextOutput, VBA.Len(TextOutput) - 1)
        .VerticalAlignment = xlVAlignTop
        .Columns.AutoFit
    End With
    
    ' Un-merge the cell
    With SelectedRange
        .UnMerge
    End With
    
    ' check if required to delete all the rows that have been merged
    myAnswer = MsgBox("Delete all blank rows that have been merged?", vbYesNo + vbDefaultButton2 + vbQuestion, myTitle)
    
    If myAnswer = vbYes Then
        BlankRows = 0
        With ActiveSheet
            For NumberOfBlankRows = .Cells.SpecialCells(xlCellTypeLastCell).Row _
                 To 1 Step -1
                If WorksheetFunction.CountA(.Rows(NumberOfBlankRows)) = 0 Then
                    ActiveSheet.Rows(NumberOfBlankRows).Delete
                    BlankRows = BlankRows + 1
                End If
            Next
        End With
    End If
    
    ActiveSheet.UsedRange.Select
    
    With Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    
    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    
    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    
    With Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    
    With Selection.Borders(xlInsideVertical)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    
    With Selection.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    
    ' Turn OFF automatic calculations
    Application.Calculation = xlCalculationManual
    
    With Selection
        .Replace What:="]", Replacement:=Chr(10), LookAt:= _
                  xlPart, SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, _
                  ReplaceFormat:=False
        .Rows.AutoFit
        .Columns.AutoFit
    End With
    
    ' Turn OFF automatic calculations
    Application.Calculation = xlCalculationAutomatic
    Range("A2").Select
    
    ' Display alerts
    Application.DisplayAlerts = True
    Application.ScreenUpdating = False
    Exit Sub
    
ErrHandler:
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    If Err.Number = 424 Then
        Exit Sub
    Else
        MsgBox "An Error has occurred." & vbCr & Err.Number & "-" & Err.Description & vbCr & "Contact john.a.banks@global.lmco.com.", vbCritical, myTitle
    End If
    Exit Sub
End Sub