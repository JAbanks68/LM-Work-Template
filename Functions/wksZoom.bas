Option Explicit
Private Sub WorksheetZoom(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Format Zoom level based on No. of columns
    ' Last Modified: 03 Aug 2024 08:23:11
    ' ===============================================================

    Dim FoundWord                   As Range
    Dim myTitle                     As String
    Dim myAnswer                    As String

    On Error GoTo ErrHandler
    myTitle = "Zoom Worksheet - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbcr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    ' Check if worksheet is empty
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation, myTitle
        Exit Sub
        
        Application.ScreenUpdating = False
        
        ' Check to see if Worksheet is protected
        If ActiveSheet.ProtectContents = True Then ActiveSheet.Unprotect
        Set FoundWord = Cells.Find(What:="*", _
             After:=Cells(Rows.Count, Columns.Count), _
             LookAt:=xlPart, _
             LookIn:=xlFormulas, _
             SearchOrder:=xlByRows, _
             SearchDirection:=xlNext, _
             MatchCase:=False)
        Range(FoundWord.Address, Range(FoundWord.Address).End(xlToRight)).Select
        ActiveWindow.Zoom = True
        ActiveSheet.UsedRange.Select
        ActiveSheet.Protect
    Else
        Set FoundWord = Cells.Find(What:="*", _
             After:=Cells(Rows.Count, Columns.Count), _
             LookAt:=xlPart, _
             LookIn:=xlFormulas, _
             SearchOrder:=xlByRows, _
             SearchDirection:=xlNext, _
             MatchCase:=False)
        Range(FoundWord.Address, Range(FoundWord.Address).End(xlToRight)).Select
        ActiveWindow.Zoom = True
        ' Hide gridlines
        With ActiveWindow
            .DisplayGridlines = False
        End With
        ' Select a cell on worksheet
        Range("A1").Select
        Range(FoundWord.Address).Select
        Application.ScreenUpdating = True
        Range(FoundWord.Address).Select
        Application.ScreenUpdating = True
    End If
    Exit Sub
ErrHandler:
    MsgBox "An Error has occurred." & vbCr & Err.Number & "-" & Err.Description & vbCr & "Contact john.a.banks@global.lmco.com.", vbCritical, myTitle, vbCritical, myTitle
    Exit Sub
End Sub