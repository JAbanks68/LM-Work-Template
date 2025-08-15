Option Explicit
Private Sub CellLink(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Create a link within a worksheet
    ' Last Modified: 03 Aug 2024 18:40:02
    ' ===============================================================

    Dim selectCellRng             As Range
    Dim linkedCellRng             As Range
    Dim linkedCellText            As String
    Dim mySelection               As String
    Dim MyTitle                   As String

    On Error GoTo ErrHandler
    MyTitle = "Cell Link - Developed by J A Banks"

    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, MyTitle
        Exit Sub
    End If
    
    ' Check if worksheet is empty
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation, MyTitle
        Exit Sub
    End If
    
    Set selectCellRng = Selection
    
    On Error Resume Next
    Set linkedCellRng = Application.InputBox(Prompt:="Select the Reference Cell", Title:="Select Reference Cell", Type:=8)
    
    ' check if cancel selected
    If linkedCellRng Is Nothing Then
        Exit Sub
    Else
        ' set the hyperlink range for selected cell
        linkedCellText = linkedCellRng.Address(external:=True)
    End If
    On Error GoTo ErrHandler
    
    ' Get the string value of the selected cell
    mySelection = linkedCellRng.Cells(1, 1).Value
    
    ' create the link in the user selected cell - displays the ref cell text in the cell
    ActiveSheet.Hyperlinks.Add Anchor:=selectCellRng, Address:=vbNullString, SubAddress:=linkedCellText, TextToDisplay:=mySelection
    
    With Selection
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlTop
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
        .EntireColumn.AutoFit
    End With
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