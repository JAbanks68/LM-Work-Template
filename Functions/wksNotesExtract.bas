Option Explicit
Private Sub NotesExtract(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Extracts Notes from Worksheets
    ' Last Modified: 03 Aug 2024 08:16:14
    ' ===============================================================

    Dim commRange                   As Range
    Dim Rng                         As Range
    Dim mCell                       As Range
    Dim Worksheet                   As Worksheet
    Dim NewWorksheet                As Worksheet
    Dim CurrentWorksheet            As Worksheet
    Dim myTitle                     As String
    Dim RowNumber                   As Long

    On Error GoTo ErrHandler
    myTitle = "Extract Notes - Developed by J A Banks"
    
    ' Check to see if the active Workbook is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    ' Turn OFF screen updating
    Application.ScreenUpdating = False
    
    Set CurrentWorksheet = ActiveSheet
    
    ' Check to see if current Worksheet contains any NOTES
    On Error Resume Next
    Set commRange = CurrentWorksheet.Cells _
         .SpecialCells(xlCellTypeComments)
    On Error GoTo 0
    
    ' If there are no NOTES then display message box and exit
    If commRange Is Nothing Then
        MsgBox "No NOTES Found in current Worksheet.", vbInformation, myTitle
        GoTo ExitHere
    End If
    
    ' Checks to see if name exists, if it does delete it it.
    For Each Worksheet In Worksheets
        If Worksheet.name = "Extracted Notes" Then
            Application.DisplayAlerts = False
            Sheets("Extracted Notes").Delete
            Application.DisplayAlerts = True
        End If
    Next
    
    ' Creates a new Worksheet
    Set NewWorksheet = Application.Worksheets.Add(After:=Worksheets(Worksheets.Count))
    
    NewWorksheet.name = "Extracted Notes"
    NewWorksheet.Range("A1").Resize(1, 4).Value = Array("Sheet", "Address", "Text Selected", "Reviewer Comment")
    
    ' Format the size of the columns
    Columns(1).ColumnWidth = 10
    Columns(2).ColumnWidth = 10
    Columns(3).ColumnWidth = 40
    Columns(4).ColumnWidth = 55
    
    Application.ScreenUpdating = False
    
    On Error Resume Next
    For Each Worksheet In Application.ActiveWorkbook.Worksheets
        Set commRange = Worksheet.Cells.SpecialCells(xlCellTypeComments)
        If Not commRange Is Nothing Then
            RowNumber = NewWorksheet.Cells(Rows.Count, 1).End(xlUp).Row
            For Each Rng In commRange
                RowNumber = RowNumber + 1
                NewWorksheet.Cells(RowNumber, 1).Resize(1, 4).Value = Array(Worksheet.name, Rng.Address, Rng.Value, Rng.Comment.Text)
            Next
        End If
        Set commRange = Nothing
    Next
    On Error GoTo 0
    
    ActiveSheet.UsedRange.Select
    
    ' Format font
    With Selection.Font
        .name = "Arial"
        .Size = 10
        .Strikethrough = False
        .Superscript = False
        .Subscript = False
        .OutlineFont = False
        .Shadow = False
        .Underline = xlUnderlineStyleNone
        .ThemeColor = xlThemeColorLight1
        .TintAndShade = 0
        .ThemeFont = xlThemeFontNone
    End With
    
    ' Format alignment
    With Selection
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlTop
        .WrapText = True
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    
    ' Select all cells
    With Selection
        Range("A1").Select
        Range(Selection, ActiveCell.SpecialCells(xlLastCell)).Select
        Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    End With
    
    ' Format borders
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
    
    ActiveWindow.DisplayGridlines = False
    
    ' Makes the Top Row fill colour Black
    Range("a1", Range("b1").End(xlToRight)).Select
    
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = 1
        .ThemeColor = xlThemeColorLight1
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    
    ' Makes the top row font colour white
    With Selection.Font
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = 0
        .Bold = True
    End With
    
    ' Align top row to the centre
    With Selection
        .VerticalAlignment = xlVAlignCenter
        .RowHeight = .RowHeight * 2
    End With
    Range("A2").Select
ExitHere:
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

