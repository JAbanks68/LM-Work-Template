Option Explicit
Private Sub WorksheetDoors(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Format export from Doors for Excel
    ' Last Modified: 03 Aug 2024 08:10:21
    ' ===============================================================

    Dim ChosenColumn                As Range
    Dim FindRng                     As Range
    Dim FiltCol                     As Long
    Dim lastRow                     As Long
    Dim cell                        As Range
    Dim OrderWorksheets             As Long
    Dim myOrder                     As Variant
    Dim myResponse                  As String
    Dim myAnswer                    As Integer
    Dim Worksheet                   As Worksheet
    Dim filename                    As Variant
    Dim myTitle                     As String
    Dim chosen                      As Variant
    Dim FilePath                    As Object
    
    On Error GoTo ErrHandler
    myTitle = "Doors Set-up - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    ' Check if worksheet is empty
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation, myTitle
        Exit Sub
    End If
    
    ' Turn OFF screen updating
    Application.ScreenUpdating = False
    
    ' Turn off Display ALerts
    Application.DisplayAlerts = False
    
    ' select the whole active workspace
    ActiveSheet.UsedRange.Select
    
    ' Check that a column title 'Object Type' is present if not exit
    With Selection
        Set FindRng = .Rows(1).Find(What:="Object Type")
        If FindRng Is Nothing Then
            Range("A1").Select
            Application.DisplayAlerts = True
            Application.ScreenUpdating = True
            MsgBox "Expected Heading: 'OBJECT TYPE' is missing!" & vbCr & vbCr & "Ensure that Object Type is included in your export.", vbExclamation, myTitle
            Application.DisplayAlerts = True
            Application.ScreenUpdating = True
            Exit Sub
        End If
        
        ' Ask if ready to format the worksheet
        myAnswer = MsgBox("Do you wish to format the Worksheet?", vbYesNo + vbDefaultButton1 + vbQuestion, myTitle)
        
        If myAnswer <> vbYes Then
            Application.DisplayAlerts = True
            Application.ScreenUpdating = True
            Exit Sub
        Else
            ' Sort by column A
            myResponse = MsgBox("Sort by Column A?", vbQuestion + vbYesNo + vbDefaultButton2, myTitle)
            
            ' Turn on status bar
            Application.DisplayStatusBar = True
            
            ' display message whilst running
            Application.StatusBar = "Updating Document... please wait."
            
            ' Scroll to top left of page
            ActiveWindow.ScrollRow = 1
            ActiveWindow.ScrollColumn = 1
            
            ' Sort by column A
            If myResponse = vbYes Then
                ActiveSheet.UsedRange.Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlYes
            End If
            
            ' Replace RAW DATA worksheet if it exists
            For Each Worksheet In ActiveWorkbook.Worksheets
                If Worksheet.name = "Raw Data" Then
                    Worksheet.Delete
                End If
            Next Worksheet
            
            ' Rename the ActiveSheet to Raw Data
            ActiveSheet.name = "Raw Data"
            
            With ActiveSheet.Range("a2").Select
            End With
            
            ' Colour code the raw data tab red
            With ActiveSheet.Tab
                .Color = RGB(255, 0, 0)
            End With
            
            ' Check for a WS call Master, delete if present
            For Each Worksheet In ActiveWorkbook.Worksheets
                If Worksheet.name = "Master" Then
                    Worksheet.Delete
                End If
            Next Worksheet
            
            ' Copy the raw data and name it Master
            ActiveSheet.Copy After:=Sheets(1)
            ActiveSheet.name = "Master"
            
            ' Colour code the master data tab blue
            With ActiveSheet.Tab
                .Color = RGB(0, 0, 255)
            End With
            
            ' This selects the whole active workspace
            ActiveSheet.UsedRange.Select
            
            ' Change the font, text alignment and table borders
            With Selection.Font
                .name = "arial"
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
            
            ' Format the active window
            With ActiveWindow
                .SplitColumn = 0
                .SplitRow = 1
                .DisplayGridlines = False
                .FreezePanes = True
            End With
            
            ' Clears an auto filter if present
            If ActiveSheet.AutoFilterMode Then ActiveSheet.AutoFilterMode = False
            
            ' Apply an Auto filter
            If Not ActiveSheet.AutoFilterMode Then
                Range("A1").Select
                Range(Selection, Selection.End(xlToRight)).Select
                ActiveSheet.Range("A1").AutoFilter
            End If
            
            ' Set up print title rows
            ActiveSheet.PageSetup.PrintTitleRows = "$1:$1"
            
            ' Filter on the "Object Type" column by term = "Heading"
            With Selection
                Set FindRng = .Rows(1).Find(What:="Object Type")
                
                ' Get the column number where "Object Type was found
                If Not FindRng Is Nothing Then
                    FiltCol = FindRng.Column
                End If
                
                ' Apply filter - "Heading"
                .AutoFilter Field:=FiltCol, Criteria1:="Heading"
            End With
            
            ' Select the rows
            Range(Selection, ActiveCell.SpecialCells(xlLastCell)).Select
            
            ' Makes the Heading background colour Blue
            With Selection.Interior
                .Pattern = xlSolid
                .ColorIndex = 55
            End With
            
            ' Makes the Heading font colour White
            With Selection.Font
                .ThemeColor = xlThemeColorDark1
                .TintAndShade = 0
                .Bold = True
            End With
            
            ' Remove the "Heading" Auto filter
            With Selection
                .AutoFilter Field:=FiltCol
            End With
            
            ' Apply filter - "Deleted"
            With Selection
                .AutoFilter Field:=FiltCol, Criteria1:="Deleted"
            End With
            
            ' Select the rows
            Range(Selection, ActiveCell.SpecialCells(xlLastCell)).Select
            
            ' Change the font colour to Red and strike through
            With Selection
                .Font.Color = RGB(255, 0, 0)
                .Font.Strikethrough = True
            End With
            
            ' Remove the "Deleted" Auto filter
            With Selection
                .AutoFilter Field:=FiltCol
            End With
            
            ' Select the Top Row'
            Range("a1", Range("b1").End(xlToRight)).Select
            
            ' Makes the Top Row fill colour Black
            With Selection.Interior
                .Pattern = xlSolid
                .PatternColorIndex = 1
                .ThemeColor = xlThemeColorLight1
                .TintAndShade = 0
                .PatternTintAndShade = 0
            End With
            
            ' Change row 1 font colour to white and remove strike through
            With Selection.Font
                .ThemeColor = xlThemeColorDark1
                .TintAndShade = 0
                .Bold = True
                .Strikethrough = False
            End With
            
            ' Selects the whole range on the Worksheet
            ActiveSheet.UsedRange.Select
            
            ' Fills any empty cell in the range with N/A
            myResponse = MsgBox("Insert N/A in blank cells?", vbQuestion + vbYesNo + vbDefaultButton2, myTitle)
            
            If myResponse = vbYes Then
                
                ' Fills any empty cell in the range with N/A
                For Each cell In Selection
                    If cell.Text = vbNullString Then
                        cell.Value = "N/A"
                    End If
                Next cell
            End If
            
            ' Prevent from crashing if A3 does not exist
            On Error Resume Next
            ' Clear header & footer
            With ActiveSheet.PageSetup
                .PaperSize = xlPaperA3
                .LeftHeader = vbNullString
                .CenterHeader = vbNullString
                .RightHeader = vbNullString
                .LeftFooter = vbNullString
                .CenterFooter = vbNullString
                .RightFooter = vbNullString
            End With
            On Error GoTo 0
            
            ' Configure print set-up for Doors classified
            With ActiveSheet.PageSetup
                .LeftMargin = Application.CentimetersToPoints(2)
                .RightMargin = Application.CentimetersToPoints(2)
                .TopMargin = Application.CentimetersToPoints(2)
                .BottomMargin = Application.CentimetersToPoints(2)
                .HeaderMargin = Application.CentimetersToPoints(1)
                .FooterMargin = Application.CentimetersToPoints(1)
                .Zoom = False
                .LeftFooter = Format$(Now, "dd mmmm yyyy")
                .Orientation = xlLandscape
                .RightHeader = "&F"
                .LeftHeader = "WC "
                .RightFooter = "Page &P of &N"
                .CenterHeader = "UK Government Information [OFFICIAL - SENSITIVE]" & Chr$(13) & "Protected Information"
                .CenterFooter = "UK Government Information [OFFICIAL - SENSITIVE]" & Chr$(13) & "Protected Information"
                .CenterHorizontally = True
                .CenterVertically = False
                .FitToPagesTall = False
                .FitToPagesWide = 1
            End With
            
            ' Select the used range on the Worksheet
            ActiveSheet.UsedRange.Select
            
            ActiveWindow.Zoom = 100
            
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
            
            ' Find the line in Doors export and delete it
            With Selection
                Cells.Replace What:="______________________", Replacement:=vbNullString, LookAt:= _
                               xlPart, SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, _
                               ReplaceFormat:=False
            End With
            
            ' Select a cell on the Worksheet to remove the selection
            Range("A2").Select
            
            ActiveWindow.Zoom = 100
            
            ' Replace IN WORK worksheet if it exists
            For Each Worksheet In ActiveWorkbook.Worksheets
                If Worksheet.name = "in Work" Then
                    Worksheet.Delete
                End If
            Next Worksheet
            
            ' Copy the Master Workbook and name it In Work
            ActiveSheet.Copy After:=Sheets(2)
            ActiveSheet.name = "IN WORK"
            
            ' Protect the Master Worksheet
            Sheets("Master").Protect
            
            ' Protect the Raw Data Worksheet
            Sheets("Raw Data").Protect
            
            ' Colour code the In Work Tab Green
            With ActiveSheet.Tab
                .Color = RGB(0, 255, 0)
            End With
            
            ' Remove empty worksheets
            For Each Worksheet In Application.Worksheets
                If Application.WorksheetFunction.CountA(Worksheet.UsedRange) = 0 Then
                    Worksheet.Delete
                End If
            Next
            
            ' Sort the Worksheets
            myOrder = Array("RAW DATA", "MASTER", "IN WORK")
            
            For OrderWorksheets = UBound(myOrder) To LBound(myOrder) Step -1
                Worksheets(myOrder(OrderWorksheets)).Move Before:=Worksheets(1)
            Next OrderWorksheets
            
            Sheets("In Work").Select
            
            ' Select a cell on the Worksheet to remove the selection
            Range("A2").Select
            
            ' Removes Excel page break lines from In Work Worksheet
            Worksheets("In work").DisplayPageBreaks = False
            
            ' Search Row 1 and find the word Maturity
            Set FindRng = Rows(1).Find(What:="Maturity")
            
            ' If maturity is found, add specific Conditional Formatting and format the data in the cell
            If Not FindRng Is Nothing Then
                FiltCol = FindRng.Column
                
                lastRow = Cells(Rows.Count, 1).End(xlUp).Row
                
                ' Find column letter e.g. 'C' from the input box range
                chosen = Split(FindRng.Address, "$")(1)
                
                ' select the input column
                Set ChosenColumn = ActiveSheet.Columns(chosen)
                
                ' Delete all present conditional formatting
                ChosenColumn.FormatConditions.Delete
                
                ' First Condition - PINK
                ChosenColumn.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Pink"""
                ChosenColumn.FormatConditions(ChosenColumn.FormatConditions.Count).SetFirstPriority
                
                ' Format the Font Colour and Cell Fill colour
                With ChosenColumn.FormatConditions(1)
                    .Interior.PatternColorIndex = xlColorIndexAutomatic
                    .Interior.ColorIndex = 7
                    .Font.ColorIndex = 7
                End With
                
                ChosenColumn.FormatConditions(1).StopIfTrue = False
                
                ' Second condition - Grey
                ChosenColumn.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Grey"""
                
                With ChosenColumn.FormatConditions(2)
                    .Interior.PatternColorIndex = xlColorIndexAutomatic
                    .Interior.ColorIndex = 15
                    .Font.ColorIndex = 15
                End With
                
                ChosenColumn.FormatConditions(2).StopIfTrue = False
                
                ' Third condition - Amber
                ChosenColumn.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Amber"""
                
                With ChosenColumn.FormatConditions(3)
                    .Interior.PatternColorIndex = xlColorIndexAutomatic
                    .Interior.ColorIndex = 44
                    .Font.ColorIndex = 44
                End With
                
                ChosenColumn.FormatConditions(3).StopIfTrue = False
                
                ' Fourth condition - Black
                ChosenColumn.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Black"""
                
                With ChosenColumn.FormatConditions(4)
                    .Interior.PatternColorIndex = xlColorIndexAutomatic
                    .Interior.ColorIndex = 1
                    .Font.ColorIndex = 1
                End With
                
                ChosenColumn.FormatConditions(4).StopIfTrue = False
                
                ' Fifth condition - Blue
                ChosenColumn.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Blue"""
                
                With ChosenColumn.FormatConditions(5)
                    .Interior.PatternColorIndex = xlColorIndexAutomatic
                    .Interior.ColorIndex = 5
                    .Font.ColorIndex = 5
                End With
                
                ChosenColumn.FormatConditions(5).StopIfTrue = False
                
                ' Sixth condition - Green
                ChosenColumn.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Green"""
                
                With ChosenColumn.FormatConditions(6)
                    .Interior.PatternColorIndex = xlColorIndexAutomatic
                    .Interior.ColorIndex = 10
                    .Font.ColorIndex = 10
                End With
                
                ChosenColumn.FormatConditions(6).StopIfTrue = False
                
                ' Seventh condition - Purple
                ChosenColumn.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Purple"""
                
                With ChosenColumn.FormatConditions(7)
                    .Interior.PatternColorIndex = xlColorIndexAutomatic
                    .Interior.ColorIndex = 21
                    .Font.ColorIndex = 21
                End With
                
                ChosenColumn.FormatConditions(7).StopIfTrue = False
                
                ' Eighth condition - Red
                ChosenColumn.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Red"""
                
                With ChosenColumn.FormatConditions(8)
                    .Interior.PatternColorIndex = xlColorIndexAutomatic
                    .Interior.ColorIndex = 3
                    .Font.ColorIndex = 3
                End With
                
                ChosenColumn.FormatConditions(8).StopIfTrue = False
                
                ' Ninth condition - Cyan
                ChosenColumn.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Cyan"""
                
                With ChosenColumn.FormatConditions(9)
                    .Interior.PatternColorIndex = xlColorIndexAutomatic
                    .Interior.ColorIndex = 28
                    .Font.ColorIndex = 28
                End With
                
                ChosenColumn.FormatConditions(9).StopIfTrue = False
                Set ChosenColumn = Nothing
            End If
            
            ' Turn status bar off
            Application.StatusBar = vbNullString
            
            ' Turn off Display ALerts
            Application.DisplayAlerts = False
            
            ' Turn ON screen updating
            Application.ScreenUpdating = True
            
            On Error Resume Next
            ' Ask user for filename
            filename = Application.InputBox("Enter Filename", "Filename", , , , , , 2)
            
            ' Check for no entry
            If filename = False Or filename = vbNullString Then
                
                ' Turn ON Display Alerts
                Application.DisplayAlerts = True
                On Error GoTo 0
                ' Tell user task complete
                MsgBox "Formatting is now complete, file not saved.", vbInformation, myTitle
                Exit Sub
            Else
                ' On Error Resume Next
                ' Turn OFF Display ALerts
                Application.DisplayAlerts = False
                
                ' Open File Save    As dialog
                Set FilePath = Application.FileDialog(msoFileDialogSaveAs)
                
                ' Format the Save   As dialog
                With FilePath
                    .InitialFileName = filename
                    .Title = "Save your File"
                    .FilterIndex = 2
                    .InitialView = msoFileDialogViewList
                    
                    ' Save file
                    If .Show = 0 Then
                        
                        ' Turn ON Display Alerts
                        Application.DisplayAlerts = True
                        Application.ScreenUpdating = True
                        
                        ' Tell user task complete, file not saved
                        MsgBox "Formatting is now complete, file not saved.", vbInformation, myTitle
                        Exit Sub
                    Else
                        ' Save file
                        ThisWorkbook.SaveAs filename:=.SelectedItems(1), FileFormat:=xlOpenXMLWorkbookMacroEnabled
                        
                        ' Turn ON Display Alerts
                        Application.DisplayAlerts = True
                        Application.ScreenUpdating = True
                        
                        ' Tell user task complete, file has been saved
                        MsgBox "Formatting is now complete and file has been saved.", vbInformation, myTitle
                    End If
                End With
            End If
        End If
    End With
    Exit Sub
    
ErrHandler:
    If Err.Number = 1004 Then
        MsgBox "There are empty cells in the header row." & vbCr & vbCr & "Add Column Title and try again.", vbCritical + vbOKOnly, myTitle
        Range("A1").Select
        Exit Sub
    End If
End Sub

