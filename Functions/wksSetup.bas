Option Explicit
Private Sub WorksheetSetup(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Formats an Excel Worksheet
    ' Last Modified: 05 Aug 2024 20:46:45
    ' ===============================================================

    Dim Cell                        As Range
    Dim FilePath                    As Object
    Dim mySheetName                 As String
    Dim oldSheetName                As String
    Dim myValue                     As Variant
    Dim SortQuestion                As String
    Dim FormatQuestion              As Integer
    Dim ClassifiedQuestion          As Integer
    Dim Worksheet                   As Worksheet
    Dim Filename                    As Variant
    Dim myTitle                     As String
    Dim FindRng                     As Range
    Dim FormatColumnConditional     As Range
    Dim FilterColumn                As Long
    Dim lastrow                     As Long
    Dim SelectedColumn              As Variant

    On Error GoTo ErrHandler
    myTitle = "Worksheet Set-up - Developed by J Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbcr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation, myTitle
        Exit Sub
    End If
    
    FormatQuestion = MsgBox("Do you wish to format the Worksheet?", vbYesNo + vbDefaultButton1 + vbQuestion, myTitle)
    
    If FormatQuestion <> vbYes Then
        Exit Sub
    Else
        ClassifiedQuestion = MsgBox("Is this document classified OFFICIAL-SENSITIVE?", vbYesNo + vbDefaultButton2 + vbQuestion, myTitle)
        
        ' sort by column A
        SortQuestion = MsgBox("Sort by Column A?", vbQuestion + vbYesNo + vbDefaultButton2, myTitle)
        
        If SortQuestion = vbYes Then ActiveSheet.UsedRange.Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlYes
Entry:
        ' Get current Worksheet Name
        oldSheetName = ActiveSheet.name
        
        ' Ask user for Worksheet Name, if no change use the current name
        mySheetName = InputBox("Enter proposed sheet name:", "Sheet name", oldSheetName)
        
        If StrPtr(mySheetName) = 0 Then Exit Sub
        
        ' Use current Worksheet Name
        If mySheetName = oldSheetName Then GoTo Format
        
        ' If the length of the entry is greater than 31 characters, disallow the entry.
        If Len(mySheetName) > 31 Then
            MsgBox "Worksheet tab names cannot be greater than 31 characters in length." & vbCrLf & _
                    "You entered " & mySheetName & ", which has " & Len(mySheetName) & " characters.", , "Keep it under 31 characters", vbExclamation, myTitle
            GoTo Entry
        End If
        
        ' Sheet tab names cannot contain the characters /, \, [, ], *, ?, or :.
        ' Verify that none of these characters are present in the Cell's entry.
        Dim IllegalCharacter(1 To 7) As String, i As Integer
        IllegalCharacter(1) = "/"
        IllegalCharacter(2) = "\"
        IllegalCharacter(3) = "["
        IllegalCharacter(4) = "]"
        IllegalCharacter(5) = "*"
        IllegalCharacter(6) = "?"
        IllegalCharacter(7) = ":"
        
        For i = 1 To 7
            If InStr(mySheetName, (IllegalCharacter(i))) > 0 Then
                MsgBox "You used a character that violates sheet naming rules." & vbCrLf & vbCrLf & _
                        "Please re-enter a sheet name without the ''" & IllegalCharacter(i) & "'' character.", vbExclamation, myTitle
                GoTo Entry
            End If
        Next i
        on error resume next
        ' Verify that the proposed sheet name does not already exist in the workbook.
        Dim strSheetName            As String, wks As Worksheet, bln As Boolean
        strSheetName = Trim$(mySheetName)
        
        Set wks = ActiveWorkbook.Worksheets(strSheetName)
        
        If Not wks Is Nothing Then
            bln = True
        Else
            bln = False
            Err.Clear
        End If
        
        ' History is a reserved word, so a sheet cannot be named History.
        If UCase$(mySheetName) = "HISTORY" Then
            MsgBox "A sheet cannot be named History, which is a reserved word.", vbExclamation, myTitle
            Set wks = Nothing
            GoTo Entry
        End If
        
        ' If the worksheet name does not already exist, name the active sheet as the InputBox entry.
        ' Otherwise, advise the user that duplicate sheet names are not allowed.
        If bln = False Then
            ActiveSheet.name = mySheetName
            GoTo Format
        Else
            MsgBox "There is already a sheet named " & strSheetName & "." & vbCrLf & _
                    "Please enter a unique name for this sheet.", vbInformation, myTitle
            Set wks = Nothing
            GoTo Entry
        End If
        on error goto ErrHandler
Format:
        ' Turn OFF screen updating
        Application.ScreenUpdating = False
        
        ' Turn off Display ALerts
        Application.DisplayAlerts = False
        
        ' turn on status bar
        Application.DisplayStatusBar = True
        
        ' display message whilst running
        Application.StatusBar = "Updating Document... please wait."
        
        ' Scroll to top left of page
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
        
        ' Clears an auto filter if present
        If ActiveSheet.AutoFilterMode Then ActiveSheet.AutoFilterMode = False
        
        ' Apply an Auto filter if one does not exist
        If Not ActiveSheet.AutoFilterMode Then
            Range("A1").Select
            Range(Selection, Selection.End(xlToRight)).Select
            ActiveSheet.Range("A1").AutoFilter
        End If
        
        ' Select the used range on the Worksheet
        ActiveSheet.UsedRange.Select
        
        With Selection.Font
            .name = "Aptos"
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
        
        SortQuestion = MsgBox("Insert N/A in blank cells?", vbQuestion + vbYesNo + vbDefaultButton2, myTitle)
        
        If SortQuestion = vbYes Then
            ' Fills any empty Cell in the range with N/A
            For Each Cell In Selection
                If Cell.Text = vbNullString Then
                    Cell.Value = "N/A"
                End If
            Next Cell
        End If
        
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
        
        ' Top row (black fill white text)
        Range("a1", Range("b1").End(xlToRight)).Select
        
        With Selection.Interior
            .Pattern = xlSolid
            .PatternColorIndex = xlAutomatic
            .ThemeColor = xlThemeColorLight1
            .TintAndShade = 0
            .PatternTintAndShade = 0
        End With
        
        With Selection.Font
            .ThemeColor = xlThemeColorDark1
            .TintAndShade = 0
            .Bold = True
        End With
        
        ' Freeze the top row
        With ActiveWindow
            .SplitColumn = 0
            .SplitRow = 1
            .FreezePanes = False
            .DisplayGridlines = False
        End With
        
        ' zoom to format column widths
        ActiveWindow.Zoom = 100
        
        ' Select the used range on the Worksheet
        ActiveSheet.UsedRange.Select
        
        ' Format the columns width
        With Selection
            .ColumnWidth = 50
            .Columns.Resize.AutoFit
        End With
        
        ' Fix column width to 50
        For Each Cell In ActiveSheet.UsedRange.Rows(1).Cells
            If Cell.EntireColumn.ColumnWidth > 50 Then _
                Cell.EntireColumn.ColumnWidth = 50
        Next Cell
        
        ' Format the row height
        With Selection
            .EntireRow.AutoFit
        End With
        
        ' Clear header & footer
        With ActiveSheet.PageSetup
            .LeftHeader = vbNullString
            .CenterHeader = vbNullString
            .RightHeader = vbNullString
            .LeftFooter = vbNullString
            .CenterFooter = vbNullString
            .RightFooter = vbNullString
            .PrintTitleRows = "$1:$1"
        End With
        
        On Error Resume Next
        With ActiveSheet.PageSetup
            .PaperSize = xlPaperA3
        End With
        On Error GoTo ErrHandler
        
        If ClassifiedQuestion = vbYes Then
            ' display message whilst running
            Application.StatusBar = "Updating Document... please wait."
            
            ' Configure print set-up for output if classified
            With ActiveSheet.PageSetup
                .LeftMargin = Application.CentimetersToPoints(2)
                .RightMargin = Application.CentimetersToPoints(2)
                .TopMargin = Application.CentimetersToPoints(2)
                .BottomMargin = Application.CentimetersToPoints(2)
                .HeaderMargin = Application.CentimetersToPoints(1)
                .FooterMargin = Application.CentimetersToPoints(1)
                .Zoom = False
                .LeftHeader = ActiveSheet.name
                .LeftFooter = Format$(Now, "dd mmmm yyyy")
                .Orientation = xlLandscape
                .RightHeader = "&F"
                .RightFooter = "Page &P of &N"
                .CenterHeader = "UK Government Information [OFFICIAL-SENSITIVE]" & Chr$(13) & "Protected Information"
                .CenterFooter = "UK Government Information [OFFICIAL-SENSITIVE]" & Chr$(13) & "Protected Information"
                .CenterHorizontally = True
                .CenterVertically = False
                .FitToPagesTall = False
                .FitToPagesWide = 1
            End With
        Else
            ' Configure print set-up for output if not classified
            With ActiveSheet.PageSetup
                .LeftMargin = Application.CentimetersToPoints(2)
                .RightMargin = Application.CentimetersToPoints(2)
                .TopMargin = Application.CentimetersToPoints(2)
                .BottomMargin = Application.CentimetersToPoints(2)
                .HeaderMargin = Application.CentimetersToPoints(1)
                .FooterMargin = Application.CentimetersToPoints(1)
                .Zoom = False
                .LeftHeader = ActiveSheet.name
                .LeftFooter = Format$(Now, "dd mmmm yyyy")
                .Orientation = xlLandscape
                .RightHeader = "&F"
                .RightFooter = "Page &P of &N"
                .CenterHeader = vbNullString
                .CenterFooter = vbNullString
                .CenterHorizontally = True
                .CenterVertically = False
                .FitToPagesTall = False
                .FitToPagesWide = 1
            End With
        End If
        
        ' Add carriage return to row 1
        myValue = Range("a1").Value
        Range("A1").Value = myValue & vbcr
        
        ' Select a Cell on the Worksheet to remove the selection
        Range("A1").Select
        
        ' Freeze the top row
        With ActiveWindow
            If .FreezePanes Then .FreezePanes = False
            .SplitColumn = 0
            .SplitRow = 1
            .FreezePanes = True
        End With
        
        ' Remove empty worksheets
        For Each Worksheet In Application.Worksheets
            If Application.WorksheetFunction.CountA(Worksheet.UsedRange) = 0 Then
                Worksheet.Delete
            End If
        Next
        
        ' Search Row 1 and find the word Maturity
        Set FindRng = Rows(1).Find(What:="Maturity")
        
        ' If maturity is found, add specific Conditional Formatting and format the data in the Cell
        If Not FindRng Is Nothing Then
            FilterColumn = FindRng.Column
            
            lastrow = Cells(Rows.Count, 1).End(xlUp).Row
            
            ' Find column letter e.g. 'C' from the input box range
            SelectedColumn = Split(FindRng.Address, "$")(1)
            
            ' select the input column
            Set FormatColumnConditional = ActiveSheet.Columns(SelectedColumn)
            
            ' Delete all present conditional formatting
            FormatColumnConditional.FormatConditions.Delete
            
            ' First Condition - PINK
            FormatColumnConditional.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Pink"""
            FormatColumnConditional.FormatConditions(FormatColumnConditional.FormatConditions.Count).SetFirstPriority
            
            ' Format the Font Colour and Cell Fill colour
            With FormatColumnConditional.FormatConditions(1)
                .Interior.PatternColorIndex = xlColorIndexAutomatic
                .Interior.ColorIndex = 7
                .Font.ColorIndex = 7
            End With
            
            FormatColumnConditional.FormatConditions(1).StopIfTrue = False
            
            ' Second condition - Grey
            FormatColumnConditional.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Grey"""
            
            With FormatColumnConditional.FormatConditions(2)
                .Interior.PatternColorIndex = xlColorIndexAutomatic
                .Interior.ColorIndex = 15
                .Font.ColorIndex = 15
            End With
            
            FormatColumnConditional.FormatConditions(2).StopIfTrue = False
            
            ' Third condition - Amber
            FormatColumnConditional.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Amber"""
            
            With FormatColumnConditional.FormatConditions(3)
                .Interior.PatternColorIndex = xlColorIndexAutomatic
                .Interior.ColorIndex = 44
                .Font.ColorIndex = 44
            End With
            
            FormatColumnConditional.FormatConditions(3).StopIfTrue = False
            
            ' Fourth condition - Black
            FormatColumnConditional.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Black"""
            
            With FormatColumnConditional.FormatConditions(4)
                .Interior.PatternColorIndex = xlColorIndexAutomatic
                .Interior.ColorIndex = 1
                .Font.ColorIndex = 1
            End With
            
            FormatColumnConditional.FormatConditions(4).StopIfTrue = False
            
            ' Fifth condition - Blue
            FormatColumnConditional.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Blue"""
            
            With FormatColumnConditional.FormatConditions(5)
                .Interior.PatternColorIndex = xlColorIndexAutomatic
                .Interior.ColorIndex = 5
                .Font.ColorIndex = 5
            End With
            
            FormatColumnConditional.FormatConditions(5).StopIfTrue = False
            
            ' Sixth condition - Green
            FormatColumnConditional.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Green"""
            
            With FormatColumnConditional.FormatConditions(6)
                .Interior.PatternColorIndex = xlColorIndexAutomatic
                .Interior.ColorIndex = 10
                .Font.ColorIndex = 10
            End With
            
            FormatColumnConditional.FormatConditions(6).StopIfTrue = False
            
            ' Seventh condition - Purple
            FormatColumnConditional.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Purple"""
            
            With FormatColumnConditional.FormatConditions(7)
                .Interior.PatternColorIndex = xlColorIndexAutomatic
                .Interior.ColorIndex = 21
                .Font.ColorIndex = 21
            End With
            
            FormatColumnConditional.FormatConditions(7).StopIfTrue = False
            
            ' Eighth condition - Red
            FormatColumnConditional.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Red"""
            
            With FormatColumnConditional.FormatConditions(8)
                .Interior.PatternColorIndex = xlColorIndexAutomatic
                .Interior.ColorIndex = 3
                .Font.ColorIndex = 3
            End With
            
            FormatColumnConditional.FormatConditions(8).StopIfTrue = False
            
            ' Ninth condition - Cyan
            FormatColumnConditional.FormatConditions.Add Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""Cyan"""
            
            With FormatColumnConditional.FormatConditions(9)
                .Interior.PatternColorIndex = xlColorIndexAutomatic
                .Interior.ColorIndex = 28
                .Font.ColorIndex = 28
            End With
            
            FormatColumnConditional.FormatConditions(9).StopIfTrue = False
            Set FormatColumnConditional = Nothing
        End If
        
        ' Removes Excel page break lines from In Work Worksheet
        ActiveSheet.DisplayPageBreaks = False
        
        ' Turn status bar off
        Application.StatusBar = vbNullString
        
        ' Turn ON screen updating
        Application.ScreenUpdating = True
        
        ' Turn OFF Display ALerts
        Application.DisplayAlerts = False
        
        ' Ask user for Filename
        Filename = Application.InputBox("Enter Filename", myTitle, , , , , , 2)
        
        ' Check for no entry
        If Filename = False Or Filename = vbNullString Then
            
            ' Turn ON Display Alerts
            Application.DisplayAlerts = True
            
            ' Tell user task complete, not saved
            MsgBox "Formatting is now complete, file not saved", vbInformation, myTitle
            Exit Sub
        Else
            ' Open File Save        As dialog
            Set FilePath = Application.FileDialog(msoFileDialogSaveAs)
            
            ' Format the Save       As dialog
            With FilePath
                .InitialFileName = Filename
                .Title = "Save your File"
                .FilterIndex = 2
                .InitialView = msoFileDialogViewList
                
                ' Save file
                If .Show = 0 Then
                    
                    ' Turn ON Display Alerts
                    Application.DisplayAlerts = True
                    
                    ' Inform user status
                    MsgBox "Formatting is now complete, file not saved", vbInformation, myTitle
                    Exit Sub
                Else
                    ' Save file
                    ThisWorkbook.SaveAs Filename:=.SelectedItems(1), FileFormat:=xlOpenXMLWorkbookMacroEnabled
                    
                    ' Turn ON Display Alerts
                    Application.DisplayAlerts = True
                    
                    ' Tell user task complete, file saved
                    MsgBox "Formatting is now complete and file has been saved", vbInformation, myTitle
                End If
            End With
        End If
    End If
    Exit Sub
    
ErrHandler:
    ErrorHandling (myTitle)
    Exit Sub
End Sub

Sub ErrorHandling(ByRef myTitle)

    Application.DisplayAlerts = True
    Application.StatusBar = vbNullString
    Application.ScreenUpdating = True
    MsgBox "Error " & Err.Number & " " & Err.Description, vbCritical, myTitle
End Sub