Option Explicit
Sub Worksheet_PTRB(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Formats Excel PTR-B Export
    ' Last Modified: 30 Jul 2024 19:56:39
    ' ===============================================================

    Dim ws                        As Worksheet
    Dim Content_sht               As Worksheet
    Dim myArray                   As Variant
    Dim x                         As Long
    Dim Y                         As Long
    Dim shtName1                  As String
    Dim shtName2                  As String
    Dim ContentName               As String
    Dim myReqd                    As Variant
    Dim Rtn                       As Variant
    Dim FxRe                      As Variant
    Dim CROWRejec                 As Variant
    Dim myOrder                   As Variant
    Dim exists                    As Boolean
    Dim AllPTRS                   As Variant
    Dim Closed                    As Variant
    Dim LC                        As Long
    Dim MyTitle                   As String
    Dim shp                       As Shape
    Dim fPth                      As Object
    Dim myAnswer                  As Integer
    Dim lRow                      As Long
    Dim filename                  As Variant
    Dim fileDate                  As String
    Dim myValue                   As String
    Dim cell                      As Variant
    Dim FindRng                   As Variant
    Dim FiltCol                   As Variant
    
    
    MyTitle = "PTR-B Report - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, MyTitle
        Exit Sub
    End If
    
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation, MyTitle
        Exit Sub
    End If
    
    On Error GoTo ErrHandler
    
    Set ws = Sheets("CROWSTS Required")
    
    If ws Is Nothing Then
        myAnswer = MsgBox("'CROWSTS Required' Worksheet is missing." & vbCr & vbCr & "Do you wish to rename this Sheet?", vbQuestion + vbYesNo, MyTitle)
        If myAnswer = vbNo Then
            Exit Sub
        Else
            ActiveSheet.name = "CROWSTS Required"
        End If
    End If

    ' do not update screen
    Application.ScreenUpdating = False
    
    Set ws = Sheets("All PTRs")
    If ws Is Nothing Then
        ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)).name = "ALL Ptrs"
        Set ws = Nothing
    Else
        Set ws = Nothing
    End If
    
    Set ws = Sheets("Closed")
    If ws Is Nothing Then
        ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)).name = "Closed"
        Set ws = Nothing
    Else
        Set ws = Nothing
    End If
    
    On Error GoTo 0
    
    Worksheets("CROWSTS Required").Activate
    
    ' Check if worksheets have been added
    myAnswer = MsgBox("Format Workbook for PTR-B?", vbYesNo + vbQuestion + vbDefaultButton2, MyTitle)
    
    If myAnswer = vbNo Then
        Exit Sub
    Else
        ' do not display alerts
        Application.DisplayAlerts = False
        
        ' turn on status bar
        Application.DisplayStatusBar = True
        
        ' Zoom the window
        ActiveWindow.Zoom = 70
        
        ' display message whilst running
        Application.StatusBar = "Updating Document... please wait."
        
        ' loop through all worksheets
        On Error Resume Next
        For Each ws In ActiveWorkbook.Worksheets
            If ws.name <> "Front Cover" Then
                For Each shp In ws.Shapes
                    shp.Delete
                Next shp
            End If
        Next ws
        On Error GoTo 0
        
        ' Delete top 3 rows
        Range("A1:A3").EntireRow.Delete
        
        ' Find last row
        lRow = Cells(Rows.Count, 1).End(xlUp).Row
        
        ' Delete last row
        Rows(lRow).Delete
        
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
        
        ' count the columns
        LC = Cells(1, Columns.Count).End(xlToLeft).Column
        
        ' Insert PTR-B Minutes column
        ActiveSheet.name = "CROWSTS Required"
        Range("G:G").EntireColumn.Insert
        Range("G1").Value = "PTR-B Minutes"
        
        ' add carriage return to row 1
        myValue = Range("a1").Value
        Range("A1").Value = myValue & vbNewLine
        
        ' Select used range
        ActiveSheet.UsedRange.Select
        
        ' Format the columns width
        With Selection
            .ColumnWidth = 50
            .Columns.Resize.Autofit
        End With
        
        ' Fix column width to 50
        For Each cell In ActiveSheet.UsedRange.Rows(1).Cells
            If cell.EntireColumn.ColumnWidth > 50 Then _
               cell.EntireColumn.ColumnWidth = 50
        Next cell
        
        ' Format column G width
        Range("G:G").ColumnWidth = 50
        
        ' Format the row height
        With Selection
            .EntireRow.Autofit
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
        
        ' Clears an auto filter if present
        If ActiveSheet.AutoFilterMode Then ActiveSheet.AutoFilterMode = False
        
        ' count the columns
        LC = Cells(1, Columns.Count).End(xlToLeft).Column
        
        ' apply an auto filter
        Range("A1", Cells(1, LC)).Select
        Selection.AutoFilter
        
        On Error Resume Next
        ' Filter column by term "Status"
        With Selection
            Set FindRng = .Rows(1).Find(What:="Status")
            
            ' Get the column number where "Status" was found
            If Not FindRng Is Nothing Then
                FiltCol = FindRng.Column
            End If
            
            ' Apply filter - "FXREJECT"
            .AutoFilter Field:=FiltCol, Criteria1:="FXREJECT"
        End With
        
        ' Copy the sheet and name it FXREJECT
        ActiveSheet.Copy After:=Sheets(1)
        ActiveSheet.name = "FXREJECT"
        ActiveWindow.Zoom = 70
        Range("A1").Select
        
        ' Select the CROWSTS worksheet
        Sheets("CROWSTS Required").Select
        
        ' Select the Status column filter
        With Selection
            Set FindRng = .Rows(1).Find(What:="Status")
            
            ' Get the column number where "Status" was found
            If Not FindRng Is Nothing Then
                FiltCol = FindRng.Column
            End If
            
            ' Apply filter - remove blanks
            .AutoFilter Field:=FiltCol, Criteria1:="<>", Criteria2:="<>FXREJECT"
        End With
        
        ' Find Vendor Issue ID Column
        With Selection
            Set FindRng = .Rows(1).Find(What:="Vendor Issue ID")
            
            ' Get the column number where "Vendor Issue ID" was found
            If Not FindRng Is Nothing Then
                FiltCol = FindRng.Column
            End If
            
            ' Apply filter - select Blanks
            .AutoFilter Field:=FiltCol, Criteria1:="<>"
        End With
        
        ' Create the Return to PTR-B worksheet
        ActiveSheet.Copy After:=Sheets(1)
        ActiveSheet.name = "Return To PTR-B"
        ActiveWindow.Zoom = 70
        Range("A4").Select
        
        ' select the CROWSTS Required Worksheet
        Sheets("CROWSTS Required").Select
        
        ' find and filter the vendor issue id column - blanks
        With Selection
            Set FindRng = .Rows(1).Find(What:="Vendor Issue ID")
            
            ' Get the column number where "Vendor Issue ID" was found
            If Not FindRng Is Nothing Then
                FiltCol = FindRng.Column
            End If
            
            ' Apply filter - "Vendor Issue ID"
            .AutoFilter Field:=FiltCol, Criteria1:="="
        End With
        ' On Error GoTo 0
        
        ' select an empty cell
        Range("a1").Select
        
        ' Closed Sheet format
        Sheets("Closed").Select
        
        ' Zoom the window
        ActiveWindow.Zoom = 70
        
        If WorksheetFunction.CountA(ActiveSheet.UsedRange) <> 0 Then
            
            ' Delete top 3 rows
            Range("A1:A3").EntireRow.Delete
            
            ' Find last row
            lRow = Cells(Rows.Count, 1).End(xlUp).Row
            
            ' Delete last row
            Rows(lRow).Delete
            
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
            
            ActiveSheet.UsedRange.Select
            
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
            
            ' Clears an auto filter if present
            If ActiveSheet.AutoFilterMode Then ActiveSheet.AutoFilterMode = False
            
            ' count the columns
            LC = Cells(1, Columns.Count).End(xlToLeft).Column
            
            ' apply an auto filter
            Range("A1", Cells(1, LC)).Select
            Selection.AutoFilter
            
            ' Format column widths
            Range("A:LC").ColumnWidth = 50
            Range("A:LC").Columns.Autofit
            ActiveSheet.UsedRange.EntireRow.Autofit
            Range("A1").Select
        End If
        
        ' All PTRs format
        Sheets("ALL PTRs").Select
        ActiveWindow.Zoom = 70
        
        If WorksheetFunction.CountA(ActiveSheet.UsedRange) <> 0 Then
            
            ' Delete top 3 rows
            Range("A1:A3").EntireRow.Delete
            
            ' Find last row
            lRow = Cells(Rows.Count, 1).End(xlUp).Row
            
            ' Delete last row
            Rows(lRow).Delete
            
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
            
            ' Clears an auto filter if present
            If ActiveSheet.AutoFilterMode Then ActiveSheet.AutoFilterMode = False
            
            ' count the columns
            LC = Cells(1, Columns.Count).End(xlToLeft).Column
            
            ' apply an auto filter
            Range("A1", Cells(1, LC)).Select
            Selection.AutoFilter
            
            ' Select used range
            ActiveSheet.UsedRange.Select
            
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
            
            ' Format the columns width
            With Selection
                .ColumnWidth = 50
                .Columns.Resize.Autofit
            End With
            
            ' Fix column width to 50
            For Each cell In ActiveSheet.UsedRange.Rows(1).Cells
                If cell.EntireColumn.ColumnWidth > 50 Then _
                   cell.EntireColumn.ColumnWidth = 50
            Next cell
            
            ' Format column G width
            Range("G:G").ColumnWidth = 50
            
            ' Select a cell
            Range("A1").Select
        End If
        
        ' Create New Contents Sheet
        Worksheets.Add Before:=Worksheets(1)
        
        ' Set variable to Contents Sheet
        Set Content_sht = ActiveSheet
        
        ' Turn off wrap text for worksheet
        Cells.WrapText = False
        
        ContentName = "Information"
        
        ' Format Contents Sheet
        With Content_sht
            .name = ContentName
            .Range("b1").Value = "Document Information"
            .Range("b1").Font.Bold = True
            .Range("b1").Font.Size = 18
            .Range("b1").Font.name = "Arial"
            .Range("B3").Value = "Document Name"
            .Range("B4").Value = "Author"
            .Range("B5").Value = "Date"
            .Range("B6").Value = "Version"
            .Range("C6").Value = "1.0"
            .Range("B7").Value = "Windchill Number"
            .Range("c7").Value = "N/A"
            .Range("B8").Value = "Description"
            .Range("C8").Value = "PTR-B Agenda / Minutes"
            .Range("B9").Value = "Comments" & vbCr & vbCr
            .Range("C9").Value = "Record of Agenda Items and Meeting Minutes post PTR-B." & vbCr & vbCr
            .Range("B10").Value = "CROWSTS Required"
            .Range("B11").Value = "Return To PTR-B"
            .Range("B12").Value = "FXREJECT"
            .Range("B13").Value = "CROWSTS Rejects"
            .Range("B14").Value = "TOTAL for Discussion"
            .Range("B15").Value = "Closed [last 2 Weeks]"
            .Range("B16").Value = "All PTRs"
            .Tab.ColorIndex = 1
        End With
        
        ' Enter user name
        Range("C4").Value = Application.UserName
        
        ' Format & enter data (now)
        Range("c5").NumberFormat = "DD MMM YYYY"
        Range("c5").Value = Format(Now(), "DD MMM YYYY")
        
        ' Enter workbook name
        Range("c3").Select
        Range("c3").Value = Format(Now(), "YYYY-MM-DD") & " - Thales PTR-B Agenda"
        
        ' Format the version number cell
        Range("C6").NumberFormat = "0.0"
        
        ' set column A width
        Columns("A").ColumnWidth = 4
        Range("B1:C1").Borders(xlEdgeBottom).Weight = xlThin
        
        ' Auto fit column B
        Content_sht.Columns(2).ColumnWidth = 25
        
        ' Changing the column width and wrapping
        Columns("C").ColumnWidth = 130
        Columns("C").WrapText = True
        
        ' Adjust Zoom and Remove Gridlines
        ActiveWindow.DisplayGridlines = False
        ActiveWindow.Zoom = 160
        
        ' Format column B
        With Range("B3:b9")
            .Borders(xlInsideHorizontal).Color = RGB(255, 255, 255)
            .Borders(xlInsideHorizontal).Weight = xlMedium
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(91, 155, 213)
            .RowHeight = 20
            .Font.name = "Arial"
            .Font.Size = 14
        End With
        
        ' CROWSTS Required
        With Range("B10")
            .Borders(xlInsideHorizontal).Color = RGB(255, 255, 255)
            .Borders(xlInsideHorizontal).Weight = xlMedium
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(124, 252, 0)
            .RowHeight = 20
            .Font.name = "Arial"
            .Font.Size = 14
        End With
        
        ' Return To PTR-B
        With Range("B11")
            .Borders(xlInsideHorizontal).Color = RGB(255, 255, 255)
            .Borders(xlInsideHorizontal).Weight = xlMedium
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(30, 144, 255)
            .RowHeight = 20
            .Font.name = "Arial"
            .Font.Size = 14
        End With
        
        ' FXREJECTS
        With Range("B12")
            .Borders(xlInsideHorizontal).Color = RGB(255, 255, 255)
            .Borders(xlInsideHorizontal).Weight = xlMedium
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(255, 0, 0)
            .RowHeight = 20
            .Font.name = "Arial"
            .Font.Size = 14
        End With
        
        ' CROWSTS Rejects
        With Range("B13")
            .Borders(xlInsideHorizontal).Color = RGB(255, 255, 255)
            .Borders(xlInsideHorizontal).Weight = xlMedium
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(255, 165, 0)
            .RowHeight = 20
            .Font.name = "Arial"
            .Font.Size = 14
        End With
        
        ' ALL PTRs
        With Range("B16")
            .Borders(xlInsideHorizontal).Color = RGB(255, 255, 255)
            .Borders(xlInsideHorizontal).Weight = xlMedium
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(160, 32, 240)
            .RowHeight = 20
            .Font.name = "Arial"
            .Font.Size = 14
        End With
        
        ' Total PTRs
        With Range("B14")
            .Borders(xlInsideHorizontal).Color = RGB(255, 255, 255)
            .Borders(xlInsideHorizontal).Weight = xlMedium
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(128, 128, 128)
            .RowHeight = 20
            .Font.name = "Arial"
            .Font.Size = 14
        End With
        
        ' Closed PTRs
        With Range("B15")
            .Borders(xlInsideHorizontal).Color = RGB(255, 255, 255)
            .Borders(xlInsideHorizontal).Weight = xlMedium
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(0, 0, 255)
            .RowHeight = 20
            .Font.name = "Arial"
            .Font.Size = 14
        End With
        
        ' Format Column C
        With Range("C3:C16")
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .RowHeight = 20
            .Font.Color = RGB(91, 155, 255)
            .Font.name = "Arial"
            .Font.Size = 14
        End With
        
        ' Count No. of CROWSTS Required
        Sheets("Crowsts Required").Select
        ActiveWindow.DisplayGridlines = False
        
        lRow = Cells(Rows.Count, "A").End(xlUp).Row
        
        myReqd = Application.WorksheetFunction.Subtotal(3, Range("a1:a" & lRow))
        Sheets("Crowsts Required").Tab.ColorIndex = 4
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
        Sheets("information").Select
        Range("c10").Value = myReqd - 1
        
        ' Count No. of Return To PTRB
        Sheets("Return To PTR-B").Select
        ActiveWindow.DisplayGridlines = False
        lRow = Cells(Rows.Count, "A").End(xlUp).Row
        Rtn = Application.WorksheetFunction.Subtotal(3, Range("a1:a" & lRow))
        Sheets("Return To PTR-B").Tab.ColorIndex = 41
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
        ActiveSheet.Range("B5").Select
        Sheets("information").Select
        
        ' Display 0 if worksheet is empty
        If Rtn >= 1 Then
            Range("c11").Value = Rtn - 1
        Else
            Range("c11").Value = 0
        End If
        
        ' Count No. of FXREJECT
        Sheets("FXREJECT").Select
        ActiveWindow.DisplayGridlines = False
        lRow = Cells(Rows.Count, "A").End(xlUp).Row
        FxRe = Application.WorksheetFunction.Subtotal(3, Range("a1:a" & lRow))
        Sheets("FXREJECT").Tab.ColorIndex = 3
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
        ActiveSheet.Range("B5").Select
        Sheets("information").Select
        
        ' Colour ALL PTRs
        Sheets("ALL PTRs").Select
        Sheets("ALL PTRs").Tab.ColorIndex = 29
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
        ActiveSheet.Range("B5").Select
        Sheets("information").Select
        
        ' Display 0 if worksheet is empty
        If FxRe >= 1 Then
            Range("c12").Value = FxRe - 1
        Else
            Range("c12").Value = 0
        End If
        
        ' Count No. of CROWSTS Rejects
        
        ' On Error Resume Next
        Set ws = Sheets("CROWSTS Rejects")
        
        If ws Is Nothing Then
            ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)).name = "CROWSTS Rejects"
            Set ws = Nothing
        Else
            Set ws = Nothing
        End If
        ' On Error GoTo 0
        
        Sheets("CROWSTS Rejects").Select
        ActiveWindow.Zoom = 70
        
        If WorksheetFunction.CountA(ActiveSheet.UsedRange) <> 0 Then
            
            Range("G:G").EntireColumn.Insert
            Range("G1").Value = "PTR-B Minutes"
            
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
            
            ' Select the data row
            With ActiveSheet.Range("a1").Select
            End With
            
            ' Clears an auto filter if present
            If ActiveSheet.AutoFilterMode Then ActiveSheet.AutoFilterMode = False
            
            ' count the columns
            LC = Cells(1, Columns.Count).End(xlToLeft).Column
            
            ' apply an auto filter
            Range("A1", Cells(4, LC)).Select
            Selection.AutoFilter
            
            ' Select used range
            ActiveSheet.UsedRange.Select
            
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
            
            ' Format the columns width
            With Selection
                .ColumnWidth = 50
                .Columns.Resize.Autofit
            End With
            
            ' Fix column width to 50
            For Each cell In ActiveSheet.UsedRange.Rows(1).Cells
                If cell.EntireColumn.ColumnWidth > 50 Then _
                   cell.EntireColumn.ColumnWidth = 50
            Next cell
            
            ' Format column G width
            Range("G:G").ColumnWidth = 50
            
            ' Format the row height
            With Selection
                .EntireRow.Autofit
            End With
            
            ActiveWindow.DisplayGridlines = False
            lRow = Cells(Rows.Count, "A").End(xlUp).Row
            CROWRejec = Application.WorksheetFunction.Subtotal(3, Range("a1:a" & lRow))
            Sheets("CROWSTS Rejects").Tab.ColorIndex = 46
            ActiveWindow.ScrollRow = 1
            ActiveWindow.ScrollColumn = 1
            ActiveSheet.Range("A2").Select
        Else
        End If
        
        Sheets("information").Select
        
        ' Display 0 if worksheet is empty
        If CROWRejec >= 1 Then
            Range("c13").Value = CROWRejec - 1
        Else
            Range("c13").Value = 0
        End If
        
        ' Count No. of ALL PTRs
        Sheets("ALL PTRS").Select
        ActiveWindow.DisplayGridlines = False
        lRow = Cells(Rows.Count, "A").End(xlUp).Row
        AllPTRS = Application.WorksheetFunction.Subtotal(3, Range("a1:a" & lRow))
        Sheets("ALL PTRS").Tab.ColorIndex = 29
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
        ActiveSheet.Range("B5").Select
        Sheets("information").Select
        
        ' Display 0 if worksheet is empty
        If AllPTRS >= 1 Then
            Range("c16").Value = AllPTRS - 1
        Else
            Range("c16").Value = 0
        End If
        
        ' Provide a total number
        If CROWRejec = 0 Then
            CROWRejec = 0
        Else
            CROWRejec = CROWRejec - 1
        End If
        
        If Rtn = 0 Then
            Rtn = 0
        Else
            Rtn = Rtn - 1
        End If
        
        If FxRe = 0 Then
            FxRe = 0
        Else
            FxRe = FxRe - 1
        End If
        
        If myReqd = 0 Then
            myReqd = 0
        Else
            myReqd = myReqd - 1
        End If
        
        Range("c14").Value = myReqd + Rtn + FxRe + CROWRejec
        
        ' Count No. of ALL PTRs
        Sheets("Closed").Select
        ActiveWindow.DisplayGridlines = False
        lRow = Cells(Rows.Count, "A").End(xlUp).Row
        Closed = Application.WorksheetFunction.Subtotal(3, Range("a1:a" & lRow))
        Sheets("Closed").Tab.ColorIndex = 32
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
        ActiveSheet.Range("B5").Select
        Sheets("information").Select
        
        ' Display 0 if worksheet is empty
        If Closed >= 1 Then
            Range("c15").Value = Closed - 1
        Else
            Range("c15").Value = 0
        End If
        
        ' Place cursor out of the way
        Range("b100").Select
        
        myOrder = Array("Information", "CROWSTS Required", "Return To PTR-B", "FXREJECT", "CROWSTS Rejects", "Closed", "All PTRs")
        
        For x = UBound(myOrder) To LBound(myOrder) Step -1
            Worksheets(myOrder(x)).Move Before:=Worksheets(1)
        Next x
        
        ' Remove empty worksheets
        For Each ws In Application.Worksheets
            If Application.WorksheetFunction.CountA(ws.UsedRange) = 0 Then
                ws.Delete
            End If
        Next
    End If
    
ExitHere:
    
    ' Turn status bar off
    Application.StatusBar = vbNullString
    
    ' Turn ON screen updating
    Application.ScreenUpdating = True
    
    ' Turn off Display ALerts
    Application.DisplayAlerts = False
    
    ' Set filename
    fileDate = Range("c3").Value
    filename = Application.InputBox("Enter Filename", MyTitle, fileDate, , , , , 2)
    
    ' Check for no entry
    If filename = False Or filename = vbNullString Then
        
        ' Turn On Alerts
        Application.DisplayAlerts = True
        
        ' Tell user task complete
        MsgBox "Formatting is now complete, file not saved.", vbInformation, MyTitle
        Exit Sub
    Else
        ' Turn off Display ALerts
        Application.DisplayAlerts = False
        
        ' Open File Save As dialog
        Set fPth = Application.FileDialog(msoFileDialogSaveAs)
        
        ' Format the Save As dialog
        With fPth
            .InitialFileName = filename
            .Title = "Save your File"
            .FilterIndex = 2
            .InitialView = msoFileDialogViewList
            
            ' save file
            If .Show = 0 Then
                
                ' Turn On Display Alerts
                Application.DisplayAlerts = True
                
                ' Inform user complete, file not saved
                MsgBox "Formatting is now complete, file not saved.", vbInformation, MyTitle
                Exit Sub
            Else
                ' Save file
                ThisWorkbook.SaveAs filename:=.SelectedItems(1), FileFormat:=xlOpenXMLWorkbookMacroEnabled
                
                ' Turn On Display Alerts
                Application.DisplayAlerts = True
                
                Sheets("information").Select
                
                ' Enter workbook name
                Range("c3").Select
                
                With Selection
                    .Value = ActiveWorkbook.name
                End With
                
                Range("A2").Select
                
                ' Tell user task complete, file has been saved
                MsgBox "Formatting is now complete and file has been saved.", vbInformation, MyTitle
            End If
        End With
    End If
    Exit Sub
    
ErrHandler:
    If Err.Number = 9 Then
        Resume Next
    ElseIf Err.Number = 1004 Then
        Resume Next
    Else
        MsgBox "An Error has occurred." & vbCr & Err.Number & "-" & Err.Description & vbCr & "Contact john.a.banks@global.lmco.com.", vbCritical, MyTitle, vbCritical, MyTitle
    End If
End Sub