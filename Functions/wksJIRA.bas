Option Explicit
Private Sub WorksheetJIRA(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Formats JIRA export for Excel
    ' Last Modified: 03 Aug 2024 08:15:07
    ' ===============================================================

    Dim Cell                      As Range
    Dim Picture                   As Shape
    Dim WorkSheet                 As Worksheet
    Dim lrow                      As Long
    Dim mySheetName               As String
    Dim oldSheetName              As String
    Dim myValue                   As Variant
    Dim myResponse                As String
    Dim myAnswer                  As Integer
    Dim FileName                  As Variant
    Dim myTitle                   As String
    Dim FilePath                  As object
    
    On Error GoTo ErrHandler
    myTitle = "JIRA Worksheet - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbcr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation, myTitle
        Exit Sub
    End If
    
    myAnswer = MsgBox("Do you wish to format the Worksheet?", vbYesNo + vbQuestion, myTitle)
    If myAnswer <> vbYes Then
        Exit Sub
    Else
Entry:
        
        ' sort by column A
        myResponse = MsgBox("Sort by Column A?", vbQuestion + vbYesNo, myTitle)
        
        ' Get current Worksheet Name
        oldSheetName = ActiveSheet.name
        
        ' Ask user for Worksheet Name, if no change use the current name
        mySheetName = InputBox("Enter proposed sheet name:", myTitle, oldSheetName)
        
        If StrPtr(mySheetName) = 0 Then Exit Sub
        
        ' Turn OFF screen updating
        Application.ScreenUpdating = False
        
        ' Use current Worksheet Name
        If mySheetName = oldSheetName Then GoTo Format
        
        'If the length of the entry is greater than 31 characters, disallow the entry.
        If Len(mySheetName) > 31 Then
            MsgBox "Worksheet tab names cannot be greater than 31 characters in length." & vbCrLf & _
                   "You entered " & mySheetName & ", which has " & Len(mySheetName) & " characters.", vbExclamation, myTitle
            GoTo Entry
        End If
        
        'Sheet tab names cannot contain the characters /, \, [, ], *, ?, or :.
        'Verify that none of these characters are present in the Cell's entry.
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
        
        'Verify that the proposed sheet name does not already exist in the workbook.
        Dim strSheetName          As String, wks As Worksheet, bln As Boolean
        strSheetName = Trim(mySheetName)
        
        On Error Resume Next
        Set wks = ActiveWorkbook.Worksheets(strSheetName)
        
        If Not wks Is Nothing Then
            bln = True
        Else
            bln = False
            Err.Clear
        End If
        
        'History is a reserved word, so a sheet cannot be named History.
        If UCase(mySheetName) = "HISTORY" Then
            MsgBox "A sheet cannot be named History, which is a reserved word.", vbExclamation, myTitle
            Set wks = Nothing
            GoTo Entry
        End If
        
        'If the worksheet name does not already exist, name the active sheet as the InputBox entry.
        'Otherwise, advise the user that duplicate sheet names are not allowed.
        If bln = False Then
            ActiveSheet.name = mySheetName
            GoTo Format
        Else
            MsgBox "There is already a sheet named " & strSheetName & "." & vbCrLf & _
                   "Please enter a unique name for this sheet.", vbCritical, myTitle
            Set wks = Nothing
            GoTo Entry
        End If
        On Error GoTo ErrHandler
        
Format:
        ' turn on status bar
        Application.DisplayStatusBar = True
        
        ' display message whilst running
        Application.StatusBar = "Updating Document... please wait."
        
        On Error Resume Next
        For Each Picture In ActiveSheet.Shapes
            If WorkSheet.name <> "Cover Sheet" Then
                Picture.Delete
            End If
        Next Picture
        Application.DisplayAlerts = True
        On Error GoTo ErrHandler
        
        ' Delete top 3 rows
        Range("A1:A3").EntireRow.Delete
        
        ' Find last row
        lrow = Cells(Rows.Count, 1).End(xlUp).Row
        
        ' Delete last row
        Rows(lrow).Delete
        
        Range("A1").Select
        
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
        
        ' Fills any empty Cell in the range with N/A
        For Each Cell In Selection
            If Cell.Text = vbNullString Then
                Cell.Value = "N/A"
            End If
        Next Cell
        
        ' Select the used range on the Worksheet
        ActiveSheet.UsedRange.Select
        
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
        
        ' This code modifies the top row (black fill white text)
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
        
        ' Select the used range on the Worksheet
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
        
        ' Freeze the top row
        With ActiveWindow
            .SplitColumn = 0
            .SplitRow = 1
            .FreezePanes = False
            .DisplayGridlines = False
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
        
        ' Configure print set-up
        With ActiveSheet.PageSetup
            .LeftMargin = Application.CentimetersToPoints(2)
            .RightMargin = Application.CentimetersToPoints(2)
            .TopMargin = Application.CentimetersToPoints(2)
            .BottomMargin = Application.CentimetersToPoints(2)
            .HeaderMargin = Application.CentimetersToPoints(1)
            .FooterMargin = Application.CentimetersToPoints(1)
            .Zoom = False
            .LeftHeader = ActiveSheet.name
            .LeftFooter = Format(Now, "dd mmmm yyyy")
            .Orientation = xlLandscape
            .RightHeader = "&F"
            .RightFooter = "Page &P of &N"
            .CenterHeader = "UK Government Information [OFFICIAL-SENSITIVE]" & Chr(13) & "Protected Information"
            .CenterFooter = "UK Government Information [OFFICIAL-SENSITIVE]" & Chr(13) & "Protected Information"
            .CenterHorizontally = True
            .CenterVertically = False
            .FitToPagesTall = False
            .FitToPagesWide = 1
        End With
        
        ' Zoom the display
        ActiveWindow.Zoom = 100
        
        If myResponse = vbYes Then
            ActiveSheet.UsedRange.Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlYes
        End If
        
        ' Select the used range on the Worksheet
        ActiveSheet.UsedRange.Select
        
        ' Force column width and then autofit
        With Selection
            .ColumnWidth = 100
            .Columns.Resize.Autofit
            .EntireRow.Autofit
        End With
        
        ' Fix column width to 50
        For Each Cell In ActiveSheet.UsedRange.Rows(1).Cells
            If Cell.EntireColumn.ColumnWidth > 50 Then _
               Cell.EntireColumn.ColumnWidth = 50
        Next Cell
        
        ' Format the row height
        With Selection
            .EntireRow.Autofit
        End With
        
        ' add carriage return to row 1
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
        
        ' Select a Cell on the Worksheet to remove the selection
        Range("A1").Select
        
        ' Removes Excel page break lines from In Work Worksheet
        ActiveSheet.DisplayPageBreaks = False
        
        ' Turn status bar off
        Application.StatusBar = vbNullString
        
        ' Turn ON screen updating
        Application.ScreenUpdating = True
        
Save:
        ' Ask user for FileName
        FileName = Application.InputBox("Enter Filename", myTitle, , , , , , 2)
        
        ' Check for no entry
        If FileName = False Or FileName = vbNullString Then
            
            ' Turn ON Display Alerts
            Application.DisplayAlerts = True
            
            ' Tell user task complete
            MsgBox "Formatting is now complete, file not saved.", vbInformation, myTitle
            Exit Sub
        Else
            ' Turn OFF Display ALerts
            Application.DisplayAlerts = False
            ' Open File Save As dialog
            Set FilePath = Application.FileDialog(msoFileDialogSaveAs)
            ' Format the Save As dialog
            With FilePath
                .InitialFileName = FileName
                .Title = "Save your File"
                .FilterIndex = 2
                .InitialView = msoFileDialogViewList
                
                ' Save file
                If .Show = 0 Then
                    ' Tell user task complete, not saved
                    MsgBox "Formatting is now complete, file not saved.", vbInformation, myTitle
                    ' Turn ON Display Alerts
                    Application.DisplayAlerts = True
                    Exit Sub
                Else
                    ' Save file
                    ThisWorkbook.SaveAs FileName:=.SelectedItems(1), FileFormat:=xlOpenXMLWorkbookMacroEnabled
                    ' Turn ON Display Alerts
                    Application.DisplayAlerts = True
                    ' Tell user task complete, file has been saved
                    MsgBox "Formatting is now complete and file has been saved.", vbInformation, myTitle
                End If
            End With
        End If
        
    End If
    Exit Sub
    
ErrHandler:
    ' Turn ON Display Alerts
    Application.DisplayAlerts = True
    ' Turn status bar off
    Application.StatusBar = vbNullString
    ' Turn ON screen updating
    Application.ScreenUpdating = True
    ' Display error message
    MsgBox "An Error has occurred." & vbCr & Err.Number & "-" & Err.Description & vbCr & "Contact john.a.banks@global.lmco.com.", vbCritical, myTitle
    Exit Sub
End Sub

