Option Explicit
Private module
Public Sub TextToRows(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Moves multiple data to new row
    ' Last Modified: 14 Aug 2025 21:13:26
    ' ===============================================================

    Dim ColumnARowsCount            As Long
    Dim NumberNewRows               As Long
    Dim r                           As Range
    Dim SplitWordColumnA            As Variant
    Dim cell                        As Range
    Dim arr                         As Variant
    Dim myCell                      As Range
    Dim lastRow                     As Long
    Dim myTitle                     As String
    Dim SelectedColumn              As Variant
    Dim myCount                     As String

    On Error GoTo errHandler
    myTitle = "Text To Rows - Developed by J A Banks"
    
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is Empty.", vbInformation, myTitle
        Exit Sub
    End If
    
    InsertComma myTitle
    
User:
    On Error Resume Next
    Set myCell = Application.InputBox("Select any cell from the required column.", myTitle, , , , , , 8)
    If myCell Is Nothing Then Exit Sub
    If myCell.Value = vbNullString Then Exit Sub
    On Error GoTo errHandler
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    If ActiveSheet.AutoFilterMode Then ActiveSheet.AutoFilterMode = False
    
    lastRow = Cells(Rows.Count, 1).End(xlUp).Row
    SelectedColumn = Split(myCell.Address, "$")(1)
    
    Range(SelectedColumn & "1", SelectedColumn & lastRow).Select
    If Selection.Find(What:=",") Is Nothing Then
        MsgBox "Text or numerals need to be separated by a comma.", vbInformation, myTitle
        Range(myCell.Address).Select
        Application.ScreenUpdating = True
        Exit Sub
    End If
    
    Application.StatusBar = "Updating Document... please wait."
    
    For Each cell In Selection
        If cell.Text = vbNullString Then cell.Value = "N/A"
    Next cell
    
    Range(SelectedColumn & "1", SelectedColumn & lastRow).Select
    Selection.Replace " ", "}"
    Selection.Copy
    Range("A1:A" & lastRow).Select
    Selection.Insert Shift:=xlToRight
    
    Range("A1", "A" & lastRow).Select
    Columns("A").Copy
    Columns("A").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False
    
    If Not ActiveSheet.AutoFilterMode Then
        Range("A1").Select
        Range(Selection, Selection.End(xlToRight)).Select
        ActiveSheet.Range("A1").AutoFilter
    End If
    
    Columns("A:A").NumberFormat = "@"
    Range("A2", Range("A2").End(xlDown)).Select
    
    For Each cell In Selection
        If cell.Text = vbNullString Then cell.Value = "N/A"
    Next cell
    
    Range("A2", Range("A2").End(xlDown)).Select
    With Selection
        .Replace What:="#N/A", Replacement:="N/A", LookAt:=xlPart
        .Replace What:="0", Replacement:="N/A", LookAt:=xlPart
    End With
    
    If ActiveSheet.FilterMode = True Then ActiveSheet.ShowAllData
    
    Range("A2", Range("A2").End(xlDown)).Select
    With Selection
        .Replace What:=",", Replacement:=" ", LookAt:=xlPart
    End With
    
    For Each cell In Selection
        cell.Value = WorksheetFunction.Trim(cell.Value)
    Next
    
    With Selection
        .Replace What:=Chr$(10), Replacement:=" ", LookAt:=xlPart
        .Replace What:=Chr$(13), Replacement:=" ", LookAt:=xlPart
        .Replace What:=",", Replacement:=" ", LookAt:=xlPart
    End With
    
    For Each cell In Selection
        cell.Value = WorksheetFunction.Trim(cell.Value)
    Next
    
    Range("A2", Range("A2").End(xlDown)).Select
    With Selection
        .Replace What:=" ", Replacement:=",", LookAt:=xlPart
    End With
    
    For ColumnARowsCount = 1 To Range("A" & Rows.Count).End(xlUp).Row
        SplitWordColumnA = Split(Range("A" & ColumnARowsCount).Value, ",")
        NumberNewRows = NumberNewRows + UBound(SplitWordColumnA) + 1
    Next ColumnARowsCount
    
    myCount = NumberNewRows - (ColumnARowsCount - 1)
    
    Dim colCount                    As Long
    colCount = Cells(1, Columns.Count).End(xlToLeft).Column
    
    For ColumnARowsCount = 2 To NumberNewRows
        Set r = Range("A" & ColumnARowsCount)
        arr = Split(r.Value, ",")
        Dim j                       As Long, k As Long
        r.Value = arr(0)
        
        For j = 1 To UBound(arr)
            Rows(r.Row + j & ":" & r.Row + j).Insert Shift:=xlDown
            r.Offset(j, 0).Value = arr(j)
            For k = 1 To colCount - 1
                r.Offset(j, k).Value = r.Offset(0, k).Value
            Next k
        Next j
    Next ColumnARowsCount
    
    Range(Cells(2, 1), Cells(ColumnARowsCount - 1, 1)).Select
    Range("A1", Range("A1").End(xlDown)).Copy
    Range(SelectedColumn & "1", SelectedColumn & lastRow).Offset(0, 1).Select
    Selection.PasteSpecial Paste:=xlPasteValues
    
    ActiveSheet.UsedRange.Select
    
    With Selection.Borders(xlEdgeLeft):
        .LineStyle = xlContinuous
        .Weight = xlThin
    End With
    
    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Weight = xlThin:
    End With
    
    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous:
        .Weight = xlThin
    End With
    
    With Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Weight = xlThin
    End With
    
    With Selection.Borders(xlInsideVertical)
        .LineStyle = xlContinuous
        .Weight = xlThin
    End With
    
    With Selection.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .Weight = xlThin
    End With
    
    lastRow = Cells(Rows.Count, 1).End(xlUp).Row
    Range(SelectedColumn & "1", SelectedColumn & lastRow).Offset(0, 1).Select
    
    For Each cell In Selection
        Selection.Replace "}", " "
    Next cell
    
    For Each cell In Selection
        cell.Value = WorksheetFunction.Trim(cell.Value)
    Next
    
    For Each cell In ActiveSheet.UsedRange.Rows(1).Cells
        cell.EntireColumn.ColumnWidth = 50
        cell.EntireColumn.AutoFit
        If cell.EntireColumn.ColumnWidth > 50 Then _
            cell.EntireColumn.ColumnWidth = 50
    Next cell
    
    ActiveSheet.UsedRange.Select
    With Selection
        .EntireRow.AutoFit
    End With
    
    Columns(1).EntireColumn.Delete
    Range("A2").Select
    
    If ActiveSheet.DisplayPageBreaks = True Then
        ActiveSheet.DisplayPageBreaks = False
    End If
    
    Application.StatusBar = vbNullString
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    
    MsgBox "Formatting is now complete." & vbCr & vbCr & "An additional " & myCount & " row(s) have been created.", vbInformation, myTitle
    Exit Sub
    
errHandler:
    errHandler myTitle
End Sub

Private Sub InsertComma(ByRef myTitle As String)
    Dim ws                          As Worksheet
    Dim myCell                      As Range
    Dim myAnswer                    As VbMsgBoxResult
    Dim tempVal                     As String

    myTitle = "Add Commas - Developed by J A Banks"
    
    ' Ask user if they want to proceed
    myAnswer = MsgBox("Do you want to add commas to a cell?", vbQuestion + vbYesNo, myTitle)
    If myAnswer = vbNo Then Exit Sub
    
    ' Get cell from user
    On Error Resume Next
    Set myCell = Application.InputBox("Select required cell.", myTitle, Type:=8)
    On Error GoTo errHandler
    
    ' Exit if nothing selected
    If myCell Is Nothing Then Exit Sub
    
    ' Exit if cell is empty
    If myCell.Value = vbNullString Then Exit Sub
    
    ' Work with active sheet
    Set ws = myCell.Worksheet
    
    Application.ScreenUpdating = False
    
    If VarType(myCell.Value) = vbString Then
        tempVal = myCell.Value
        
        ' Replace spaces with commas
        tempVal = Replace(tempVal, " ", ",")
        
        ' Replace line breaks (Chr(10)) with commas
        tempVal = Replace(tempVal, Chr(10), ",")
        
        ' Write back to cell
        myCell.Value = tempVal
    End If
    
    Application.ScreenUpdating = True
    
    Exit Sub
    
errHandler:
    errHandler myTitle
End Sub

Sub errHandler(ByRef myTitle)
    Range("A1").Select
    Application.StatusBar = vbNullString
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If Err.Number = 13 Then
        MsgBox "There is an issue with the data in selected column (Check for: '#Value!')", vbExclamation, myTitle
    Else
        MsgBox "An Error had been detected." & vbCr & Err.Number & "-" & Err.Description & vbCr & "Contact john.a.banks@global.lmco.com.", vbCritical, myTitle
    End If
End Sub