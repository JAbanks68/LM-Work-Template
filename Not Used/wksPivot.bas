Option Explicit
Sub Pivot_Tool(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Create a Pivot Table on new worksheet
    ' Last Modified: 30 Jul 2024 21:03:59
    ' ===============================================================

    Dim PSheet                    As Worksheet
    Dim DSheet                    As Worksheet
    Dim PCache                    As PivotCache
    Dim PTable                    As PivotTable
    Dim PRange                    As Range
    Dim lastRow                   As Long
    Dim lastCol                   As Long
    Dim PChart                    As Object
    Dim exists                    As Boolean
    Dim myAnswer                  As Integer
    Dim MyTitle                   As String

    MyTitle = "PIVOT Table - Developed by J A Banks"

    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbNewLine & "Please unlock the Worksheet and try again.", vbCritical, MyTitle
        Exit Sub
    End If
    
    ' Check if Worksheet is empty
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is Empty.", vbInformation, MyTitle
        Exit Sub
    End If
    
    ' Check if worksheet has been formatted
    myAnswer = MsgBox("The Worksheet needs to be formatted correctly." & vbCr & "Select 'Worksheet Set-up' before use.", _
                      vbOKCancel + vbInformation, MyTitle)
    
    ' Exit if not formatted
    If myAnswer = vbCancel Then
        Exit Sub
    End If
    
    ' Turn off alerts
    Application.DisplayAlerts = False
    
    ' Check if PivotTable already exists
    For Each PSheet In ThisWorkbook.Worksheets
        If PSheet.name = "PivotTable" Then
            PSheet.Delete
        End If
    Next PSheet

    Set PSheet = Nothing
    
    ' Rename current worksheet
    ActiveSheet.name = "Pivot Data"
    
    ' Add new worksheet
    Sheets.Add Before:=ActiveSheet
    
    ' Rename new worksheet
    ActiveSheet.name = "PivotTable"
    
    ' Turn off Gridlines
    ActiveWindow.DisplayGridlines = False
    
    ' Turn on Alerts
    Application.DisplayAlerts = True
    
    ' Define worksheet names
    Set PSheet = Worksheets("PivotTable")
    Set DSheet = Worksheets("Pivot Data")
    
    ' Define Data Range
    lastRow = DSheet.Cells(Rows.Count, 1).End(xlUp).Row
    lastCol = DSheet.Cells(1, Columns.Count).End(xlToLeft).Column
    
    ' Set Pivot chart range
    Set PRange = DSheet.Cells(1, 1).Resize(lastRow, lastCol)
    
    On Error Resume Next
    ' Define Pivot Cache
    Set PCache = ActiveWorkbook.PivotCaches.Create _
                 (SourceType:=xlDatabase, SourceData:=PRange). _
                 CreatePivotTable(TableDestination:=PSheet.Cells(2, 2), _
                                  TableName:="PivotTable")
    
    ' Insert Blank Pivot Table
    Set PTable = PCache.CreatePivotTable _
                 (TableDestination:=PSheet.Cells(1, 1), TableName:="PivotTable")
    
    ' Format Pivot Table
    ActiveSheet.PivotTables("PivotTable").ShowTableStyleRowStripes = True
    ActiveSheet.PivotTables("PivotTable").TableStyle2 = "PivotStyleMedium9"
    
    ' Automatically update the chart data
    PTable.ManualUpdate = False
    
    ' Select the Pivot table
    Range("B2").Select
    
    ' Add a chart
    Set PChart = ActiveSheet.Shapes.AddChart2
    
    ' Set source data
    PChart.Chart.SetSourceData Source:=PTable
    On Error GoTo 0
    
    ' Set chart as column clustered
    PChart.Chart.ChartType = xlColumnClustered
    Exit Sub
End Sub