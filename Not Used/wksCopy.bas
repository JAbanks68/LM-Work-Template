Option Explicit
Sub Worksheets_Copy(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Loop through Worksheets and charts, copy to new
    ' Last Modified: 30 Jul 2024 19:56:39
    ' ===============================================================
    
    Dim thisWb                    As Workbook
    Dim wbTemp                    As Workbook
    Dim ws                        As Worksheet
    Dim FileToOpen                As Variant
    Dim OpenBook                  As Workbook
    Dim name                      As String
    Dim xCount                    As Integer
    Dim obj                       As Object
    Dim MyTitle                   As String
    Dim i                         As Long
    

    MyTitle = "Worksheet Copy - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbNewLine & "Please unlock the Worksheet and try again.", vbCritical, MyTitle
        Exit Sub
    End If

    Set thisWb = ActiveWorkbook
    
    Application.ScreenUpdating = False
    
    FileToOpen = Application.GetOpenFilename(Title:=MyTitle)
    
    If FileToOpen <> False Then
        Set OpenBook = Application.Workbooks.Open(FileToOpen)
        
        Set wbTemp = OpenBook
        
        Application.DisplayAlerts = False
        
        On Error Resume Next
        
        For Each ws In wbTemp
            If ws.name <> ThisWorkbook.ActiveSheet.name And ws.name <> "Cover Sheet" And ws.name <> "Data" And ws.name <> "Issue Record" Then
                ws.Delete
            End If
        Next
        
        wbTemp.Select
        
        For Each obj In ActiveWorkbook.Sheets
            obj.Copy After:=thisWb.Sheets(1)
        Next obj
         
        ' close temp workbook
        wbTemp.Close SaveChanges:=False
        
        ' select primary workbook
        thisWb.Select
        
        On Error GoTo 0
        
        ' Reorder sheets based on original document
        xCount = Application.ActiveWorkbook.Sheets.Count
        
        For i = 1 To xCount - 1
            Application.Sheets(1).Move After:=Application.Sheets(xCount - i + 1)
        Next
        
        ' Remove empty worksheets
        For Each ws In Application.Worksheets
            If Application.WorksheetFunction.CountA(ws.UsedRange) = 0 Then
                ws.Delete
            End If
        Next
        
        Application.DisplayAlerts = True
        Application.ScreenUpdating = True
        
        MsgBox "Workbook has been copied.", vbInformation, MyTitle
    End If
EndProc:
    Exit Sub
End Sub