Option Explicit
Sub WorkSheet_Copy()
 
    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Copy Worksheet Ver.2
    ' Last Modified: 01 Jul 2025 18:19:24
    ' ===============================================================
    Dim wb          As Workbook
    Dim wb1         As Workbook
    Dim wb2         As Workbook
    Dim ws          As Worksheet
    Dim ws2         As Worksheet
    Dim ws1         As Worksheet
    Dim Title       As String
    Dim xCount      As Integer
    Dim Path        As String
    Dim OldName     As String
    Dim NewName     As String
    Dim i
   
    
    Title = "Worksheet Copy - Developed by J Banks"
   
    ' Turn OFF screen updating
    Application.ScreenUpdating = False
   
    ' Check if Work Template selected
    If ActiveWorkbook.Name = "Work Template.xlsm" Then
        MsgBox "You have the Master Workbook Selected", vbCritical, Title
        GoTo EndProc
    End If
   
    ' Work PC File Location
    Path = "H:\John B Documents\Templates\Excel LM Work Templates\"
   
    ' Get the path to the user Desktop - Test Environment
    ' Path = CreateObject("WScript.Shell").SpecialFolders("Desktop") & "\"
   
    Set wb1 = ActiveWorkbook
   
    For Each wb In Workbooks
        If wb.Name = "Work Template.xlsm" Then
        Else
            Workbooks.Open Path & "Work Template.xlsm"
            Set wb2 = ActiveWorkbook
        End If
    Next
   
    ' Just in case of any errors
    On Error Resume Next
    Application.DisplayAlerts = False
   
    wb1.Activate
   
    ' Get current name
    OldName = ActiveSheet.Name
   
    ' Reorder to original document
    xCount = Application.ActiveWorkbook.Worksheets.Count
   
    For i = 1 To xCount - 1
        Application.Worksheets(1).Count
    Next
   
    ' Display input box for new name, displays Old Name if want to keep
    NewName = InputBox("Enter Name", "Enter Worksheet Name", OldName)
   
    ' Handle cancel and nothing entered
    If StrPtr(NewName) = False Then
        GoTo EndProc
    ElseIf (NewName = "") Then
        GoTo EndProc
    Else
        ' Name the sheet
        ActiveSheet.Name = NewName
    End If
   
    ' Copy the work sheet to the Work Template at the end of current worksheets
    ActiveSheet.Copy After:=Workbooks("Work Template.xlsm").Sheets(Workbooks("Work Template.xlsm").Sheets.Count)
   
    ' Activate Work Template
    wb2.Activate
   
    ' Clear Template excluding Cover Sheet
    For Each ws In wb2.Worksheets
        If ws.Name <> "Cover Sheet" And ws.Name <> "Issue Record" And ws.Name <> "Data" And ws.Name <> "Project Overview" Then
            ws.Delete
        End If
    Next
   
    ' Remove empty worksheets
    For Each ws In Application.Worksheets
        If Application.WorksheetFunction.CountA(ws.UsedRange) = 0 Then
            ws.Delete
        End If
    Next
   
    wb2.Activate
   
    Range("a2").Select
   
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
   
    ' Tell user complete
    MsgBox "Workbook has been copied", vbInformation, Title
    Exit Sub
   
EndProc:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
   
End Sub