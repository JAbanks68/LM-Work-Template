Option Explicit
Public Sub WorksheetDelete()

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Worksheets Delete
    ' Last Modified: 03 Aug 2024 08:34:30
    ' ===============================================================

    Dim WorkSheet                 As Worksheet
    Dim myChart                   As Chart
    Dim myAnswer                  As Integer
    Dim myTitle                   As String
    
    On Error GoTo ErrHandler
    Application.Caption = "Developed by J A Banks"
    myTitle = "Worksheet Delete - Developed by J A Banks"
        
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then ActiveSheet.Unprotect
    
    ' Check if Worksheet is empty
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is Empty.", vbInformation, myTitle
        Exit Sub
    End If
    
    myAnswer = MsgBox("Do you wish to Delete ALL Worksheets?", vbYesNo + vbQuestion, myTitle)
    
    Application.ScreenUpdating = False
    
    If myAnswer = vbYes Then
        For Each myChart In ThisWorkbook.Charts
            Application.DisplayAlerts = False
            myChart.Delete
        Next
        
        Sheets.Add.name = "MyTempSheet"
        Sheets("MyTempSheet").Select
            
        For Each WorkSheet In ThisWorkbook.Worksheets
            Application.DisplayAlerts = False
            If WorkSheet.name <> ThisWorkbook.ActiveSheet.name And WorkSheet.name <> "Cover Sheet" And WorkSheet.name <> "Data" And WorkSheet.name <> "Issue Record" Then
                WorkSheet.Delete
                Application.DisplayAlerts = True
            End If
        Next WorkSheet
            
        ThisWorkbook.ActiveSheet.name = "Sheet1"
        Application.ScreenUpdating = True
        Exit Sub
    End If
    
    If myAnswer = vbNo Then
        myAnswer = MsgBox("Do you wish to Delete the CURRENT Worksheet?", vbYesNo + vbQuestion, myTitle)
        If myAnswer = vbYes Then
            Application.DisplayAlerts = False
            ActiveSheet.Delete
            Application.DisplayAlerts = True
            Exit Sub
        End If
    End If
    Exit Sub

ErrHandler:
    MsgBox "An Error has occurred." & vbCr & Err.Number & "-" & Err.Description & vbCr & "Contact john.a.banks@global.lmco.com.", vbCritical, myTitle, vbCritical, myTitle
    Exit Sub
End Sub