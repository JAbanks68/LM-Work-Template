Option Explicit
Public Sub RemoveCover(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Remove Cover Sheet Details
    ' Last Modified: 28 Jun 2025 19:00:38
    ' ===============================================================

    Dim MyTitle     As String
    Dim myAnswer    As String
    
    On Error GoTo ErrHandler

    MyTitle = "Cover Sheet Clear - Developed by J A Banks"
    
    If Sheets("Cover Sheet").Visible = False Then
        MsgBox "There is no data to delete.", vbExclamation + vbOKOnly, MyTitle
        Exit Sub
    End If
    
    If Sheets("Issue Record").Visible = False Then
        MsgBox "There is no data to delete.", vbExclamation + vbOKOnly, MyTitle
        Exit Sub
    End If
    
    myAnswer = MsgBox("Confirm remove all data?", vbQuestion & vbYesNo, MyTitle)
    
    If myAnswer = vbNo Then
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    
    ' DATA Worksheet data -
    ActiveWorkbook.Sheets("Data").Unprotect
    Sheets("Data").Range("b1").Value = vbNullString
    Sheets("Data").Range("b2").Value = vbNullString
    Sheets("Data").Range("b3").Value = vbNullString
    Sheets("Data").Range("b4").Value = vbNullString
    Sheets("Data").Range("b5").Value = vbNullString
    Sheets("Data").Range("b6").Value = vbNullString
    Sheets("Data").Range("b7").Value = vbNullString
    Sheets("Data").Range("b8").Value = vbNullString
    Sheets("Data").Range("b9").Value = vbNullString
    Sheets("Data").Range("b10").Value = vbNullString
    Sheets("Data").Range("b11").Value = vbNullString
    Sheets("Data").Range("b12").Value = vbNullString
    Sheets("Data").Protect
    
    ' ISSUE RECORD Worksheet Data
    Sheets("Issue Record").Unprotect
    Sheets("Issue Record").Select
    Sheets("Issue Record").Range("b10:i33").ClearContents
    Sheets("Issue Record").Range("b2") = vbNullString
    Sheets("Issue Record").Range("b3") = vbNullString
    Sheets("Issue Record").Range("b48") = vbNullString
    Sheets("Issue Record").Range("b49") = vbNullString
    Sheets("Issue Record").Range("d38") = vbNullString
    Sheets("Issue Record").Range("d39") = vbNullString
    Sheets("Issue Record").Range("e38") = vbNullString
    Sheets("Issue Record").Range("e39") = vbNullString
    Sheets("Issue Record").Range("f38") = vbNullString
    Sheets("Issue Record").Range("f39") = vbNullString

    ActiveSheet.DisplayPageBreaks = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.Zoom = 115
    ActiveWindow.ScrollRow = 1
    Range("F10").Select
    Sheets("Issue Record").Protect
    
    ' Hide unused sheets
    Sheets("Issue Record").Visible = False
    Sheets("Cover Sheet").Visible = False
    Sheets("Cover Sheet").Visible = False
    Sheets("Project Overview").Visible = False
    
    Application.ScreenUpdating = True
    Exit Sub
    
ErrHandler:
    
    ' Turn ON screen updating
    Application.ScreenUpdating = True
    
    ' Display error message
    MsgBox "An Error has occurred." & vbCr & Err.Number & "-" & Err.Description & vbCr & "Contact john.a.banks@global.lmco.com.", vbCritical, MyTitle
    
    Exit Sub
End Sub