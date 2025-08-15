Option Explicit
Private Sub NotesDelete(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Deletes Notes from an Excel workbook
    ' Last Modified: 03 Aug 2024 08:15:51
    ' ===============================================================

    Dim Worksheet                 As Worksheet
    Dim commRange                 As Range
    Dim Response                  As Integer
    Dim myTitle                   As String

    On Error GoTo ErrHandler
    myTitle = "Delete Notes - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbcr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        GoTo ExitHere
    End If

    ' Turn OFF screen updating
    Application.ScreenUpdating = False
    
    Set Worksheet = ActiveSheet
    
    ' Check to see if current Worksheet contains any NOTES
    On Error Resume Next
    Set commRange = Worksheet.Cells _
                    .SpecialCells(xlCellTypeComments)
    On Error GoTo 0
    
    ' If there are no Notes then display message box and exit
    If commRange Is Nothing Then
        MsgBox "No NOTES Found in current Worksheet.", vbInformation, myTitle
        GoTo ExitHere
    End If
    
    ' Check to see if user wants to delete Worksheet or Workbook comments
    Response = MsgBox("Delete ALL NOTES from the Current Worksheet?", vbYesNo + vbDefaultButton2 + vbQuestion, myTitle)
    
    Select Case Response
        Case vbYes
            Cells.SpecialCells(xlCellTypeComments).ClearComments
        Case vbNo
            GoTo ExitHere
    End Select
    
ExitHere:
    ' Turn ON screen updating
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    ErrorHandler (myTitle)
End Sub

Sub ErrorHandler(byRef myTitle)

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    MsgBox "An Error has occurred." & vbCr & Err.Number & "-" & Err.Description & vbCr & "Contact john.a.banks@global.lmco.com.", vbCritical, myTitle
    Exit Sub
End Sub

