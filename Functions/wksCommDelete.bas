Option Explicit
Private Sub CommentsDelete(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Deletes Threaded Notes and Comments from Worksheet
    ' Last Modified: 03 Aug 2024 08:53:28
    ' ===============================================================

    Dim Worksheet                 As Worksheet
    Dim CommentCount              As Long
    Dim myResponse                As Integer
    Dim myTitle                   As String

    On Error GoTo ErrHandler
    Application.Caption = "Developed by J A Banks"
    myTitle = "Comments Delete - Developed by J A Banks"

    #If Mac Then
        MsgBox "This function only works with Microsoft Windows.", vbCritical, myTitle
        GoTo ExitHere
    #Else
        
        ' Turn OFF screen updating
        Application.ScreenUpdating = False
        
        Set Worksheet = ActiveSheet
        CommentCount = Worksheet.CommentsThreaded.Count
        
        ' Check to see if Worksheet is protected
        If Worksheet.ProtectContents = True Then
            MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
            GoTo ExitHere
        End If
        
        If CommentCount = 0 Then
            MsgBox "No COMMENTS Found in current Worksheet.", vbInformation, myTitle
            GoTo ExitHere
        End If
        
        myResponse = MsgBox("Do you want to delete ALL Comments & ALL Notes?", vbYesNo + vbDefaultButton2 + vbQuestion, myTitle)
        
        If myResponse = vbNo Then
            GoTo ExitHere
        Else
            ' Select the used range on active worksheet
            Worksheet.UsedRange.Select
            ' Clear the comments from the worksheet
            Selection.ClearComments
        End If
    #End If
    
ExitHere:
    ' Select a cell
    Range("A1").Select
    
    ' Turn On screen updating
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    ErrorHandler (myTitle)
End Sub

Sub ErrorHandler(ByRef myTitle)

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    MsgBox "An Error has occurred." & vbCr & Err.Number & "-" & Err.Description & vbCr & "Contact john.a.banks@global.lmco.com.", vbCritical, myTitle
    Exit Sub
End Sub