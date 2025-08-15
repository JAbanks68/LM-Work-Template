Option Explicit
Private Sub CommentsExtract(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Extracts formatted comments from worksheet
    ' Last Modified: 03 Aug 2024 08:09:24
    ' ===============================================================

    Dim Comment                     As CommentThreaded
    Dim CurrentWorksheet            As WorkSheet
    Dim NewWorksheet                As WorkSheet
    Dim myList                      As ListObject
    Dim CommentCount                As Long
    Dim CommentReply                As Long
    Dim CommentReplyColumn          As Long
    Dim ListCols                    As Long
    Dim cmtCount                    As Long
    Dim mCell                       As Range
    Dim ContentName                 As String
    Dim myAnswer                    As Integer
    Dim myTitle                     As String

    On Error GoTo ErrHandler
    myTitle = "Comments Extract - Developed by J A Banks"
    
    #If Mac Then
        MsgBox "This function only works with Microsoft Windows.", vbCritical, myTitle
        GoTo ExitHere
    #Else
        Application.DisplayAlerts = False
        Application.ScreenUpdating = False
        
        ' Check to see if Worksheet is protected
        If ActiveSheet.ProtectContents = True Then
            MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
            GoTo ExitHere
        End If
        
        ' Apply a content name
        ContentName = "Extracted Comments"
        
        ' Delete Contents Sheet if it already exists
        On Error Resume Next
        Worksheets("Extracted Comments").Activate
        On Error GoTo 0
        
        If ActiveSheet.name = ContentName Then
            myAnswer = MsgBox("Comments have already been extracted, do you wish to replace them?", vbYesNo + vbDefaultButton2 + vbQuestion, myTitle)
            
            ' Did user select No or Cancel?
            If myAnswer = vbNo Then
                GoTo ExitHere
            Else
                ' Delete Extracted Comments Tab
                Worksheets(ContentName).Delete
            End If
        End If
        
        Set CurrentWorksheet = ActiveSheet
        cmtCount = CurrentWorksheet.CommentsThreaded.Count
        
        If cmtCount = 0 Then
            MsgBox "No COMMENTS Found in current Worksheet.", vbInformation, myTitle
            GoTo ExitHere
        End If
        
        Worksheets.Add After:=Sheets(Sheets.Count)
        ActiveSheet.name = "Extracted Comments"
        Set NewWorksheet = ActiveSheet
        
        NewWorksheet.Range("A1:F1").Value = _
                                            Array("Number", "Cell", "Author", _
                                            "Date", "Replies", "Text")
        
        CommentCount = 1
        For Each Comment In CurrentWorksheet.CommentsThreaded
            With NewWorksheet
                CommentCount = CommentCount + 1
                On Error Resume Next
                .Cells(CommentCount, 1).Value = CommentCount - 1
                .Cells(CommentCount, 2).Value = Comment.Parent.Address
                .Cells(CommentCount, 3).Value = Comment.Author.name
                .Cells(CommentCount, 4).Value = Comment.Date
                .Cells(CommentCount, 5).Value = Comment.Replies.Count
                .Cells(CommentCount, 6).Value = Comment.Text
                If Comment.Replies.Count > 1 Then
                    CommentReply = 1
                    CommentReplyColumn = 7
                    For CommentReply = 1 To Comment.Replies.Count
                        .Cells(1, CommentReplyColumn).Value = "Reply " & CommentReply
                        .Cells(CommentCount, CommentReplyColumn).Value _
                                              = Comment.Replies(CommentReply).Author.name _
                                            & vbCrLf _
                                            & Comment.Replies(CommentReply).Date _
                                            & vbCrLf _
                                            & Comment.Replies(CommentReply).Text
                        CommentReplyColumn = CommentReplyColumn + 1
                    Next CommentReply
                End If
            End With
        Next Comment
        
        With NewWorksheet
            .ListObjects.Add(xlSrcRange, _
                                          .Cells(1, 1) _
                                          .CurrentRegion, , xlYes) _
                                          .name = vbNullString
        End With
        
        Set myList = NewWorksheet.ListObjects(1)
        myList.TableStyle = "TableStyleMedium15"
        ListCols = myList.DataBodyRange _
                   .Columns.Count
        
        With myList.DataBodyRange
            .Cells.VerticalAlignment = xlTop
            .HorizontalAlignment = xlLeft
            .Columns.EntireColumn.ColumnWidth = 50
            .Cells.WrapText = True
            .Columns.EntireColumn.AutoFit
            .Rows.EntireRow.AutoFit
        End With
        
        With ActiveWindow
            .SplitColumn = 0
            .SplitRow = 1
            .DisplayGridlines = False
            .FreezePanes = True
        End With
        
        ' Selects the whole range on the Worksheet
        ActiveSheet.UsedRange.Select
        
        ' Fills any empty cell in the range with N/A
        For Each mCell In Selection
            If mCell.Text = vbNullString Then
                mCell.Value = "N/A"
            End If
        Next mCell
    #End If
    
ExitHere:
    ' Select a cell on the Worksheet to remove the selection
    Range("A2").Select
    
    Application.DisplayAlerts = True
    
    ' Turn ON screen updating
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