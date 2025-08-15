Option Explicit
Private Sub HighlightRange(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Highlight Key Words to Red or Black
    ' Last Modified: 03 Aug 2024 08:14:01
    ' ===============================================================

    Dim Rng                       As Range
    Dim TextToHighlight           As String
    Dim myTemp                    As String
    Dim LengthOfWord              As Long
    Dim CompareCellText           As Long
    Dim LengthText                As Long
    Dim myAnswer                  As Integer
    Dim myTitle                   As String
    Dim CusDocProperty            As Object
    Dim propExists                As Boolean
    Dim oldLMExcelHighKeyword     As String

    On Error GoTo ErrHandler
    myTitle = "Highlight Range - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbcr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation, myTitle
        Exit Sub
    End If
    
    If Selection.Rows.Count < 2 Then
        MsgBox "You need to select 2 or more Rows.", vbInformation, myTitle
        Exit Sub
    End If
    
    ' Turn OFF screen updating
    Application.ScreenUpdating = False
    
    myAnswer = MsgBox("To Colour Text RED, select YES." & vbCr & vbCr & "To Colour Text BLACK, select NO.", vbYesNoCancel + vbQuestion, myTitle)
    
    If myAnswer = vbCancel Then GoTo ExitHere
    If myAnswer = vbYes Then
        
        ' Check if properties exist
        For Each CusDocProperty In ActiveWorkbook.CustomDocumentProperties
            If CusDocProperty.name = "LM Excel Keyword Highlight" Then
                propExists = True
                Exit For
            End If
        Next CusDocProperty
        
        ' If not, create it
        If propExists = False Then
            ActiveWorkbook.CustomDocumentProperties.Add name:="LM Excel Keyword Highlight", Type:=msoPropertyTypeString, Value:=vbNullString, LinkToContent:=False
        End If
        
        ' Get the LM Keyword for display if there is one
        oldLMExcelHighKeyword = ActiveWorkbook.CustomDocumentProperties("LM Excel Keyword Highlight").Value
        
        ' Ask for word to highlight
        TextToHighlight = InputBox("Enter the Text to Highlight", myTitle, oldLMExcelHighKeyword)
        
        ' If new Keyword entered save it to the property
        If oldLMExcelHighKeyword <> TextToHighlight Then ActiveWorkbook.CustomDocumentProperties("LM Excel Keyword Highlight").Value = TextToHighlight
        
        ' Handle if user cancels
        If StrPtr(TextToHighlight) = 0 Then
            GoTo ExitHere
            
            ' Handle if user does not enter anything
        ElseIf TextToHighlight = vbNullString Then
            MsgBox "You did not enter anything!", vbInformation, myTitle
            GoTo ExitHere
        Else
            ' Select the used range for the search
            With Selection
                On Error Resume Next
                LengthText = Len(TextToHighlight)
                For Each Rng In Selection
                    With Rng
                        CompareCellText = UBound(Split(Rng.Value, TextToHighlight))
                        If CompareCellText > 0 Then
                            myTemp = vbNullString
                            For LengthOfWord = 0 To CompareCellText - 1
                                myTemp = myTemp & Split(Rng.Value, TextToHighlight)(LengthOfWord)
                                .Characters(Start:=Len(myTemp) + 1, Length:=LengthText).Font.ColorIndex = 3
                                .Characters(Start:=Len(myTemp) + 1, Length:=LengthText).Font.Bold = True
                                myTemp = myTemp & TextToHighlight
                            Next
                        End If
                    End With
                Next Rng
            End With
        End If
        On Error GoTo 0
    Else
        ' Get the LM Keyword for display if there is one
        oldLMExcelHighKeyword = ActiveWorkbook.CustomDocumentProperties("LM Excel Keyword Highlight").Value
        
        ' Ask for word to highlight
        TextToHighlight = InputBox("Enter the Text to Highlight", myTitle, oldLMExcelHighKeyword)
        
        ' Handle if user cancels
        If StrPtr(TextToHighlight) = 0 Then
            GoTo ExitHere
            
            ' Handle if user does not enter anything
        ElseIf TextToHighlight = vbNullString Then
            MsgBox "You did not enter anything!", vbInformation, myTitle
            GoTo ExitHere
        Else
            ' Select the used range for the search
            With Selection
                On Error Resume Next
                LengthText = Len(TextToHighlight)
                For Each Rng In Selection
                    With Rng
                        CompareCellText = UBound(Split(Rng.Value, TextToHighlight))
                        If CompareCellText > 0 Then
                            myTemp = vbNullString
                            For LengthOfWord = 0 To CompareCellText - 1
                                myTemp = myTemp & Split(Rng.Value, TextToHighlight)(LengthOfWord)
                                .Characters(Start:=Len(myTemp) + 1, Length:=LengthText).Font.ColorIndex = 1
                                .Characters(Start:=Len(myTemp) + 1, Length:=LengthText).Font.Bold = False
                                myTemp = myTemp & TextToHighlight
                            Next
                        End If
                    End With
                Next Rng
            End With
        End If
    End If
    On Error GoTo 0
ExitHere:
    ' Select a cell to clear selection
    Range("a1").Select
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
