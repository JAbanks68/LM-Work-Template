Option Explicit
Private Sub HighlightKeyword(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Highlight Key Words in Worksheet to Red or Black
    ' Last Modified: 03 Aug 2024 08:12:57
    ' ===============================================================

    Dim Rng                       As Range
    Dim myAnswer                  As Integer
    Dim TextToHighlight           As String
    Dim xTmp                      As String
    Dim x                         As Long
    Dim m                         As Long
    Dim LengthOfTextHighlight     As Long
    Dim myTitle                   As String
    Dim DocProperty               As Object
    Dim propExists                As Boolean
    Dim oldLMExcelKeyword         As String

    On Error GoTo ErrHandler
    myTitle = "Highlight Keyword - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbcr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        GoTo ExitHere
    End If
    
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation, myTitle
        GoTo ExitHere
    End If
    
    ' Turn OFF screen updating
    Application.ScreenUpdating = False
    
    myAnswer = MsgBox("To Highlight RED - Select YES." & vbCr & "To Highlight BLACK - Select NO.", vbYesNoCancel + vbQuestion, myTitle)
    
    If myAnswer = vbCancel Then GoTo ExitHere
    
    If myAnswer = vbYes Then
        ' Check if properties exist
        For Each DocProperty In ActiveWorkbook.CustomDocumentProperties
            If DocProperty.name = "LM Excel Keyword" Then
                propExists = True
                Exit For
            End If
        Next DocProperty
        
        ' If not, create it
        If propExists = False Then
            ActiveWorkbook.CustomDocumentProperties.Add name:="LM Excel Keyword", Type:=msoPropertyTypeString, Value:=vbNullString, LinkToContent:=False
        End If
        
        ' Get the LM Keyword for display if there is one
        oldLMExcelKeyword = ActiveWorkbook.CustomDocumentProperties("LM Excel Keyword").Value
        
        ' Ask for word to highlight
        'NewLMKeyword = InputBox("Enter Keyword to Highlight", myTitle, oldLMKeyword)
        TextToHighlight = InputBox("Enter the Text to Highlight", myTitle, oldLMExcelKeyword)
        
        ' If new Keyword entered save it to the property
        If oldLMExcelKeyword <> TextToHighlight Then ActiveWorkbook.CustomDocumentProperties("LM Excel Keyword").Value = TextToHighlight
        
        ' Handle if user cancels
        If StrPtr(TextToHighlight) = 0 Then
            GoTo ExitHere
        End If
        
        ' Handle if user does not enter anything
        If TextToHighlight = vbNullString Then
            MsgBox "You did not enter anything!", vbInformation, myTitle
            GoTo ExitHere
        End If
        
        ' Select the used range for the search
        ActiveSheet.UsedRange.Select
        
        LengthOfTextHighlight = Len(TextToHighlight)
        For Each Rng In Selection
            With Rng
                m = UBound(Split(Rng.Value, TextToHighlight))
                If m > 0 Then
                    xTmp = vbNullString
                    For x = 0 To m - 1
                        xTmp = xTmp & Split(Rng.Value, TextToHighlight)(x)
                        .Characters(Start:=Len(xTmp) + 1, Length:=LengthOfTextHighlight).Font.ColorIndex = 3
                        .Characters(Start:=Len(xTmp) + 1, Length:=LengthOfTextHighlight).Font.Bold = True
                        xTmp = xTmp & TextToHighlight
                    Next
                End If
            End With
        Next Rng
    Else
        ' Get the LM Keyword for display if there is one
        oldLMExcelKeyword = ActiveWorkbook.CustomDocumentProperties("LM Excel Keyword").Value
        
        ' Ask for word to highlight
        TextToHighlight = InputBox("Enter the Text to Highlight", myTitle, oldLMExcelKeyword)
        
        ' Handle if user cancels
        If StrPtr(TextToHighlight) = 0 Then
            GoTo ExitHere
            
            ' Handle if user does not enter anything
        ElseIf TextToHighlight = vbNullString Then
            MsgBox "You did not enter anything!", vbInformation, myTitle
            GoTo ExitHere
        Else
            ' Select the used range for the search
            ActiveSheet.UsedRange.Select
            
            LengthOfTextHighlight = Len(TextToHighlight)
            For Each Rng In Selection
                With Rng
                    m = UBound(Split(Rng.Value, TextToHighlight))
                    If m > 0 Then
                        xTmp = vbNullString
                        For x = 0 To m - 1
                            xTmp = xTmp & Split(Rng.Value, TextToHighlight)(x)
                            .Characters(Start:=Len(xTmp) + 1, Length:=LengthOfTextHighlight).Font.ColorIndex = 1
                            .Characters(Start:=Len(xTmp) + 1, Length:=LengthOfTextHighlight).Font.Bold = False
                            xTmp = xTmp & TextToHighlight
                        Next
                    End If
                End With
            Next Rng
        End If
    End If
    
ExitHere:
    ' Select a cell to clear selection
    Range("a1").Select
    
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