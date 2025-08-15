Option Explicit
Private Sub SearchDoorsKeywords(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Search & highlight column for specific words
    ' Last Modified: 03 Aug 2024 08:10:42
    ' ===============================================================

    Dim sPos                        As Long
    Dim LengthOfArrayWord           As Long
    Dim myWords                     As Variant
    Dim ChangeFoundWord             As Integer
    Dim ArrayWord                   As Byte
    Dim FoundArrayWord              As Range
    Dim firstAddress                As String
    Dim myCol                       As Range
    Dim myTitle                     As String
    Dim myAnswer                    As String
    Dim lrow                        As Long
    Dim chosen                      As Variant

    On Error GoTo ErrHandler
    myTitle = "Highlight Doors Keywords - Developed by J A Banks"
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If
    
    ' Check if worksheet is empty
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is empty.", vbInformation, myTitle
        Exit Sub
    End If
    
    myAnswer = MsgBox("Do you wish to HIGHLIGHT Specific Keywords that should net be part of a Requirements Specification?" & vbCr & vbCr & "Select YES to Highlight." & vbCr & "Select NO to remove Highlighting." & vbCr & "Select CANCEL to abort.", vbYesNoCancel, myTitle)
    
    If myAnswer = vbCancel Then
        Exit Sub
    End If
User:
    On Error Resume Next
    Set myCol = Application.InputBox("Select any cell within the column to be formatted.", , , , , , , 8)
    
    ' Exit if cancel selected
    If myCol.Value = vbNullString Then
        Exit Sub
    End If
    On Error GoTo 0
    
    Application.ScreenUpdating = False
    
    lrow = Cells(Rows.Count, 1).End(xlUp).Row
    chosen = Split(myCol.Address, "$")(1)
    Range(myCol.Address, chosen & lrow).Select
    
    myWords = Array("about", "adequate", "applicable", "approximate", "bad", "best", "best practice", _
              "between", "clearly", "could", "e.g.", "eg", "e.g.", "ie", "ChangeFoundWord.e.", "ChangeFoundWord.e.", "easily", "easy", "effective", _
              "efficient", "enable", "etc.", "etc", "excellent", "fast", "finest", "good", "high", "his / her", "his", "her", _
              "ideal", "etc.", "etc", "include but shall not be limited to", "least", "like", "low", "maximize", "may", "minimum", _
              "mostly", "relevant", "safe", "same", "should", "similar", "so as", "state of the art", "sufficient", _
              "support", "target", "user friendly", "worse", "would", "About", "Adequate", "Applicable", "Approximate", _
              "Bad", "Best", "Best Practice", "Between", "Clearly", "Could", "E.G.", "Eg", "E.G.", "Ie", "I.E.", "I.E.", _
              "Easily", "Easy", "Effective", "Efficient", "Enable", "Etc.", "Etc", "Excellent", "Fast", "Finest", "Good", _
              "High", "His / Her", "His", "Her", "Ideal", "Etc.", "Etc", "Include But Shall Not Be Limited To", "Least", _
              "Like", "Low", "Maximize", "May", "Minimum", "Mostly", "Relevant", "Safe", "Same", "Should", "Similar", "So As", _
              "State Of The Art", "Sufficient", "Support", "Target", "User Friendly", "Worse", "Would", "Almost", "Always", _
              "Appropriate", "Approximately", "Close", "Expandable", "Few", "Flexible", "Friendly", "High", "Many", "Maximise", _
              "Minimal", "Minimise", "Minimum", "Nearly", "Necessary", "Nominal", "Optimal", "Optimise", "Possible", "Practices", _
              "Proficient", "Quickly", "Reasonable", "Requested", "Significant", "Speed", "Sufficiently", "Support", "Typically", _
              "almost", "always", "appropriate", "approximately", "close", "expandable", "few", "flexible", "friendly", "high", _
              "many", "maximise", "minimal", "minimise", "minimum", "nearly", "necessary", "nominal", "optimal", "optimise", _
              "possible", "practices", "proficient", "quickly", "reasonable", "requested", "significant", "speed", "sufficiently", _
              "support", "typically")
    
    If myAnswer = vbYes Then
        For ArrayWord = 0 To UBound(myWords)
            
            With Selection
                Set FoundArrayWord = .Find(myWords(ArrayWord), LookIn:=xlValues)
                
                If Not FoundArrayWord Is Nothing Then
                    firstAddress = FoundArrayWord.Address
                    Do
                        If Not IsError(Application.Match(myWords(ArrayWord), Split(FoundArrayWord.Value, " "), 0)) Then
                            
                            For ChangeFoundWord = 1 To Len(FoundArrayWord.Value)
                                sPos = InStr(ChangeFoundWord, FoundArrayWord.Value, myWords(ArrayWord))
                                LengthOfArrayWord = Len(myWords(ArrayWord))
                                If (sPos <> 0) Then
                                    FoundArrayWord.Characters(Start:=sPos, Length:=LengthOfArrayWord).Font.Color = RGB(255, 0, 0)
                                    FoundArrayWord.Characters(Start:=sPos, Length:=LengthOfArrayWord).Font.Bold = True
                                    ChangeFoundWord = sPos + Len(myWords(ArrayWord)) - 1
                                End If
                            Next ChangeFoundWord
                        End If
                        
                        Set FoundArrayWord = .FindNext(FoundArrayWord)
                        If firstAddress = FoundArrayWord.Address Then Exit Do
                    Loop While Not FoundArrayWord Is Nothing
                End If
            End With
        Next ArrayWord
        
        Range("A1").Select
        Application.DisplayStatusBar = True
        Application.StatusBar = vbNullString
        Application.ScreenUpdating = True
        
        MsgBox "Doors Keywords are coloured Red.", vbInformation, myTitle
        Exit Sub
        
    Else
        For ArrayWord = 0 To UBound(myWords)
            
            With Selection
                Set FoundArrayWord = .Find(myWords(ArrayWord), LookIn:=xlValues)
                
                If Not FoundArrayWord Is Nothing Then
                    firstAddress = FoundArrayWord.Address
                    Do
                        If Not IsError(Application.Match(myWords(ArrayWord), Split(FoundArrayWord.Value, " "), 0)) Then
                            
                            For ChangeFoundWord = 1 To Len(FoundArrayWord.Value)
                                sPos = InStr(ChangeFoundWord, FoundArrayWord.Value, myWords(ArrayWord))
                                LengthOfArrayWord = Len(myWords(ArrayWord))
                                If (sPos <> 0) Then
                                    FoundArrayWord.Characters(Start:=sPos, Length:=LengthOfArrayWord).Font.Color = RGB(0, 0, 0)
                                    FoundArrayWord.Characters(Start:=sPos, Length:=LengthOfArrayWord).Font.Bold = False
                                    ChangeFoundWord = sPos + Len(myWords(ArrayWord)) - 1
                                End If
                            Next ChangeFoundWord
                        End If
                        
                        Set FoundArrayWord = .FindNext(FoundArrayWord)
                        If firstAddress = FoundArrayWord.Address Then Exit Do
                    Loop While Not FoundArrayWord Is Nothing
                End If
            End With
        Next ArrayWord
    End If
    
    Range("A1").Select
    Application.DisplayStatusBar = True
    Application.StatusBar = vbNullString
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

