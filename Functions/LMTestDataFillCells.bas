Sub FillCellsWithRandomText()

    Dim rng                         As Range
    Dim row                         As Long, col As Long
    Dim cellText                    As String
    Dim charSet                     As String
    Dim i                           As Long, textLength As Long

    ' Character set: A–Z and a–z
    charSet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
    
    ' Target range: A1 to AN20 (10 rows x 20 columns)
    Set rng = Range("A1").Resize(20, 40)
    
    Application.ScreenUpdating = False
    
    For row = 1 To 20
        For col = 1 To 40
            ' Random length between 5 and 10
            textLength = Int((6) * Rnd + 5)
            cellText = ""
            For i = 1 To textLength
                cellText = cellText & Mid(charSet, Int(Len(charSet) * Rnd + 1), 1)
            Next i
            rng.Cells(row, col).Value = cellText
        Next col
    Next row
    
    Application.ScreenUpdating = True
End Sub