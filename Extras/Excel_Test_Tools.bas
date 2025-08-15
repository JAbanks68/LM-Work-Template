Sub VeryHiddenActiveSheet()

    On Error GoTo ErrorHandler
    
    ActiveSheet.Visible = xlSheetVeryHidden
    Exit Sub
    
ErrorHandler:
    MsgBox "A workbook must contain at least one visible worksheet.", vbOKOnly, "Unable to Hide Worksheet"
End Sub

Sub UnhideVeryHiddenSheets()

    Dim wks    As Worksheet

    For Each wks In Worksheets
        If wks.Visible = xlSheetVeryHidden Then wks.Visible = xlSheetVisible
    Next
    
    Sheets("Data").Select
End Sub

Sub Clear_data()
    ActiveWorkbook.Sheets("Data").Range("b1") = ""
    ActiveWorkbook.Sheets("Data").Range("b2") = ""
    ActiveWorkbook.Sheets("Data").Range("b3") = ""
    ActiveWorkbook.Sheets("Data").Range("b4") = ""
    ActiveWorkbook.Sheets("Data").Range("b5") = ""
    ActiveWorkbook.Sheets("Data").Range("b6") = ""
    ActiveWorkbook.Sheets("Data").Range("b7") = ""
    ActiveWorkbook.Sheets("Data").Range("b8") = ""
    ActiveWorkbook.Sheets("Data").Range("b9") = ""
    MsgBox "Data has been removed", vbInformation
End Sub

Sub Clear_Issue()
    Worksheets("Issue Record").unprotect
    ActiveWorkbook.Sheets("Issue Record").Range("b10:i33").ClearContents
    Worksheets("Issue Record").Protect
    MsgBox "Data has been removed", vbInformation
End Sub
