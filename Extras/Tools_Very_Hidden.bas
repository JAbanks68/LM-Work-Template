Sub VeryHiddenActiveSheet()
  On Error GoTo ErrorHandler

  ActiveSheet.Visible = xlSheetVeryHidden
  Exit Sub

  ErrorHandler:
    MsgBox "A workbook must contain at least one visible worksheet.", vbOKOnly, "Unable to Hide Worksheet"
End Sub


Sub UnhideVeryHiddenSheets()
  Dim wks As Worksheet

  For Each wks In Worksheets
      If wks.Visible = xlSheetVeryHidden Then wks.Visible = xlSheetVisible
  Next
End Sub