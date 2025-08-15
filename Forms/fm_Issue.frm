Option Explicit
Private Sub UserForm_Initialize()

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Add Front Cover and Issue to Excel Worksheet
    ' Last Modified: 06 Aug 2025 11:29:00
    ' ===============================================================

    With Me.cb_status
        .AddItem "Draft"
        .AddItem "Final"
    End With
    
    With Me.cb_Classification
        .AddItem vbNullString
        .AddItem "UK GOVERNMENT INFORMATION [UNCLASSIFIED]"
        .AddItem "UK GOVERNMENT INFORMATION [OFFICIAL]"
        .AddItem "UK GOVERNMENT INFORMATION [OFFICIAL-SENSITIVE]"
    End With
    
    With Me.cb_Proprietary
        .AddItem vbNullString
        .AddItem "Lockheed Martin Proprietary Information"
        .AddItem "UK Export Controlled"
        .AddItem "Lockheed Martin Proprietary Information & UK Export Controlled"
    End With
    
    tb_title.Value = Sheets("Data").Range("b1").Value
    tb_author.Value = Sheets("Data").Range("b2").Value
    tb_windchill.Value = Sheets("Data").Range("b3").Value
    tb_issue.Value = Sheets("Data").Range("b4").Value
    tb_date.Value = Sheets("Data").Range("b5").Value
    tb_sdrl.Value = Sheets("Data").Range("b6").Value
    cb_status.Value = Sheets("Data").Range("b7").Value
    cb_Classification.Value = Sheets("Data").Range("b8").Value
    cb_Proprietary.Value = Sheets("Data").Range("b9").Value
    
    With fm_Issue
        .StartUpPosition = 0
        .Left = Application.Left + (0.5 * Application.Width) - (0.5 * .Width)
        .Top = Application.Top + (0.5 * Application.Height) - (0.5 * .Height)
        .Show
    End With
    
    ' if date empty, insert today's date
    If tb_date.Value = vbNullString Then
        tb_date.Value = Format$(Now(), "dd/mm/yyyy")
    End If
End Sub

Private Sub UserForm_Activate()
    tb_author.SetFocus
    tb_title.SetFocus
    
    With Me.tb_title
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub tb_issue_AfterUpdate()
    tb_issue.Text = Format$(tb_issue.Text, "0.0")
End Sub

Private Sub tb_title_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, _
         ByVal x As Single, ByVal Y As Single)

    With Me.tb_title
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub tb_author_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, _
         ByVal x As Single, ByVal Y As Single)

    With Me.tb_author
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub tb_windchill_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, _
         ByVal x As Single, ByVal Y As Single)

    With Me.tb_title
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub tb_issue_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, _
         ByVal x As Single, ByVal Y As Single)

    With Me.tb_issue
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub tb_date_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, _
         ByVal x As Single, ByVal Y As Single)

    With Me.tb_date
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub tb_sdrl_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, _
         ByVal x As Single, ByVal Y As Single)

    With Me.tb_sdrl
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub cb_status_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, _
         ByVal x As Single, ByVal Y As Single)

    With Me.cb_status
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub cb_classification_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, _
         ByVal x As Single, ByVal Y As Single)

    With Me.cb_Classification
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub cb_proprietary_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, _
         ByVal x As Single, ByVal Y As Single)

    With Me.cb_Proprietary
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub tb_issue_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)

    ' Check entry
    With tb_issue
        If Not IsNumeric(tb_issue) Then
            .BackColor = vbRed
            .Text = vbNullString
            Cancel.Value = True
        Else
            .BackColor = vbWhite
        End If
    End With
    Exit Sub
End Sub

Private Sub tb_windchill_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    ' Check entry
    With tb_windchill
        If Not IsNumeric(tb_windchill) Then
            .BackColor = vbRed
            .Text = vbNullString
            Cancel.Value = True
        Else
            .BackColor = vbWhite
        End If
    End With
    Exit Sub
End Sub

Private Sub tb_date_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    ' Check entry
    With tb_date
        If IsDate(.Text) Then
            .Text = Format$(DateValue(.Text), "dd/mm/yyyy")
            .BackColor = vbWhite
        Else
            .BackColor = vbRed
            Cancel.Value = True
            tb_date.Value = vbNullString
        End If
    End With
    Exit Sub
End Sub

Private Sub btn_cancel_Click()
    Unload Me
End Sub

Private Sub btnOk_Click()

    Dim shtName                     As String
    Dim Title                       As String
    Dim lastRow                     As Integer
    Dim i                           As Integer
    Dim myAnswer                    As String
    Dim Order                       As Variant
    Dim x                           As Long
    Dim myResponse                  As String

    Title = "Front Cover - Developed by J Banks"
    
    ' Turn OFF screen updating
    Application.ScreenUpdating = False
    
    Sheets("Data").Unprotect
    Sheets("Data").Range("b1").Value = tb_title.Value
    Sheets("Data").Range("b2").Value = tb_author.Value
    Sheets("Data").Range("b3").Value = tb_windchill.Value
    Sheets("Data").Range("b4").Value = tb_issue.Value
    Sheets("Data").Range("b5").Value = tb_date.Value
    Sheets("Data").Range("b6").Value = tb_sdrl.Value
    Sheets("Data").Range("b7").Value = cb_status.Value
    Sheets("Data").Range("b8").Value = cb_Classification.Value
    Sheets("Data").Range("b9").Value = cb_Proprietary.Value
    
    ' Check if the Issue Record page is present
    shtName = "Cover Sheet"
    
    ' Copy Front Cover
    Sheets("Cover Sheet").Visible = True
    Sheets("Cover Sheet").Unprotect
    Sheets("Cover Sheet").Select
    
    ' set the row height of standard text
    Rows("33:44").Select
    
    With Selection.Rows
        .RowHeight = 15.4
    End With
    
    ' Classify
    Range("b2").Value = cb_Classification.Value
    Range("b49").Value = cb_Classification.Value
    
    ' Properties
    Range("b3").Value = cb_Proprietary.Value
    Range("b48").Value = cb_Proprietary.Value
    
    ' Title
    Range("b12").Value = tb_title.Value
    
    ' Author
    Range("d18").Value = "Author: " & tb_author.Value
    
    ' Windchill Number
    Range("b22").Value = "Windchill Number: " & tb_windchill.Value
    
    ' Status
    Range("b24").Value = "Status: " & cb_status.Value
    
    ' Issue
    Range("b26").Value = "Issue: " & tb_issue.Value
    
    ' Issue Date
    Range("b28").Value = "Date: " & tb_date.Value
    
    ' C/SDRL
    Range("b30").Value = "CDRL: " & tb_sdrl.Value
    
    Sheets("Cover Sheet").Protect
    
    myAnswer = MsgBox("Do you want to update the Issue Record?", vbQuestion + vbYesNo, Title)
    If myAnswer = vbYes Then
        
        Sheets("Issue Record").Visible = True
        Sheets("Issue Record").Unprotect
        Sheets("Issue Record").Select
        Sheets("Data").Protect
        
        With Sheets("Issue Record")
            lastRow = .Cells(.Rows.Count, "B").End(xlUp).Row
            
            For i = 10 To lastRow + 1
                If .Range("B" & i).Value = vbNullString Then
                    Exit For
                End If
            Next i
        End With
        
        ' Insert the new values
        Range("b" & i).Value = tb_issue.Value
        Range("c" & i).Value = tb_date.Value
        Range("d" & i).Value = cb_status.Value
        Range("F" & i).Select
        
        ' Classify
        Range("b2").Value = cb_Classification.Value
        Range("b31").Value = cb_Classification.Value
        
        ' Properties
        Range("b3").Value = cb_Proprietary.Value
        Range("b30").Value = cb_Proprietary.Value
        
        ' Protect the Issue Record worksheet
        Sheets("Issue Record").Protect
        
    End If
    
    ' Zoom
    ActiveWindow.Zoom = 85
    
    Sheets("Cover Sheet").Select
    Range("A100").Select
    
    ' Zoom
    ActiveWindow.Zoom = 85
    
    ' Sort the Worksheets
    Order = Array("Cover Sheet", "Issue Record")
    
    For x = UBound(Order) To LBound(Order) Step -1
        Worksheets(Order(x)).Move Before:=Worksheets(1)
    Next x
    
    On Error Resume Next
    Sheets("Issue Record").Select
    Range("F" & i).Select
    
    On Error GoTo 0
    
    ' Turn ON Display Alerts
    Application.DisplayAlerts = True
    
    ' Turn ON screen updating
    Application.ScreenUpdating = True
    Unload Me
    Exit Sub
    
End Sub