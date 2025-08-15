Option Explicit
Sub UserForm_Initialize()

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Add Front Cover and Issue to Excel Worksheet
    ' Last Modified: 22 Dec 2023 00:18:52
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
    
    ' Get default values from hidden worksheet
    tb_title.Value = ActiveWorkbook.Sheets("Data").Range("b1")
    tb_author.Value = ActiveWorkbook.Sheets("Data").Range("b2")
    tb_windchill.Value = ActiveWorkbook.Sheets("Data").Range("b3")
    tb_issue.Value = ActiveWorkbook.Sheets("Data").Range("b4")
    tb_date.Value = ActiveWorkbook.Sheets("Data").Range("b5")
    tb_sdrl.Value = ActiveWorkbook.Sheets("Data").Range("b6")
    cb_status = ActiveWorkbook.Sheets("Data").Range("b7")
    cb_Classification.Value = ActiveWorkbook.Sheets("Data").Range("b8")
    cb_Proprietary.Value = ActiveWorkbook.Sheets("Data").Range("b9")
    
    ' Set system user name for author if nothing entered
    If tb_author.Value = vbNullString Then
        tb_author.Value = Application.UserName
    End If
    
    ' Set Status value to DRAFT if nothing entered
    If cb_status = vbNullString Then
        cb_status = "Draft"
    End If
    
    ' Set S/CDRL value to N/A if nothing entered
    If tb_sdrl.Value = vbNullString Then
        tb_sdrl.Value = "N/A"
    End If
    
    With fm_Issue
        .StartUpPosition = 0
        .Left = Application.Left + (0.5 * Application.Width) - (0.5 * .Width)
        .Top = Application.Top + (0.5 * Application.Height) - (0.5 * .Height)
        .Show
    End With
    
    ' if date empty, insert today's date
    If tb_date.Value = vbNullString Then
        tb_date = Format(Now(), "dd/mm/yyyy")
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
    tb_issue.Text = Format(tb_issue.Text, "0.0")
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
            Cancel = True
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
            Cancel = True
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
            .Text = Format(DateValue(.Text), "dd/mm/yyyy")
            .BackColor = vbWhite
        Else
            .BackColor = vbRed
            Cancel = True
            tb_date.Value = vbNullString
        End If
    End With
    
    Exit Sub
End Sub

Private Sub btn_cancel_Click()

    Unload Me
    
End Sub

Private Sub btnOk_Click()

    Dim shtName         As String
    Dim myTitle         As String
    Dim lRow            As Integer
    Dim i               As Integer
    Dim c               As Integer
    Dim myAnswer        As String
    Dim Order           As Variant
    Dim x               As Long


    myTitle = "Front Cover - Developed by J Banks"
    
    ' Turn OFF screen updating
    Application.ScreenUpdating = False

    Worksheets("Data").UnProtect
    
    ActiveWorkbook.Sheets("Data").Range("b1") = tb_title.Value
    ActiveWorkbook.Sheets("Data").Range("b2") = tb_author.Value
    ActiveWorkbook.Sheets("Data").Range("b3") = tb_windchill.Value
    ActiveWorkbook.Sheets("Data").Range("b4") = tb_issue.Value
    ActiveWorkbook.Sheets("Data").Range("b5") = tb_date.Value
    ActiveWorkbook.Sheets("Data").Range("b6") = tb_sdrl.Value
    ActiveWorkbook.Sheets("Data").Range("b7") = cb_status
    ActiveWorkbook.Sheets("Data").Range("b8") = cb_Classification.Value
    ActiveWorkbook.Sheets("Data").Range("b9") = cb_Proprietary.Value

    Worksheets("Data").Protect
    
    ' Check if the Issue Record page is present
    shtName = "Cover Sheet"
    
    ' Copy Front Cover
    Worksheets("Cover Sheet").Visible = True
    Worksheets("Cover Sheet").unprotect
    Worksheets("Cover Sheet").Select
    
    ' set the row height of standard text
    Rows("33:44").Select
    
    With Selection.Rows
        .RowHeight = 15.4
    End With
    
    ' Classify
    Range("b2") = cb_Classification.Value
    Range("b49") = cb_Classification.Value
    
    ' Properties
    Range("b3") = cb_Proprietary.Value
    Range("b48") = cb_Proprietary.Value
    
    ' Title
    Range("b12") = tb_title
    
    ' Author
    Range("d18") = "Author: " & tb_author
    
    ' Windchill Number
    Range("b22") = "Windchill Number: " & tb_windchill
    
    ' Status
    Range("b24") = "Status: " & cb_status
    
    ' Issue
    Range("b26") = "Issue: " & tb_issue
    
    ' Issue Date
    Range("b28") = "Date: " & tb_date
    
    ' C/SDRL
    Range("b30") = "C/SDRL: " & tb_sdrl
    
    Worksheets("Cover Sheet").Protect
    Worksheets("Issue Record").Visible = True
    Worksheets("Issue Record").unprotect
    Worksheets("Issue Record").Select
    
    myAnswer = MsgBox("Do you want to update the Issue Record?", vbQuestion + vbYesNo, myTitle)
    If myAnswer = vbYes Then
        
        With ThisWorkbook.Worksheets("Issue Record")
            
            lRow = .Cells(.Rows.Count, "B").End(xlUp).Row
            
            For i = 10 To lRow + 1
                If .Range("B" & i).Value = vbNullString Then
                    Exit For
                End If
            Next i
        End With
        
        ' Insert the new values
        Range("b" & i).Value = tb_issue
        Range("c" & i).Value = tb_date
        Range("d" & i).Value = cb_status
        Range("F" & i).Select
        
        ' Classify
        Range("b2") = cb_Classification.Value
        Range("b49") = cb_Classification.Value
        
        ' Properties
        Range("b3") = cb_Proprietary.Value
        Range("b48") = cb_Proprietary.Value
        
        ' Protect the Issue Record worksheet
        Worksheets("Issue Record").Protect
        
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
        
        Sheets("Issue Record").Select
        
        ' Turn ON Display Alerts
        Application.DisplayAlerts = True
        
        ' Turn ON screen updating
        Application.ScreenUpdating = True
        Unload Me
        Exit Sub
        
    Else
        ActiveWindow.Zoom = 85
        Sheets("Cover Sheet").Select
        Range("A100").Select
        Application.ScreenUpdating = True
        Unload Me
        Exit Sub
    End If
End Sub