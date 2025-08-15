Option Explicit
Sub SafeSendDocument(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Email XLSM as XLSX
    ' Last Modified: 02 Aug 2025 21:00:53
    ' ===============================================================

    Dim wbXlsm                      As Workbook
    Dim wbCopy                      As Workbook
    Dim xlsmPath                    As String
    Dim xlsxPath                    As String
    Dim baseName                    As String
    Dim outlookApp                  As Object
    Dim outlookMail                 As Object
    Dim MyTitle                     As String

    ' Reference to current workbook
    Set wbXlsm = ThisWorkbook
    MyTitle = "Safe Email - Developed by J A Banks"
    
    Application.ScreenUpdating = False
    Application.Cursor = xlWait
    Application.StatusBar = "Updating Document... please wait."
    
    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        Application.Cursor = xlDefault
        Application.StatusBar = vbNullString
        MsgBox "The Worksheet is Protected!" & vbCr & "Please unlock the Worksheet and try again.", vbCritical, MyTitle
        Exit Sub
    End If
    
    ' Check if worksheet is empty
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        Application.Cursor = xlDefault
        Application.StatusBar = vbNullString
        MsgBox "The Worksheet is empty.", vbInformation, MyTitle
        Exit Sub
    End If
    
    ' Ensure it's saved
    If wbXlsm.Path = "" Then
        Application.Cursor = xlDefault
        Application.StatusBar = vbNullString
        MsgBox "Please save the workbook before running this macro.", vbExclamation, MyTitle
        Exit Sub
    End If
    
    ' Build path details
    xlsmPath = wbXlsm.FullName
    baseName = Left(wbXlsm.Name, InStrRev(wbXlsm.Name, ".") - 1)
    xlsxPath = wbXlsm.Path & "\" & baseName & ".xlsx"
    
    ' Save a copy of the current workbook as a temp .xlsm file
    Dim tempPath                    As String
    tempPath = wbXlsm.Path & "\" & baseName & "_temp.xlsm"
    wbXlsm.SaveCopyAs tempPath
    
    ' Open the temp copy
    Set wbCopy = Workbooks.Open(tempPath)
    
    ' Save the temp copy            as a true .xlsx file (no macros)
    Application.DisplayAlerts = False
    ' xlOpenXMLWorkbook = .xlsx
    wbCopy.SaveAs Filename:=xlsxPath, FileFormat:=xlOpenXMLWorkbook
    wbCopy.Close SaveChanges:=False
    
    ' Delete the temp .xlsm file
    Kill tempPath
    Application.DisplayAlerts = True
    
    ' Create Outlook email
    On Error Resume Next
    Set outlookApp = GetObject(, "Outlook.Application")
    If outlookApp Is Nothing Then Set outlookApp = CreateObject("Outlook.Application")
    On Error GoTo 0
    
    If outlookApp Is Nothing Then
        Application.Cursor = xlDefault
        MsgBox "Outlook is not available.", vbExclamation, MyTitle
        Exit Sub
    End If
    
    Set outlookMail = outlookApp.CreateItem(0)
    With outlookMail
        .Subject = "Attached Excel File: " & baseName & ".xlsx"
        .Body = "Please find the attached file."
        .Attachments.Add xlsxPath
    End With

    ' Delete the .xlsx file after attaching
    Kill xlsxPath
    
    ' Reactivate the original workbook
    wbXlsm.Activate
    Application.Cursor = xlDefault
    Application.ScreenUpdating = True
    Application.StatusBar = vbNullString
    MsgBox "Safe Document attached to email.", vbInformation, MyTitle
    
    ' Now show the email draft
    outlookMail.Display
End Sub