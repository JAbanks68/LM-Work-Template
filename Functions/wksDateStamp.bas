Option Explicit
Private Sub DateStamp(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Date Stamp
    ' Last Modified: 03 Aug 2024 08:09:47
    ' ===============================================================

    Dim FormatName                As Long
    Dim OutputName                As String
    Dim UserName                  As Variant
    Dim myTitle                   As String

    On Error GoTo ErrHandler
    myTitle = "Date Stamp - Developed by J A Banks"

    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbcr & "Please unlock the Worksheet and try again.", vbCritical, myTitle
        Exit Sub
    End If

    UserName = Split(UCase(Application.UserName), " ")

    For FormatName = LBound(UserName) To UBound(UserName)
        OutputName = OutputName & Left(UserName(FormatName), 1)
    Next FormatName
    
    With Selection
        .Value = "[" & OutputName & " " & Format(Now, "yyyy-mm-dd") & "] "
    End With
    
    With Selection
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlTop
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
        .EntireColumn.Autofit
    End With
    
    Application.SendKeys "{F2}"
    Application.SendKeys "{END}"
    Application.SendKeys "{RIGHT}"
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