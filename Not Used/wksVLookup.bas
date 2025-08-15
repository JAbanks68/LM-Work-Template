Option Explicit
Sub vLookup(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Conduct a VLOOKUP calculation
    ' Last Modified: 30 Jul 2024 19:56:39
    ' ===============================================================

    Dim myLookupValue             As Range
    Dim myArray                   As Range
    Dim myIndex                   As String
    Dim myMatch                   As Boolean
    Dim myCell                    As Range
    Dim lastRow                   As Long
    Dim myAnswer                  As Integer
    Dim MyTitle                   As String
    Dim outMyLookup               As Variant
    Dim outMyArray                As Variant
    Dim outMyIndex                As Variant
    Dim outMyMatch                As Variant
    Dim outCell                   As Variant
    Dim chosen                    As Variant

    MyTitle = "VLook-up - Developed by J A Banks"

    ' Check to see if Worksheet is protected
    If ActiveSheet.ProtectContents = True Then
        MsgBox "The Worksheet is Protected!" & vbNewLine & "Please unlock the Worksheet and try again.", vbCritical, MyTitle
        Exit Sub
    End If
    
    ' Check if Worksheet is empty
    If WorksheetFunction.CountA(ActiveSheet.UsedRange) = 0 Then
        MsgBox "The Worksheet is Empty.", vbInformation, MyTitle
        Exit Sub
    End If

    ' Resume if error detected
    On Error Resume Next
    
    ' Ask user for the look up value - as a range
    Set myLookupValue = Application.InputBox(Title:=MyTitle, Prompt:="Select the Value to Look Up", Type:=8)
    
    If myLookupValue Is Nothing Then
        Exit Sub
    Else
        ' Format the range for the VLOOKUP formula
        outMyLookup = myLookupValue.Address(0, 0, xlA1, 1)
    End If
    
    ' Ask user for the table array - as a range
    Set myArray = Application.InputBox("Select where the Look up value is located", MyTitle, , , , , , 8)
    
    If myArray Is Nothing Then
        Exit Sub
    Else
        ' Format the array range for the VLOOKUP formula
        outMyArray = myArray.Address(1, 1, xlA1, 1)
    End If
    
    ' Ask user for column to display in lookup
    myIndex = Application.InputBox("Enter Column Number of required Data." & vbCr & "Count From the first column of the selected Range." & vbCr & "If data on different sheet, delete the reference to the Sheet," & vbCr & "and enter column number", MyTitle, vbNullString, , , , , 1)
    
    If myIndex = False Then
        Exit Sub
    Else
        ' Format the column number for the VLOOKUP formula
        outMyIndex = myIndex
    End If
    
    myMatch = Application.InputBox(Title:=MyTitle, Prompt:="Exact Match (0) or Approximate Match (1)", Default:="0", Type:=4)
    
    ' Format the boolean response for the VLOOKUP formula
    outMyMatch = myMatch
    
    ' Get the required cell as a range
    Set myCell = Application.InputBox("Select Cell for Look Up Result", MyTitle, , , , , , 8)
    
    If myCell Is Nothing Then
        Exit Sub
    Else
        ' Format the required cell for formula
        outCell = myCell.Address(0, 0, xlA1, 1)
    End If
   
    ' Place the formula in the required cell
    Range(myCell.Address).Formula2 = "= IFERROR(Vlookup(" & outMyLookup & "," & outMyArray & "," & outMyIndex & "," & outMyMatch & ")" & "," & """Not Found""" & ")"
    
    ' Select the input cell - removes any previous selections
    Range(myCell.Address).Select
    
    ' Ask if user wants to fill the formula down
    myAnswer = MsgBox("Fill Column with V-lookup Result?", vbYesNo + vbQuestion, MyTitle)
    
    If myAnswer = vbYes Then
        ' Find the last row
        lastRow = Cells(Rows.Count, 1).End(xlUp).Row
    
        ' Find column letter e.g. 'C' from the input box range
        chosen = Split(myCell.Address, "$")(1)
    
        ' Fill the vlookup formula down the column
        Range(myCell.Address, chosen & lastRow).FillDown
        
        On Error GoTo 0
        Exit Sub
    Else
        On Error GoTo 0
        Exit Sub
    End If
End Sub