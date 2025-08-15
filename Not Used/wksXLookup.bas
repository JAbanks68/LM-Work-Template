Option Explicit
Sub XLookUp(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   Conduct a XLOOKUP calculation
    ' Last Modified: 30 Jul 2024 19:56:39
    ' ===============================================================

    Dim myLookupValue             As Range
    Dim myLArray                  As Range
    Dim myRArray                  As Range
    Dim myCell                    As Range
    Dim lastRow                   As Long
    Dim myMatch                   As Long
    Dim mySearch                  As Long
    Dim myAnswer                  As Integer
    Dim MyTitle                   As String
    Dim outMyLookup               As Variant
    Dim outCell                   As Variant
    Dim chosen                    As Variant
    Dim outMyLArray               As Variant
    Dim outMyRArray               As Variant
    
    MyTitle = "XLook-up - Developed by J A Banks"
        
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
    
    ' Ask user for the Look Up Array array - as a range
    Set myLArray = Application.InputBox(Title:=MyTitle, Prompt:="Select Sheet + Range", Type:=8)
    
    MsgBox myLArray
    
    If myLArray Is Nothing Then
        Exit Sub
    Else
        ' Format the Look Up Array for the XLOOKUP formula
        outMyLArray = myLArray.Address(1, 1, xlA1, 1)
    End If
    
    ' Ask user for the Return Array - as a range
    Set myRArray = Application.InputBox(Prompt:="Select the Return value Range", Title:=MyTitle, Type:=8)
    
    If myRArray Is Nothing Then
        Exit Sub
    Else
        ' Format the array range for the VLOOKUP formula
        outMyRArray = myRArray.Address(1, 1, xlA1, 1)
    End If
    
Match:
    ' Give required info to user
    MsgBox "Specify the MATCH MODE to use:" & vbCr & vbCr & _
           " 0 - Exact match. If none found, return Not Found." & vbCr & vbCr & _
           "-1 - Exact match. If none found, return the next smaller item." & vbCr & vbCr & _
           " 1 - Exact match. If none found, return the next larger item." & vbCr & vbCr & _
           " 2 - A wildcard match where *, ?, and ~ have special meaning.", vbOKOnly + vbInformation, MyTitle
    
    ' Ask user for column to display in lookup
    myMatch = Application.InputBox(Prompt:="Enter required Match Mode", Title:=MyTitle, Default:="0", Type:=0)
    
    ' Give required info to user
    MsgBox "Specify the SEARCH MODE to use:" & vbCr & vbCr & _
           " 1 - Perform a search starting at the first item." & vbCr & vbCr & _
           "-1 - Perform a reverse search starting at the last item." & vbCr & vbCr & _
           " 2 - Perform a binary search that relies on lookup_array being sorted in ascending order. If not sorted, invalid results will be returned." & vbCr & vbCr & _
           "-2 - Perform a binary search that relies on lookup_array being sorted in descending order. If not sorted, invalid results will be returned.", vbOKOnly + vbInformation, MyTitle
    
    ' Ask user for column to display in lookup
    mySearch = Application.InputBox(Prompt:="Enter required Search Mode", Title:=MyTitle, Default:="1", Type:=1)
    
    If mySearch = False Then
        Exit Sub
    End If
    
    ' Get the required cell as a range
    Set myCell = Application.InputBox(Prompt:="Select Cell to Enter Result", Title:=MyTitle, Type:=8)
    
    If myCell Is Nothing Then
        Exit Sub
    Else
        ' Format the required cell for formula
        outCell = myCell.Address(0, 0, xlA1, 1)
    End If
    
    ' Place the formula in the required cell
    Range(myCell.Address).Formula2 = "= xlookup(" & outMyLookup & "," & outMyLArray & "," & outMyRArray & "," & """Not Found""" & "," & myMatch & "," & mySearch & ")"
    
    ' Select the input cell - removes any previous selections
    Range(myCell.Address).Select
    
    ' Ask if user wants to fill the formula down
    myAnswer = MsgBox("Fill Column with Xlookup Result?", vbYesNo + vbQuestion, MyTitle)
    
    If myAnswer = vbYes Then
        ' Find the last row
        lastRow = Cells(Rows.Count, 1).End(xlUp).Row
        
        ' Find column letter e.g. 'C' from the input box range
        chosen = Split(myCell.Address, "$")(1)
        
        ' Fill the vlookup formula down the column
        Range(myCell.Address, chosen & lastRow).FillDown
        
        On Error GoTo 0
        Exit Sub
    End If
    exit sub
End Sub