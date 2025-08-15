Option Explicit
Private Sub About(ByVal control As IRibbonControl)
    
    ' ===============================================================
    ' Author:        John Banks
    ' Description:   About dialog
    ' Last Modified: 14 Aug 2025 21:13:50
    ' ===============================================================
 
    Dim MyVersion                 As String
    Dim myText                    As String
   
    MyVersion = "3.0.5 - 14 Aug 2025"
   
    myText = MsgBox("Microsoft Excel® VBA Macros created:" & vbCr & vbCr & "J. A. Banks AFC, BA(Hons), IEng MRAeS." & vbCr & vbCr & "Version: " & MyVersion & vbCr & vbCr & "DISCLAIMER:" & vbCr & "It is not guaranteed that the macros are free from defects." & vbCr & "They are provided as is, and you use them at your own risk." & vbCr & _
    "There are no warranties as to performance, merchantability," & vbCr & "fitness for a particular purpose, or any other warranties whether expressed or implied." & vbCr & vbCr & "Under no circumstances shall the author be liable for direct, indirect, special, incidental, or consequential damages resulting from the use, misuse, or inability to use this software." & vbCr & vbCr & "If there are any issues or suggestions then please contact the author john.a.banks@global.lmco.com." & vbCr & vbCr & "© J A Banks, Nov 2023", vbOKOnly + vbInformation, "About")
End Sub