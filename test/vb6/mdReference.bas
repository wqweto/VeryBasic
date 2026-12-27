Attribute VB_Name = "mdReference"
'=========================================================================
'
' VeryBasic
'
' Runs a test program compiled with VB6 and reports its error
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)

'=========================================================================
' Functions
'=========================================================================

Private Sub Main()
    Dim lExitCode       As Long

    On Error GoTo EH
    lExitCode = RunTest()
QH:
    '--- otherwise the objects of the program are not released
    If lExitCode <> 0 Then
        Call ExitProcess(lExitCode)
    End If
    Exit Sub
EH:
    WriteErrorOutput "error " & Err.Number & vbCrLf
    lExitCode = 1
    Resume QH
End Sub
