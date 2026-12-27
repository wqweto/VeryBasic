Attribute VB_Name = "mdDebugWindow"
'=========================================================================
'
' VeryBasic
'
' Opens the window of the debugger
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Function WaitMessage Lib "user32" () As Long

'=========================================================================
' Functions
'=========================================================================

'--- returns when the window is closed
Public Function RunDebugWindow(sFile As String, lExitCode As Long) As Boolean
    Dim sText           As String

    If Not ReadSourceFile(sFile, sText) Then
        WriteErrorOutput FormatError(sFile, 1, 1, ucsErrCannotRead, Replace(GetErrorText(ucsErrCannotRead), "%1", sFile)) & vbCrLf
        Exit Function
    End If
    frmDebugger.Show
    frmDebugger.frStart sFile, sText
    Do While Forms.Count > 0
        Call WaitMessage
        DoEvents
    Loop
    lExitCode = 0
    RunDebugWindow = True
End Function
