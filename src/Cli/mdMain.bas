Attribute VB_Name = "mdMain"
'=========================================================================
'
' VeryBasic
'
' Command line of veb.exe
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Function CommandLineToArgv Lib "shell32" Alias "CommandLineToArgvW" (ByVal lpCmdLine As LongPtr, pNumArgs As Long) As LongPtr
Private Declare Function GetCommandLine Lib "kernel32" Alias "GetCommandLineW" () As LongPtr
Private Declare Function LocalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenW" (ByVal lpString As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_USAGE                 As String = "Usage: veb <command>" & vbCrLf & vbCrLf & _
                                                    "Commands:" & vbCrLf & _
                                                    "  help      Shows this text" & vbCrLf & _
                                                    "  version   Shows the version" & vbCrLf
Private Const STR_ERR_UNKNOWN_COMMAND   As String = "error: unknown command '%1', see 'veb help'"

Private Enum UcsExitCodeEnum
    ucsExtOk = 0
    ucsExtUsage = 2
End Enum

'=========================================================================
' Functions
'=========================================================================

Private Sub Main()
    Dim eExitCode       As UcsExitCodeEnum
    Dim bInIde          As Boolean: Debug.Assert SetTrue(bInIde)

    eExitCode = pvRunCommand(pvGetArguments())
    If Not bInIde Then
        Call ExitProcess(eExitCode)
    End If
End Sub

Private Function pvRunCommand(cArgs As Collection) As UcsExitCodeEnum
    Dim sCommand        As String

    If cArgs.Count > 0 Then
        sCommand = cArgs.Item(1)
    End If
    Select Case sCommand
    Case "help", "--help", "-h"
        WriteOutput STR_USAGE
    Case "version", "--version"
        WriteOutput "veb " & App.Major & "." & App.Minor & "." & App.Revision & vbCrLf
    Case vbNullString
        WriteErrorOutput STR_USAGE
        pvRunCommand = ucsExtUsage
    Case Else
        WriteErrorOutput Replace(STR_ERR_UNKNOWN_COMMAND, "%1", sCommand) & vbCrLf
        pvRunCommand = ucsExtUsage
    End Select
End Function

Private Function pvGetArguments() As Collection
    Dim sCommandLine    As String
    Dim lpCommandLine   As LongPtr
    Dim lCount          As Long
    Dim lpArgs          As LongPtr
    Dim lIdx            As Long
    Dim lpText          As LongPtr
    Dim sText           As String

    Set pvGetArguments = New Collection
    If pvIsInIde() Then
        sCommandLine = "veb " & Command$
        lpCommandLine = StrPtr(sCommandLine)
    Else
        lpCommandLine = GetCommandLine()
    End If
    lpArgs = CommandLineToArgv(lpCommandLine, lCount)
    If lpArgs = 0 Then
        Exit Function
    End If
    '--- the first one is the program itself
    For lIdx = 1 To lCount - 1
        Call CopyMemory(VarPtr(lpText), lpArgs + lIdx * LenB(lpText), LenB(lpText))
        sText = String$(lstrlen(lpText), 0)
        Call CopyMemory(StrPtr(sText), lpText, LenB(sText))
        pvGetArguments.Add sText
    Next
    Call LocalFree(lpArgs)
End Function

Public Function SetTrue(bValue As Boolean) As Boolean
    bValue = True
    SetTrue = True
End Function
