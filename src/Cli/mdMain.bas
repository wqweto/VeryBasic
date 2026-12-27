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

Private Const STR_USAGE                 As String = "Usage: veb <command> [file]" & vbCrLf & vbCrLf & _
                                                    "Commands:" & vbCrLf & _
                                                    "  run       Runs a program" & vbCrLf & _
                                                    "  debug     Runs a program in the debugger" & vbCrLf & _
                                                    "  check     Reports errors without running" & vbCrLf & _
                                                    "  disasm    Shows the bytecode" & vbCrLf & _
                                                    "  help      Shows this text" & vbCrLf & _
                                                    "  version   Shows the version" & vbCrLf & vbCrLf & _
                                                    "Without a file the commands use main.veb in the current folder" & vbCrLf & _
                                                    "With debug --inline the program uses the same console as the debugger" & vbCrLf
Private Const STR_ERR_INTERNAL          As String = "Internal error %1: %2"
Private Const STR_DEFAULT_FILE          As String = "main.veb"
Private Const STR_ERR_UNKNOWN_COMMAND   As String = "error: unknown command '%1', see 'veb help'"

Private Enum UcsExitCodeEnum
    ucsExtOk = 0
    ucsExtFailed = 1
    ucsExtUsage = 2
    ucsExtInternal = 3
End Enum

'=========================================================================
' Functions
'=========================================================================

Private Sub Main()
    Dim eExitCode       As UcsExitCodeEnum
    Dim bInIde          As Boolean: Debug.Assert SetTrue(bInIde)

    On Error GoTo EH
    eExitCode = pvRunCommand(pvGetArguments())
QH:
    If Not bInIde Then
        Call ExitProcess(eExitCode)
    End If
    Exit Sub
EH:
    WriteErrorOutput Replace(Replace(STR_ERR_INTERNAL, "%1", Err.Number), "%2", Err.Description) & vbCrLf
    eExitCode = ucsExtInternal
    Resume QH
End Sub

Private Function pvRunCommand(cArgs As Collection) As Long
    Dim sCommand        As String
    Dim bInline         As Boolean
    Dim sFile           As String

    If cArgs.Count > 0 Then
        sCommand = cArgs.Item(1)
        cArgs.Remove 1
    End If
    If cArgs.Count > 0 And sCommand = "debug" Then
        If cArgs.Item(1) = "--inline" Then
            bInline = True
            cArgs.Remove 1
        End If
    End If
    sFile = STR_DEFAULT_FILE
    If cArgs.Count > 0 Then
        sFile = cArgs.Item(1)
        cArgs.Remove 1
    End If
    g_sProgramFile = GetFullPath(sFile)
    g_sCommand = pvJoinArguments(cArgs)
    Select Case sCommand
    Case "debug"
        If Not RunDebugger(sFile, bInline, pvRunCommand) Then
            pvRunCommand = ucsExtFailed
        End If
    Case "host"
        '--- started by the debugger
        If Not RunDebugHost(sFile) Then
            pvRunCommand = ucsExtFailed
        End If
    Case "run", "check", "disasm"
        pvRunCommand = pvProcessFile(sCommand, sFile)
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

'--- what Command returns in the program
Private Function pvJoinArguments(cArgs As Collection) As String
    Dim vElem           As Variant
    Dim sText           As String

    For Each vElem In cArgs
        sText = vElem
        If InStr(sText, " ") <> 0 Or LenB(sText) = 0 Then
            sText = """" & sText & """"
        End If
        If LenB(pvJoinArguments) <> 0 Then
            sText = " " & sText
        End If
        pvJoinArguments = pvJoinArguments & sText
    Next
End Function

Private Function pvProcessFile(sCommand As String, sFile As String) As UcsExitCodeEnum
    Dim oCompiler       As cCompiler
    Dim uProgram        As UcsProgram

    Set oCompiler = New cCompiler
    If Not oCompiler.CompileFile(sFile) Then
        pvPrintDiagnostics oCompiler
        pvProcessFile = ucsExtFailed
        Exit Function
    End If
    oCompiler.frGetProgram uProgram
    Set oCompiler = Nothing
    Select Case sCommand
    Case "run"
        pvProcessFile = pvRunProgram(uProgram)
    Case "disasm"
        WriteOutput FormatProgram(uProgram)
    End Select
End Function

Private Function pvRunProgram(uProgram As UcsProgram) As Long
    Dim uFault          As UcsFault
    Dim lExitCode       As Long
    Dim lStatement      As Long

    If RunProgram(uProgram, uFault, lExitCode) Then
        pvRunProgram = lExitCode
    ElseIf uFault.Number <> ucsErrNone Then
        With uProgram.Procedures(uFault.Procedure)
            lStatement = FindStatement(uProgram.Procedures(uFault.Procedure), uFault.Position)
            WriteErrorOutput FormatError(uProgram.Files(.File), .Statements(lStatement).Line, .Statements(lStatement).Column, uFault.Number, uFault.Text) & vbCrLf
        End With
        pvRunProgram = ucsExtFailed
    End If
End Function

Private Sub pvPrintDiagnostics(oCompiler As cCompiler)
    Dim uProgram        As UcsProgram
    Dim uDiags          As UcsDiagnostics
    Dim lIdx            As Long

    oCompiler.frGetProgram uProgram
    oCompiler.frGetDiagnostics uDiags
    For lIdx = 1 To uDiags.Count
        With uDiags.Items(lIdx)
            WriteErrorOutput FormatError(uProgram.Files(.File), .Line, .Column, .Number, .Text) & vbCrLf
        End With
    Next
End Sub

Private Function pvGetArguments() As Collection
    Dim sCommandLine    As String
    Dim lpCommandLine   As LongPtr
    Dim lCount          As Long
    Dim lpArgs          As LongPtr
    Dim lIdx            As Long
    Dim lpText          As LongPtr
    Dim sText           As String
    Dim bInIde          As Boolean: Debug.Assert SetTrue(bInIde)

    Set pvGetArguments = New Collection
    If bInIde Then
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
