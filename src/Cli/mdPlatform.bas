Attribute VB_Name = "mdPlatform"
'=========================================================================
'
' VeryBasic
'
' veb run --x64: a program of 64 bits needs veb-x64.exe, beside this one.
' veb-x64 build --native: the C compiler that comes with veb is a DLL of 32
' bits, so veb.exe has to build the program
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Const INFINITE                      As Long = -1
'--- for GetStdHandle
Private Const STD_ERROR_HANDLE              As Long = -12
Private Const STD_OUTPUT_HANDLE             As Long = -11
Private Const STD_INPUT_HANDLE              As Long = -10
'--- for CreateProcess
Private Const STARTF_USESTDHANDLES          As Long = &H100

Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function CreateProcess Lib "kernel32" Alias "CreateProcessW" (ByVal lpApplicationName As LongPtr, ByVal lpCommandLine As LongPtr, ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, ByVal lpCurrentDirectory As LongPtr, lpStartupInfo As STARTUPINFO, lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As LongPtr, lpExitCode As Long) As Long
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As LongPtr
Private Declare Function SetConsoleCtrlHandler Lib "kernel32" (ByVal HandlerRoutine As LongPtr, ByVal bAdd As Long) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, ByVal dwMilliseconds As Long) As Long

Private Type STARTUPINFO
    cb                  As Long
    lpReserved          As LongPtr
    lpDesktop           As LongPtr
    lpTitle             As LongPtr
    dwX                 As Long
    dwY                 As Long
    dwXSize             As Long
    dwYSize             As Long
    dwXCountChars       As Long
    dwYCountChars       As Long
    dwFillAttribute     As Long
    dwFlags             As Long
    wShowWindow         As Integer
    cbReserved2         As Integer
    lpReserved2         As LongPtr
    hStdInput           As LongPtr
    hStdOutput          As LongPtr
    hStdError           As LongPtr
End Type

Private Type PROCESS_INFORMATION
    hProcess            As LongPtr
    hThread             As LongPtr
    dwProcessId         As Long
    dwThreadId          As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

#If Win64 Then
Private Const STR_PROGRAM               As String = "veb.exe"
Private Const STR_ERR_START             As String = "error: --native needs '%1'"
#Else
Private Const STR_PROGRAM               As String = "veb-x64.exe"
Private Const STR_ERR_START             As String = "error: --x64 needs 64-bit Windows and '%1'"
#End If

'=========================================================================
' Functions
'=========================================================================

'--- in the same console and until it ends. The arguments are as they have come from the command line
Public Function RunOtherPlatform(sArguments As String, lExitCode As Long) As Boolean
    Dim sExe            As String
    Dim sCommand        As String
    Dim uStartup        As STARTUPINFO
    Dim uProcess        As PROCESS_INFORMATION

    sExe = App.Path & "\" & STR_PROGRAM
    sCommand = """" & sExe & """ " & sArguments
    uStartup.cb = LenB(uStartup)
    uStartup.dwFlags = STARTF_USESTDHANDLES
    uStartup.hStdInput = GetStdHandle(STD_INPUT_HANDLE)
    uStartup.hStdOutput = GetStdHandle(STD_OUTPUT_HANDLE)
    uStartup.hStdError = GetStdHandle(STD_ERROR_HANDLE)
    If CreateProcess(StrPtr(sExe), StrPtr(sCommand), 0, 0, 1, 0, 0, 0, uStartup, uProcess) = 0 Then
        WriteErrorOutput Replace(STR_ERR_START, "%1", sExe) & vbCrLf
        Exit Function
    End If
    '--- Ctrl+C is for the other program
    Call SetConsoleCtrlHandler(0, 1)
    Call CloseHandle(uProcess.hThread)
    Call WaitForSingleObject(uProcess.hProcess, INFINITE)
    Call GetExitCodeProcess(uProcess.hProcess, lExitCode)
    Call CloseHandle(uProcess.hProcess)
    RunOtherPlatform = True
End Function
