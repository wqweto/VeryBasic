Attribute VB_Name = "mdOwnProgram"
'=========================================================================
'
' VeryBasic
'
' What a native program needs around its own code: the command line, the
' message for an error and the functions that use resources. Only programs
' without a VM have this file
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- standard handles
Private Const STD_ERROR_HANDLE              As Long = -12
'--- code pages
Private Const CP_UTF8                       As Long = 65001

Private Declare Function GetCommandLine Lib "kernel32" Alias "GetCommandLineW" () As LongPtr
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal hConsoleHandle As LongPtr, lpMode As Long) As Long
Private Declare Function GetConsoleOutputCP Lib "kernel32" () As Long
Private Declare Function GetModuleFileName Lib "kernel32" Alias "GetModuleFileNameW" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As LongPtr
Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenW" (ByVal lpString As LongPtr) As Long
Private Declare Function PathGetArgs Lib "shlwapi" Alias "PathGetArgsW" (ByVal pszPath As LongPtr) As LongPtr
Private Declare Function SetLocalTime Lib "kernel32" (lpSystemTime As Integer) As Long
Private Declare Function VariantTimeToSystemTime Lib "oleaut32" (ByVal vtime As Date, lpSystemTime As Integer) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare Function WriteConsole Lib "kernel32" Alias "WriteConsoleW" (ByVal hConsoleOutput As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfCharsToWrite As Long, lpNumberOfCharsWritten As Long, ByVal lpReserved As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_MAX_PATH              As Long = 32768

'=========================================================================
' Functions
'=========================================================================

'--- the file of the program or of the DLL
Public Function OwnGetProgramFile() As String
    Dim sFile           As String

    sFile = String$(LNG_MAX_PATH, 0)
    OwnGetProgramFile = Left$(sFile, GetModuleFileName(GetInstanceHandle(), StrPtr(sFile), Len(sFile)))
End Function

'--- the error that ends the program, as the VM shows it. Err has it already
Public Sub OwnReportFault(sFile As String, ByVal lLine As Long, ByVal lColumn As Long, ByVal lNumber As Long, ByVal bWindowed As Boolean)
    Dim sText           As String

    sText = FormatError(sFile, lLine, lColumn, lNumber, OwnErrDescription())
    If bWindowed Then
        OwnMsgBox sText, vbCritical, OwnMissing(), OwnMissing(), OwnMissing()
    Else
        pvWriteError sText & vbCrLf
    End If
End Sub

Private Function OwnMissing(Optional vValue As Variant) As Variant
    OwnMissing = vValue
End Function

Private Sub pvWriteError(sText As String)
    Dim hError          As LongPtr
    Dim lMode           As Long
    Dim lWritten        As Long
    Dim lCodePage       As Long
    Dim lSize           As Long
    Dim baText()        As Byte

    hError = GetStdHandle(STD_ERROR_HANDLE)
    If GetConsoleMode(hError, lMode) <> 0 Then
        Call WriteConsole(hError, StrPtr(sText), Len(sText), lWritten, 0)
        Exit Sub
    End If
    lCodePage = GetConsoleOutputCP()
    If lCodePage = 0 Then
        lCodePage = CP_UTF8
    End If
    lSize = WideCharToMultiByte(lCodePage, 0, StrPtr(sText), Len(sText), 0, 0, 0, 0)
    ReDim baText(0 To lSize) As Byte
    lSize = WideCharToMultiByte(lCodePage, 0, StrPtr(sText), Len(sText), VarPtr(baText(0)), lSize, 0, 0)
    Call WriteFile(hError, VarPtr(baText(0)), lSize, lWritten, 0)
End Sub

'--- Date = and Time =, only for a user that has the right to change the clock

Public Sub OwnLetDate(ByVal dValue As Date)
    pvSetClock CDate(Int(CDbl(dValue)) + CDbl(OwnTime()))
End Sub

Public Sub OwnLetTime(ByVal dValue As Date)
    pvSetClock CDate(CDbl(OwnDate()) + CDbl(dValue) - Fix(CDbl(dValue)))
End Sub

Private Sub pvSetClock(ByVal dValue As Date)
    Dim aTime(0 To 7)   As Integer

    If VariantTimeToSystemTime(dValue, aTime(0)) = 0 Then
        CheckError ucsErrInvalidCall
    ElseIf SetLocalTime(aTime(0)) = 0 Then
        CheckError ucsErrPermissionDenied
    End If
End Sub

'--- everything after the name of the program, as it was typed
Public Function OwnCommand() As String
    Dim lpText          As LongPtr
    Dim sText           As String

    lpText = PathGetArgs(GetCommandLine())
    If lstrlen(lpText) <> 0 Then
        sText = String$(lstrlen(lpText), 0)
        Call CopyMemory(StrPtr(sText), lpText, LenB(sText))
        OwnCommand = Trim$(sText)
    End If
End Function
