Attribute VB_Name = "mdStub"
'=========================================================================
'
' VeryBasic
'
' Start of a built program. The program is in a resource of the file
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Function GetCommandLine Lib "kernel32" Alias "GetCommandLineW" () As LongPtr
Private Declare Function GetModuleFileName Lib "kernel32" Alias "GetModuleFileNameW" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long
Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenW" (ByVal lpString As LongPtr) As Long
Private Declare Function PathGetArgs Lib "shlwapi" Alias "PathGetArgsW" (ByVal pszPath As LongPtr) As LongPtr
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_ERR_NO_PROGRAM        As String = "There is no program in this file. It is used by 'veb build'"
Private Const STR_ERR_INTERNAL          As String = "Internal error %1: %2"

Private Const LNG_MAX_PATH              As Long = 32768

'=========================================================================
' Functions
'=========================================================================

Private Sub Main()
    Dim lExitCode       As Long
    Dim bInIde          As Boolean: Debug.Assert SetTrue(bInIde)

    On Error GoTo EH
    lExitCode = pvRunPackage()
QH:
    If Not bInIde Then
        Call ExitProcess(lExitCode)
    End If
    Exit Sub
EH:
    ReportFault Replace(Replace(STR_ERR_INTERNAL, "%1", Err.Number), "%2", Err.Description)
    lExitCode = 1
    Resume QH
End Sub

Private Function pvRunPackage() As Long
    Dim uPackage        As UcsPackage
    Dim uFault          As UcsFault

    pvRunPackage = 1
    If Not LoadPackage(uPackage) Then
        ReportFault STR_ERR_NO_PROGRAM
        Exit Function
    End If
    If LenB(uPackage.Title) <> 0 Then
        App.Title = uPackage.Title
    End If
    g_bWindowed = uPackage.IsWindowed
    g_sProgramFile = String$(LNG_MAX_PATH, 0)
    g_sProgramFile = Left$(g_sProgramFile, GetModuleFileName(App.hInstance, StrPtr(g_sProgramFile), Len(g_sProgramFile)))
    g_sCommand = pvGetCommand()
    If Not RunProgram(uPackage.Program, uFault, pvRunPackage) Then
        ReportFault uFault.Text
        pvRunPackage = 1
    End If
End Function

'--- everything after the name of the program, as it was typed
Private Function pvGetCommand() As String
    Dim lpText          As LongPtr
    Dim sText           As String

    lpText = PathGetArgs(GetCommandLine())
    sText = String$(lstrlen(lpText), 0)
    Call CopyMemory(StrPtr(sText), lpText, LenB(sText))
    pvGetCommand = Trim$(sText)
End Function

Public Function SetTrue(bValue As Boolean) As Boolean
    bValue = True
    SetTrue = True
End Function
