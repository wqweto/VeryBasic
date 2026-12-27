Attribute VB_Name = "mdStubLibrary"
'=========================================================================
'
' VeryBasic
'
' Start of a built DLL. The first call from outside starts the runtime of
' VB6, which runs Main. See mdLinker
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Function GetModuleFileName Lib "kernel32" Alias "GetModuleFileNameW" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_ERR_NO_PROGRAM        As String = "There is no program in this file. It is used by 'veb build'"
Private Const STR_ERR_INTERNAL          As String = "Internal error %1: %2"

Private Const LNG_MAX_PATH              As Long = 32768

'=========================================================================
' Functions
'=========================================================================

'--- if something fails, the functions of the DLL go on returning an error
Private Sub Main()
    Dim uPackage        As UcsPackage
    Dim uFault          As UcsFault
    Dim lExitCode       As Long

    On Error GoTo EH
    g_bWindowed = True
    If Not LoadPackage(uPackage) Then
        ReportFault STR_ERR_NO_PROGRAM
        Exit Sub
    End If
    If LenB(uPackage.Title) <> 0 Then
        App.Title = uPackage.Title
    End If
    g_sProgramFile = String$(LNG_MAX_PATH, 0)
    g_sProgramFile = Left$(g_sProgramFile, GetModuleFileName(App.hInstance, StrPtr(g_sProgramFile), Len(g_sProgramFile)))
    LoadProgram uPackage.Program
    ShareClasses uPackage
    If RunStart(uPackage.Program.StartProcedure, uFault, lExitCode) Then
        SetLibraryHandlers AddressOf GetClassObject, AddressOf InstallLibrary, AddressOf RegisterServer, AddressOf UnregisterServer
    Else
        ReportFault uFault.Text
    End If
    Exit Sub
EH:
    ReportFault Replace(Replace(STR_ERR_INTERNAL, "%1", Err.Number), "%2", Err.Description)
End Sub
