Attribute VB_Name = "mdRegistration"
'=========================================================================
'
' VeryBasic
'
' Keys in the registry for the classes of a DLL, for all users or only for
' the current one
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Const REG_SZ                        As Long = 1
Private Const HKEY_CURRENT_USER             As Long = &H80000001
Private Const HKEY_LOCAL_MACHINE            As Long = &H80000002
'--- HRESULT
Private Const S_OK                          As Long = 0
Private Const SELFREG_E_CLASS               As Long = &H80040201

Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenW" (ByVal lpString As LongPtr) As Long
Private Declare Function SHDeleteKey Lib "shlwapi" Alias "SHDeleteKeyW" (ByVal hKey As LongPtr, ByVal pszSubKey As LongPtr) As Long
Private Declare Function SHSetValue Lib "shlwapi" Alias "SHSetValueW" (ByVal hKey As LongPtr, ByVal pszSubKey As LongPtr, ByVal pszValue As LongPtr, ByVal dwType As Long, ByVal pvData As LongPtr, ByVal cbData As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_CLASSES               As String = "Software\Classes\"
Private Const STR_PROXY                 As String = "{00020424-0000-0000-C000-000000000046}"
Private Const STR_VERSION               As String = "1.0"
Private Const STR_USER                  As String = "user"

Private m_hRoot                     As LongPtr
Private m_bFailed                   As Boolean

'=========================================================================
' Functions
'=========================================================================

'--- DllRegisterServer. Without the rights to register for all users it does this for the current one
Public Function RegisterServer() As Long
    On Error GoTo EH
    If Not pvAddKeys(HKEY_LOCAL_MACHINE) Then
        If Not pvAddKeys(HKEY_CURRENT_USER) Then
            RegisterServer = SELFREG_E_CLASS
        End If
    End If
    Exit Function
EH:
    RegisterServer = SELFREG_E_CLASS
End Function

'--- DllUnregisterServer
Public Function UnregisterServer() As Long
    On Error GoTo EH
    pvRemoveKeys HKEY_CURRENT_USER
    pvRemoveKeys HKEY_LOCAL_MACHINE
    Exit Function
EH:
    UnregisterServer = SELFREG_E_CLASS
End Function

'--- DllInstall, for regsvr32 /n /i:user
Public Function InstallLibrary(ByVal lInstall As Long, ByVal lpText As LongPtr) As Long
    Dim sText           As String

    On Error GoTo EH
    If lpText <> 0 Then
        sText = String$(lstrlen(lpText), 0)
        Call CopyMemory(StrPtr(sText), lpText, LenB(sText))
    End If
    If LCase$(sText) <> STR_USER Then
        InstallLibrary = IIf(lInstall <> 0, RegisterServer(), UnregisterServer())
    ElseIf lInstall = 0 Then
        pvRemoveKeys HKEY_CURRENT_USER
    ElseIf Not pvAddKeys(HKEY_CURRENT_USER) Then
        InstallLibrary = SELFREG_E_CLASS
    End If
    Exit Function
EH:
    InstallLibrary = SELFREG_E_CLASS
End Function

Private Function pvAddKeys(ByVal hRoot As LongPtr) As Boolean
    Dim sPath           As String
    Dim lIdx            As Long
    Dim sProgram        As String

    m_hRoot = hRoot
    m_bFailed = False
    sPath = "TypeLib\" & g_uPackage.LibraryId & "\" & STR_VERSION
    pvSetKey sPath, vbNullString, g_uPackage.Title
    pvSetKey sPath & "\0\win32", vbNullString, g_sProgramFile
    pvSetKey sPath & "\FLAGS", vbNullString, "0"
    pvSetKey sPath & "\HELPDIR", vbNullString, Left$(g_sProgramFile, InStrRev(g_sProgramFile, "\") - 1)
    For lIdx = 1 To g_uPackage.ClassCount
        With g_uPackage.Classes(lIdx)
            sProgram = g_uPackage.LibraryName & "." & .Name
            sPath = "Interface\" & .InterfaceId
            pvSetKey sPath, vbNullString, "_" & .Name
            pvSetKey sPath & "\ProxyStubClsid", vbNullString, STR_PROXY
            pvSetKey sPath & "\ProxyStubClsid32", vbNullString, STR_PROXY
            pvSetKey sPath & "\TypeLib", vbNullString, g_uPackage.LibraryId
            pvSetKey sPath & "\TypeLib", "Version", STR_VERSION
            If .IsCreatable Then
                pvSetKey sProgram, vbNullString, sProgram
                pvSetKey sProgram & "\Clsid", vbNullString, .ClassId
                sPath = "CLSID\" & .ClassId
                pvSetKey sPath, vbNullString, sProgram
                pvSetKey sPath & "\InprocServer32", vbNullString, g_sProgramFile
                If LenB(g_uPackage.ThreadingModel) <> 0 Then
                    pvSetKey sPath & "\InprocServer32", "ThreadingModel", g_uPackage.ThreadingModel
                End If
                pvSetKey sPath & "\ProgID", vbNullString, sProgram
                pvSetKey sPath & "\Programmable", vbNullString, vbNullString
                pvSetKey sPath & "\TypeLib", vbNullString, g_uPackage.LibraryId
                pvSetKey sPath & "\VERSION", vbNullString, STR_VERSION
            End If
        End With
    Next
    pvAddKeys = Not m_bFailed
End Function

Private Sub pvRemoveKeys(ByVal hRoot As LongPtr)
    Dim lIdx            As Long

    m_hRoot = hRoot
    For lIdx = 1 To g_uPackage.ClassCount
        With g_uPackage.Classes(lIdx)
            pvDeleteKey "Interface\" & .InterfaceId
            If .IsCreatable Then
                pvDeleteKey "CLSID\" & .ClassId
                pvDeleteKey g_uPackage.LibraryName & "." & .Name
            End If
        End With
    Next
    pvDeleteKey "TypeLib\" & g_uPackage.LibraryId
End Sub

'--- after the first failure the rest is left out
Private Sub pvSetKey(sPath As String, sName As String, sValue As String)
    If Not m_bFailed Then
        m_bFailed = (SHSetValue(m_hRoot, StrPtr(STR_CLASSES & sPath), StrPtr(sName), REG_SZ, StrPtr(sValue & vbNullChar), LenB(sValue) + 2) <> 0)
    End If
End Sub

Private Sub pvDeleteKey(sPath As String)
    Call SHDeleteKey(m_hRoot, StrPtr(STR_CLASSES & sPath))
End Sub
