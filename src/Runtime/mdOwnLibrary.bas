Attribute VB_Name = "mdOwnLibrary"
'=========================================================================
'
' VeryBasic
'
' What mdRegistration needs in a DLL without a VM: the names and the ids
' of its classes, from the tables of the C code
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Function CountClasses Lib "own" Alias "vb_library_size" () As Long
Private Declare Function CopyLibraryText Lib "own" Alias "vb_library_text" (ByVal lClass As Long, ByVal lPart As Long, ByVal lpVariable As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Public g_uPackage                   As UcsPackage
Public g_sProgramFile               As String

Public Type UcsSharedClassType
    Name                As String
    ClassId             As String
    InterfaceId         As String
    IsCreatable         As Boolean
End Type

Public Type UcsPackage
    Title               As String
    LibraryName         As String
    LibraryId           As String
    ThreadingModel      As String
    Classes()           As UcsSharedClassType
    ClassCount          As Long
End Type

'=========================================================================
' Functions
'=========================================================================

'--- 1 for DllRegisterServer, 2 for DllUnregisterServer, 3 for DllInstall with its parameters
Public Function OwnRegister(ByVal lKind As Long, ByVal lInstall As Long, ByVal lpText As LongPtr) As Long
    pvPreparePackage
    Select Case lKind
    Case 1
        OwnRegister = RegisterServer()
    Case 2
        OwnRegister = UnregisterServer()
    Case Else
        OwnRegister = InstallLibrary(lInstall, lpText)
    End Select
End Function

Private Sub pvPreparePackage()
    Dim lIdx            As Long

    g_sProgramFile = OwnGetProgramFile()
    g_uPackage.LibraryName = pvGetText(0, 0)
    g_uPackage.LibraryId = pvGetText(0, 1)
    g_uPackage.Title = pvGetText(0, 2)
    g_uPackage.ThreadingModel = pvGetText(0, 3)
    g_uPackage.ClassCount = CountClasses()
    ReDim g_uPackage.Classes(1 To g_uPackage.ClassCount) As UcsSharedClassType
    For lIdx = 1 To g_uPackage.ClassCount
        g_uPackage.Classes(lIdx).Name = pvGetText(lIdx, 0)
        g_uPackage.Classes(lIdx).ClassId = pvGetText(lIdx, 1)
        g_uPackage.Classes(lIdx).InterfaceId = pvGetText(lIdx, 2)
        g_uPackage.Classes(lIdx).IsCreatable = (LenB(pvGetText(lIdx, 3)) <> 0)
    Next
End Sub

Private Function pvGetText(ByVal lClass As Long, ByVal lPart As Long) As String
    Dim sText           As String

    Call CopyLibraryText(lClass, lPart, VarPtr(sText))
    pvGetText = sText
End Function
