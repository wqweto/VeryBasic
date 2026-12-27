Attribute VB_Name = "mdFiles"
'=========================================================================
'
' VeryBasic
'
' Reads and writes source files through API calls
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- for CreateFile
Private Const FILE_SHARE_READ               As Long = &H1
Private Const FILE_SHARE_WRITE              As Long = &H2
Private Const CREATE_ALWAYS                 As Long = 2
Private Const OPEN_EXISTING                 As Long = 3
Private Const FILE_ATTRIBUTE_NORMAL         As Long = &H80
Private Const GENERIC_WRITE                 As Long = &H40000000
Private Const GENERIC_READ                  As Long = &H80000000
Private Const INVALID_HANDLE_VALUE          As Long = -1
'--- for MultiByteToWideChar
Private Const CP_ACP                        As Long = 0
Private Const CP_UTF8                       As Long = 65001

Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function CreateFile Lib "kernel32" Alias "CreateFileW" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function GetFullPathName Lib "kernel32" Alias "GetFullPathNameW" (ByVal lpFileName As LongPtr, ByVal nBufferLength As Long, ByVal lpBuffer As LongPtr, ByVal lpFilePart As LongPtr) As Long
Private Declare Function GetFileSize Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpFileSizeHigh As LongPtr) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long

'=========================================================================
' Functions
'=========================================================================

Public Function ReadSourceFile(sFile As String, sText As String) As Boolean
    Dim hFile           As LongPtr
    Dim lSize           As Long
    Dim baBuffer()      As Byte
    Dim lRead           As Long
    Dim bResult         As Boolean

    sText = vbNullString
    hFile = CreateFile(StrPtr(sFile), GENERIC_READ, FILE_SHARE_READ Or FILE_SHARE_WRITE, 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)
    If hFile = INVALID_HANDLE_VALUE Then
        Exit Function
    End If
    lSize = GetFileSize(hFile, 0)
    If lSize > 0 Then
        ReDim baBuffer(0 To lSize - 1) As Byte
        bResult = (ReadFile(hFile, VarPtr(baBuffer(0)), lSize, lRead, 0) <> 0)
        If bResult And lRead > 0 Then
            sText = pvDecodeSource(baBuffer, lRead)
        End If
    Else
        bResult = (lSize = 0)
    End If
    Call CloseHandle(hFile)
    ReadSourceFile = bResult
End Function

'--- a path that is relative to the folder of another file
Public Function CombinePath(sBaseFile As String, sPath As String) As String
    If Left$(sPath, 1) = "\" Or Mid$(sPath, 2, 1) = ":" Then
        CombinePath = sPath
    Else
        CombinePath = Left$(sBaseFile, InStrRev(sBaseFile, "\")) & sPath
    End If
End Function

Public Function GetFullPath(sFile As String) As String
    Dim lSize           As Long

    lSize = GetFullPathName(StrPtr(sFile), 0, 0, 0)
    GetFullPath = String$(lSize, 0)
    lSize = GetFullPathName(StrPtr(sFile), lSize, StrPtr(GetFullPath), 0)
    GetFullPath = Left$(GetFullPath, lSize)
End Function

Public Function DecodeText(ByVal lCodePage As Long, baBuffer() As Byte, ByVal lStart As Long, ByVal lSize As Long) As String
    Dim lChars          As Long
    Dim sText           As String

    If lSize <= 0 Then
        Exit Function
    End If
    lChars = MultiByteToWideChar(lCodePage, 0, VarPtr(baBuffer(lStart)), lSize, 0, 0)
    sText = String$(lChars, 0)
    Call MultiByteToWideChar(lCodePage, 0, VarPtr(baBuffer(lStart)), lSize, StrPtr(sText), lChars)
    DecodeText = sText
End Function

'--- UTF-8 with BOM, or without one if all characters are ASCII
Public Function WriteSourceFile(sFile As String, sText As String) As Boolean
    Dim lStart          As Long
    Dim lSize           As Long
    Dim baBuffer()      As Byte
    Dim hFile           As LongPtr
    Dim lWritten        As Long
    Dim bResult         As Boolean

    lStart = 3
    lSize = WideCharToMultiByte(CP_UTF8, 0, StrPtr(sText), Len(sText), 0, 0, 0, 0)
    If lSize = Len(sText) Then
        lStart = 0
    End If
    ReDim baBuffer(0 To lStart + lSize) As Byte
    If lStart > 0 Then
        baBuffer(0) = &HEF
        baBuffer(1) = &HBB
        baBuffer(2) = &HBF
    End If
    If lSize > 0 Then
        Call WideCharToMultiByte(CP_UTF8, 0, StrPtr(sText), Len(sText), VarPtr(baBuffer(lStart)), lSize, 0, 0)
    End If
    hFile = CreateFile(StrPtr(sFile), GENERIC_WRITE, 0, 0, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0)
    If hFile = INVALID_HANDLE_VALUE Then
        Exit Function
    End If
    lSize = lStart + lSize
    bResult = (WriteFile(hFile, VarPtr(baBuffer(0)), lSize, lWritten, 0) <> 0)
    Call CloseHandle(hFile)
    WriteSourceFile = (bResult And lWritten = lSize)
End Function

Private Function pvDecodeSource(baBuffer() As Byte, ByVal lSize As Long) As String
    If lSize >= 3 Then
        If baBuffer(0) = &HEF And baBuffer(1) = &HBB And baBuffer(2) = &HBF Then
            pvDecodeSource = DecodeText(CP_UTF8, baBuffer, 3, lSize - 3)
            Exit Function
        End If
    End If
    pvDecodeSource = DecodeText(CP_ACP, baBuffer, 0, lSize)
End Function
