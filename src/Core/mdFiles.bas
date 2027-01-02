Attribute VB_Name = "mdFiles"
'=========================================================================
'
' VeryBasic
'
' Reads and writes files through API calls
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
Private Const MAX_PATH                      As Long = 260
'--- for GetFileAttributes
Private Const FILE_ATTRIBUTE_DIRECTORY      As Long = &H10
'--- for MultiByteToWideChar
Private Const CP_ACP                        As Long = 0
Private Const CP_UTF8                       As Long = 65001

Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function CreateDirectory Lib "kernel32" Alias "CreateDirectoryW" (ByVal lpPathName As LongPtr, ByVal lpSecurityAttributes As LongPtr) As Long
Private Declare Function CreateFile Lib "kernel32" Alias "CreateFileW" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function DeleteFile Lib "kernel32" Alias "DeleteFileW" (ByVal lpFileName As LongPtr) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesW" (ByVal lpFileName As LongPtr) As Long
Private Declare Function GetFileAttributesEx Lib "kernel32" Alias "GetFileAttributesExW" (ByVal lpFileName As LongPtr, ByVal fInfoLevelId As Long, lpFileInformation As Long) As Long
Private Declare Function GetFullPathName Lib "kernel32" Alias "GetFullPathNameW" (ByVal lpFileName As LongPtr, ByVal nBufferLength As Long, ByVal lpBuffer As LongPtr, ByVal lpFilePart As LongPtr) As Long
Private Declare Function GetFileSize Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpFileSizeHigh As LongPtr) As Long
Private Declare Function GetTempPath Lib "kernel32" Alias "GetTempPathW" (ByVal nBufferLength As Long, ByVal lpBuffer As LongPtr) As Long
Private Declare Function MoveFile Lib "kernel32" Alias "MoveFileW" (ByVal lpExistingFileName As LongPtr, ByVal lpNewFileName As LongPtr) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function RtlComputeCrc32 Lib "ntdll" (ByVal dwInitial As Long, ByVal lpData As LongPtr, ByVal lSize As Long) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

'--- folders and copies
Public Const STR_LIBRARY_FOLDER         As String = "std\"
Private Const LNG_MAX_COPIES            As Long = 10
'--- UTF-8 mark
Private Const LNG_MARK_SIZE             As Long = 3
Private Const LNG_MARK_FIRST            As Long = &HEF
Private Const LNG_MARK_SECOND           As Long = &HBB
Private Const LNG_MARK_THIRD            As Long = &HBF

'=========================================================================
' Functions
'=========================================================================

Public Function ReadSourceFile(sFile As String, sText As String) As Boolean
    Dim baBuffer()      As Byte

    sText = vbNullString
    If ReadBinaryFile(sFile, baBuffer) Then
        If UBound(baBuffer) >= 0 Then
            sText = pvDecodeSource(baBuffer, UBound(baBuffer) + 1)
        End If
        ReadSourceFile = True
    End If
End Function

'--- an empty file gives an array with an upper bound of -1
Public Function ReadBinaryFile(sFile As String, baBuffer() As Byte) As Boolean
    Dim hFile           As LongPtr
    Dim lSize           As Long
    Dim lRead           As Long

    hFile = CreateFile(StrPtr(sFile), GENERIC_READ, FILE_SHARE_READ Or FILE_SHARE_WRITE, 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)
    If hFile = INVALID_HANDLE_VALUE Then
        Exit Function
    End If
    lSize = GetFileSize(hFile, 0)
    If lSize > 0 Then
        ReDim baBuffer(0 To lSize - 1) As Byte
        ReadBinaryFile = (ReadFile(hFile, VarPtr(baBuffer(0)), lSize, lRead, 0) <> 0 And lRead = lSize)
    Else
        baBuffer = vbNullString
        ReadBinaryFile = (lSize = 0)
    End If
    Call CloseHandle(hFile)
End Function

'--- without an extension. The content decides the name, OwnName is for a file that this process deletes
Public Function GetTemporaryName(baBuffer() As Byte, Optional ByVal OwnName As Boolean) As String
    Dim sFolder         As String

    sFolder = String$(MAX_PATH, 0)
    sFolder = Left$(sFolder, GetTempPath(Len(sFolder), StrPtr(sFolder))) & "VeryBasic\"
    Call CreateDirectory(StrPtr(sFolder), 0)
    GetTemporaryName = sFolder & Hex$(RtlComputeCrc32(0, VarPtr(baBuffer(0)), UBound(baBuffer) + 1)) & "-" & (UBound(baBuffer) + 1)
    If OwnName Then
        GetTemporaryName = GetTemporaryName & "-" & Hex$(GetCurrentProcessId())
    End If
End Function

'--- a file that is already there and has the same content is used again
Public Function SaveTemporaryFile(baBuffer() As Byte, sExtension As String, sFile As String, Optional ByVal OwnName As Boolean) As Boolean
    Dim sName           As String
    Dim lIdx            As Long
    Dim sPartial        As String

    sName = GetTemporaryName(baBuffer, OwnName:=OwnName)
    For lIdx = 0 To LNG_MAX_COPIES - 1
        sFile = sName & IIf(lIdx = 0, vbNullString, "-" & lIdx) & sExtension
        If pvHasContent(sFile, baBuffer) Then
            SaveTemporaryFile = True
            Exit Function
        End If
        '--- another process can need the same file now, so it appears at once with all of its content
        sPartial = sName & "-" & Hex$(GetCurrentProcessId()) & ".tmp"
        If WriteBinaryFile(sPartial, baBuffer, UBound(baBuffer) + 1) Then
            If MoveFile(StrPtr(sPartial), StrPtr(sFile)) <> 0 Then
                SaveTemporaryFile = True
                Exit Function
            End If
            Call DeleteFile(StrPtr(sPartial))
        End If
        If pvHasContent(sFile, baBuffer) Then
            SaveTemporaryFile = True
            Exit Function
        End If
    Next
End Function

Public Sub DeleteTemporaryFile(sFile As String)
    Call DeleteFile(StrPtr(sFile))
End Sub

'--- a file of the standard library, which is not on the disk
Public Function IsLibraryFile(sFile As String) As Boolean
    IsLibraryFile = (LCase$(Left$(sFile, Len(STR_LIBRARY_FOLDER))) = STR_LIBRARY_FOLDER)
End Function

'--- the length is known before the text is made, so nothing is copied twice
Public Function ConcatCollection(oCol As Collection, Optional Separator As String) As String
    Dim lSize           As Long
    Dim vElem           As Variant

    For Each vElem In oCol
        lSize = lSize + Len(vElem) + Len(Separator)
    Next
    If lSize > 0 Then
        ConcatCollection = String$(lSize - Len(Separator), 0)
        lSize = 1
        For Each vElem In oCol
            If lSize <= Len(ConcatCollection) Then
                Mid$(ConcatCollection, lSize, Len(vElem) + Len(Separator)) = vElem & Separator
            End If
            lSize = lSize + Len(vElem) + Len(Separator)
        Next
    End If
End Function

#If STUB = 0 Then
'--- False when there is no such key or number, without an error. A number is a place, so the keys of numbers start with a letter
Public Function SearchCollection(ByVal oCol As Collection, Index As Variant, Optional RetVal As Variant) As Boolean
    Dim pVbCol          As IVbCollection
    Dim vItem           As Variant

    If Not oCol Is Nothing Then
        Set pVbCol = oCol
        If pVbCol.Item(Index, vItem) >= 0 Then
            If IsObject(vItem) Then
                Set RetVal = vItem
            Else
                RetVal = vItem
            End If
            SearchCollection = True
        End If
    End If
End Function
#End If

'--- a path that is relative to the folder of another file
Public Function CombinePath(sBaseFile As String, sPath As String) As String
    Dim sFolder         As String
    Dim sLast           As String

    If Left$(sPath, 1) = "\" Or Mid$(sPath, 2, 1) = ":" Or IsLibraryFile(sPath) Then
        CombinePath = sPath
    Else
        '--- Windows takes both, this is how the file of a command can be written
        sFolder = Replace(sBaseFile, "/", "\")
        sFolder = Left$(sFolder, InStrRev(sFolder, "\"))
        CombinePath = sPath
        Do While Left$(CombinePath, 3) = "..\" And Len(sFolder) > 1
            sLast = Mid$(sFolder, InStrRev(sFolder, "\", Len(sFolder) - 1) + 1)
            If sLast = "..\" Or sLast = ".\" Or sLast = "\" Or Right$(sLast, 2) = ":\" Then
                Exit Do
            End If
            sFolder = Left$(sFolder, Len(sFolder) - Len(sLast))
            CombinePath = Mid$(CombinePath, 4)
        Loop
        CombinePath = sFolder & CombinePath
    End If
End Function

Public Function GetFullPath(sFile As String) As String
    Dim lSize           As Long

    lSize = GetFullPathName(StrPtr(sFile), 0, 0, 0)
    GetFullPath = String$(lSize, 0)
    lSize = GetFullPathName(StrPtr(sFile), lSize, StrPtr(GetFullPath), 0)
    GetFullPath = Left$(GetFullPath, lSize)
End Function

'--- not a folder. All bits are set when there is nothing with this name
Public Function IsFile(sFile As String) As Boolean
    IsFile = ((GetFileAttributes(StrPtr(sFile)) And FILE_ATTRIBUTE_DIRECTORY) = 0)
End Function

'--- changes when something writes the file, empty without a file
Public Function GetFileStamp(sFile As String) As String
    Dim aInfo(0 To 8)   As Long

    If GetFileAttributesEx(StrPtr(sFile), 0, aInfo(0)) <> 0 Then
        '--- the time of the last write and the size
        GetFileStamp = aInfo(5) & " " & aInfo(6) & " " & aInfo(8)
    End If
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

    lStart = LNG_MARK_SIZE
    lSize = WideCharToMultiByte(CP_UTF8, 0, StrPtr(sText), Len(sText), 0, 0, 0, 0)
    If lSize = Len(sText) Then
        lStart = 0
    End If
    ReDim baBuffer(0 To lStart + lSize) As Byte
    If lStart > 0 Then
        baBuffer(0) = LNG_MARK_FIRST
        baBuffer(1) = LNG_MARK_SECOND
        baBuffer(2) = LNG_MARK_THIRD
    End If
    If lSize > 0 Then
        Call WideCharToMultiByte(CP_UTF8, 0, StrPtr(sText), Len(sText), VarPtr(baBuffer(lStart)), lSize, 0, 0)
    End If
    WriteSourceFile = WriteBinaryFile(sFile, baBuffer, lStart + lSize)
End Function

Public Function WriteBinaryFile(sFile As String, baBuffer() As Byte, ByVal lSize As Long) As Boolean
    Dim hFile           As LongPtr
    Dim lWritten        As Long
    Dim bResult         As Boolean

    hFile = CreateFile(StrPtr(sFile), GENERIC_WRITE, 0, 0, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0)
    If hFile = INVALID_HANDLE_VALUE Then
        Exit Function
    End If
    bResult = True
    If lSize > 0 Then
        bResult = (WriteFile(hFile, VarPtr(baBuffer(0)), lSize, lWritten, 0) <> 0)
    End If
    Call CloseHandle(hFile)
    WriteBinaryFile = (bResult And lWritten = lSize)
End Function

Private Function pvDecodeSource(baBuffer() As Byte, ByVal lSize As Long) As String
    If lSize >= LNG_MARK_SIZE Then
        If baBuffer(0) = LNG_MARK_FIRST And baBuffer(1) = LNG_MARK_SECOND And baBuffer(2) = LNG_MARK_THIRD Then
            pvDecodeSource = DecodeText(CP_UTF8, baBuffer, LNG_MARK_SIZE, lSize - LNG_MARK_SIZE)
            Exit Function
        End If
    End If
    pvDecodeSource = DecodeText(CP_ACP, baBuffer, 0, lSize)
End Function

Private Function pvHasContent(sFile As String, baBuffer() As Byte) As Boolean
    Dim baOther()       As Byte

    If ReadBinaryFile(sFile, baOther) Then
        If UBound(baOther) = UBound(baBuffer) Then
            pvHasContent = (InStrB(1, baOther, baBuffer, vbBinaryCompare) = 1)
        End If
    End If
End Function
