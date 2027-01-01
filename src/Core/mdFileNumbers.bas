Attribute VB_Name = "mdFileNumbers"
'=========================================================================
'
' VeryBasic
'
' The file statements: Open, Close, Get, Put, Print #, Input # and others.
' They return an error number instead of raising a VB6 error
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
Private Const OPEN_ALWAYS                   As Long = 4
Private Const FILE_ATTRIBUTE_NORMAL         As Long = &H80
Private Const GENERIC_WRITE                 As Long = &H40000000
Private Const GENERIC_READ                  As Long = &H80000000
Private Const INVALID_HANDLE_VALUE          As Long = -1
'--- errors of Windows
Private Const ERROR_FILE_NOT_FOUND          As Long = 2
Private Const ERROR_PATH_NOT_FOUND          As Long = 3
Private Const ERROR_ACCESS_DENIED           As Long = 5
Private Const ERROR_NOT_SAME_DEVICE         As Long = 17
Private Const ERROR_SHARING_VIOLATION       As Long = 32
Private Const ERROR_LOCK_VIOLATION          As Long = 33
Private Const ERROR_HANDLE_DISK_FULL        As Long = 39
Private Const ERROR_FILE_EXISTS             As Long = 80
Private Const ERROR_DISK_FULL               As Long = 112
Private Const ERROR_INVALID_NAME            As Long = 123
Private Const ERROR_BAD_PATHNAME            As Long = 161
Private Const ERROR_ALREADY_EXISTS          As Long = 183
'--- for SetFilePointer
Private Const FILE_BEGIN                    As Long = 0

Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function CreateFile Lib "kernel32" Alias "CreateFileW" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function GetFileSize Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpFileSizeHigh As LongPtr) As Long
Private Declare Function LockFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal dwFileOffsetLow As Long, ByVal dwFileOffsetHigh As Long, ByVal nNumberOfBytesToLockLow As Long, ByVal nNumberOfBytesToLockHigh As Long) As Long
Private Declare Function MoveFile Lib "kernel32" Alias "MoveFileW" (ByVal lpExistingFileName As LongPtr, ByVal lpNewFileName As LongPtr) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function SetFilePointer Lib "kernel32" (ByVal hFile As LongPtr, ByVal lDistanceToMove As Long, ByVal lpDistanceToMoveHigh As LongPtr, ByVal dwMoveMethod As Long) As Long
Private Declare Function UnlockFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal dwFileOffsetLow As Long, ByVal dwFileOffsetHigh As Long, ByVal nNumberOfBytesToUnlockLow As Long, ByVal nNumberOfBytesToUnlockHigh As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)

'=========================================================================
' Constants and member variables
'=========================================================================

'--- modes
Public Const LNG_MODE_INPUT             As Long = 1
Public Const LNG_MODE_OUTPUT            As Long = 2
Public Const LNG_MODE_RANDOM            As Long = 4
Public Const LNG_MODE_APPEND            As Long = 8
Public Const LNG_MODE_BINARY            As Long = 32
'--- access and locks
Public Const LNG_ACCESS_READ            As Long = 1
Public Const LNG_ACCESS_WRITE           As Long = 2
Private Const LNG_WHOLE_FILE            As Long = &H7FFFFFFF
'--- file numbers
Private Const LNG_MAX_FILES             As Long = 512
Private Const LNG_FIRST_HIGH            As Long = 256
Public Const LNG_FILE_OMITTED           As Long = &H80000000
Private Const LNG_LONG_TEXT             As Long = &HFFFF&
'--- records and buffers
Private Const LNG_DEFAULT_RECORD        As Long = 128
Private Const LNG_MAX_RECORD            As Long = 32767
Private Const LNG_BUFFER_SIZE           As Long = 4096
'--- text
Private Const LNG_END_OF_TEXT           As Long = 26
Private Const LNG_ENGLISH               As Long = &H409
'--- Print
Private Const LNG_PRINT_ZONE            As Long = 14
Private Const LNG_MAX_WIDTH             As Long = 255
Private Const LNG_PRINT_MOVE            As Long = 50000
Private Const LNG_PRINT_COLUMN          As Long = 52000
Private Const LNG_PRINT_SPACES          As Long = 58000
Private Const STR_NUMBER_START          As String = "0123456789+-.&"

'--- files
Private m_aFiles()                  As UcsFileType
Private m_lFiles                    As Long
Private m_lInputFile                As Long
'--- Get and Put
Private m_baData()                  As Byte
Private m_lCapacity                 As Long
Private m_lData                     As Long
Private m_lTaken                    As Long

Private Enum UcsInputKindEnum
    ucsInpNumber
    ucsInpText
    ucsInpAny
End Enum

'--- Position is that of the next byte, from 0. The buffer has a part of the file that is already read
Private Type UcsFileType
    Handle              As LongPtr
    File                As String
    Mode                As Long
    RecordLength        As Long
    Position            As Long
    Column              As Long
    Width               As Long
    IsPastEnd           As Boolean
    Buffer()            As Byte
    BufferStart         As Long
    BufferSize          As Long
End Type

'=========================================================================
' Functions
'=========================================================================

Public Function OpenFile(sFile As String, ByVal lMode As Long, ByVal lAccess As Long, ByVal lLock As Long, ByVal lNumber As Long, ByVal lLength As Long) As UcsErrorEnum
    Dim lIdx            As Long
    Dim uFile           As UcsFileType
    Dim lShare          As Long

    If lNumber < 1 Or lNumber > LNG_MAX_FILES Then
        OpenFile = ucsErrBadFile
        Exit Function
    ElseIf LenB(sFile) = 0 Then
        OpenFile = ucsErrPathAccess
        Exit Function
    ElseIf lLength <> LNG_FILE_OMITTED And (lLength < 1 Or lLength > LNG_MAX_RECORD) Then
        OpenFile = ucsErrInvalidCall
        Exit Function
    End If
    If m_lFiles < lNumber Then
        ReDim Preserve m_aFiles(1 To lNumber) As UcsFileType
        m_lFiles = lNumber
    End If
    uFile.File = GetFullPath(sFile)
    For lIdx = 1 To m_lFiles
        If m_aFiles(lIdx).Handle <> 0 Then
            If lIdx = lNumber Then
                OpenFile = ucsErrFileOpen
                Exit Function
            ElseIf StrComp(m_aFiles(lIdx).File, uFile.File, vbTextCompare) = 0 Then
                If Not pvCanShare(lMode, m_aFiles(lIdx).Mode) Then
                    OpenFile = ucsErrFileOpen
                    Exit Function
                End If
            End If
        End If
    Next
    uFile.Mode = lMode
    uFile.RecordLength = LNG_DEFAULT_RECORD
    If lLength <> LNG_FILE_OMITTED Then
        uFile.RecordLength = lLength
    End If
    lShare = IIf((lLock And LNG_ACCESS_READ) = 0, FILE_SHARE_READ, 0) Or IIf((lLock And LNG_ACCESS_WRITE) = 0, FILE_SHARE_WRITE, 0)
    OpenFile = pvCreateHandle(uFile, lAccess, lShare)
    If OpenFile = ucsErrNone Then
        If lMode = LNG_MODE_APPEND Then
            uFile.Position = GetFileSize(uFile.Handle, 0)
        End If
        m_aFiles(lNumber) = uFile
    End If
End Function

'--- two numbers for one file
Private Function pvCanShare(ByVal lFirst As Long, ByVal lSecond As Long) As Boolean
    If (lFirst And (LNG_MODE_BINARY Or LNG_MODE_RANDOM)) <> 0 Then
        pvCanShare = ((lSecond And (LNG_MODE_BINARY Or LNG_MODE_RANDOM)) <> 0)
    Else
        pvCanShare = (lFirst = LNG_MODE_INPUT And lSecond = LNG_MODE_INPUT)
    End If
End Function

'--- for the functions that cannot work with a file of the program that is open
Public Function IsFileOpen(sFile As String) As Boolean
    Dim lIdx            As Long
    Dim sFull           As String

    If m_lFiles > 0 And LenB(sFile) <> 0 Then
        sFull = GetFullPath(sFile)
        For lIdx = 1 To m_lFiles
            If m_aFiles(lIdx).Handle <> 0 Then
                If StrComp(m_aFiles(lIdx).File, sFull, vbTextCompare) = 0 Then
                    IsFileOpen = True
                    Exit For
                End If
            End If
        Next
    End If
End Function

'--- without Access a file is opened for as much as possible
Private Function pvCreateHandle(uFile As UcsFileType, ByVal lAccess As Long, ByVal lShare As Long) As UcsErrorEnum
    Dim lCreate         As Long
    Dim lError          As Long
    Dim vElem           As Variant

    Select Case uFile.Mode
    Case LNG_MODE_INPUT
        lCreate = OPEN_EXISTING
        lAccess = GENERIC_READ
    Case LNG_MODE_OUTPUT
        lCreate = CREATE_ALWAYS
        lAccess = GENERIC_WRITE
    Case LNG_MODE_APPEND
        lCreate = OPEN_ALWAYS
        lAccess = GENERIC_WRITE
    Case Else
        lCreate = OPEN_ALWAYS
        lAccess = IIf((lAccess And LNG_ACCESS_READ) <> 0, GENERIC_READ, 0) Or IIf((lAccess And LNG_ACCESS_WRITE) <> 0, GENERIC_WRITE, 0)
    End Select
    For Each vElem In Array(GENERIC_READ Or GENERIC_WRITE, GENERIC_WRITE, GENERIC_READ)
        If lAccess <> 0 Then
            vElem = lAccess
        End If
        uFile.Handle = CreateFile(StrPtr(uFile.File), vElem, lShare, 0, lCreate, FILE_ATTRIBUTE_NORMAL, 0)
        If uFile.Handle <> INVALID_HANDLE_VALUE Then
            Exit Function
        End If
        lError = Err.LastDllError
        If lAccess <> 0 Or lError <> ERROR_ACCESS_DENIED Then
            Exit For
        End If
    Next
    uFile.Handle = 0
    pvCreateHandle = pvGetSystemError(lError)
End Function

Private Function pvGetSystemError(ByVal lError As Long) As UcsErrorEnum
    Select Case lError
    Case ERROR_FILE_NOT_FOUND
        pvGetSystemError = ucsErrFileNotFound
    Case ERROR_PATH_NOT_FOUND
        pvGetSystemError = ucsErrPathNotFound
    Case ERROR_ACCESS_DENIED
        pvGetSystemError = ucsErrPathAccess
    Case ERROR_NOT_SAME_DEVICE
        pvGetSystemError = ucsErrOtherDrive
    Case ERROR_SHARING_VIOLATION, ERROR_LOCK_VIOLATION
        pvGetSystemError = ucsErrPermissionDenied
    Case ERROR_FILE_EXISTS, ERROR_ALREADY_EXISTS
        pvGetSystemError = ucsErrFileExists
    Case ERROR_HANDLE_DISK_FULL, ERROR_DISK_FULL
        pvGetSystemError = ucsErrDiskFull
    Case ERROR_INVALID_NAME, ERROR_BAD_PATHNAME
        pvGetSystemError = ucsErrBadFile
    Case Else
        pvGetSystemError = ucsErrDevice
    End Select
End Function

'--- the array has the file numbers, all files if it is empty. A number that is not open is not an error
Public Function CloseFiles(ByVal lpArray As LongPtr) As UcsErrorEnum
    Dim lIdx            As Long
    Dim vNumber         As Variant
    Dim lNumber         As Long

    If CountArrayElements(lpArray) = 0 Then
        CloseAllFiles
        Exit Function
    End If
    For lIdx = 0 To CountArrayElements(lpArray) - 1
        LoadVariant VarPtr(vNumber) \ 4, GetItemAddress(lpArray, lIdx)
        lNumber = vNumber
        If lNumber < 0 Or lNumber > LNG_MAX_FILES Then
            CloseFiles = ucsErrBadFile
            Exit Function
        End If
        pvCloseFile lNumber
    Next
End Function

Public Sub CloseAllFiles()
    Dim lIdx            As Long

    For lIdx = 1 To m_lFiles
        pvCloseFile lIdx
    Next
End Sub

Private Sub pvCloseFile(ByVal lNumber As Long)
    Dim uEmpty          As UcsFileType

    If pvCheckFile(lNumber) = ucsErrNone Then
        Call CloseHandle(m_aFiles(lNumber).Handle)
        m_aFiles(lNumber) = uEmpty
    End If
End Sub

Public Function RenameFile(sFrom As String, sTo As String) As UcsErrorEnum
    If IsFileOpen(sFrom) Then
        RenameFile = ucsErrFileOpen
    ElseIf MoveFile(StrPtr(sFrom), StrPtr(sTo)) = 0 Then
        RenameFile = pvGetSystemError(Err.LastDllError)
        If RenameFile = ucsErrPermissionDenied Then
            RenameFile = ucsErrPathAccess
        End If
    End If
End Function

'--- the range is 0 for numbers up to 255, 1 for those above
Public Function GetFreeFile(ByVal lRange As Long, lResult As Long) As UcsErrorEnum
    Dim lIdx            As Long

    If lRange <> 0 And lRange <> 1 Then
        GetFreeFile = ucsErrInvalidCall
        Exit Function
    End If
    For lIdx = IIf(lRange = 0, 1, LNG_FIRST_HIGH) To IIf(lRange = 0, LNG_FIRST_HIGH - 1, LNG_MAX_FILES)
        If pvCheckFile(lIdx) <> ucsErrNone Then
            lResult = lIdx
            Exit Function
        End If
    Next
    GetFreeFile = ucsErrTooManyFiles
End Function

'--- EOF, LOF, Loc, Seek and FileAttr
Public Function GetFileState(ByVal eBuiltin As UcsBuiltinEnum, ByVal lNumber As Long, ByVal lAttribute As Long, lResult As Long) As UcsErrorEnum
    GetFileState = pvCheckFile(lNumber)
    If GetFileState <> ucsErrNone Then
        Exit Function
    End If
    With m_aFiles(lNumber)
        Select Case eBuiltin
        Case ucsBltEOF
            Select Case .Mode
            Case LNG_MODE_INPUT
                lResult = (pvPeekByte(lNumber) < 0)
            Case LNG_MODE_BINARY, LNG_MODE_RANDOM
                lResult = .IsPastEnd
            Case Else
                lResult = True
            End Select
        Case ucsBltLOF
            lResult = GetFileSize(.Handle, 0)
        Case ucsBltLoc
            Select Case .Mode
            Case LNG_MODE_BINARY
                lResult = .Position
            Case LNG_MODE_RANDOM
                lResult = .Position \ .RecordLength
            Case Else
                lResult = (.Position + LNG_DEFAULT_RECORD - 1) \ LNG_DEFAULT_RECORD
            End Select
        Case ucsBltSeek
            lResult = .Position + 1
            If .Mode = LNG_MODE_RANDOM Then
                lResult = .Position \ .RecordLength + 1
            End If
        Case Else
            lResult = .Mode
            If lAttribute = 2 Then
                lResult = CLng(.Handle)
            ElseIf lAttribute <> 1 Then
                GetFileState = ucsErrInvalidCall
            End If
        End Select
    End With
End Function

Private Function pvCheckFile(ByVal lNumber As Long) As UcsErrorEnum
    pvCheckFile = ucsErrBadFile
    If lNumber >= 1 And lNumber <= m_lFiles Then
        If m_aFiles(lNumber).Handle <> 0 Then
            pvCheckFile = ucsErrNone
        End If
    End If
End Function

Private Function pvCheckMode(ByVal lNumber As Long, ByVal lModes As Long) As UcsErrorEnum
    pvCheckMode = pvCheckFile(lNumber)
    If pvCheckMode = ucsErrNone Then
        If (m_aFiles(lNumber).Mode And lModes) = 0 Then
            pvCheckMode = ucsErrBadFileMode
        End If
    End If
End Function

'--- the position is a record or a byte, from 1
Public Function SeekFile(ByVal lNumber As Long, ByVal lPosition As Long) As UcsErrorEnum
    SeekFile = pvCheckFile(lNumber)
    If SeekFile = ucsErrNone Then
        If lPosition < 1 Then
            SeekFile = ucsErrBadRecord
            Exit Function
        End If
        With m_aFiles(lNumber)
            .Position = lPosition - 1
            If .Mode = LNG_MODE_RANDOM Then
                .Position = (lPosition - 1) * .RecordLength
            End If
            .IsPastEnd = False
        End With
    End If
End Function

'--- the first and the last record or byte, both left out for the whole file
Public Function LockRange(ByVal lNumber As Long, ByVal bLock As Boolean, ByVal lFirst As Long, ByVal lLast As Long) As UcsErrorEnum
    Dim lStart          As Long
    Dim lSize           As Long
    Dim lUnit           As Long

    LockRange = pvCheckFile(lNumber)
    If LockRange <> ucsErrNone Then
        Exit Function
    End If
    lSize = LNG_WHOLE_FILE
    With m_aFiles(lNumber)
        If lFirst <> LNG_FILE_OMITTED And (.Mode And (LNG_MODE_BINARY Or LNG_MODE_RANDOM)) <> 0 Then
            If lLast = LNG_FILE_OMITTED Then
                lLast = lFirst
            End If
            If lFirst < 1 Or lLast < lFirst Then
                LockRange = ucsErrBadRecord
                Exit Function
            End If
            lUnit = IIf(.Mode = LNG_MODE_RANDOM, .RecordLength, 1)
            lStart = (lFirst - 1) * lUnit
            lSize = (lLast - lFirst + 1) * lUnit
        End If
        If bLock Then
            If LockFile(.Handle, lStart, 0, lSize, 0) = 0 Then
                LockRange = ucsErrPermissionDenied
            End If
        ElseIf UnlockFile(.Handle, lStart, 0, lSize, 0) = 0 Then
            LockRange = ucsErrPermissionDenied
        End If
    End With
End Function

'--- text

Public Function PrintText(ByVal lNumber As Long, sText As String) As UcsErrorEnum
    Dim sBytes          As String

    PrintText = pvCheckMode(lNumber, LNG_MODE_OUTPUT Or LNG_MODE_APPEND)
    If PrintText = ucsErrNone Then
        sBytes = StrConv(sText, vbFromUnicode)
        PrintText = pvWriteBlock(lNumber, StrPtr(sBytes), LenB(sBytes))
        With m_aFiles(lNumber)
            If InStrRev(sText, vbLf) > 0 Then
                .Column = Len(sText) - InStrRev(sText, vbLf)
            Else
                .Column = .Column + Len(sText)
            End If
        End With
    End If
End Function

'--- Width #, 0 is for lines without a limit
Public Function SetPrintWidth(ByVal lNumber As Long, ByVal lWidth As Long) As UcsErrorEnum
    SetPrintWidth = pvCheckFile(lNumber)
    If SetPrintWidth = ucsErrNone Then
        If lWidth < 0 Or lWidth > LNG_MAX_WIDTH Then
            SetPrintWidth = ucsErrInvalidCall
        Else
            m_aFiles(lNumber).Width = lWidth
        End If
    End If
End Function

Public Function GetPrintWidth(ByVal lNumber As Long) As Long
    If pvCheckFile(lNumber) = ucsErrNone Then
        GetPrintWidth = m_aFiles(lNumber).Width
    End If
End Function

'--- what Tab and Spc give to Print: a value of CVErr that no error has. Without a column it is the next zone
Public Function MakePrintColumn(ByVal lColumn As Long) As Variant
    If lColumn = &H80000000 Then
        MakePrintColumn = CVErr(LNG_PRINT_MOVE)
    Else
        MakePrintColumn = CVErr(LNG_PRINT_COLUMN + pvLimit(lColumn, 1, LNG_PRINT_SPACES - LNG_PRINT_COLUMN - 1))
    End If
End Function

Public Function MakePrintSpaces(ByVal lCount As Long) As Variant
    MakePrintSpaces = CVErr(LNG_PRINT_SPACES + pvLimit(lCount, 0, &HFFFF& - LNG_PRINT_SPACES))
End Function

Private Function pvLimit(ByVal lValue As Long, ByVal lFirst As Long, ByVal lLast As Long) As Long
    pvLimit = lValue
    If lValue < lFirst Then
        pvLimit = lFirst
    ElseIf lValue > lLast Then
        pvLimit = lLast
    End If
End Function

Public Function IsPrintMove(ByVal lError As Long) As Boolean
    IsPrintMove = (lError >= LNG_PRINT_MOVE And lError <= &HFFFF&)
End Function

'--- adds an item to the text of Print. It goes to the next line if this one is too short, lColumn is where the text starts
Public Sub AddPrintItem(sText As String, sItem As String, ByVal lColumn As Long, ByVal lWidth As Long)
    Dim lSize           As Long

    If lWidth > 0 Then
        lSize = InStr(sItem, vbCr) - 1
        If lSize < 0 Then
            lSize = Len(sItem)
        End If
        If pvGetPlace(sText, lColumn) > 0 And pvGetPlace(sText, lColumn) + lSize > lWidth Then
            sText = sText & vbCrLf
        End If
    End If
    sText = sText & sItem
End Sub

'--- a comma has the number 0
Public Sub AddPrintMove(sText As String, ByVal lError As Long, ByVal lColumn As Long, ByVal lWidth As Long)
    Dim lPlace          As Long
    Dim lCount          As Long

    lPlace = pvGetPlace(sText, lColumn)
    If lError >= LNG_PRINT_SPACES Then
        lCount = lError - LNG_PRINT_SPACES
        If lWidth > 0 Then
            lCount = lCount Mod lWidth
            If lPlace + lCount > lWidth Then
                sText = sText & vbCrLf
                lCount = lCount - (lWidth - lPlace)
            End If
        End If
    ElseIf lError >= LNG_PRINT_COLUMN Then
        lCount = lError - LNG_PRINT_COLUMN
        If lWidth > 0 And lCount > lWidth Then
            lCount = lCount Mod lWidth
        End If
        lCount = lCount - 1
        If lCount < 0 Then
            lCount = 0
        End If
        If lPlace > lCount Then
            sText = sText & vbCrLf
        Else
            lCount = lCount - lPlace
        End If
    Else
        lCount = LNG_PRINT_ZONE - lPlace Mod LNG_PRINT_ZONE
        If lWidth > 0 And lPlace > 0 And lPlace + lCount + LNG_PRINT_ZONE > lWidth Then
            '--- there is no place for one more zone
            sText = sText & vbCrLf
            lCount = 0
        End If
    End If
    sText = sText & Space$(lCount)
End Sub

Private Function pvGetPlace(sText As String, ByVal lColumn As Long) As Long
    pvGetPlace = lColumn + Len(sText)
    If InStrRev(sText, vbLf) > 0 Then
        pvGetPlace = Len(sText) - InStrRev(sText, vbLf)
    End If
End Function

Public Function GetPrintColumn(ByVal lNumber As Long) As Long
    If pvCheckFile(lNumber) = ucsErrNone Then
        GetPrintColumn = m_aFiles(lNumber).Column
    End If
End Function

'--- the items of Write #, in the form that Input # reads back
Public Function FormatWrite(ByVal lpArray As LongPtr, ByVal bNewLine As Boolean) As String
    Dim lIdx            As Long

    For lIdx = 0 To CountArrayElements(lpArray) - 1
        FormatWrite = FormatWrite & IIf(lIdx > 0, ",", vbNullString) & pvFormatWriteItem(GetItemAddress(lpArray, lIdx) \ 4)
    Next
    FormatWrite = FormatWrite & IIf(bNewLine, vbCrLf, ",")
End Function

Private Function pvFormatWriteItem(ByVal lItem As LongPtr) As String
    Dim vItem           As Variant

    LoadVariant VarPtr(vItem) \ 4, lItem * 4
    Select Case VarType(vItem)
    Case vbEmpty
        pvFormatWriteItem = vbNullString
    Case vbNull
        pvFormatWriteItem = "#NULL#"
    Case vbBoolean
        pvFormatWriteItem = IIf(vItem, "#TRUE#", "#FALSE#")
    Case vbDate
        pvFormatWriteItem = "#" & Format$(vItem, IIf(Int(CDbl(vItem)) = CDbl(vItem), "yyyy\-mm\-dd", "yyyy\-mm\-dd hh\:nn\:ss")) & "#"
    Case vbError
        pvFormatWriteItem = "#ERROR " & (g_uMem.Longs(lItem + LNG_VARIANT_DATA) And &HFFFF&) & "#"
    Case vbString
        pvFormatWriteItem = """" & Replace(vItem, """", """""") & """"
    Case Else
        pvFormatWriteItem = Trim$(Str$(vItem))
    End Select
End Function

'--- Line Input #, a line ends with CR or CR LF
Public Function ReadTextLine(ByVal lNumber As Long, sResult As String) As UcsErrorEnum
    Dim lByte           As Long

    ReadTextLine = pvStartInput(lNumber)
    If ReadTextLine <> ucsErrNone Then
        Exit Function
    End If
    m_lData = 0
    Do
        lByte = pvTakeByte(lNumber)
        If lByte = ucsChrReturn Then
            If pvPeekByte(lNumber) = ucsChrLineFeed Then
                lByte = pvTakeByte(lNumber)
            End If
            Exit Do
        ElseIf lByte < 0 Then
            Exit Do
        End If
        pvAddByte lByte
    Loop
    sResult = pvTakeText()
End Function

'--- Input() and InputB()
Public Function ReadCharacters(ByVal lNumber As Long, ByVal lCount As Long, ByVal bBytes As Boolean, sResult As String) As UcsErrorEnum
    ReadCharacters = pvCheckMode(lNumber, LNG_MODE_INPUT Or LNG_MODE_BINARY)
    If ReadCharacters <> ucsErrNone Then
        Exit Function
    ElseIf lCount < 0 Then
        ReadCharacters = ucsErrInvalidCall
        Exit Function
    End If
    pvPrepareData lCount
    m_lData = pvReadBlock(lNumber, VarPtr(m_baData(0)), lCount)
    If m_lData < lCount Then
        m_aFiles(lNumber).IsPastEnd = True
        ReadCharacters = ucsErrPastEndOfFile
    ElseIf bBytes Then
        sResult = pvTakeBytes()
    Else
        sResult = pvTakeText()
    End If
End Function

'--- the next item for Input #, lNumber is 0 for those after the first one of a statement
Public Function ReadItem(ByVal lNumber As Long, ByVal lKind As Long, vResult As Variant) As UcsErrorEnum
    Dim lByte           As Long
    Dim bQuoted         As Boolean
    Dim sText           As String

    If lNumber <> 0 Then
        m_lInputFile = lNumber
    End If
    lNumber = m_lInputFile
    ReadItem = pvStartInput(lNumber)
    If ReadItem <> ucsErrNone Then
        Exit Function
    End If
    Do While pvIsBlank(pvPeekByte(lNumber), lKind)
        lByte = pvTakeByte(lNumber)
    Loop
    m_lData = 0
    If pvPeekByte(lNumber) = ucsChrQuote Then
        bQuoted = True
        lByte = pvTakeByte(lNumber)
        Do
            lByte = pvTakeByte(lNumber)
            If lByte = ucsChrQuote Or lByte < 0 Then
                Exit Do
            End If
            pvAddByte lByte
        Loop
        sText = pvTakeText()
        Do While pvIsBlank(pvPeekByte(lNumber), ucsInpText)
            lByte = pvTakeByte(lNumber)
        Loop
        pvSkipDelimiter lNumber
    Else
        Do
            lByte = pvPeekByte(lNumber)
            If lByte < 0 Or lByte = ucsChrComma Or lByte = ucsChrReturn Or (lByte = ucsChrSpace And pvCanSplit(lKind)) Then
                Exit Do
            End If
            pvAddByte pvTakeByte(lNumber)
        Loop
        sText = pvTakeText()
        Do While lKind <> ucsInpText And pvPeekByte(lNumber) = ucsChrSpace
            lByte = pvTakeByte(lNumber)
        Loop
        pvSkipDelimiter lNumber
    End If
    vResult = IIf(bQuoted, sText, RTrim$(sText))
    If lKind <> ucsInpText And Not bQuoted Then
        vResult = pvParseItem(RTrim$(sText), lKind = ucsInpNumber)
    ElseIf lKind = ucsInpNumber Then
        vResult = Val(sText)
    End If
End Function

'--- numbers can be separated with spaces. A date, an error and a text have spaces inside
Private Function pvCanSplit(ByVal lKind As Long) As Boolean
    If m_lData = 0 Then
        Exit Function
    ElseIf lKind = ucsInpNumber Then
        pvCanSplit = (m_baData(0) <> ucsChrHash)
    ElseIf lKind = ucsInpAny Then
        pvCanSplit = (InStr(STR_NUMBER_START, Chr$(m_baData(0))) > 0)
    End If
End Function

Private Sub pvSkipDelimiter(ByVal lNumber As Long)
    Dim lByte           As Long

    Select Case pvPeekByte(lNumber)
    Case ucsChrComma
        lByte = pvTakeByte(lNumber)
    Case ucsChrReturn
        lByte = pvTakeByte(lNumber)
        If pvPeekByte(lNumber) = ucsChrLineFeed Then
            lByte = pvTakeByte(lNumber)
        End If
    End Select
End Sub

Private Function pvIsBlank(ByVal lByte As Long, ByVal lKind As Long) As Boolean
    pvIsBlank = (lByte = ucsChrSpace Or lByte = ucsChrTab Or (lKind <> ucsInpText And lByte = ucsChrLineFeed))
End Function

Private Function pvParseItem(sText As String, ByVal bNumber As Boolean) As Variant
    Dim dValue          As Date

    Select Case UCase$(sText)
    Case "#TRUE#"
        pvParseItem = True
        Exit Function
    Case "#FALSE#"
        pvParseItem = False
        Exit Function
    Case "#NULL#"
        pvParseItem = Null
        Exit Function
    Case vbNullString
        If bNumber Then
            pvParseItem = 0
        End If
        Exit Function
    End Select
    If UCase$(Left$(sText, 7)) = "#ERROR " Then
        pvParseItem = CVErr(Val(Mid$(sText, 8)))
    ElseIf Left$(sText, 1) = "#" Then
        If ParseDate(Replace(sText, "#", vbNullString), LNG_ENGLISH, dValue) = ucsErrNone Then
            pvParseItem = dValue
        ElseIf bNumber Then
            pvParseItem = 0
        Else
            pvParseItem = sText
        End If
    ElseIf bNumber Then
        pvParseItem = Val(sText)
    ElseIf InStr(STR_NUMBER_START, Left$(sText, 1)) > 0 Then
        pvParseItem = pvGetSmallest(sText)
    Else
        pvParseItem = sText
    End If
End Function

'--- a Variant gets the smallest type that has the value
Private Function pvGetSmallest(sText As String) As Variant
    Dim dblValue        As Double
    Dim lDot            As Long
    Dim sDigits         As String
    Dim lPlaces         As Long
    Dim vScale          As Variant

    dblValue = Val(sText)
    pvGetSmallest = dblValue
    lDot = InStr(sText, ".")
    If lDot > 0 Then
        Do While Mid$(sText, lDot + 1 + lPlaces, 1) Like "#"
            lPlaces = lPlaces + 1
        Loop
        sDigits = Left$(sText, lDot - 1) & Mid$(sText, lDot + 1, lPlaces)
        Do While lPlaces > 0 And Right$(sDigits, 1) = "0"
            sDigits = Left$(sDigits, Len(sDigits) - 1)
            lPlaces = lPlaces - 1
        Loop
    Else
        sDigits = sText
    End If
    If dblValue = Int(dblValue) And Abs(dblValue) <= 2147483647 And pvIsPlainNumber(sText) Then
        pvGetSmallest = CLng(dblValue)
        If dblValue >= -32768 And dblValue <= 32767 Then
            pvGetSmallest = CInt(dblValue)
        End If
    ElseIf Not pvIsPlainNumber(sText) Or Not pvIsPlainNumber(sDigits) Or Len(sDigits) > 28 Then
        '--- it has an exponent or too many digits
    ElseIf lPlaces > 0 And lPlaces <= 4 And Abs(dblValue) < 900000000000000# Then
        pvGetSmallest = CCur(dblValue)
    ElseIf lPlaces > 0 Or Len(sDigits) > 15 Then
        vScale = CDec("1" & String$(lPlaces, "0"))
        pvGetSmallest = CDec(sDigits) / vScale
    End If
End Function

Private Function pvIsPlainNumber(sText As String) As Boolean
    pvIsPlainNumber = Not (UCase$(sText) Like "*#[ED]*")
End Function
Private Function pvStartInput(ByVal lNumber As Long) As UcsErrorEnum
    pvStartInput = pvCheckMode(lNumber, LNG_MODE_INPUT Or LNG_MODE_BINARY)
    If pvStartInput = ucsErrNone Then
        If pvPeekByte(lNumber) < 0 Then
            m_aFiles(lNumber).IsPastEnd = True
            pvStartInput = ucsErrPastEndOfFile
        End If
    End If
End Function

'--- -1 at the end of the file, for text also at its end mark
Private Function pvPeekByte(ByVal lNumber As Long) As Long
    pvPeekByte = -1
    If pvFillBuffer(lNumber) Then
        With m_aFiles(lNumber)
            pvPeekByte = .Buffer(.Position - .BufferStart)
            If pvPeekByte = LNG_END_OF_TEXT And .Mode = LNG_MODE_INPUT Then
                pvPeekByte = -1
            End If
        End With
    End If
End Function

Private Function pvTakeByte(ByVal lNumber As Long) As Long
    pvTakeByte = pvPeekByte(lNumber)
    If pvTakeByte >= 0 Then
        m_aFiles(lNumber).Position = m_aFiles(lNumber).Position + 1
    End If
End Function

Private Sub pvAddByte(ByVal lByte As Long)
    pvPrepareData m_lData + 1
    m_baData(m_lData) = lByte
    m_lData = m_lData + 1
End Sub

Private Function pvTakeText() As String
    pvTakeText = StrConv(pvTakeBytes(), vbUnicode)
End Function

Private Function pvTakeBytes() As String
    Dim sBytes          As String

    If m_lData > 0 Then
        sBytes = StrConv(String$(m_lData, 65), vbFromUnicode)
        Call CopyMemory(StrPtr(sBytes), VarPtr(m_baData(0)), m_lData)
    End If
    m_lData = 0
    pvTakeBytes = sBytes
End Function

'--- Get and Put

'--- writes the value of a type, which can be anything but an object
Public Function PutValue(ByVal lNumber As Long, ByVal lRecord As Long, ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr) As UcsErrorEnum
    PutValue = pvStartRecord(lNumber, lRecord)
    If PutValue <> ucsErrNone Then
        Exit Function
    End If
    m_lData = 0
    PutValue = pvCollectVariable(eType, lpValue, m_aFiles(lNumber).Mode = LNG_MODE_RANDOM)
    If PutValue <> ucsErrNone Then
        Exit Function
    End If
    With m_aFiles(lNumber)
        lRecord = .Position + .RecordLength
        If .Mode = LNG_MODE_RANDOM And m_lData > .RecordLength Then
            PutValue = ucsErrBadLength
            Exit Function
        End If
        pvPrepareData 1
        PutValue = pvWriteBlock(lNumber, VarPtr(m_baData(0)), m_lData)
        If .Mode = LNG_MODE_RANDOM Then
            .Position = lRecord
        End If
        .IsPastEnd = False
    End With
End Function

Public Function GetValue(ByVal lNumber As Long, ByVal lRecord As Long, ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr) As UcsErrorEnum
    GetValue = pvStartRecord(lNumber, lRecord)
    If GetValue <> ucsErrNone Then
        Exit Function
    End If
    m_lTaken = 0
    With m_aFiles(lNumber)
        lRecord = .Position + .RecordLength
        .IsPastEnd = False
        GetValue = pvReadVariable(lNumber, eType, lpValue, .Mode = LNG_MODE_RANDOM)
        If .Mode = LNG_MODE_RANDOM Then
            .Position = lRecord
        End If
    End With
End Function

Private Function pvStartRecord(ByVal lNumber As Long, ByVal lRecord As Long) As UcsErrorEnum
    pvStartRecord = pvCheckMode(lNumber, LNG_MODE_BINARY Or LNG_MODE_RANDOM)
    If pvStartRecord = ucsErrNone And lRecord <> LNG_FILE_OMITTED Then
        pvStartRecord = SeekFile(lNumber, lRecord)
    End If
End Function

'--- the array of a variable is somewhere else, that of a UDT is in place
Private Function pvCollectVariable(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, ByVal bDescribed As Boolean) As UcsErrorEnum
    If GetTypeKind(g_aTypes, eType) = ucsKndArray Then
        pvCollectVariable = pvCollectArray(g_uMem.Pointers(lpValue \ 4), bDescribed And g_aTypes(eType).DimCount = 0)
    Else
        pvCollectVariable = pvCollectValue(eType, lpValue, bDescribed)
    End If
End Function

Private Function pvCollectArray(ByVal lpArray As LongPtr, ByVal bBounds As Boolean) As UcsErrorEnum
    Dim lDims           As Long
    Dim lIdx            As Long

    If bBounds Then
        If lpArray <> 0 Then
            lDims = g_uMem.Ints(lpArray \ 2)
        End If
        pvCollectBytes VarPtr(lDims), 2
        For lIdx = 0 To lDims - 1
            pvCollectBytes lpArray + (ucsArpCount + 2 * lIdx) * 4, 8
        Next
    End If
    If lpArray <> 0 Then
        pvCollectArray = pvCollectItems(GetElementType(lpArray), GetItemAddress(lpArray, 0), CountArrayElements(lpArray))
    End If
End Function

Private Function pvCollectItems(ByVal eElement As UcsDataTypeEnum, ByVal lpData As LongPtr, ByVal lCount As Long) As UcsErrorEnum
    Dim lSize           As Long
    Dim lIdx            As Long

    lSize = GetTypeSize(g_aTypes, eElement)
    If pvIsPlain(eElement) Then
        pvCollectBytes lpData, lCount * lSize
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        pvCollectItems = pvCollectValue(eElement, lpData + lIdx * lSize, True)
        If pvCollectItems <> ucsErrNone Then
            Exit For
        End If
    Next
End Function

'--- the bytes in the file are those in memory
Private Function pvIsPlain(ByVal eType As UcsDataTypeEnum) As Boolean
    pvIsPlain = (eType < LNG_TYPE_FIRST And eType <> ucsTypStr And eType <> ucsTypVar And eType <> ucsTypObj)
End Function

Private Function pvCollectValue(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, ByVal bDescribed As Boolean) As UcsErrorEnum
    Dim lIdx            As Long

    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndNone
        If eType = ucsTypStr Then
            pvCollectText g_uMem.Strings(lpValue \ 4), bDescribed
        ElseIf eType = ucsTypVar Then
            pvCollectValue = pvCollectVariant(lpValue)
        ElseIf eType = ucsTypObj Then
            pvCollectValue = ucsErrTypeMismatch
        Else
            pvCollectBytes lpValue, GetTypeSize(g_aTypes, eType)
        End If
    Case ucsKndFixedString
        pvCollectText GetFixedString(eType, lpValue), False
    Case ucsKndRecord
        For lIdx = 1 To g_aTypes(eType).FieldCount
            With g_aTypes(eType).Fields(lIdx)
                pvCollectValue = pvCollectValue(.DataType, lpValue + .Offset, True)
            End With
            If pvCollectValue <> ucsErrNone Then
                Exit For
            End If
        Next
    Case ucsKndArray
        If g_aTypes(eType).DimCount = 0 Then
            pvCollectValue = pvCollectArray(g_uMem.Pointers(lpValue \ 4), True)
        Else
            pvCollectValue = pvCollectItems(g_aTypes(eType).ElementType, lpValue, CountElements(g_aTypes, eType))
        End If
    Case Else
        pvCollectValue = ucsErrTypeMismatch
    End Select
End Function

'--- the type comes first
Private Function pvCollectVariant(ByVal lpValue As LongPtr) As UcsErrorEnum
    Dim vValue          As Variant
    Dim nKind           As Integer

    LoadVariant VarPtr(vValue) \ 4, lpValue
    nKind = VarType(vValue)
    Select Case nKind
    Case vbEmpty, vbNull
        pvCollectBytes VarPtr(nKind), 2
    Case vbString
        pvCollectBytes VarPtr(nKind), 2
        pvCollectText CStr(vValue), True
    Case vbByte
        pvCollectBytes VarPtr(nKind), 2
        pvCollectBytes VarPtr(vValue) + LNG_VARIANT_DATA * 4, 1
    Case vbBoolean, vbInteger
        pvCollectBytes VarPtr(nKind), 2
        pvCollectBytes VarPtr(vValue) + LNG_VARIANT_DATA * 4, 2
    Case vbLong, vbSingle, vbError
        pvCollectBytes VarPtr(nKind), 2
        pvCollectBytes VarPtr(vValue) + LNG_VARIANT_DATA * 4, 4
    Case vbDouble, vbCurrency, vbDate
        pvCollectBytes VarPtr(nKind), 2
        pvCollectBytes VarPtr(vValue) + LNG_VARIANT_DATA * 4, 8
    Case vbDecimal
        pvCollectBytes VarPtr(nKind), 2
        pvCollectBytes VarPtr(vValue) + 2, 14
    Case Else
        pvCollectVariant = ucsErrTypeMismatch
    End Select
End Function

Private Sub pvCollectText(sText As String, ByVal bDescribed As Boolean)
    Dim sBytes          As String
    Dim lSize           As Long
    Dim lMark           As Long

    sBytes = StrConv(sText, vbFromUnicode)
    lSize = LenB(sBytes)
    If bDescribed And lSize < LNG_LONG_TEXT Then
        pvCollectBytes VarPtr(lSize), 2
    ElseIf bDescribed Then
        lMark = LNG_LONG_TEXT
        pvCollectBytes VarPtr(lMark), 2
        pvCollectBytes VarPtr(lSize), 4
    End If
    pvCollectBytes StrPtr(sBytes), lSize
End Sub

Private Sub pvCollectBytes(ByVal lpData As LongPtr, ByVal lSize As Long)
    If lSize > 0 Then
        pvPrepareData m_lData + lSize
        Call CopyMemory(VarPtr(m_baData(m_lData)), lpData, lSize)
        m_lData = m_lData + lSize
    End If
End Sub

Private Function pvReadVariable(ByVal lNumber As Long, ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, ByVal bDescribed As Boolean) As UcsErrorEnum
    If GetTypeKind(g_aTypes, eType) = ucsKndArray Then
        pvReadVariable = pvReadArray(lNumber, eType, lpValue, bDescribed And g_aTypes(eType).DimCount = 0)
    Else
        pvReadVariable = pvReadValue(lNumber, eType, lpValue, bDescribed)
    End If
End Function

'--- with a description of the bounds the array is created again
Private Function pvReadArray(ByVal lNumber As Long, ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, ByVal bBounds As Boolean) As UcsErrorEnum
    Dim lDims           As Long
    Dim aHeader()       As Long
    Dim aBounds()       As Long
    Dim lIdx            As Long
    Dim lpArray         As LongPtr

    If bBounds Then
        pvReadArray = pvReadBytes(lNumber, VarPtr(lDims), 2)
        If pvReadArray <> ucsErrNone Then
            Exit Function
        ElseIf lDims > 60 Then
            pvReadArray = ucsErrSubscript
            Exit Function
        End If
        EraseArray eType, lpValue
        If lDims = 0 Then
            Exit Function
        End If
        ReDim aHeader(0 To 2 * lDims - 1) As Long
        pvReadArray = pvReadBytes(lNumber, VarPtr(aHeader(0)), 8 * lDims)
        If pvReadArray <> ucsErrNone Then
            Exit Function
        End If
        '--- the description starts with the last dimension
        ReDim aBounds(0 To 2 * lDims - 1) As Long
        For lIdx = 0 To lDims - 1
            If aHeader(2 * lIdx) < 1 Or aHeader(2 * lIdx) > LNG_WHOLE_FILE - Abs(CDbl(aHeader(2 * lIdx + 1))) Then
                pvReadArray = ucsErrSubscript
                Exit Function
            End If
            aBounds(2 * (lDims - 1 - lIdx)) = aHeader(2 * lIdx + 1)
            aBounds(2 * (lDims - 1 - lIdx) + 1) = aHeader(2 * lIdx + 1) + aHeader(2 * lIdx) - 1
        Next
        pvReadArray = CreateArray(g_aTypes(eType).ElementType, aBounds, lDims, lpArray)
        If pvReadArray <> ucsErrNone Then
            Exit Function
        End If
        g_uMem.Pointers(lpValue \ 4) = lpArray
    End If
    lpArray = g_uMem.Pointers(lpValue \ 4)
    If lpArray <> 0 Then
        pvReadArray = pvReadItems(lNumber, GetElementType(lpArray), GetItemAddress(lpArray, 0), CountArrayElements(lpArray))
    End If
End Function

Private Function pvReadItems(ByVal lNumber As Long, ByVal eElement As UcsDataTypeEnum, ByVal lpData As LongPtr, ByVal lCount As Long) As UcsErrorEnum
    Dim lSize           As Long
    Dim lIdx            As Long

    lSize = GetTypeSize(g_aTypes, eElement)
    If pvIsPlain(eElement) Then
        pvReadItems = pvReadBytes(lNumber, lpData, lCount * lSize)
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        pvReadItems = pvReadValue(lNumber, eElement, lpData + lIdx * lSize, True)
        If pvReadItems <> ucsErrNone Then
            Exit For
        End If
    Next
End Function

Private Function pvReadValue(ByVal lNumber As Long, ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, ByVal bDescribed As Boolean) As UcsErrorEnum
    Dim sText           As String
    Dim lIdx            As Long

    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndNone
        If eType = ucsTypStr Then
            sText = g_uMem.Strings(lpValue \ 4)
            pvReadValue = pvReadText(lNumber, bDescribed, sText)
            If pvReadValue = ucsErrNone Then
                g_uMem.Strings(lpValue \ 4) = sText
            End If
        ElseIf eType = ucsTypVar Then
            pvReadValue = pvReadVariant(lNumber, lpValue)
        ElseIf eType = ucsTypObj Then
            pvReadValue = ucsErrTypeMismatch
        Else
            pvReadValue = pvReadBytes(lNumber, lpValue, GetTypeSize(g_aTypes, eType))
        End If
    Case ucsKndFixedString
        sText = String$(g_aTypes(eType).Length, 0)
        pvReadValue = pvReadText(lNumber, False, sText)
        If pvReadValue = ucsErrNone Then
            SetFixedString eType, lpValue, sText
        End If
    Case ucsKndRecord
        For lIdx = 1 To g_aTypes(eType).FieldCount
            With g_aTypes(eType).Fields(lIdx)
                pvReadValue = pvReadValue(lNumber, .DataType, lpValue + .Offset, True)
            End With
            If pvReadValue <> ucsErrNone Then
                Exit For
            End If
        Next
    Case ucsKndArray
        If g_aTypes(eType).DimCount = 0 Then
            pvReadValue = pvReadArray(lNumber, eType, lpValue, True)
        Else
            pvReadValue = pvReadItems(lNumber, g_aTypes(eType).ElementType, lpValue, CountElements(g_aTypes, eType))
        End If
    Case Else
        pvReadValue = ucsErrTypeMismatch
    End Select
End Function

'--- as many characters as the text has, or as many as the file says
Private Function pvReadText(ByVal lNumber As Long, ByVal bDescribed As Boolean, sText As String) As UcsErrorEnum
    Dim lSize           As Long

    If bDescribed Then
        pvReadText = pvReadBytes(lNumber, VarPtr(lSize), 2)
        If pvReadText = ucsErrNone And lSize = LNG_LONG_TEXT Then
            pvReadText = pvReadBytes(lNumber, VarPtr(lSize), 4)
        End If
        If pvReadText <> ucsErrNone Then
            Exit Function
        End If
    Else
        lSize = LenB(StrConv(sText, vbFromUnicode))
    End If
    pvPrepareData lSize + 1
    pvReadText = pvReadBytes(lNumber, VarPtr(m_baData(0)), lSize)
    If pvReadText = ucsErrNone Then
        m_lData = lSize
        sText = pvTakeText()
    End If
End Function

Private Function pvReadVariant(ByVal lNumber As Long, ByVal lpValue As LongPtr) As UcsErrorEnum
    Dim nKind           As Integer
    Dim vValue          As Variant
    Dim sText           As String
    Dim lOffset         As Long
    Dim lSize           As Long

    pvReadVariant = pvReadBytes(lNumber, VarPtr(nKind), 2)
    If pvReadVariant <> ucsErrNone Then
        Exit Function
    End If
    lOffset = LNG_VARIANT_DATA * 4
    Select Case nKind
    Case vbEmpty, vbNull
        lSize = 0
    Case vbString
        pvReadVariant = pvReadText(lNumber, True, sText)
        vValue = sText
    Case vbByte
        lSize = 1
    Case vbBoolean, vbInteger
        lSize = 2
    Case vbLong, vbSingle, vbError
        lSize = 4
    Case vbDouble, vbCurrency, vbDate
        lSize = 8
    Case vbDecimal
        lOffset = 2
        lSize = 14
    Case Else
        pvReadVariant = ucsErrInvalidVariable
    End Select
    If pvReadVariant = ucsErrNone And nKind <> vbString Then
        pvReadVariant = pvReadBytes(lNumber, VarPtr(vValue) + lOffset, lSize)
        Call CopyMemory(VarPtr(vValue), VarPtr(nKind), 2)
    End If
    If pvReadVariant = ucsErrNone Then
        ReleaseVariant lpValue \ 4
        LoadVariant lpValue \ 4, VarPtr(vValue)
    End If
End Function

'--- what is not in the file becomes 0
Private Function pvReadBytes(ByVal lNumber As Long, ByVal lpData As LongPtr, ByVal lSize As Long) As UcsErrorEnum
    Dim lRead           As Long
    Dim lIdx            As Long

    m_lTaken = m_lTaken + lSize
    With m_aFiles(lNumber)
        If .Mode = LNG_MODE_RANDOM And m_lTaken > .RecordLength Then
            pvReadBytes = ucsErrBadLength
            Exit Function
        End If
        lRead = pvReadBlock(lNumber, lpData, lSize)
        If lRead < lSize Then
            .IsPastEnd = True
            .Position = .Position + lSize - lRead
            For lIdx = lRead To lSize - 1
                g_uMem.Bytes(lpData + lIdx) = 0
            Next
        End If
    End With
End Function

'--- files

Private Sub pvPrepareData(ByVal lSize As Long)
    If lSize > m_lCapacity Then
        m_lCapacity = 2 * lSize + 255
        ReDim Preserve m_baData(0 To m_lCapacity) As Byte
    End If
End Sub

'--- False at the end of the file
Private Function pvFillBuffer(ByVal lNumber As Long) As Boolean
    With m_aFiles(lNumber)
        If .Position < .BufferStart Or .Position >= .BufferStart + .BufferSize Then
            If .BufferSize = 0 Then
                ReDim .Buffer(0 To LNG_BUFFER_SIZE - 1) As Byte
            End If
            .BufferStart = .Position
            .BufferSize = 0
            Call SetFilePointer(.Handle, .Position, 0, FILE_BEGIN)
            Call ReadFile(.Handle, VarPtr(.Buffer(0)), LNG_BUFFER_SIZE, .BufferSize, 0)
        End If
        pvFillBuffer = (.BufferSize > 0)
    End With
End Function

'--- returns the number of bytes, which is smaller at the end of the file
Private Function pvReadBlock(ByVal lNumber As Long, ByVal lpData As LongPtr, ByVal lSize As Long) As Long
    Dim lPart           As Long

    With m_aFiles(lNumber)
        If lSize >= LNG_BUFFER_SIZE Then
            Call SetFilePointer(.Handle, .Position, 0, FILE_BEGIN)
            Call ReadFile(.Handle, lpData, lSize, pvReadBlock, 0)
            .Position = .Position + pvReadBlock
            Exit Function
        End If
        Do While pvReadBlock < lSize
            If Not pvFillBuffer(lNumber) Then
                Exit Do
            End If
            lPart = .BufferStart + .BufferSize - .Position
            If lPart > lSize - pvReadBlock Then
                lPart = lSize - pvReadBlock
            End If
            Call CopyMemory(lpData + pvReadBlock, VarPtr(.Buffer(.Position - .BufferStart)), lPart)
            .Position = .Position + lPart
            pvReadBlock = pvReadBlock + lPart
        Loop
    End With
End Function

Private Function pvWriteBlock(ByVal lNumber As Long, ByVal lpData As LongPtr, ByVal lSize As Long) As UcsErrorEnum
    Dim lWritten        As Long

    If lSize = 0 Then
        Exit Function
    End If
    With m_aFiles(lNumber)
        .BufferSize = 0
        Call SetFilePointer(.Handle, .Position, 0, FILE_BEGIN)
        If WriteFile(.Handle, lpData, lSize, lWritten, 0) = 0 Then
            pvWriteBlock = pvGetSystemError(Err.LastDllError)
        ElseIf lWritten < lSize Then
            pvWriteBlock = ucsErrDiskFull
        End If
        .Position = .Position + lWritten
    End With
End Function
