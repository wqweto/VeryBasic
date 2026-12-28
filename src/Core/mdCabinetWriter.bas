Attribute VB_Name = "mdCabinetWriter"
'=========================================================================
'
' VeryBasic
'
' Compresses data to a cabinet file, see mdCabinet. cabinet.dll of Windows
' does it, with files in memory. VB6 cannot have its cdecl callbacks and
' runs makecab.exe
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

#If VeryBasic Then
'--- for FCIAddFile
Private Const tcompTYPE_MSZIP               As Long = 1
'--- how a file is opened
Private Const O_TRUNC                       As Long = &H200

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)
Private Declare Function FCIAddFile CDecl Lib "cabinet" (ByVal hfci As LongPtr, ByVal pszSourceFile As LongPtr, ByVal pszFileName As LongPtr, ByVal fExecute As Long, ByVal pfnfcignc As LongPtr, ByVal pfnfcis As LongPtr, ByVal pfnfcigoi As LongPtr, ByVal typeCompress As Long) As Long
Private Declare Function FCICreate CDecl Lib "cabinet" (ByVal perf As LongPtr, ByVal pfnfcifp As LongPtr, ByVal pfna As LongPtr, ByVal pfnf As LongPtr, ByVal pfnopen As LongPtr, ByVal pfnread As LongPtr, ByVal pfnwrite As LongPtr, ByVal pfnclose As LongPtr, ByVal pfnseek As LongPtr, ByVal pfndelete As LongPtr, ByVal pfnfcigtf As LongPtr, lpCab As CCAB, ByVal pv As LongPtr) As LongPtr
Private Declare Function FCIDestroy CDecl Lib "cabinet" (ByVal hfci As LongPtr) As Long
Private Declare Function FCIFlushCabinet CDecl Lib "cabinet" (ByVal hfci As LongPtr, ByVal fGetNextCab As Long, ByVal pfnfcignc As LongPtr, ByVal pfnfcis As LongPtr) As Long

Private Type CCAB
    cb                  As Long
    cbFolderThresh      As Long
    cbReserveCFHeader   As Long
    cbReserveCFFolder   As Long
    cbReserveCFData     As Long
    iCab                As Long
    iDisk               As Long
    fFailOnIncompressible As Long
    setID               As Integer
    szDisk(0 To 255)    As Byte
    szCab(0 To 255)     As Byte
    szCabPath(0 To 255) As Byte
End Type
#Else
Private Const MAX_PATH                      As Long = 260

Private Declare Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryW" (ByVal lpBuffer As LongPtr, ByVal uSize As Long) As Long
#End If

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_FILE_NAME             As String = "data"
Private Const STR_ERR_FAILED            As String = "%1 has made a file that cannot be read"
Private Const LNG_FIRST_DATE            As Long = &H21
Private Const LNG_NORMAL_FILE           As Long = &H20
#If VeryBasic Then
Private Const STR_TOOL                  As String = "cabinet.dll"
Private Const STR_ERR_LIBRARY           As String = "error %1 of cabinet.dll"
Private Const LNG_MAX_SIZE              As Long = &H7FFFFFFF
Private Const LNG_CABINET               As Long = 1
Private Const LNG_INPUT                 As Long = 2

'--- a file has a letter for a name, that of its number
Private Type UcsMemoryFileType
    Data()              As Byte
    Size                As Long
    Place               As Long
End Type

Private m_aFiles()                  As UcsMemoryFileType
Private m_lFiles                    As Long
#Else
Private Const STR_TOOL                  As String = "makecab.exe"
Private Const STR_ARGUMENTS             As String = "/D CompressionType=MSZIP ""%1"" ""%2"""
Private Const STR_ERR_TEMPORARY         As String = "a file cannot be written in the folder for temporary files"
Private Const LNG_VERSION               As Long = &H103
#End If

'=========================================================================
' Functions
'=========================================================================

'--- data that would not get smaller stays as it is. False when it cannot be compressed, Text tells why
Public Function CompressData(baData() As Byte, sText As String) As Boolean
    Dim baCabinet()     As Byte
    Dim baCheck()       As Byte

    If UBound(baData) < LNG_CABINET_HEADER + LNG_CABINET_FOLDER + LNG_CABINET_FILE Then
        CompressData = True
        Exit Function
    End If
    If pvMakeCabinet(baData, baCabinet, sText) Then
        baCheck = baCabinet
        If ExpandData(baCheck) Then
            CompressData = (UBound(baCheck) = UBound(baData) And InStrB(1, baCheck, baData, vbBinaryCompare) = 1)
        End If
        If Not CompressData Then
            sText = Replace(STR_ERR_FAILED, "%1", STR_TOOL)
        ElseIf UBound(baCabinet) < UBound(baData) Then
            baData = baCabinet
        End If
    End If
End Function

#If VeryBasic Then
Private Function pvMakeCabinet(baData() As Byte, baCabinet() As Byte, sText As String) As Boolean
    Dim uCabinet        As CCAB
    Dim aError(0 To 2)  As Long
    Dim hContext        As LongPtr
    Dim baName()        As Byte

    ReDim m_aFiles(1 To 16) As UcsMemoryFileType
    m_lFiles = LNG_INPUT
    m_aFiles(LNG_INPUT).Data = baData
    m_aFiles(LNG_INPUT).Size = UBound(baData) + 1
    uCabinet.cb = LNG_MAX_SIZE
    uCabinet.cbFolderThresh = LNG_MAX_SIZE
    uCabinet.setID = LNG_CABINET_MARK
    uCabinet.szCab(0) = Asc("A") + LNG_CABINET
    hContext = FCICreate(VarPtr(aError(0)), AddressOf pvPlaceFile, AddressOf CabinetAlloc, AddressOf CabinetFree, AddressOf pvOpen, AddressOf pvRead, AddressOf pvWrite, AddressOf pvClose, AddressOf pvSeek, AddressOf pvDelete, AddressOf pvGetTemporaryName, uCabinet, 0)
    If hContext <> 0 Then
        baName = StrConv(STR_FILE_NAME & vbNullChar, vbFromUnicode)
        If FCIAddFile(hContext, VarPtr(baName(0)), VarPtr(baName(0)), 0, AddressOf pvGetNextCabinet, AddressOf pvReportStatus, AddressOf pvOpenInput, tcompTYPE_MSZIP) <> 0 Then
            pvMakeCabinet = (FCIFlushCabinet(hContext, 0, AddressOf pvGetNextCabinet, AddressOf pvReportStatus) <> 0)
        End If
        Call FCIDestroy(hContext)
    End If
    If pvMakeCabinet Then
        baCabinet = m_aFiles(LNG_CABINET).Data
        ReDim Preserve baCabinet(0 To m_aFiles(LNG_CABINET).Size - 1) As Byte
    Else
        sText = Replace(STR_ERR_LIBRARY, "%1", aError(0))
    End If
    Erase m_aFiles
End Function

'--- callbacks

Private Function pvOpen CDecl(ByVal lpName As LongPtr, ByVal lFlags As Long, ByVal lMode As Long, ByVal lpError As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim baName(0 To 0)  As Byte

    Call CopyMemory(VarPtr(baName(0)), lpName, 1)
    pvOpen = baName(0) - Asc("A")
    m_aFiles(pvOpen).Place = 0
    If (lFlags And O_TRUNC) <> 0 Then
        m_aFiles(pvOpen).Size = 0
    End If
End Function

'--- the date is always the same, so that the same data gives the same bytes
Private Function pvOpenInput CDecl(ByVal lpName As LongPtr, nDate As Integer, nTime As Integer, nAttributes As Integer, ByVal lpError As LongPtr, ByVal lParam As LongPtr) As LongPtr
    nDate = LNG_FIRST_DATE
    nTime = 0
    nAttributes = LNG_NORMAL_FILE
    pvOpenInput = LNG_INPUT
End Function

Private Function pvRead CDecl(ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal lSize As Long, ByVal lpError As LongPtr, ByVal lParam As LongPtr) As Long
    With m_aFiles(hFile)
        pvRead = .Size - .Place
        If pvRead > lSize Then
            pvRead = lSize
        End If
        If pvRead > 0 Then
            Call CopyMemory(lpBuffer, VarPtr(.Data(.Place)), pvRead)
            .Place = .Place + pvRead
        End If
    End With
End Function

Private Function pvWrite CDecl(ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal lSize As Long, ByVal lpError As LongPtr, ByVal lParam As LongPtr) As Long
    With m_aFiles(hFile)
        If .Size = 0 Then
            ReDim .Data(0 To 65535 + lSize) As Byte
        ElseIf .Place + lSize > UBound(.Data) + 1 Then
            ReDim Preserve .Data(0 To 2 * (.Place + lSize)) As Byte
        End If
        If lSize > 0 Then
            Call CopyMemory(VarPtr(.Data(.Place)), lpBuffer, lSize)
        End If
        .Place = .Place + lSize
        If .Place > .Size Then
            .Size = .Place
        End If
    End With
    pvWrite = lSize
End Function

Private Function pvClose CDecl(ByVal hFile As LongPtr, ByVal lpError As LongPtr, ByVal lParam As LongPtr) As Long
    pvClose = 0
End Function

'--- from the start, from the current place or from the end
Private Function pvSeek CDecl(ByVal hFile As LongPtr, ByVal lDistance As Long, ByVal lFrom As Long, ByVal lpError As LongPtr, ByVal lParam As LongPtr) As Long
    With m_aFiles(hFile)
        .Place = lDistance + Choose(lFrom + 1, 0, .Place, .Size)
        pvSeek = .Place
    End With
End Function

Private Function pvDelete CDecl(ByVal lpName As LongPtr, ByVal lpError As LongPtr, ByVal lParam As LongPtr) As Long
    pvDelete = 0
End Function

Private Function pvGetTemporaryName CDecl(ByVal lpName As LongPtr, ByVal lSize As Long, ByVal lParam As LongPtr) As Long
    Dim baName(0 To 1)  As Byte

    If m_lFiles < UBound(m_aFiles) Then
        m_lFiles = m_lFiles + 1
        baName(0) = Asc("A") + m_lFiles
        Call CopyMemory(lpName, VarPtr(baName(0)), 2)
        pvGetTemporaryName = 1
    End If
End Function

Private Function pvGetNextCabinet CDecl(ByVal lpCabinet As LongPtr, ByVal lSize As Long, ByVal lParam As LongPtr) As Long
    pvGetNextCabinet = 0
End Function

Private Function pvPlaceFile CDecl(ByVal lpCabinet As LongPtr, ByVal lpName As LongPtr, ByVal lSize As Long, ByVal lContinued As Long, ByVal lParam As LongPtr) As Long
    pvPlaceFile = 0
End Function

Private Function pvReportStatus CDecl(ByVal lKind As Long, ByVal lFirst As Long, ByVal lSecond As Long, ByVal lParam As LongPtr) As Long
    pvReportStatus = 0
End Function
#Else
Private Function pvMakeCabinet(baData() As Byte, baCabinet() As Byte, sText As String) As Boolean
    Dim sFile           As String
    Dim sFolder         As String
    Dim sCabinet        As String

    If Not SaveTemporaryFile(baData, ".dat", sFile, OwnName:=True) Then
        sText = STR_ERR_TEMPORARY
        Exit Function
    End If
    sFolder = String$(MAX_PATH, 0)
    sFolder = Left$(sFolder, GetSystemDirectory(StrPtr(sFolder), Len(sFolder)))
    sCabinet = sFile & ".cab"
    '--- it runs in the folder of its files, because it knows only names in the code page of Windows
    If RunTool(sFolder & "\" & STR_TOOL, Replace(Replace(STR_ARGUMENTS, "%1", pvGetName(sFile)), "%2", pvGetName(sCabinet)), sCabinet, sText) Then
        If ReadBinaryFile(sCabinet, baCabinet) Then
            pvMakeCabinet = pvRewriteHeader(baCabinet, UBound(baData) + 1)
        End If
        If Not pvMakeCabinet Then
            sText = Replace(STR_ERR_FAILED, "%1", STR_TOOL)
        End If
    End If
    DeleteTemporaryFile sFile
    DeleteTemporaryFile sCabinet
End Function

'--- without the name and the time of the temporary file, so that the same data gives the same bytes
Private Function pvRewriteHeader(baCabinet() As Byte, ByVal lSize As Long) As Boolean
    Dim uFile           As UcsMessage
    Dim baName()        As Byte
    Dim lStart          As Long
    Dim lBlocks         As Long
    Dim lHeader         As Long

    If UBound(baCabinet) < LNG_CABINET_HEADER + LNG_CABINET_FOLDER + LNG_CABINET_FILE Then
        Exit Function
    End If
    '--- the first folder starts after a header without optional parts
    lStart = baCabinet(LNG_CABINET_HEADER) + baCabinet(LNG_CABINET_HEADER + 1) * &H100&
    lBlocks = baCabinet(LNG_CABINET_HEADER + LNG_FOLDER_BLOCKS) + baCabinet(LNG_CABINET_HEADER + LNG_FOLDER_BLOCKS + 1) * &H100&
    If baCabinet(LNG_CABINET_HEADER + 2) <> 0 Or baCabinet(LNG_CABINET_HEADER + 3) <> 0 Or baCabinet(LNG_CABINET_FLAGS) <> 0 Or lStart > UBound(baCabinet) Then
        Exit Function
    End If
    baName = StrConv(STR_FILE_NAME & vbNullChar, vbFromUnicode)
    lHeader = LNG_CABINET_HEADER + LNG_CABINET_FOLDER + LNG_CABINET_FILE + UBound(baName) + 1
    ClearMessage uFile
    AddLong uFile, LNG_CABINET_SIGNATURE
    AddLong uFile, 0
    AddLong uFile, lHeader + UBound(baCabinet) + 1 - lStart
    AddLong uFile, 0
    AddLong uFile, LNG_CABINET_HEADER + LNG_CABINET_FOLDER
    AddLong uFile, 0
    '--- one folder with one file, no other cabinets
    AddWord uFile, LNG_VERSION
    AddWord uFile, 1
    AddWord uFile, 1
    AddWord uFile, 0
    AddWord uFile, LNG_CABINET_MARK
    AddWord uFile, 0
    AddLong uFile, lHeader
    AddWord uFile, lBlocks
    AddWord uFile, LNG_CABINET_MSZIP
    '--- the size of the file, its place in the folder, the folder, date, time and attributes
    AddLong uFile, lSize
    AddLong uFile, 0
    AddWord uFile, 0
    AddWord uFile, LNG_FIRST_DATE
    AddWord uFile, 0
    AddWord uFile, LNG_NORMAL_FILE
    AddBytes uFile, VarPtr(baName(0)), UBound(baName) + 1
    AddBytes uFile, VarPtr(baCabinet(lStart)), UBound(baCabinet) + 1 - lStart
    baCabinet = uFile.Buffer
    ReDim Preserve baCabinet(0 To uFile.Size - 1) As Byte
    pvRewriteHeader = True
End Function

Private Function pvGetName(sFile As String) As String
    pvGetName = Mid$(sFile, InStrRev(sFile, "\") + 1)
End Function
#End If
