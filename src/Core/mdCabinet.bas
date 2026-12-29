Attribute VB_Name = "mdCabinet"
'=========================================================================
'
' VeryBasic
'
' Reads compressed data, a cabinet file with one file in it. cabinet.dll of
' Windows does it with cdecl callbacks, which VB6 cannot have. There the
' blocks are read here: they are in the format of deflate, and each can
' refer to the 32 KB before it
'
'=========================================================================
Option Explicit
DefObj A-Z

#If VeryBasic Then

'=========================================================================
' API
'=========================================================================

'--- what FDICopy tells about the files in a cabinet
Private Const FDINT_COPY_FILE               As Long = 2
Private Const FDINT_CLOSE_FILE_INFO         As Long = 3

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)
Private Declare Function FDICopy CDecl Lib "cabinet" (ByVal hfdi As LongPtr, ByVal pszCabinet As LongPtr, ByVal pszCabPath As LongPtr, ByVal Flags As Long, ByVal pfnfdin As LongPtr, ByVal pfnfdid As LongPtr, ByVal pvUser As LongPtr) As Long
Private Declare Function FDICreate CDecl Lib "cabinet" (ByVal pfnalloc As LongPtr, ByVal pfnfree As LongPtr, ByVal pfnopen As LongPtr, ByVal pfnread As LongPtr, ByVal pfnwrite As LongPtr, ByVal pfnclose As LongPtr, ByVal pfnseek As LongPtr, ByVal cpuType As Long, ByVal perf As LongPtr) As LongPtr
Private Declare Function FDIDestroy CDecl Lib "cabinet" (ByVal hfdi As LongPtr) As Long
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr

#End If

'=========================================================================
' Constants and member variables
'=========================================================================

'--- numbers in headers
Public Const LNG_CABINET_SIGNATURE      As Long = &H4643534D
Public Const LNG_CABINET_MARK           As Long = &H4256
Public Const LNG_CABINET_MSZIP          As Long = 1
'--- sizes of headers
Public Const LNG_CABINET_HEADER         As Long = 36
Public Const LNG_CABINET_FOLDER         As Long = 8
Public Const LNG_CABINET_FILE           As Long = 16
'--- places in headers
Public Const LNG_CABINET_FLAGS          As Long = 30
Public Const LNG_CABINET_SET            As Long = 32
Public Const LNG_FOLDER_BLOCKS          As Long = 4

Private m_baInput()                 As Byte
#If VeryBasic Then
Private Const LNG_OUTPUT_HANDLE         As Long = 100

Private m_aPlaces(1 To 8)           As Long
Private m_lOpened                   As Long
Private m_baOutput()                As Byte
Private m_lOutput                   As Long
#Else
'--- headers
Private Const LNG_FOLDER_METHOD         As Long = 6
Private Const LNG_BLOCK_HEADER          As Long = 8
Private Const LNG_BLOCK_PACKED          As Long = 4
Private Const LNG_BLOCK_FULL            As Long = 6
Private Const LNG_BLOCK_SIGNATURE       As Long = &H4B43
Private Const LNG_STORED_HEADER         As Long = 4
'--- Huffman tables
Private Const LNG_MAX_BITS              As Long = 15
Private Const LNG_FAST_BITS             As Long = 10
Private Const LNG_FAST_SIZE             As Long = 1024
Private Const LNG_ENTRY_SCALE           As Long = 16
Private Const LNG_KEPT_BITS             As Long = 30
'--- codes
Private Const LNG_LITERALS              As Long = 288
Private Const LNG_DISTANCES             As Long = 32
Private Const LNG_END_OF_BLOCK          As Long = 256
Private Const LNG_LENGTH_CODES          As Long = 29
Private Const LNG_DISTANCE_CODES        As Long = 30
Private Const LNG_MIN_LENGTH            As Long = 3
Private Const LNG_MAX_LENGTH            As Long = 258
'--- lengths of codes
Private Const STR_LENGTH_ORDER          As String = "16 17 18 0 8 7 9 6 10 5 11 4 12 3 13 2 14 1 15"
Private Const LNG_ORDER_CODES           As Long = 19
Private Const LNG_REPEAT_LAST           As Long = 16
Private Const LNG_REPEAT_ZERO           As Long = 17

'--- input
Private m_lPosition                 As Long
Private m_lEnd                      As Long
Private m_lBits                     As Long
Private m_lBitCount                 As Long
Private m_bFailed                   As Boolean
'--- tables
Private m_aPowers(0 To LNG_KEPT_BITS) As Long
Private m_aLengthBase(0 To LNG_LENGTH_CODES - 1) As Long
Private m_aLengthBits(0 To LNG_LENGTH_CODES - 1) As Long
Private m_aDistanceBase(0 To LNG_DISTANCE_CODES - 1) As Long
Private m_aDistanceBits(0 To LNG_DISTANCE_CODES - 1) As Long
'--- current block
Private m_uLiterals                 As UcsCodeType
Private m_uDistances                As UcsCodeType

'--- Fast has the symbol and the length of the code that starts with some bits, or 0 for a longer code
Private Type UcsCodeType
    Fast(0 To LNG_FAST_SIZE - 1) As Long
    Counts(0 To LNG_MAX_BITS) As Long
    Symbols(0 To LNG_LITERALS - 1) As Long
End Type
#End If

'=========================================================================
' Functions
'=========================================================================

'--- True only for data that veb has compressed, not for another cabinet file
Public Function IsCompressedData(baData() As Byte) As Boolean
    If UBound(baData) >= LNG_CABINET_HEADER + LNG_CABINET_FOLDER + LNG_CABINET_FILE Then
        IsCompressedData = (pvGetLong(baData, 0) = LNG_CABINET_SIGNATURE And pvGetWord(baData, LNG_CABINET_SET) = LNG_CABINET_MARK)
    End If
End Function

'--- compressed data becomes what it was made from, any other stays as it is. False if it is damaged
Public Function ExpandData(baData() As Byte) As Boolean
    Dim lSize           As Long

    If Not IsCompressedData(baData) Then
        ExpandData = True
        Exit Function
    End If
    lSize = pvGetLong(baData, LNG_CABINET_HEADER + LNG_CABINET_FOLDER)
    If lSize > 0 Then
        m_baInput = baData
        ExpandData = pvExpandInput(baData, lSize)
        Erase m_baInput
    End If
End Function

#If VeryBasic Then
Private Function pvExpandInput(baData() As Byte, ByVal lSize As Long) As Boolean
    Dim aError(0 To 2)  As Long
    Dim hContext        As LongPtr
    Dim sName           As String

    m_lOpened = 0
    ReDim m_baOutput(0 To lSize - 1) As Byte
    m_lOutput = 0
    hContext = FDICreate(AddressOf CabinetAlloc, AddressOf CabinetFree, AddressOf pvOpen, AddressOf pvRead, AddressOf pvWrite, AddressOf pvClose, AddressOf pvSeek, -1, VarPtr(aError(0)))
    If hContext <> 0 Then
        '--- there is only one file to open, so its name and folder are empty
        sName = vbNullChar
        pvExpandInput = (FDICopy(hContext, StrPtr(sName), StrPtr(sName), 0, AddressOf pvNotify, 0, 0) <> 0 And m_lOutput = lSize)
        Call FDIDestroy(hContext)
    End If
    If pvExpandInput Then
        baData = m_baOutput
    End If
    Erase m_baOutput
End Function

Public Function CabinetAlloc CDecl(ByVal lSize As Long) As LongPtr
    CabinetAlloc = GlobalAlloc(0, lSize)
End Function

Public Sub CabinetFree CDecl(ByVal lpMemory As LongPtr)
    Call GlobalFree(lpMemory)
End Sub

'--- the input is opened more than once, each time with a place of its own
Private Function pvOpen CDecl(ByVal lpName As LongPtr, ByVal lFlags As Long, ByVal lMode As Long) As LongPtr
    pvOpen = -1
    If m_lOpened < UBound(m_aPlaces) Then
        m_lOpened = m_lOpened + 1
        m_aPlaces(m_lOpened) = 0
        pvOpen = m_lOpened
    End If
End Function

Private Function pvRead CDecl(ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal lSize As Long) As Long
    pvRead = UBound(m_baInput) + 1 - m_aPlaces(hFile)
    If pvRead > lSize Then
        pvRead = lSize
    End If
    If pvRead > 0 Then
        Call CopyMemory(lpBuffer, VarPtr(m_baInput(m_aPlaces(hFile))), pvRead)
        m_aPlaces(hFile) = m_aPlaces(hFile) + pvRead
    End If
End Function

Private Function pvWrite CDecl(ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal lSize As Long) As Long
    pvWrite = -1
    If lSize > 0 And lSize <= UBound(m_baOutput) + 1 - m_lOutput Then
        Call CopyMemory(VarPtr(m_baOutput(m_lOutput)), lpBuffer, lSize)
        m_lOutput = m_lOutput + lSize
        pvWrite = lSize
    End If
End Function

Private Function pvClose CDecl(ByVal hFile As LongPtr) As Long
    pvClose = 0
End Function

'--- from the start, from the current place or from the end. Damaged data can ask for any place
Private Function pvSeek CDecl(ByVal hFile As LongPtr, ByVal lDistance As Long, ByVal lFrom As Long) As Long
    Dim lSize           As Long

    pvSeek = -1
    lSize = UBound(m_baInput) + 1
    If lDistance >= -lSize And lDistance <= lSize Then
        lDistance = lDistance + Choose(lFrom + 1, 0, m_aPlaces(hFile), lSize)
        If lDistance >= 0 And lDistance <= lSize Then
            m_aPlaces(hFile) = lDistance
            pvSeek = lDistance
        End If
    End If
End Function

Private Function pvNotify CDecl(ByVal lEvent As Long, ByVal lpData As LongPtr) As LongPtr
    If lEvent = FDINT_COPY_FILE Then
        pvNotify = LNG_OUTPUT_HANDLE
    ElseIf lEvent = FDINT_CLOSE_FILE_INFO Then
        pvNotify = 1
    End If
End Function
#Else
Private Function pvExpandInput(baData() As Byte, ByVal lSize As Long) As Boolean
    Dim lPos            As Long
    Dim lBlocks         As Long
    Dim baOutput()      As Byte
    Dim lBlock          As Long
    Dim lInput          As Long
    Dim lLimit          As Long
    Dim lOutput         As Long

    lPos = pvGetLong(m_baInput, LNG_CABINET_HEADER)
    lBlocks = pvGetWord(m_baInput, LNG_CABINET_HEADER + LNG_FOLDER_BLOCKS)
    If pvGetWord(m_baInput, LNG_CABINET_HEADER + LNG_FOLDER_METHOD) <> LNG_CABINET_MSZIP Then
        Exit Function
    End If
    pvInitTables
    ReDim baOutput(0 To lSize - 1) As Byte
    m_bFailed = False
    For lBlock = 1 To lBlocks
        If lPos < 0 Or lPos > UBound(m_baInput) + 1 - LNG_BLOCK_HEADER - 2 Then
            m_bFailed = True
            Exit For
        End If
        lInput = pvGetWord(m_baInput, lPos + LNG_BLOCK_PACKED)
        lLimit = lOutput + pvGetWord(m_baInput, lPos + LNG_BLOCK_FULL)
        lPos = lPos + LNG_BLOCK_HEADER
        If lInput < 2 Or lInput > UBound(m_baInput) + 1 - lPos Or lLimit > lSize Then
            m_bFailed = True
            Exit For
        ElseIf pvGetWord(m_baInput, lPos) <> LNG_BLOCK_SIGNATURE Then
            m_bFailed = True
            Exit For
        End If
        m_lPosition = lPos + 2
        m_lEnd = lPos + lInput
        pvInflateBlock baOutput, lOutput, lLimit
        If m_bFailed Or lOutput <> lLimit Then
            m_bFailed = True
            Exit For
        End If
        lPos = lPos + lInput
    Next
    If Not m_bFailed And lOutput = lSize Then
        baData = baOutput
        pvExpandInput = True
    End If
End Function

'--- fills the output up to the limit
Private Sub pvInflateBlock(baOutput() As Byte, lOutput As Long, ByVal lLimit As Long)
    Dim bLast           As Boolean

    m_lBits = 0
    m_lBitCount = 0
    Do While Not bLast And Not m_bFailed
        bLast = (pvTakeBits(1) = 1)
        Select Case pvTakeBits(2)
        Case 0
            pvCopyStored baOutput, lOutput, lLimit
        Case 1
            pvSetFixedCodes
            pvInflateCodes baOutput, lOutput, lLimit
        Case 2
            pvReadCodes
            pvInflateCodes baOutput, lOutput, lLimit
        Case Else
            m_bFailed = True
        End Select
    Loop
End Sub

Private Sub pvCopyStored(baOutput() As Byte, lOutput As Long, ByVal lLimit As Long)
    Dim lSize           As Long
    Dim lIdx            As Long

    '--- it starts at the next whole byte, the ones that were read too early go back
    m_lPosition = m_lPosition - m_lBitCount \ 8
    m_lBits = 0
    m_lBitCount = 0
    If m_lPosition + LNG_STORED_HEADER > m_lEnd Then
        m_bFailed = True
        Exit Sub
    End If
    lSize = pvGetWord(m_baInput, m_lPosition)
    If lSize + pvGetWord(m_baInput, m_lPosition + 2) <> &HFFFF& Then
        m_bFailed = True
        Exit Sub
    End If
    m_lPosition = m_lPosition + LNG_STORED_HEADER
    If m_lPosition + lSize > m_lEnd Or lOutput + lSize > lLimit Then
        m_bFailed = True
        Exit Sub
    End If
    For lIdx = 0 To lSize - 1
        baOutput(lOutput + lIdx) = m_baInput(m_lPosition + lIdx)
    Next
    m_lPosition = m_lPosition + lSize
    lOutput = lOutput + lSize
End Sub

Private Sub pvInflateCodes(baOutput() As Byte, lOutput As Long, ByVal lLimit As Long)
    Dim lSymbol         As Long
    Dim lLength         As Long
    Dim lFrom           As Long
    Dim lIdx            As Long

    Do While Not m_bFailed
        lSymbol = pvTakeSymbol(m_uLiterals)
        If lSymbol < LNG_END_OF_BLOCK Then
            If lOutput >= lLimit Or m_bFailed Then
                m_bFailed = True
                Exit Do
            End If
            baOutput(lOutput) = lSymbol
            lOutput = lOutput + 1
        ElseIf lSymbol = LNG_END_OF_BLOCK Then
            Exit Do
        ElseIf lSymbol > LNG_END_OF_BLOCK + LNG_LENGTH_CODES Then
            m_bFailed = True
        Else
            lSymbol = lSymbol - LNG_END_OF_BLOCK - 1
            lLength = m_aLengthBase(lSymbol) + pvTakeBits(m_aLengthBits(lSymbol))
            lSymbol = pvTakeSymbol(m_uDistances)
            If lSymbol >= LNG_DISTANCE_CODES Or m_bFailed Then
                m_bFailed = True
                Exit Do
            End If
            lFrom = lOutput - m_aDistanceBase(lSymbol) - pvTakeBits(m_aDistanceBits(lSymbol))
            If lFrom < 0 Or lOutput + lLength > lLimit Then
                m_bFailed = True
                Exit Do
            End If
            '--- one by one, the source can be in what is being written
            For lIdx = lFrom To lFrom + lLength - 1
                baOutput(lOutput) = baOutput(lIdx)
                lOutput = lOutput + 1
            Next
        End If
    Loop
End Sub

'--- codes

Private Sub pvSetFixedCodes()
    Dim aLengths(0 To LNG_LITERALS + LNG_DISTANCES - 1) As Long
    Dim lIdx            As Long

    For lIdx = 0 To UBound(aLengths)
        Select Case lIdx
        Case 144 To 255
            aLengths(lIdx) = 9
        Case 256 To 279
            aLengths(lIdx) = 7
        Case Is >= LNG_LITERALS
            aLengths(lIdx) = 5
        Case Else
            aLengths(lIdx) = 8
        End Select
    Next
    pvBuildCode m_uLiterals, aLengths, 0, LNG_LITERALS
    pvBuildCode m_uDistances, aLengths, LNG_LITERALS, LNG_DISTANCES
End Sub

'--- the lengths of the codes are compressed too
Private Sub pvReadCodes()
    Dim lLiterals       As Long
    Dim lDistances      As Long
    Dim lCount          As Long
    Dim vElem           As Variant
    Dim aLengths(0 To LNG_LITERALS + LNG_DISTANCES - 1) As Long
    Dim lIdx            As Long
    Dim lSymbol         As Long
    Dim lValue          As Long

    lLiterals = pvTakeBits(5) + LNG_END_OF_BLOCK + 1
    lDistances = pvTakeBits(5) + 1
    lCount = pvTakeBits(4) + 4
    If lLiterals > LNG_LITERALS Then
        m_bFailed = True
        Exit Sub
    End If
    For Each vElem In Split(STR_LENGTH_ORDER, " ")
        If lIdx < lCount Then
            aLengths(CLng(vElem)) = pvTakeBits(3)
        End If
        lIdx = lIdx + 1
    Next
    pvBuildCode m_uLiterals, aLengths, 0, LNG_ORDER_CODES
    Erase aLengths
    lIdx = 0
    Do While lIdx < lLiterals + lDistances And Not m_bFailed
        lSymbol = pvTakeSymbol(m_uLiterals)
        lCount = 1
        lValue = 0
        Select Case lSymbol
        Case 0 To LNG_MAX_BITS
            lValue = lSymbol
        Case LNG_REPEAT_LAST
            If lIdx = 0 Then
                m_bFailed = True
                Exit Sub
            End If
            lValue = aLengths(lIdx - 1)
            lCount = 3 + pvTakeBits(2)
        Case LNG_REPEAT_ZERO
            lCount = 3 + pvTakeBits(3)
        Case Else
            lCount = 11 + pvTakeBits(7)
        End Select
        If lIdx + lCount > lLiterals + lDistances Then
            m_bFailed = True
            Exit Sub
        End If
        For lIdx = lIdx To lIdx + lCount - 1
            aLengths(lIdx) = lValue
        Next
    Loop
    If Not m_bFailed Then
        pvBuildCode m_uLiterals, aLengths, 0, lLiterals
        pvBuildCode m_uDistances, aLengths, lLiterals, lDistances
    End If
End Sub

'--- codes of the same length follow each other in the order of their symbols
Private Sub pvBuildCode(uCode As UcsCodeType, aLengths() As Long, ByVal lFirst As Long, ByVal lCount As Long)
    Dim lIdx            As Long
    Dim aNext(0 To LNG_MAX_BITS + 1) As Long
    Dim aPlaces(0 To LNG_MAX_BITS + 1) As Long
    Dim lLeft           As Long
    Dim lLength         As Long
    Dim lCode           As Long
    Dim lReversed       As Long
    Dim lBit            As Long

    Erase uCode.Fast
    Erase uCode.Counts
    For lIdx = lFirst To lFirst + lCount - 1
        uCode.Counts(aLengths(lIdx)) = uCode.Counts(aLengths(lIdx)) + 1
    Next
    uCode.Counts(0) = 0
    lLeft = 1
    For lIdx = 1 To LNG_MAX_BITS
        lLeft = lLeft * 2 - uCode.Counts(lIdx)
        If lLeft < 0 Then
            '--- more codes than there can be
            m_bFailed = True
            Exit Sub
        End If
        aNext(lIdx + 1) = (aNext(lIdx) + uCode.Counts(lIdx)) * 2
        aPlaces(lIdx + 1) = aPlaces(lIdx) + uCode.Counts(lIdx)
    Next
    For lIdx = 0 To lCount - 1
        lLength = aLengths(lFirst + lIdx)
        If lLength > 0 Then
            uCode.Symbols(aPlaces(lLength)) = lIdx
            aPlaces(lLength) = aPlaces(lLength) + 1
            lCode = aNext(lLength)
            aNext(lLength) = lCode + 1
            If lLength <= LNG_FAST_BITS Then
                '--- the first bit of a code is the lowest one in the input
                lReversed = 0
                For lBit = 1 To lLength
                    lReversed = lReversed * 2 + (lCode And 1)
                    lCode = lCode \ 2
                Next
                For lReversed = lReversed To LNG_FAST_SIZE - 1 Step m_aPowers(lLength)
                    uCode.Fast(lReversed) = lIdx * LNG_ENTRY_SCALE + lLength
                Next
            End If
        End If
    Next
End Sub

'--- input

Private Function pvTakeSymbol(uCode As UcsCodeType) As Long
    Dim lEntry          As Long
    Dim lLength         As Long
    Dim lBits           As Long
    Dim lCode           As Long
    Dim lFirst          As Long
    Dim lPlace          As Long

    If m_lBitCount < LNG_MAX_BITS Then
        pvFillBits
    End If
    lEntry = uCode.Fast(m_lBits And (LNG_FAST_SIZE - 1))
    If lEntry <> 0 Then
        lLength = lEntry And (LNG_ENTRY_SCALE - 1)
        pvTakeSymbol = lEntry \ LNG_ENTRY_SCALE
    Else
        lBits = m_lBits
        For lLength = 1 To LNG_MAX_BITS
            lCode = lCode * 2 + (lBits And 1)
            lBits = lBits \ 2
            If lCode - lFirst < uCode.Counts(lLength) Then
                pvTakeSymbol = uCode.Symbols(lPlace + lCode - lFirst)
                Exit For
            End If
            lPlace = lPlace + uCode.Counts(lLength)
            lFirst = (lFirst + uCode.Counts(lLength)) * 2
        Next
    End If
    If lLength > m_lBitCount Or lLength > LNG_MAX_BITS Then
        m_bFailed = True
        Exit Function
    End If
    m_lBits = m_lBits \ m_aPowers(lLength)
    m_lBitCount = m_lBitCount - lLength
End Function

Private Function pvTakeBits(ByVal lCount As Long) As Long
    If m_lBitCount < lCount Then
        pvFillBits
        If m_lBitCount < lCount Then
            m_bFailed = True
            Exit Function
        End If
    End If
    pvTakeBits = m_lBits And (m_aPowers(lCount) - 1)
    m_lBits = m_lBits \ m_aPowers(lCount)
    m_lBitCount = m_lBitCount - lCount
End Function

'--- up to 30 bits, so that the number is never negative
Private Sub pvFillBits()
    Do While m_lBitCount <= LNG_KEPT_BITS - 8 And m_lPosition < m_lEnd
        m_lBits = m_lBits + m_baInput(m_lPosition) * m_aPowers(m_lBitCount)
        m_lBitCount = m_lBitCount + 8
        m_lPosition = m_lPosition + 1
    Loop
End Sub

Private Sub pvInitTables()
    Dim lIdx            As Long

    If m_aPowers(0) <> 0 Then
        Exit Sub
    End If
    m_aPowers(0) = 1
    For lIdx = 1 To UBound(m_aPowers)
        m_aPowers(lIdx) = m_aPowers(lIdx - 1) * 2
    Next
    m_aLengthBase(0) = LNG_MIN_LENGTH
    For lIdx = 1 To LNG_LENGTH_CODES - 2
        m_aLengthBase(lIdx) = m_aLengthBase(lIdx - 1) + m_aPowers(m_aLengthBits(lIdx - 1))
        If lIdx >= 8 Then
            m_aLengthBits(lIdx) = lIdx \ 4 - 1
        End If
    Next
    m_aLengthBase(LNG_LENGTH_CODES - 1) = LNG_MAX_LENGTH
    m_aDistanceBase(0) = 1
    For lIdx = 1 To LNG_DISTANCE_CODES - 1
        m_aDistanceBase(lIdx) = m_aDistanceBase(lIdx - 1) + m_aPowers(m_aDistanceBits(lIdx - 1))
        If lIdx >= 4 Then
            m_aDistanceBits(lIdx) = lIdx \ 2 - 1
        End If
    Next
End Sub
#End If

Private Function pvGetWord(baData() As Byte, ByVal lPos As Long) As Long
    pvGetWord = baData(lPos) + baData(lPos + 1) * &H100&
End Function

'--- negative when the number is too large
Private Function pvGetLong(baData() As Byte, ByVal lPos As Long) As Long
    pvGetLong = -1
    If baData(lPos + 3) < &H80 Then
        pvGetLong = pvGetWord(baData, lPos) + baData(lPos + 2) * &H10000 + baData(lPos + 3) * &H1000000
    End If
End Function
