Attribute VB_Name = "mdPdb"
'=========================================================================
'
' VeryBasic
'
' Writes the PDB file of a native program, with the names of its procedures
' and the lines of their statements in the .veb files, for debuggers and
' profilers of Windows. The linker gives the addresses
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Const CP_UTF8                       As Long = 65001
'--- machines
Private Const IMAGE_FILE_MACHINE_I386       As Long = &H14C
Private Const IMAGE_FILE_MACHINE_AMD64      As Long = &H8664&
'--- sections
Private Const IMAGE_SCN_MEM_EXECUTE         As Long = &H20000000
Private Const IMAGE_SCN_MEM_WRITE           As Long = &H80000000

Private Declare Function CoCreateGuid Lib "ole32" (ByVal lpGuid As LongPtr) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

'--- names in the C code
Public Const STR_LINE_FILE              As String = "vb%1.veb"
Private Const STR_PROCEDURE_PREFIX      As String = "p"
Private Const STR_CALLBACK_PREFIX       As String = "w"
Private Const STR_CALLBACK_NAME         As String = ".Callback"
Private Const STR_RUNTIME_MODULE        As String = "* Runtime *"
Private Const STR_PRODUCER              As String = "VeryBasic"
Private Const LNG_MAX_NAME              As Long = 1000
'--- blocks of the file
Private Const STR_SIGNATURE             As String = "Microsoft C/C++ MSF 7.00"
Private Const LNG_BLOCK_SIZE            As Long = 4096
Private Const LNG_FIRST_BLOCK           As Long = 3
Private Const LNG_BLOCKS_PER_MAP        As Long = 32768
'--- streams with fixed numbers, the ones of the modules follow
Private Const LNG_STREAM_INFO           As Long = 1
Private Const LNG_STREAM_TYPES          As Long = 2
Private Const LNG_STREAM_MODULES        As Long = 3
Private Const LNG_STREAM_IDS            As Long = 4
Private Const LNG_STREAM_NAMES          As Long = 5
Private Const LNG_STREAM_SECTIONS       As Long = 6
Private Const LNG_STREAM_GLOBALS        As Long = 7
Private Const LNG_STREAM_PUBLICS        As Long = 8
Private Const LNG_STREAM_SYMBOLS        As Long = 9
Private Const LNG_NO_STREAM             As Long = &HFFFF&
'--- versions
Private Const LNG_INFO_VERSION          As Long = 20000404
Private Const LNG_INFO_FEATURES         As Long = 20140508
Private Const LNG_TYPES_VERSION         As Long = 20040203
Private Const LNG_MODULES_VERSION       As Long = 19990903
Private Const LNG_PLACES_VERSION        As Long = &HF12EBA2D
Private Const LNG_HASH_VERSION          As Long = &HF12F091A
Private Const LNG_TOOL_VERSION          As Long = &H8E0B&
Private Const LNG_NAMES_SIGNATURE       As Long = &HEFFEEFFE
Private Const LNG_SYMBOLS_SIGNATURE     As Long = 4
'--- types
Private Const LNG_FIRST_TYPE            As Long = &H1000
Private Const LNG_TYPE_HEADER           As Long = 56
Private Const LNG_TYPE_BUCKETS          As Long = &H3FFFF
'--- symbols
Private Const S_END                     As Long = &H6
Private Const S_OBJNAME                 As Long = &H1101
Private Const S_PUB32                   As Long = &H110E
Private Const S_GPROC32                 As Long = &H1110
Private Const S_PROCREF                 As Long = &H1125
Private Const S_COMPILE3                As Long = &H113C
Private Const LNG_PUBLIC_FUNCTION       As Long = 2
Private Const LNG_CPU_X86               As Long = 7
Private Const LNG_CPU_X64               As Long = &HD0
'--- lines
Private Const DEBUG_S_LINES             As Long = &HF2
Private Const DEBUG_S_FILECHKSMS        As Long = &HF4
Private Const LNG_IS_STATEMENT          As Long = &H80000000
Private Const LNG_MAX_LINE              As Long = &HFFFFFF
Private Const LNG_SHORT_LINES           As Long = 65536
'--- table of names
Private Const LNG_BUCKETS               As Long = 4096
Private Const LNG_BUCKET_WORDS          As Long = 129
Private Const LNG_BUCKET_ENTRY          As Long = 12

'--- what the file is for
Private m_sFile                     As String
Private m_baGuid()                  As Byte
Private m_aNames()                  As String
Private m_aNameFiles()              As Long
Private m_aStartLines()             As Long
Private m_lNames                    As Long
Private m_aFiles()                  As String
Private m_aIsLibrary()              As Boolean
'--- what the linker has found
Private m_aFunctions()              As UcsPdbFunctionType
Private m_lFunctions                As Long
Private m_aLines()                  As UcsPdbLineType
Private m_lLines                    As Long
Private m_aSections()               As UcsPdbSectionType
Private m_lSections                 As Long
'--- the file
Private m_aModules()                As UcsPdbModuleType
Private m_lModules                  As Long
Private m_aStreams()                As UcsPdbBufferType
Private m_lStreams                  As Long
Private m_uTexts                    As UcsPdbBufferType

Private Type UcsPdbBufferType
    Data()              As Byte
    Size                As Long
End Type

'--- Procedure and File are 0 for a function of the runtime. Symbol is its place in the stream of the module
Private Type UcsPdbFunctionType
    Address             As Long
    Size                As Long
    Section             As Long
    Offset              As Long
    Name                As String
    Procedure           As Long
    File                As Long
    Module              As Long
    Symbol              As Long
    Bucket              As Long
    SortKey             As String
End Type

Private Type UcsPdbLineType
    Address             As Long
    File                As Long
    Line                As Long
End Type

Private Type UcsPdbSectionType
    Address             As Long
    Size                As Long
    Flags               As Long
End Type

Private Type UcsPdbModuleType
    Name                As String
    File                As Long
    TextOffset          As Long
    First               As Long
    SymbolSize          As Long
    LineSize            As Long
End Type

'=========================================================================
' Functions
'=========================================================================

'--- an empty name is for a program without such a file. The files of the program still have their full names here
Public Sub InitPdb(sFile As String, uProgram As UcsProgram)
    Dim lIdx            As Long
    Dim sName           As String
    Dim sModule         As String

    m_sFile = sFile
    m_lFunctions = 0
    m_lLines = 0
    m_lNames = 0
    If LenB(sFile) = 0 Then
        Exit Sub
    End If
    ReDim m_baGuid(0 To 15) As Byte
    Call CoCreateGuid(VarPtr(m_baGuid(0)))
    ReDim m_aFunctions(1 To 1024) As UcsPdbFunctionType
    ReDim m_aLines(1 To 4096) As UcsPdbLineType
    ReDim m_aFiles(1 To UBound(uProgram.Files)) As String
    ReDim m_aIsLibrary(1 To UBound(uProgram.Files)) As Boolean
    For lIdx = 1 To UBound(uProgram.Files)
        m_aIsLibrary(lIdx) = IsLibraryFile(uProgram.Files(lIdx))
        m_aFiles(lIdx) = uProgram.Files(lIdx)
        If Not m_aIsLibrary(lIdx) Then
            m_aFiles(lIdx) = GetFullPath(uProgram.Files(lIdx))
        End If
    Next
    m_lNames = uProgram.ProcedureCount
    ReDim m_aNames(0 To m_lNames) As String
    ReDim m_aNameFiles(0 To m_lNames) As Long
    ReDim m_aStartLines(0 To m_lNames) As Long
    For lIdx = 1 To m_lNames
        With uProgram.Procedures(lIdx)
            sName = Replace(Replace(.Name, " [", "."), "]", vbNullString)
            If .File > 0 And .File <= UBound(m_aFiles) Then
                m_aNameFiles(lIdx) = .File
                If InStr(.Name, ".") = 0 Then
                    sModule = Mid$(m_aFiles(.File), InStrRev(m_aFiles(.File), "\") + 1)
                    If InStrRev(sModule, ".") > 1 Then
                        sModule = Left$(sModule, InStrRev(sModule, ".") - 1)
                    End If
                    sName = sModule & "." & sName
                End If
            End If
            m_aNames(lIdx) = Left$(sName, LNG_MAX_NAME)
            m_aStartLines(lIdx) = .StartLine
        End With
    Next
End Sub

Public Function HasPdb() As Boolean
    HasPdb = (LenB(m_sFile) <> 0)
End Function

'--- the number of a file in the name that the C code has for it, 0 for another file
Public Function GetLineFile(sName As String) As Long
    Dim lPos            As Long
    Dim aParts()        As String

    lPos = InStrRev(Replace(sName, "/", "\"), "\")
    aParts = Split(STR_LINE_FILE, "%1")
    If Mid$(sName, lPos + 1) Like aParts(0) & "#*" & aParts(1) Then
        GetLineFile = Val(Mid$(sName, lPos + 1 + Len(aParts(0))))
        If GetLineFile > UBound(m_aFiles) Then
            GetLineFile = 0
        ElseIf GetLineFile > 0 Then
            If m_aIsLibrary(GetLineFile) Then
                GetLineFile = 0
            End If
        End If
    End If
End Function

'--- p12 is the procedure with this number, and w12 its callback for Windows
Public Sub AddPdbFunction(ByVal lAddress As Long, sSymbol As String)
    Dim lProcedure      As Long
    Dim sPrefix         As String

    sPrefix = Left$(sSymbol, 1)
    If (sPrefix = STR_PROCEDURE_PREFIX Or sPrefix = STR_CALLBACK_PREFIX) And Len(sSymbol) < 9 Then
        If Mid$(sSymbol, 2) = CStr(Val(Mid$(sSymbol, 2))) Then
            lProcedure = Val(Mid$(sSymbol, 2))
        End If
    End If
    If lProcedure > m_lNames Then
        lProcedure = 0
    End If
    m_lFunctions = m_lFunctions + 1
    If m_lFunctions > UBound(m_aFunctions) Then
        ReDim Preserve m_aFunctions(1 To 2 * m_lFunctions) As UcsPdbFunctionType
    End If
    With m_aFunctions(m_lFunctions)
        .Address = lAddress
        .Procedure = lProcedure
        If lProcedure > 0 Then
            .Name = m_aNames(lProcedure) & IIf(sPrefix = STR_CALLBACK_PREFIX, STR_CALLBACK_NAME, vbNullString)
            .File = m_aNameFiles(lProcedure)
        Else
            .Name = Left$(sSymbol, LNG_MAX_NAME)
        End If
    End With
End Sub

Public Sub AddPdbLine(ByVal lAddress As Long, ByVal lFile As Long, ByVal lLine As Long)
    m_lLines = m_lLines + 1
    If m_lLines > UBound(m_aLines) Then
        ReDim Preserve m_aLines(1 To 2 * m_lLines) As UcsPdbLineType
    End If
    m_aLines(m_lLines).Address = lAddress
    m_aLines(m_lLines).File = lFile
    m_aLines(m_lLines).Line = lLine
End Sub

'--- what the program has to say about its file, so that a debugger finds the right one
Public Sub GetPdbRecord(baRecord() As Byte)
    Dim uRecord         As UcsPdbBufferType

    pvAddText uRecord, "RSDS", HasZero:=False
    pvAddBytes uRecord, m_baGuid, UBound(m_baGuid) + 1
    pvAddLong uRecord, 1
    pvAddText uRecord, m_sFile
    ReDim baRecord(0 To uRecord.Size - 1) As Byte
    Call CopyMemory(VarPtr(baRecord(0)), VarPtr(uRecord.Data(0)), uRecord.Size)
End Sub

'--- Headers are those of the sections in the program, as they are there
Public Function SavePdb(baHeaders() As Byte, ByVal lSections As Long) As Boolean
    Dim lIdx            As Long

    m_lSections = lSections
    ReDim m_aSections(1 To lSections) As UcsPdbSectionType
    For lIdx = 1 To lSections
        Call CopyMemory(VarPtr(m_aSections(lIdx).Size), VarPtr(baHeaders((lIdx - 1) * ucsShdSize + ucsShdVirtualSize)), 4)
        Call CopyMemory(VarPtr(m_aSections(lIdx).Address), VarPtr(baHeaders((lIdx - 1) * ucsShdSize + ucsShdAddress)), 4)
        Call CopyMemory(VarPtr(m_aSections(lIdx).Flags), VarPtr(baHeaders((lIdx - 1) * ucsShdSize + ucsShdFlags)), 4)
    Next
    pvPlaceFunctions
    pvSortLines
    pvFillModules
    m_lStreams = LNG_STREAM_SYMBOLS + m_lModules
    ReDim m_aStreams(0 To m_lStreams) As UcsPdbBufferType
    pvAddTypes m_aStreams(LNG_STREAM_TYPES)
    pvAddTypes m_aStreams(LNG_STREAM_IDS)
    pvAddBytes m_aStreams(LNG_STREAM_SECTIONS), baHeaders, lSections * ucsShdSize
    m_uTexts.Size = 0
    pvAddByte m_uTexts, 0
    For lIdx = 1 To m_lModules
        If m_aModules(lIdx).File > 0 Then
            m_aModules(lIdx).TextOffset = m_uTexts.Size
            pvAddText m_uTexts, m_aModules(lIdx).Name
        End If
        pvWriteModule lIdx, m_aStreams(LNG_STREAM_SYMBOLS + lIdx)
    Next
    pvWriteNames
    pvWriteSymbols
    pvWriteModules m_aStreams(LNG_STREAM_MODULES)
    pvWriteInfo m_aStreams(LNG_STREAM_INFO)
    SavePdb = pvSaveStreams()
    Erase m_aStreams
    Erase m_aFunctions
    Erase m_aLines
    m_uTexts.Size = 0
End Function

'--- functions and lines

'--- in the order of their addresses. A function goes to the next one or to the end of its section
Private Sub pvPlaceFunctions()
    Dim aKeys()         As Long
    Dim aOrder()        As Long
    Dim aOld()          As UcsPdbFunctionType
    Dim lOld            As Long
    Dim lIdx            As Long
    Dim bNext           As Boolean
    Dim lSection        As Long
    Dim lEnd            As Long

    lOld = m_lFunctions
    ReDim aKeys(0 To lOld) As Long
    For lIdx = 1 To lOld
        aKeys(lIdx) = m_aFunctions(lIdx).Address
    Next
    pvSortKeys aKeys, aOrder, lOld
    aOld = m_aFunctions
    m_lFunctions = 0
    For lIdx = 1 To lOld
        bNext = True
        If m_lFunctions > 0 Then
            bNext = (m_aFunctions(m_lFunctions).Address <> aOld(aOrder(lIdx)).Address)
        End If
        If bNext Then
            m_lFunctions = m_lFunctions + 1
            m_aFunctions(m_lFunctions) = aOld(aOrder(lIdx))
        ElseIf m_aFunctions(m_lFunctions).Procedure = 0 Then
            '--- the same place with two names
            m_aFunctions(m_lFunctions) = aOld(aOrder(lIdx))
        End If
    Next
    lSection = 1
    For lIdx = 1 To m_lFunctions
        With m_aFunctions(lIdx)
            Do While lSection < m_lSections And .Address >= m_aSections(lSection).Address + m_aSections(lSection).Size
                lSection = lSection + 1
            Loop
            .Section = lSection
            .Offset = .Address - m_aSections(lSection).Address
            lEnd = m_aSections(lSection).Address + m_aSections(lSection).Size
            If lIdx < m_lFunctions Then
                If m_aFunctions(lIdx + 1).Address < lEnd Then
                    lEnd = m_aFunctions(lIdx + 1).Address
                End If
            End If
            .Size = lEnd - .Address
        End With
    Next
End Sub

'--- by address, and only the last one of those with the same address
Private Sub pvSortLines()
    Dim aKeys()         As Long
    Dim aOrder()        As Long
    Dim aOld()          As UcsPdbLineType
    Dim lOld            As Long
    Dim lIdx            As Long
    Dim bNext           As Boolean

    lOld = m_lLines
    ReDim aKeys(0 To lOld) As Long
    For lIdx = 1 To lOld
        aKeys(lIdx) = m_aLines(lIdx).Address
    Next
    pvSortKeys aKeys, aOrder, lOld
    aOld = m_aLines
    m_lLines = 0
    For lIdx = 1 To lOld
        bNext = True
        If m_lLines > 0 Then
            bNext = (m_aLines(m_lLines).Address <> aOld(aOrder(lIdx)).Address)
        End If
        If bNext Then
            m_lLines = m_lLines + 1
        End If
        m_aLines(m_lLines) = aOld(aOrder(lIdx))
    Next
End Sub

'--- the numbers from 1 to Count in the order of their keys. Equal keys stay as they are
Private Sub pvSortKeys(aKeys() As Long, aOrder() As Long, ByVal lCount As Long)
    Dim aOther()        As Long
    Dim lIdx            As Long
    Dim lSize           As Long
    Dim lStart          As Long
    Dim lLeft           As Long
    Dim lRight          As Long
    Dim lMiddle         As Long
    Dim lEnd            As Long
    Dim bLeft           As Boolean

    ReDim aOrder(0 To lCount) As Long
    For lIdx = 1 To lCount
        aOrder(lIdx) = lIdx
    Next
    ReDim aOther(0 To lCount) As Long
    lSize = 1
    Do While lSize < lCount
        For lStart = 1 To lCount Step 2 * lSize
            lLeft = lStart
            lMiddle = lStart + lSize
            If lMiddle > lCount + 1 Then
                lMiddle = lCount + 1
            End If
            lRight = lMiddle
            lEnd = lMiddle + lSize
            If lEnd > lCount + 1 Then
                lEnd = lCount + 1
            End If
            For lIdx = lStart To lEnd - 1
                bLeft = (lRight >= lEnd)
                If Not bLeft And lLeft < lMiddle Then
                    bLeft = (aKeys(aOrder(lLeft)) <= aKeys(aOrder(lRight)))
                End If
                If bLeft Then
                    aOther(lIdx) = aOrder(lLeft)
                    lLeft = lLeft + 1
                Else
                    aOther(lIdx) = aOrder(lRight)
                    lRight = lRight + 1
                End If
            Next
        Next
        aOrder = aOther
        lSize = lSize * 2
    Loop
End Sub

'--- one for each file with procedures, and the last one for the runtime
Private Sub pvFillModules()
    Dim aNumbers()      As Long
    Dim lIdx            As Long

    m_lModules = 0
    ReDim m_aModules(1 To UBound(m_aFiles) + 1) As UcsPdbModuleType
    ReDim aNumbers(0 To UBound(m_aFiles)) As Long
    For lIdx = 1 To m_lFunctions
        aNumbers(m_aFunctions(lIdx).File) = 1
    Next
    For lIdx = 1 To UBound(m_aFiles) + 1
        If lIdx > UBound(m_aFiles) Then
            m_lModules = m_lModules + 1
            aNumbers(0) = m_lModules
            m_aModules(m_lModules).Name = STR_RUNTIME_MODULE
        ElseIf aNumbers(lIdx) <> 0 Then
            m_lModules = m_lModules + 1
            aNumbers(lIdx) = m_lModules
            m_aModules(m_lModules).Name = m_aFiles(lIdx)
            m_aModules(m_lModules).File = lIdx
        End If
    Next
    For lIdx = m_lFunctions To 1 Step -1
        m_aFunctions(lIdx).Module = aNumbers(m_aFunctions(lIdx).File)
        m_aModules(m_aFunctions(lIdx).Module).First = lIdx
    Next
End Sub

'--- streams of the modules

Private Sub pvWriteModule(ByVal lModule As Long, uStream As UcsPdbBufferType)
    Dim lStart          As Long
    Dim lIdx            As Long
    Dim lSymbol         As Long

    pvAddLong uStream, LNG_SYMBOLS_SIGNATURE
    lStart = pvStartSymbol(uStream, S_OBJNAME)
    pvAddLong uStream, 0
    pvAddText uStream, m_aModules(lModule).Name
    pvEndSymbol uStream, lStart
    lStart = pvStartSymbol(uStream, S_COMPILE3)
    pvAddLong uStream, 0
    pvAddWord uStream, IIf(g_bX64, LNG_CPU_X64, LNG_CPU_X86)
    For lIdx = 0 To 1
        '--- version of the compiler and of what comes after it
        pvAddWord uStream, App.Major
        pvAddWord uStream, App.Minor
        pvAddWord uStream, App.Revision
        pvAddWord uStream, 0
    Next
    pvAddText uStream, STR_PRODUCER
    pvEndSymbol uStream, lStart
    If m_aModules(lModule).First > 0 Then
        For lIdx = m_aModules(lModule).First To m_lFunctions
            If m_aFunctions(lIdx).Module = lModule Then
                lSymbol = uStream.Size
                m_aFunctions(lIdx).Symbol = lSymbol
                lStart = pvStartSymbol(uStream, S_GPROC32)
                pvAddZeros uStream, 12
                pvAddLong uStream, m_aFunctions(lIdx).Size
                pvAddLong uStream, 0
                pvAddLong uStream, m_aFunctions(lIdx).Size
                pvAddLong uStream, 0
                pvAddLong uStream, m_aFunctions(lIdx).Offset
                pvAddWord uStream, m_aFunctions(lIdx).Section
                pvAddByte uStream, 0
                pvAddText uStream, m_aFunctions(lIdx).Name
                pvEndSymbol uStream, lStart
                '--- where its end is
                pvSetLong uStream, lSymbol + 8, uStream.Size
                pvEndSymbol uStream, pvStartSymbol(uStream, S_END)
            End If
        Next
    End If
    m_aModules(lModule).SymbolSize = uStream.Size
    If m_aModules(lModule).File > 0 Then
        '--- the only file of the module, without a checksum
        pvAddLong uStream, DEBUG_S_FILECHKSMS
        pvAddLong uStream, 8
        pvAddLong uStream, m_aModules(lModule).TextOffset
        pvAddLong uStream, 0
        For lIdx = m_aModules(lModule).First To m_lFunctions
            If m_aFunctions(lIdx).Module = lModule Then
                pvWriteLines m_aFunctions(lIdx), uStream
            End If
        Next
    End If
    m_aModules(lModule).LineSize = uStream.Size - m_aModules(lModule).SymbolSize
    pvAddLong uStream, 0
End Sub

Private Sub pvWriteLines(uFunction As UcsPdbFunctionType, uStream As UcsPdbBufferType)
    Dim lIdx            As Long
    Dim lStart          As Long
    Dim lCount          As Long
    Dim lLine           As Long
    Dim lLast           As Long

    lStart = uStream.Size
    For lIdx = pvFindLine(uFunction.Address) To m_lLines
        If m_aLines(lIdx).Address >= uFunction.Address + uFunction.Size Then
            Exit For
        ElseIf m_aLines(lIdx).File = uFunction.File Then
            lLine = m_aLines(lIdx).Line
            Do While lLine < m_aStartLines(uFunction.Procedure)
                '--- TCC has only 16 bits for the number
                lLine = lLine + LNG_SHORT_LINES
            Loop
            If lLine <> lLast And lLine <= LNG_MAX_LINE Then
                If lCount = 0 Then
                    pvAddLong uStream, DEBUG_S_LINES
                    pvAddLong uStream, 0
                    pvAddLong uStream, uFunction.Offset
                    pvAddWord uStream, uFunction.Section
                    pvAddWord uStream, 0
                    pvAddLong uStream, uFunction.Size
                    '--- the place of the file in the table before
                    pvAddLong uStream, 0
                    pvAddLong uStream, 0
                    pvAddLong uStream, 0
                End If
                '--- everything before the first statement belongs to the first line
                pvAddLong uStream, IIf(lCount = 0, 0, m_aLines(lIdx).Address - uFunction.Address)
                pvAddLong uStream, lLine Or LNG_IS_STATEMENT
                lCount = lCount + 1
                lLast = lLine
            End If
        End If
    Next
    If lCount > 0 Then
        pvSetLong uStream, lStart + 4, uStream.Size - lStart - 8
        pvSetLong uStream, lStart + 24, lCount
        pvSetLong uStream, lStart + 28, 12 + 8 * lCount
    End If
End Sub

'--- the first line that is not before the address
Private Function pvFindLine(ByVal lAddress As Long) As Long
    Dim lLast           As Long
    Dim lMiddle         As Long

    pvFindLine = 1
    lLast = m_lLines + 1
    Do While pvFindLine < lLast
        lMiddle = (pvFindLine + lLast) \ 2
        If m_aLines(lMiddle).Address < lAddress Then
            pvFindLine = lMiddle + 1
        Else
            lLast = lMiddle
        End If
    Loop
End Function

'--- a record has the size of what follows it, and the next one starts at a multiple of 4
Private Function pvStartSymbol(uStream As UcsPdbBufferType, ByVal lKind As Long) As Long
    pvStartSymbol = uStream.Size
    pvAddWord uStream, 0
    pvAddWord uStream, lKind
End Function

Private Sub pvEndSymbol(uStream As UcsPdbBufferType, ByVal lStart As Long)
    Dim lSize           As Long

    pvAlign uStream
    lSize = uStream.Size - lStart - 2
    Call CopyMemory(VarPtr(uStream.Data(lStart)), VarPtr(lSize), 2)
End Sub

'--- other streams

Private Sub pvAddTypes(uStream As UcsPdbBufferType)
    pvAddLong uStream, LNG_TYPES_VERSION
    pvAddLong uStream, LNG_TYPE_HEADER
    pvAddLong uStream, LNG_FIRST_TYPE
    pvAddLong uStream, LNG_FIRST_TYPE
    pvAddLong uStream, 0
    pvAddWord uStream, LNG_NO_STREAM
    pvAddWord uStream, LNG_NO_STREAM
    pvAddLong uStream, 4
    pvAddLong uStream, LNG_TYPE_BUCKETS
    pvAddZeros uStream, 24
End Sub

Private Sub pvWriteInfo(uStream As UcsPdbBufferType)
    Const STR_NAMES     As String = "/names"

    pvAddLong uStream, LNG_INFO_VERSION
    pvAddLong uStream, DateDiff("s", #1/1/1970#, Now)
    pvAddLong uStream, 1
    pvAddBytes uStream, m_baGuid, UBound(m_baGuid) + 1
    '--- a table with the number of one stream
    pvAddLong uStream, Len(STR_NAMES) + 1
    pvAddText uStream, STR_NAMES
    pvAddLong uStream, 1
    pvAddLong uStream, 8
    pvAddLong uStream, 1
    pvAddLong uStream, 2 ^ ((pvGetHash(STR_NAMES) And &HFFFF&) Mod 8)
    pvAddLong uStream, 0
    pvAddLong uStream, 0
    pvAddLong uStream, LNG_STREAM_NAMES
    pvAddLong uStream, LNG_INFO_FEATURES
End Sub

'--- the names of the files, found by their place
Private Sub pvWriteNames()
    Dim lBuckets        As Long
    Dim lCount          As Long
    Dim aBuckets()      As Long
    Dim lIdx            As Long
    Dim lBucket         As Long

    lBuckets = 1
    For lIdx = 1 To m_lModules
        If m_aModules(lIdx).File > 0 Then
            lCount = lCount + 1
            If lBuckets * 3 \ 4 < lCount Then
                lBuckets = lBuckets * 3 \ 2 + 1
            End If
        End If
    Next
    ReDim aBuckets(0 To lBuckets - 1) As Long
    For lIdx = 1 To m_lModules
        If m_aModules(lIdx).File > 0 Then
            lBucket = pvGetRemainder(pvGetHash(m_aModules(lIdx).Name), lBuckets)
            Do While aBuckets(lBucket) <> 0
                lBucket = (lBucket + 1) Mod lBuckets
            Loop
            aBuckets(lBucket) = m_aModules(lIdx).TextOffset
        End If
    Next
    pvAddLong m_aStreams(LNG_STREAM_NAMES), LNG_NAMES_SIGNATURE
    pvAddLong m_aStreams(LNG_STREAM_NAMES), 1
    pvAddLong m_aStreams(LNG_STREAM_NAMES), m_uTexts.Size
    pvAddBytes m_aStreams(LNG_STREAM_NAMES), m_uTexts.Data, m_uTexts.Size
    pvAddLong m_aStreams(LNG_STREAM_NAMES), lBuckets
    For lIdx = 0 To lBuckets - 1
        pvAddLong m_aStreams(LNG_STREAM_NAMES), aBuckets(lIdx)
    Next
    pvAddLong m_aStreams(LNG_STREAM_NAMES), lCount
End Sub

'--- all functions twice: with their addresses, and with their places in the modules
Private Sub pvWriteSymbols()
    Dim aPublics()      As Long
    Dim aGlobals()      As Long
    Dim lIdx            As Long
    Dim lStart          As Long
    Dim uHash           As UcsPdbBufferType

    ReDim aPublics(0 To m_lFunctions) As Long
    ReDim aGlobals(0 To m_lFunctions) As Long
    For lIdx = 1 To m_lFunctions
        m_aFunctions(lIdx).Bucket = pvGetRemainder(pvGetHash(m_aFunctions(lIdx).Name), LNG_BUCKETS)
        m_aFunctions(lIdx).SortKey = pvGetSortKey(m_aFunctions(lIdx).Name)
        aPublics(lIdx) = m_aStreams(LNG_STREAM_SYMBOLS).Size
        lStart = pvStartSymbol(m_aStreams(LNG_STREAM_SYMBOLS), S_PUB32)
        pvAddLong m_aStreams(LNG_STREAM_SYMBOLS), LNG_PUBLIC_FUNCTION
        pvAddLong m_aStreams(LNG_STREAM_SYMBOLS), m_aFunctions(lIdx).Offset
        pvAddWord m_aStreams(LNG_STREAM_SYMBOLS), m_aFunctions(lIdx).Section
        pvAddText m_aStreams(LNG_STREAM_SYMBOLS), m_aFunctions(lIdx).Name
        pvEndSymbol m_aStreams(LNG_STREAM_SYMBOLS), lStart
    Next
    For lIdx = 1 To m_lFunctions
        aGlobals(lIdx) = m_aStreams(LNG_STREAM_SYMBOLS).Size
        lStart = pvStartSymbol(m_aStreams(LNG_STREAM_SYMBOLS), S_PROCREF)
        pvAddLong m_aStreams(LNG_STREAM_SYMBOLS), 0
        pvAddLong m_aStreams(LNG_STREAM_SYMBOLS), m_aFunctions(lIdx).Symbol
        pvAddWord m_aStreams(LNG_STREAM_SYMBOLS), m_aFunctions(lIdx).Module
        pvAddText m_aStreams(LNG_STREAM_SYMBOLS), m_aFunctions(lIdx).Name
        pvEndSymbol m_aStreams(LNG_STREAM_SYMBOLS), lStart
    Next
    pvAddHash aGlobals, m_aStreams(LNG_STREAM_GLOBALS)
    pvAddHash aPublics, uHash
    pvAddLong m_aStreams(LNG_STREAM_PUBLICS), uHash.Size
    pvAddLong m_aStreams(LNG_STREAM_PUBLICS), 4 * m_lFunctions
    pvAddZeros m_aStreams(LNG_STREAM_PUBLICS), 20
    pvAddBytes m_aStreams(LNG_STREAM_PUBLICS), uHash.Data, uHash.Size
    For lIdx = 1 To m_lFunctions
        '--- in the order of the addresses
        pvAddLong m_aStreams(LNG_STREAM_PUBLICS), aPublics(lIdx)
    Next
End Sub

'--- a table to find the symbols at these places by name
Private Sub pvAddHash(aPlaces() As Long, uStream As UcsPdbBufferType)
    Dim aHeads()        As Long
    Dim aNext()         As Long
    Dim lIdx            As Long
    Dim lBucket         As Long
    Dim lPrevious       As Long
    Dim lCurrent        As Long
    Dim uRecords        As UcsPdbBufferType
    Dim uBuckets        As UcsPdbBufferType
    Dim aBits(0 To LNG_BUCKET_WORDS - 1) As Long
    Dim lRecords        As Long

    ReDim aHeads(0 To LNG_BUCKETS - 1) As Long
    ReDim aNext(0 To m_lFunctions) As Long
    For lIdx = 1 To m_lFunctions
        lBucket = m_aFunctions(lIdx).Bucket
        lPrevious = 0
        lCurrent = aHeads(lBucket)
        Do While lCurrent <> 0
            If StrComp(m_aFunctions(lCurrent).SortKey, m_aFunctions(lIdx).SortKey, vbBinaryCompare) > 0 Then
                Exit Do
            End If
            lPrevious = lCurrent
            lCurrent = aNext(lCurrent)
        Loop
        aNext(lIdx) = lCurrent
        If lPrevious = 0 Then
            aHeads(lBucket) = lIdx
        Else
            aNext(lPrevious) = lIdx
        End If
    Next
    For lBucket = 0 To LNG_BUCKETS - 1
        If aHeads(lBucket) <> 0 Then
            If lBucket Mod 32 = 31 Then
                aBits(lBucket \ 32) = aBits(lBucket \ 32) Or &H80000000
            Else
                aBits(lBucket \ 32) = aBits(lBucket \ 32) Or 2 ^ (lBucket Mod 32)
            End If
            pvAddLong uBuckets, lRecords * LNG_BUCKET_ENTRY
            lCurrent = aHeads(lBucket)
            Do While lCurrent <> 0
                pvAddLong uRecords, aPlaces(lCurrent) + 1
                pvAddLong uRecords, 1
                lRecords = lRecords + 1
                lCurrent = aNext(lCurrent)
            Loop
        End If
    Next
    pvAddLong uStream, -1
    pvAddLong uStream, LNG_HASH_VERSION
    pvAddLong uStream, uRecords.Size
    pvAddLong uStream, LNG_BUCKET_WORDS * 4 + uBuckets.Size
    pvAddBytes uStream, uRecords.Data, uRecords.Size
    For lIdx = 0 To LNG_BUCKET_WORDS - 1
        pvAddLong uStream, aBits(lIdx)
    Next
    pvAddBytes uStream, uBuckets.Data, uBuckets.Size
End Sub

'--- the order inside of a bucket is the one that DIA expects: short names first, then by their bytes in UTF-8. Capital letters
'--- are the same as small ones, but only in names without other characters
Private Function pvGetSortKey(sName As String) As String
    Dim baName()        As Byte
    Dim lIdx            As Long

    pvEncode sName, baName
    If UBound(baName) = Len(sName) Then
        pvGetSortKey = LCase$(sName)
    Else
        pvGetSortKey = String$(UBound(baName), 0)
        For lIdx = 1 To UBound(baName)
            Mid$(pvGetSortKey, lIdx, 1) = ChrW$(baName(lIdx - 1))
        Next
    End If
    pvGetSortKey = ChrW$(Len(pvGetSortKey) + 1) & pvGetSortKey
End Function

'--- the modules, which places in the program are theirs, and their files
Private Sub pvWriteModules(uStream As UcsPdbBufferType)
    Dim uModules        As UcsPdbBufferType
    Dim uPlaces         As UcsPdbBufferType
    Dim uMap            As UcsPdbBufferType
    Dim uFiles          As UcsPdbBufferType
    Dim uNames          As UcsPdbBufferType
    Dim lIdx            As Long
    Dim lFiles          As Long
    Dim lLast           As Long
    Dim uEmpty          As UcsPdbBufferType

    For lIdx = 1 To m_lModules
        With m_aModules(lIdx)
            pvAddLong uModules, 0
            pvAddPlace .First, .First, lIdx, uModules
            pvAddWord uModules, 0
            pvAddWord uModules, LNG_STREAM_SYMBOLS + lIdx
            pvAddLong uModules, .SymbolSize
            pvAddLong uModules, 0
            pvAddLong uModules, .LineSize
            pvAddWord uModules, Abs(.File > 0)
            pvAddWord uModules, 0
            pvAddZeros uModules, 12
            pvAddText uModules, .Name
            pvAddText uModules, .Name
            pvAlign uModules
        End With
    Next
    pvAddLong uPlaces, LNG_PLACES_VERSION
    lIdx = 1
    Do While lIdx <= m_lFunctions
        '--- neighbours of the same module are one place
        lLast = lIdx
        Do While lLast < m_lFunctions
            If m_aFunctions(lLast + 1).Module <> m_aFunctions(lIdx).Module Or m_aFunctions(lLast + 1).Section <> m_aFunctions(lIdx).Section Then
                Exit Do
            End If
            lLast = lLast + 1
        Loop
        pvAddPlace lIdx, lLast, m_aFunctions(lIdx).Module, uPlaces
        lIdx = lLast + 1
    Loop
    pvAddWord uMap, m_lSections + 1
    pvAddWord uMap, m_lSections + 1
    For lIdx = 1 To m_lSections + 1
        If lIdx <= m_lSections Then
            pvAddWord uMap, &H109 Or IIf((m_aSections(lIdx).Flags And IMAGE_SCN_MEM_WRITE) <> 0, 2, 0) Or IIf((m_aSections(lIdx).Flags And IMAGE_SCN_MEM_EXECUTE) <> 0, 4, 0)
        Else
            pvAddWord uMap, &H208
        End If
        pvAddLong uMap, 0
        pvAddWord uMap, lIdx
        pvAddLong uMap, -1
        pvAddLong uMap, 0
        If lIdx <= m_lSections Then
            pvAddLong uMap, m_aSections(lIdx).Size
        Else
            pvAddLong uMap, -1
        End If
    Next
    For lIdx = 1 To m_lModules
        lFiles = lFiles + Abs(m_aModules(lIdx).File > 0)
    Next
    pvAddWord uFiles, m_lModules
    pvAddWord uFiles, lFiles
    lFiles = 0
    For lIdx = 1 To m_lModules
        pvAddWord uFiles, lFiles
        lFiles = lFiles + Abs(m_aModules(lIdx).File > 0)
    Next
    For lIdx = 1 To m_lModules
        pvAddWord uFiles, Abs(m_aModules(lIdx).File > 0)
    Next
    For lIdx = 1 To m_lModules
        If m_aModules(lIdx).File > 0 Then
            pvAddLong uFiles, uNames.Size
            pvAddText uNames, m_aModules(lIdx).Name
        End If
    Next
    pvAddBytes uFiles, uNames.Data, uNames.Size
    pvAlign uFiles
    '--- a table without names, for changes while a program runs
    pvAddLong uEmpty, LNG_NAMES_SIGNATURE
    pvAddLong uEmpty, 1
    pvAddLong uEmpty, 4
    pvAddLong uEmpty, 0
    pvAddLong uEmpty, 1
    pvAddLong uEmpty, 0
    pvAddLong uEmpty, 0
    pvAddLong uStream, -1
    pvAddLong uStream, LNG_MODULES_VERSION
    pvAddLong uStream, 1
    pvAddWord uStream, LNG_STREAM_GLOBALS
    pvAddWord uStream, LNG_TOOL_VERSION
    pvAddWord uStream, LNG_STREAM_PUBLICS
    pvAddWord uStream, LNG_TOOL_VERSION
    pvAddWord uStream, LNG_STREAM_SYMBOLS
    pvAddWord uStream, 0
    pvAddLong uStream, uModules.Size
    pvAddLong uStream, uPlaces.Size
    pvAddLong uStream, uMap.Size
    pvAddLong uStream, uFiles.Size
    pvAddLong uStream, 0
    pvAddLong uStream, 0
    pvAddLong uStream, 22
    pvAddLong uStream, uEmpty.Size
    pvAddWord uStream, 0
    pvAddWord uStream, IIf(g_bX64, IMAGE_FILE_MACHINE_AMD64, IMAGE_FILE_MACHINE_I386)
    pvAddLong uStream, 0
    pvAddBytes uStream, uModules.Data, uModules.Size
    pvAddBytes uStream, uPlaces.Data, uPlaces.Size
    pvAddBytes uStream, uMap.Data, uMap.Size
    pvAddBytes uStream, uFiles.Data, uFiles.Size
    pvAddBytes uStream, uEmpty.Data, uEmpty.Size
    For lIdx = 0 To 10
        '--- streams that only some programs have, the sixth one is for sections
        pvAddWord uStream, IIf(lIdx = 5, LNG_STREAM_SECTIONS, LNG_NO_STREAM)
    Next
End Sub

'--- the functions from First to Last, 0 for a module without code
Private Sub pvAddPlace(ByVal lFirst As Long, ByVal lLast As Long, ByVal lModule As Long, uStream As UcsPdbBufferType)
    If lFirst = 0 Then
        pvAddLong uStream, &HFFFF&
        pvAddLong uStream, 0
        pvAddLong uStream, -1
        pvAddLong uStream, 0
    Else
        pvAddLong uStream, m_aFunctions(lFirst).Section
        pvAddLong uStream, m_aFunctions(lFirst).Offset
        pvAddLong uStream, m_aFunctions(lLast).Offset + m_aFunctions(lLast).Size - m_aFunctions(lFirst).Offset
        pvAddLong uStream, m_aSections(m_aFunctions(lFirst).Section).Flags
    End If
    pvAddLong uStream, lModule - 1
    pvAddLong uStream, 0
    pvAddLong uStream, 0
End Sub

'--- the hash of a name in all tables, the same for small and capital letters
Private Function pvGetHash(sName As String) As Long
    Dim baName()        As Byte
    Dim lPos            As Long
    Dim lSize           As Long
    Dim lValue          As Long

    pvEncode sName, baName
    lSize = UBound(baName)
    Do While lPos < lSize
        lValue = 0
        If lSize - lPos >= 4 Then
            Call CopyMemory(VarPtr(lValue), VarPtr(baName(lPos)), 4)
            lPos = lPos + 4
        ElseIf lSize - lPos >= 2 Then
            Call CopyMemory(VarPtr(lValue), VarPtr(baName(lPos)), 2)
            lPos = lPos + 2
        Else
            lValue = baName(lPos)
            lPos = lPos + 1
        End If
        pvGetHash = pvGetHash Xor lValue
    Loop
    pvGetHash = pvGetHash Or &H20202020
    pvGetHash = pvGetHash Xor pvShiftRight(pvGetHash, 11)
    pvGetHash = pvGetHash Xor pvShiftRight(pvGetHash, 16)
End Function

Private Function pvShiftRight(ByVal lValue As Long, ByVal lBits As Long) As Long
    pvShiftRight = (lValue And &H7FFFFFFF) \ 2 ^ lBits
    If lValue < 0 Then
        pvShiftRight = pvShiftRight Or 2 ^ (31 - lBits)
    End If
End Function

'--- of a number without a sign
Private Function pvGetRemainder(ByVal lValue As Long, ByVal lDivisor As Long) As Long
    Dim dblValue        As Double

    dblValue = lValue
    If lValue < 0 Then
        dblValue = dblValue + 4294967296#
    End If
    pvGetRemainder = dblValue - Int(dblValue / lDivisor) * lDivisor
End Function

'--- the file

'--- streams are in blocks, and the last stream lists them. Two blocks of each 4096 tell which ones are free
Private Function pvSaveStreams() As Boolean
    Dim uFile           As UcsPdbBufferType
    Dim uDirectory      As UcsPdbBufferType
    Dim uBlocks         As UcsPdbBufferType
    Dim lNext           As Long
    Dim lIdx            As Long
    Dim uLast           As UcsPdbBufferType
    Dim lPos            As Long
    Dim lBlock          As Long

    lNext = LNG_FIRST_BLOCK
    pvAddLong uDirectory, m_lStreams + 1
    For lIdx = 0 To m_lStreams
        pvAddLong uDirectory, m_aStreams(lIdx).Size
    Next
    For lIdx = 0 To m_lStreams
        pvAddStream m_aStreams(lIdx), uFile, lNext, uDirectory
        Erase m_aStreams(lIdx).Data
    Next
    pvAddStream uDirectory, uFile, lNext, uBlocks
    pvAddStream uBlocks, uFile, lNext, uLast
    If (lNext - 1) Mod LNG_BLOCK_SIZE = 0 Then
        '--- the two blocks at the start of a group are always there
        lNext = lNext + 2
    End If
    pvReserve uFile, lNext * LNG_BLOCK_SIZE
    uFile.Size = lNext * LNG_BLOCK_SIZE
    Do While lPos * LNG_BLOCK_SIZE + 2 < lNext
        For lIdx = 1 To 2
            lBlock = lPos * LNG_BLOCK_SIZE + lIdx
            pvFillFreeBlocks uFile, lBlock * LNG_BLOCK_SIZE, lPos * LNG_BLOCKS_PER_MAP, lNext
        Next
        lPos = lPos + 1
    Loop
    pvSetText uFile, 0, STR_SIGNATURE & vbCrLf & Chr$(26) & "DS"
    pvSetLong uFile, 32, LNG_BLOCK_SIZE
    pvSetLong uFile, 36, 1
    pvSetLong uFile, 40, lNext
    pvSetLong uFile, 44, uDirectory.Size
    Call CopyMemory(VarPtr(uFile.Data(52)), VarPtr(uLast.Data(0)), 4)
    pvSaveStreams = WriteBinaryFile(m_sFile, uFile.Data, uFile.Size)
End Function

'--- the numbers of the blocks go to the end of List
Private Sub pvAddStream(uStream As UcsPdbBufferType, uFile As UcsPdbBufferType, lNext As Long, uList As UcsPdbBufferType)
    Dim lPos            As Long
    Dim lSize           As Long
    Dim lStreamSize     As Long

    lStreamSize = uStream.Size
    Do While lPos < lStreamSize
        If lNext Mod LNG_BLOCK_SIZE = 1 Then
            lNext = lNext + 2
        End If
        lSize = lStreamSize - lPos
        If lSize > LNG_BLOCK_SIZE Then
            lSize = LNG_BLOCK_SIZE
        End If
        pvReserve uFile, (lNext + 1) * LNG_BLOCK_SIZE
        Call CopyMemory(VarPtr(uFile.Data(lNext * LNG_BLOCK_SIZE)), VarPtr(uStream.Data(lPos)), lSize)
        pvAddLong uList, lNext
        lNext = lNext + 1
        lPos = lPos + lSize
    Loop
End Sub

'--- a bit for each block, set when it is free
Private Sub pvFillFreeBlocks(uFile As UcsPdbBufferType, ByVal lStart As Long, ByVal lFirst As Long, ByVal lCount As Long)
    Dim lIdx            As Long
    Dim lUsed           As Long

    lUsed = lCount - lFirst
    For lIdx = 0 To LNG_BLOCK_SIZE - 1
        If lUsed >= 8 Then
            lUsed = lUsed - 8
        ElseIf lUsed > 0 Then
            uFile.Data(lStart + lIdx) = 256 - 2 ^ lUsed
            lUsed = 0
        Else
            uFile.Data(lStart + lIdx) = 255
        End If
    Next
End Sub

'--- bytes

'--- in UTF-8, with a zero at the end
Private Sub pvEncode(sText As String, baText() As Byte)
    Dim lSize           As Long

    lSize = WideCharToMultiByte(CP_UTF8, 0, StrPtr(sText), Len(sText), 0, 0, 0, 0)
    ReDim baText(0 To lSize) As Byte
    If lSize > 0 Then
        Call WideCharToMultiByte(CP_UTF8, 0, StrPtr(sText), Len(sText), VarPtr(baText(0)), lSize, 0, 0)
    End If
End Sub

Private Sub pvReserve(uBuffer As UcsPdbBufferType, ByVal lSize As Long)
    If uBuffer.Size = 0 Then
        ReDim uBuffer.Data(0 To lSize + 255) As Byte
        '--- the size is kept by the caller, so the array has to stay after this
        uBuffer.Size = 1
    ElseIf lSize > UBound(uBuffer.Data) Then
        ReDim Preserve uBuffer.Data(0 To lSize + lSize \ 2) As Byte
    End If
End Sub

Private Sub pvAddZeros(uBuffer As UcsPdbBufferType, ByVal lSize As Long)
    If uBuffer.Size = 0 Then
        ReDim uBuffer.Data(0 To lSize + 255) As Byte
    ElseIf uBuffer.Size + lSize > UBound(uBuffer.Data) Then
        ReDim Preserve uBuffer.Data(0 To (uBuffer.Size + lSize) * 2) As Byte
    End If
    uBuffer.Size = uBuffer.Size + lSize
End Sub

Private Sub pvAddByte(uBuffer As UcsPdbBufferType, ByVal bytValue As Byte)
    pvAddZeros uBuffer, 1
    uBuffer.Data(uBuffer.Size - 1) = bytValue
End Sub

Private Sub pvAddWord(uBuffer As UcsPdbBufferType, ByVal lValue As Long)
    pvAddZeros uBuffer, 2
    Call CopyMemory(VarPtr(uBuffer.Data(uBuffer.Size - 2)), VarPtr(lValue), 2)
End Sub

Private Sub pvAddLong(uBuffer As UcsPdbBufferType, ByVal lValue As Long)
    pvAddZeros uBuffer, 4
    pvSetLong uBuffer, uBuffer.Size - 4, lValue
End Sub

Private Sub pvSetLong(uBuffer As UcsPdbBufferType, ByVal lPos As Long, ByVal lValue As Long)
    Call CopyMemory(VarPtr(uBuffer.Data(lPos)), VarPtr(lValue), 4)
End Sub

Private Sub pvAddBytes(uBuffer As UcsPdbBufferType, baData() As Byte, ByVal lSize As Long)
    If lSize > 0 Then
        pvAddZeros uBuffer, lSize
        Call CopyMemory(VarPtr(uBuffer.Data(uBuffer.Size - lSize)), VarPtr(baData(0)), lSize)
    End If
End Sub

Private Sub pvAddText(uBuffer As UcsPdbBufferType, sText As String, Optional ByVal HasZero As Boolean = True)
    Dim baText()        As Byte

    pvEncode sText, baText
    pvAddBytes uBuffer, baText, UBound(baText) + IIf(HasZero, 1, 0)
End Sub

Private Sub pvSetText(uBuffer As UcsPdbBufferType, ByVal lPos As Long, sText As String)
    Dim baText()        As Byte

    pvEncode sText, baText
    Call CopyMemory(VarPtr(uBuffer.Data(lPos)), VarPtr(baText(0)), UBound(baText))
End Sub

Private Sub pvAlign(uBuffer As UcsPdbBufferType)
    pvAddZeros uBuffer, (4 - uBuffer.Size Mod 4) Mod 4
End Sub
