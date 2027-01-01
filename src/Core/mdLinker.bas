Attribute VB_Name = "mdLinker"
'=========================================================================
'
' VeryBasic
'
' Joins COFF object files into a DLL, or with a stub into a program
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsCoffHeaderEnum
    ucsCofSectionCount = 2
    ucsCofSymbols = 8
    ucsCofSymbolCount = 12
    ucsCofOptionalSize = 16
    ucsCofSize = 20
End Enum

'--- files made with /bigobj
Public Enum UcsBigHeaderEnum
    ucsBigVersion = 4
    ucsBigMachine = 6
    ucsBigClassId = 12
    ucsBigSectionCount = 44
    ucsBigSymbols = 48
    ucsBigSymbolCount = 52
    ucsBigSize = 56
End Enum

Public Enum UcsSectionHeaderEnum
    ucsShdVirtualSize = 8
    ucsShdAddress = 12
    ucsShdRawSize = 16
    ucsShdRawStart = 20
    ucsShdRelocStart = 24
    ucsShdRelocCount = 32
    ucsShdFlags = 36
    ucsShdSize = 40
End Enum

Public Enum UcsCoffRecordEnum
    ucsCrcLongName = 4
    ucsCrcValue = 8
    ucsCrcSection = 12
    ucsCrcClass = 16
    ucsCrcAuxCount = 17
    ucsCrcSymbolSize = 18
    ucsCrcAuxSelection = 14
    ucsCrcRelocSymbol = 4
    ucsCrcRelocKind = 8
    ucsCrcRelocSize = 10
End Enum

'=========================================================================
' API
'=========================================================================

'--- headers
Private Const IMAGE_SUBSYSTEM_WINDOWS_GUI   As Long = 2
Private Const IMAGE_FILE_EXECUTABLE_IMAGE   As Long = &H2
Private Const IMAGE_SUBSYSTEM_WINDOWS_CUI   As Long = 3
Private Const IMAGE_NUMBEROF_DIRECTORY_ENTRIES As Long = 16
Private Const IMAGE_FILE_LARGE_ADDRESS_AWARE As Long = &H20
Private Const IMAGE_DLL_HIGH_ENTROPY_VA     As Long = &H20
Private Const IMAGE_DLL_DYNAMIC_BASE        As Long = &H40
Private Const IMAGE_SIZEOF_OPTIONAL_HEADER  As Long = &HE0
Private Const IMAGE_SIZEOF_OPTIONAL_HEADER64 As Long = &HF0
Private Const IMAGE_DLL_NX_COMPAT           As Long = &H100
Private Const IMAGE_FILE_32BIT_MACHINE      As Long = &H100
Private Const IMAGE_NT_OPTIONAL_HDR_MAGIC   As Long = &H10B
Private Const IMAGE_NT_OPTIONAL_HDR64_MAGIC As Long = &H20B
Private Const IMAGE_FILE_DLL                As Long = &H2000
Private Const IMAGE_NT_SIGNATURE            As Long = &H4550
Private Const IMAGE_DOS_SIGNATURE           As Long = &H5A4D
'--- machines
Private Const IMAGE_FILE_MACHINE_I386       As Long = &H14C
Private Const IMAGE_FILE_MACHINE_AMD64      As Long = &H8664&
'--- sections
Private Const IMAGE_SCN_CNT_CODE            As Long = &H20
Private Const IMAGE_SCN_CNT_INITIALIZED_DATA As Long = &H40
Private Const IMAGE_SCN_CNT_UNINITIALIZED_DATA As Long = &H80
Private Const IMAGE_SCN_LNK_INFO            As Long = &H200
Private Const IMAGE_SCN_LNK_REMOVE          As Long = &H800
Private Const IMAGE_SCN_ALIGN_1BYTES        As Long = &H100000
Private Const IMAGE_SCN_ALIGN_MASK          As Long = &HF00000
Private Const IMAGE_SCN_LNK_NRELOC_OVFL     As Long = &H1000000
Private Const IMAGE_SCN_MEM_DISCARDABLE     As Long = &H2000000
Private Const IMAGE_SCN_MEM_EXECUTE         As Long = &H20000000
Private Const IMAGE_SCN_MEM_READ            As Long = &H40000000
Private Const IMAGE_SCN_MEM_WRITE           As Long = &H80000000
'--- classes of symbols
Private Const IMAGE_SYM_CLASS_EXTERNAL      As Long = 2
Private Const IMAGE_SYM_CLASS_STATIC        As Long = 3
Private Const IMAGE_SYM_CLASS_WEAK_EXTERNAL As Long = 105
'--- relocations
Private Const IMAGE_REL_I386_ABSOLUTE       As Long = 0
Private Const IMAGE_REL_I386_DIR32          As Long = 6
Private Const IMAGE_REL_I386_DIR32NB        As Long = 7
Private Const IMAGE_REL_I386_SECTION        As Long = 10
Private Const IMAGE_REL_I386_SECREL         As Long = 11
Private Const IMAGE_REL_I386_REL32          As Long = 20
Private Const IMAGE_REL_AMD64_ABSOLUTE      As Long = 0
Private Const IMAGE_REL_AMD64_ADDR64        As Long = 1
Private Const IMAGE_REL_AMD64_ADDR32NB      As Long = 3
Private Const IMAGE_REL_AMD64_REL32         As Long = 4
Private Const IMAGE_REL_AMD64_REL32_5       As Long = 9
Private Const IMAGE_REL_AMD64_SECTION       As Long = 10
Private Const IMAGE_REL_AMD64_SECREL        As Long = 11
'--- debug information
Private Const IMAGE_DEBUG_TYPE_CODEVIEW     As Long = 2
Private Const IMAGE_SIZEOF_DEBUG_DIRECTORY  As Long = 28
Private Const DEBUG_S_LINES                 As Long = &HF2
Private Const DEBUG_S_STRINGTABLE           As Long = &HF3
Private Const DEBUG_S_FILECHKSMS            As Long = &HF4

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

'--- file header
Private Const LNG_DOS_NEW_HEADER        As Long = &H3C
Private Const LNG_DOS_SIZE              As Long = &H40
Private Const LNG_HEADER_SIZE           As Long = &H400
Private Const LNG_DIRECTORIES64         As Long = 16
Private Const LNG_LINKER_VERSION        As Long = 6
Private Const LNG_WINDOWS_VERSION       As Long = 4
Private Const LNG_WINDOWS_VERSION64     As Long = &H20005
'--- sections
Private Const LNG_NAME_SIZE             As Long = 8
Private Const LNG_PAGE_SIZE             As Long = &H1000
Private Const LNG_FILE_ALIGN            As Long = &H200
Private Const LNG_DEFAULT_ALIGN         As Long = 16
Private Const LNG_EXCEPTION_SIZE        As Long = 12
'--- lines of the source
Private Const STR_CODEVIEW              As String = ".debug$S"
Private Const LNG_LINE_SIZE             As Long = 12
Private Const LNG_MAX_LINE              As Long = &HFFFFFF
Private Const LNG_NO_LINE               As Long = &HF00000
'--- addresses
Private Const LNG_IMAGE_BASE            As Long = &H10000000
Private Const LNG_PROGRAM_BASE          As Long = &H400000
Private Const LNG_LIBRARY_BASE          As Long = &H10000000
Private Const LNG_PROGRAM_BASE64        As Long = &H40000000
Private Const LNG_LIBRARY_BASE64        As Long = &H80000000
Private Const LNG_IMAGE_BASE64_HIGH     As Long = 1
Private Const LNG_HIGHLOW               As Long = &H3000
Private Const LNG_DIR64                 As Long = &HA000&
'--- stack
Private Const LNG_STACK_RESERVE         As Long = &H100000
Private Const LNG_STACK_COMMIT          As Long = &H1000
Private Const LNG_NATIVE_STACK          As Long = &H4000000
Private Const STR_TCC_STACK_CODE        As String = "872C24558D6C24045189E981E90010000085012D001000003D001000007DEC29C1850189E089CC8B08FF6004"
Private Const STR_TCC_STACK_CODE64      As String = "48872C2455488D6C2408514889E94863C04881E900100000488501482D00100000483D001000007DE84829C14885014889E04889CC488B08FF6008"
'--- symbols
Private Const LNG_BUCKETS               As Long = 65536
Private Const LNG_HASH_FACTOR           As Long = 31
Private Const LNG_SLASH                 As Long = 47
Private Const LNG_BIG_SYMBOL_SIZE       As Long = 20
Private Const LNG_BIG_EXTRA             As Long = 2
Private Const STR_BIG_CLASS_ID          As String = "C7A1BAD1EEBAA94BAF20FAF66AA4DCB8"
Private Const STR_LIBRARY_START         As String = "DllGetClassObject"
Private Const STR_LIBRARY_MAIN          As String = "DllMain"
Private Const STR_LIBRARY_FUNCTIONS     As String = "DllCanUnloadNow DllInstall DllRegisterServer DllUnregisterServer"
Private Const STR_LINKS                 As String = "vb_links"
'--- buffers
Private Const LNG_FULL_GROWTH           As Long = &H1000000
'--- parts of the DLL
Private Const LNG_PART_EXCEPTIONS       As Long = -1
Private Const LNG_PART_CODE             As Long = 0
Private Const LNG_PART_CONST            As Long = 1
Private Const LNG_PART_DATA             As Long = 2
Private Const LNG_PART_RESOURCE         As Long = 3
Private Const LNG_PART_RELOC            As Long = 4
'--- special sections and objects
Private Const LNG_FIRST_SPECIAL         As Long = &HFFFE&
Private Const LNG_SECTION_NONE          As Long = 0
Private Const LNG_SECTION_ABSOLUTE      As Long = -1
Private Const LNG_SECTION_IMPORT        As Long = -2
Private Const LNG_SECTION_STUB          As Long = -3
Private Const LNG_OBJECT_EXTRA          As Long = 0

'--- object files
Private m_aObjects()                As UcsObjectType
Private m_lObjects                  As Long
Private m_aSections()               As UcsSectionType
Private m_lSections                 As Long
Private m_aSymbols()                As UcsLinkSymbolType
Private m_lSymbols                  As Long
Private m_aBuckets()                As Long
Private m_aFixups()                 As UcsFixupType
Private m_lFixups                   As Long
'--- progress
Private m_aWaiting()                As Long
Private m_lWaiting                  As Long
Private m_lResolved                 As Long
Private m_lRead                     As Long
Private m_sError                    As String
'--- imports
Private m_aKnown()                  As UcsImportType
Private m_lKnown                    As Long
Private m_aImports()                As UcsImportType
Private m_lImports                  As Long
'--- image
Private m_aParts(0 To 4)            As UcsPartType
Private m_lImageBase                As Long
Private m_lImageBaseHigh            As Long
Private m_lImportTable              As Long
Private m_lImportSize               As Long
Private m_lExportTable              As Long
Private m_lExportSize               As Long
Private m_lExceptions               As Long
Private m_lExceptionsSize           As Long
Private m_lDebug                    As Long
'--- built file
Private m_bProgram                  As Boolean
Private m_bNative                   As Boolean
Private m_sLibrary                  As String
Private m_uStub                     As UcsBufferType
Private m_lStubEnd                  As Long
Private m_lStart                    As Long
Private m_lHeadSection              As Long
Private m_lNativeStart              As Long
Private m_lLibraryMain              As Long

Private Enum UcsProgramHeaderEnum
    ucsPehSections = 6
    ucsPehOptionalSize = 20
    ucsPehOptional = 24
    ucsPehImageBase64 = 48
    ucsPehImageBase = 52
    ucsPehFileAlign = 60
    ucsPehImageSize = 80
    ucsPehHeadersSize = 84
    ucsPehSubsystem = 92
    ucsPehStackReserve = 96
    ucsPehExports = 120
    ucsPehExportsSize = 124
    ucsPehImports = 128
    ucsPehImportsSize = 132
    ucsPehResources = 136
    ucsPehResourcesSize = 140
    ucsPehExceptions = 144
    ucsPehExceptionsSize = 148
    ucsPehRelocations = 160
    ucsPehRelocationsSize = 164
    ucsPehDebug = 168
    ucsPehDebugSize = 172
    ucsPehBoundImports = 208
    ucsPehBoundImportsSize = 212
End Enum

'--- an address in the image takes the size of a pointer, an offset is counted from the start of the image
Private Enum UcsFixupEnum
    ucsFixNone
    ucsFixAddress
    ucsFixOffset
    ucsFixRelative
End Enum

Private Enum UcsImportTableEnum
    ucsImtName = 12
    ucsImtAddresses = 16
    ucsImtSize = 20
End Enum

Private Enum UcsExportTableEnum
    ucsExtName = 12
    ucsExtBase = 16
    ucsExtAddressCount = 20
    ucsExtNameCount = 24
    ucsExtAddresses = 28
    ucsExtNames = 32
    ucsExtOrdinals = 36
    ucsExtSize = 40
End Enum

'--- the table is from mdElf
Private Enum UcsLinesEnum
    ucsLinNone
    ucsLinCodeView
    ucsLinTable
End Enum

Private Type UcsBufferType
    Data()              As Byte
    Size                As Long
End Type

'--- the numbers of sections and symbols of a file are counted from First
Private Type UcsObjectType
    File                As String
    Buffer              As UcsBufferType
    FirstSection        As Long
    FirstSymbol         As Long
    IsBig               As Boolean
    IsPart              As Boolean
End Type

'--- Start is a place in the file, 0 when there is no data
Private Type UcsSectionType
    Object              As Long
    Flags               As Long
    Part                As Long
    Start               As Long
    Size                As Long
    Align               As Long
    RelocStart          As Long
    RelocCount          As Long
    Selection           As Long
    IsDropped           As Boolean
    IsUsed              As Boolean
    Lines               As UcsLinesEnum
    Address             As Long
End Type

'--- Target is the symbol to use instead of this one, NextSymbol the next one with the same hash
Private Type UcsLinkSymbolType
    Name                As String
    Object              As Long
    Section             As Long
    Value               As Long
    Class               As Long
    Target              As Long
    NextSymbol          As Long
End Type

'--- Extra is how many bytes the instruction has after a relative place
Private Type UcsFixupType
    Section             As Long
    Offset              As Long
    Kind                As UcsFixupEnum
    Symbol              As Long
    Extra               As Long
End Type

Private Type UcsImportType
    Library             As String
    Name                As String
    Address             As Long
End Type

Private Type UcsPartType
    Buffer              As UcsBufferType
    Address             As Long
    Size                As Long
End Type

'=========================================================================
' Functions
'=========================================================================

Public Sub InitLinker()
    Dim uEmpty          As UcsBufferType

    m_lObjects = 0
    ReDim m_aObjects(0 To 4) As UcsObjectType
    m_aObjects(LNG_OBJECT_EXTRA).Buffer = uEmpty
    m_lSections = 0
    ReDim m_aSections(1 To 32) As UcsSectionType
    m_lSymbols = 0
    ReDim m_aSymbols(1 To 128) As UcsLinkSymbolType
    ReDim m_aBuckets(0 To LNG_BUCKETS - 1) As Long
    m_lFixups = 0
    ReDim m_aFixups(1 To 128) As UcsFixupType
    m_lWaiting = 0
    ReDim m_aWaiting(1 To 32) As Long
    m_lKnown = 0
    ReDim m_aKnown(1 To 16) As UcsImportType
    m_lImports = 0
    ReDim m_aImports(1 To 16) As UcsImportType
    m_sError = vbNullString
    m_bProgram = False
    m_bNative = False
    m_sLibrary = vbNullString
    m_lImageBase = LNG_IMAGE_BASE
    m_lImageBaseHigh = 0
    m_lStart = LNG_PAGE_SIZE
    m_lHeadSection = 0
    m_lResolved = 0
    m_lRead = 0
    m_lNativeStart = 0
    m_lLibraryMain = 0
End Sub

Public Function HasObjectFiles() As Boolean
    HasObjectFiles = (m_lObjects > 0)
End Function

'--- Text says what is wrong when the result is False. IsPart is for code of the program itself, only what is used stays
Public Function AddObjectFile(sFile As String, sText As String, Optional ByVal IsPart As Boolean) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_lObjects
        If StrComp(m_aObjects(lIdx).File, sFile, vbTextCompare) = 0 Then
            AddObjectFile = True
            Exit Function
        End If
    Next
    m_sError = vbNullString
    m_lObjects = m_lObjects + 1
    If m_lObjects > UBound(m_aObjects) Then
        ReDim Preserve m_aObjects(0 To 2 * m_lObjects) As UcsObjectType
    End If
    With m_aObjects(m_lObjects)
        .File = sFile
        .IsPart = IsPart
        .Buffer.Size = 0
        .FirstSection = m_lSections
        .FirstSymbol = m_lSymbols
        If Not ReadBinaryFile(sFile, .Buffer.Data) Then
            m_sError = "the file cannot be read"
        Else
            If IsElfFile(.Buffer.Data) Then
                m_sError = ConvertElfFile(.Buffer.Data)
            End If
            If LenB(m_sError) = 0 Then
                .Buffer.Size = UBound(.Buffer.Data) + 1
            End If
        End If
    End With
    If LenB(m_sError) = 0 Then
        pvReadHeader m_lObjects
    End If
    If LenB(m_sError) <> 0 Then
        sText = pvGetFileName(sFile) & ": " & m_sError
        m_lObjects = m_lObjects - 1
        Exit Function
    End If
    AddObjectFile = True
End Function

'--- a function that object files can use, from a Declare statement
Public Sub AddKnownFunction(sLibrary As String, sName As String)
    m_lKnown = m_lKnown + 1
    If m_lKnown > UBound(m_aKnown) Then
        ReDim Preserve m_aKnown(1 To 2 * m_lKnown) As UcsImportType
    End If
    m_aKnown(m_lKnown).Library = sLibrary
    m_aKnown(m_lKnown).Name = sName
End Sub

'--- the name as it is in the object file: _name for CDecl and _name@8 for the others
Public Function FindObjectFunction(sFile As String, sName As String) As String
    Dim lObject         As Long
    Dim lIdx            As Long
    Dim lLast           As Long
    Dim sSymbol         As String

    For lObject = 1 To m_lObjects
        If StrComp(m_aObjects(lObject).File, sFile, vbTextCompare) = 0 Then
            Exit For
        End If
    Next
    If lObject > m_lObjects Then
        Exit Function
    End If
    lLast = m_lSymbols
    If lObject < m_lObjects Then
        lLast = m_aObjects(lObject + 1).FirstSymbol
    End If
    For lIdx = m_aObjects(lObject).FirstSymbol + 1 To lLast
        If m_aSymbols(lIdx).Class = IMAGE_SYM_CLASS_EXTERNAL And m_aSymbols(lIdx).Section > 0 Then
            sSymbol = m_aSymbols(lIdx).Name
            If sSymbol = sName Or (Not g_bX64 And (sSymbol = "_" & sName Or Left$(sSymbol, Len(sName) + 2) = "_" & sName & "@")) Then
                FindObjectFunction = sSymbol
                Exit Function
            End If
        End If
    Next
End Function

'--- makes the DLL from all files, File gets its name. Text says what is wrong when the result is False
Public Function LinkObjectFiles(sFile As String, sText As String) As Boolean
    Dim uImage          As UcsBufferType

    If ResolveObjectFiles(sText) Then
        pvPlaceSections
        pvApplyFixups
        If LenB(m_sError) = 0 Then
            pvWriteImage uImage
            If Not pvSaveImage(uImage, sFile) Then
                m_sError = "a file cannot be written in the folder for temporary files"
            End If
        End If
    End If
    sText = m_sError
    LinkObjectFiles = (LenB(m_sError) = 0)
End Function

'--- the file with the compiled code of the program. Start is a function in it. The ones for the exports of a DLL have
'--- names that start with vb_
Public Function AddNativeObject(sFile As String, sStart As String, sText As String) As Boolean
    Dim vElem           As Variant
    Dim sSymbol         As String
    Dim lSymbol         As Long

    If AddObjectFile(sFile, sText) Then
        If ResolveObjectFiles(sText) Then
            m_lNativeStart = pvFindName(FindObjectFunction(sFile, sStart))
            AddNativeObject = (m_lNativeStart <> 0)
            If Not AddNativeObject Then
                sText = "the start of the program is missing"
            End If
            sSymbol = FindObjectFunction(sFile, "vb_" & STR_LIBRARY_MAIN)
            If LenB(sSymbol) <> 0 Then
                m_lLibraryMain = pvFindName(sSymbol)
            End If
            For Each vElem In Split(STR_LIBRARY_FUNCTIONS, " ")
                sSymbol = FindObjectFunction(sFile, "vb_" & vElem)
                If LenB(sSymbol) <> 0 Then
                    lSymbol = pvFindName(sSymbol)
                    pvAddSymbol CStr(vElem), LNG_OBJECT_EXTRA, m_aSymbols(lSymbol).Section, m_aSymbols(lSymbol).Value, IMAGE_SYM_CLASS_EXTERNAL
                End If
            Next
        End If
    End If
End Function

'--- finds everything that the files need. For a program the rest is done by LinkProgram
Public Function ResolveObjectFiles(sText As String) As Boolean
    Dim lIdx            As Long

    m_sError = vbNullString
    pvDefineSymbols
    For lIdx = m_lResolved + 1 To m_lSymbols
        If m_aSymbols(lIdx).Class = IMAGE_SYM_CLASS_EXTERNAL And m_aSymbols(lIdx).Section > 0 Then
            If Not m_aObjects(m_aSymbols(lIdx).Object).IsPart Then
                pvUseSection m_aSymbols(lIdx).Section
            End If
        End If
    Next
    Do While m_lRead < m_lWaiting And LenB(m_sError) = 0
        m_lRead = m_lRead + 1
        pvReadRelocations m_aWaiting(m_lRead)
        If m_lRead = m_lWaiting And g_bX64 Then
            pvUseExceptions
        End If
    Loop
    m_lResolved = m_lSymbols
    sText = m_sError
    ResolveObjectFiles = (LenB(m_sError) = 0)
End Function

'--- the bytes of a program from a stub, whose resources are replaced, and from the object files. Functions has the
'--- names of the ones that the program calls, in the order of their numbers. Library is the name of a DLL
Public Function LinkProgram(baStub() As Byte, cFunctions As Collection, ByVal lCallbacks As Long, ByVal lBindings As Long, ByVal lMethods As Long, ByVal IsWindowed As Boolean, sLibrary As String, baImage() As Byte, sText As String) As Boolean
    Dim uImage          As UcsBufferType
    Dim uResources      As UcsBufferType

    m_sError = vbNullString
    m_bProgram = True
    m_uStub.Data = baStub
    m_uStub.Size = UBound(baStub) + 1
    m_lStubEnd = pvFindStubSection(".rsrc")
    If g_bX64 Then
        m_lImageBase = pvGetLong(m_uStub, pvGetStubHeader() + ucsPehImageBase64)
        m_lImageBaseHigh = pvGetLong(m_uStub, pvGetStubHeader() + ucsPehImageBase64 + 4)
    Else
        m_lImageBase = pvGetLong(m_uStub, pvGetStubHeader() + ucsPehImageBase)
    End If
    m_lStart = pvGetLong(m_uStub, m_lStubEnd + ucsShdAddress)
    WriteResources m_lStart, uResources.Data, uResources.Size
    m_sLibrary = sLibrary
    If cFunctions.Count > 0 Or lCallbacks > 0 Or lBindings > 0 Or lMethods > 0 Or LenB(sLibrary) <> 0 Then
        pvAddNativeSections cFunctions, lCallbacks, lBindings, lCallbacks + lBindings + lMethods
    End If
    m_lStart = pvAlign(m_lStart + uResources.Size, LNG_PAGE_SIZE)
    pvPlaceSections
    pvApplyFixups
    pvWriteProgram uResources, IsWindowed, uImage
    ReDim baImage(0 To uImage.Size - 1) As Byte
    Call CopyMemory(VarPtr(baImage(0)), VarPtr(uImage.Data(0)), uImage.Size)
    sText = m_sError
    LinkProgram = (LenB(m_sError) = 0)
End Function

'--- the bytes of a native program, which starts with the function given to AddNativeObject. A DLL has the name Library, and
'--- this function is its DllGetClassObject
Public Function LinkNative(sLibrary As String, ByVal IsWindowed As Boolean, baImage() As Byte, sText As String) As Boolean
    Dim uImage          As UcsBufferType

    m_sError = vbNullString
    m_bNative = True
    m_sLibrary = sLibrary
    m_lImageBase = IIf(g_bX64, LNG_PROGRAM_BASE64, LNG_PROGRAM_BASE)
    m_lImageBaseHigh = IIf(g_bX64, LNG_IMAGE_BASE64_HIGH, 0)
    If LenB(sLibrary) <> 0 Then
        m_lImageBase = IIf(g_bX64, LNG_LIBRARY_BASE64, LNG_LIBRARY_BASE)
        pvAddSymbol STR_LIBRARY_START, LNG_OBJECT_EXTRA, m_aSymbols(m_lNativeStart).Section, m_aSymbols(m_lNativeStart).Value, IMAGE_SYM_CLASS_EXTERNAL
    End If
    ReportProgress "Linking", Share:=0.5
    pvPlaceSections
    If HasPdb() Then
        pvCollectFunctions
        pvCollectLines
    End If
    pvReleaseObjects
    ReportProgress "Linking", Share:=0.65
    pvApplyFixups
    ReDim m_aFixups(1 To 1) As UcsFixupType
    m_lFixups = 0
    ReportProgress "Linking", Share:=0.85
    pvWriteImage uImage
    If Not IsWindowed Then
        uImage.Data(LNG_DOS_SIZE + ucsPehSubsystem) = IMAGE_SUBSYSTEM_WINDOWS_CUI
    End If
    If HasPdb() Then
        ReportProgress "Writing PDB file"
        pvSavePdb uImage
    End If
    ReDim baImage(0 To uImage.Size - 1) As Byte
    Call CopyMemory(VarPtr(baImage(0)), VarPtr(uImage.Data(0)), uImage.Size)
    sText = m_sError
    LinkNative = (LenB(m_sError) = 0)
End Function

'--- all functions with a name, also the ones of the runtime. Compilers have names with a dot or a dollar for places in them
Private Sub pvCollectFunctions()
    Dim lIdx            As Long

    For lIdx = 1 To m_lSymbols
        With m_aSymbols(lIdx)
            If .Section > 0 And (.Class = IMAGE_SYM_CLASS_EXTERNAL Or .Class = IMAGE_SYM_CLASS_STATIC) And LenB(.Name) <> 0 Then
                If m_aSections(.Section).IsUsed And m_aSections(.Section).Part = LNG_PART_CODE And InStr(.Name, ".") = 0 And InStr(.Name, "$") = 0 Then
                    AddPdbFunction pvGetSymbolAddress(lIdx), pvGetPlainName(.Name)
                End If
            End If
        End With
    Next
End Sub

Private Sub pvCollectLines()
    Dim lObject         As Long
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim lTexts          As Long
    Dim lFiles          As Long
    Dim lIdx            As Long
    Dim cFiles          As Collection

    For lObject = 1 To m_lObjects
        lFirst = m_aObjects(lObject).FirstSection + 1
        lLast = m_lSections
        If lObject < m_lObjects Then
            lLast = m_aObjects(lObject + 1).FirstSection
        End If
        '--- the names of the files are only once in an object file
        lTexts = 0
        lFiles = 0
        For lIdx = lFirst To lLast
            If m_aSections(lIdx).Object = lObject And m_aSections(lIdx).Lines = ucsLinCodeView Then
                If lTexts = 0 Then
                    lTexts = pvFindCodeView(lIdx, DEBUG_S_STRINGTABLE)
                End If
                If lFiles = 0 Then
                    lFiles = pvFindCodeView(lIdx, DEBUG_S_FILECHKSMS)
                End If
            End If
        Next
        Set cFiles = New Collection
        For lIdx = lFirst To lLast
            If m_aSections(lIdx).Object = lObject Then
                If m_aSections(lIdx).Lines = ucsLinTable Then
                    pvCollectTable lIdx
                ElseIf m_aSections(lIdx).Lines = ucsLinCodeView And lTexts > 0 And lFiles > 0 Then
                    pvCollectCodeView lIdx, lTexts, lFiles, cFiles
                End If
            End If
        Next
    Next
End Sub

'--- see mdElf.pvAddLines
Private Sub pvCollectTable(ByVal lSection As Long)
    Dim lObject         As Long
    Dim lCode           As Long
    Dim lPos            As Long

    lObject = m_aSections(lSection).Object
    lCode = m_aObjects(lObject).FirstSection + pvGetLong(m_aObjects(lObject).Buffer, m_aSections(lSection).Start)
    If m_aSections(lCode).IsUsed Then
        For lPos = m_aSections(lSection).Start + 4 To m_aSections(lSection).Start + m_aSections(lSection).Size - LNG_LINE_SIZE Step LNG_LINE_SIZE
            AddPdbLine m_aSections(lCode).Address + pvGetLong(m_aObjects(lObject).Buffer, lPos), pvGetLong(m_aObjects(lObject).Buffer, lPos + 4), pvGetLong(m_aObjects(lObject).Buffer, lPos + 8)
        Next
    End If
End Sub

'--- the place of the first part of this kind, 0 if there is none. Each part has its kind and its size in front
Private Function pvFindCodeView(ByVal lSection As Long, ByVal lKind As Long) As Long
    Dim lPos            As Long
    Dim lEnd            As Long

    With m_aObjects(m_aSections(lSection).Object)
        lPos = m_aSections(lSection).Start + 4
        lEnd = m_aSections(lSection).Start + m_aSections(lSection).Size
        Do While lPos + 8 <= lEnd
            If pvGetLong(.Buffer, lPos) = lKind Then
                pvFindCodeView = lPos + 8
                Exit Do
            End If
            lPos = lPos + 8 + pvAlign(pvGetLong(.Buffer, lPos + 4), 4)
        Loop
    End With
End Function

'--- the lines of a function have a relocation for its address, then blocks for each file
Private Sub pvCollectCodeView(ByVal lSection As Long, ByVal lTexts As Long, ByVal lFiles As Long, cFiles As Collection)
    Dim lObject         As Long
    Dim lPos            As Long
    Dim lEnd            As Long
    Dim lNext           As Long
    Dim lReloc          As Long
    Dim lSymbol         As Long

    lObject = m_aSections(lSection).Object
    With m_aObjects(lObject)
        lPos = m_aSections(lSection).Start + 4
        lEnd = m_aSections(lSection).Start + m_aSections(lSection).Size
        Do While lPos + 8 <= lEnd
            lNext = lPos + 8 + pvAlign(pvGetLong(.Buffer, lPos + 4), 4)
            If pvGetLong(.Buffer, lPos) = DEBUG_S_LINES Then
                lSymbol = pvFindRelocation(lSection, lPos + 8 - m_aSections(lSection).Start, lReloc)
                If lSymbol > 0 Then
                    If pvIsPlaced(lSymbol) Then
                        pvCollectBlocks lObject, lPos + 20, lNext, pvGetSymbolAddress(lSymbol) + pvGetLong(.Buffer, lPos + 8), lTexts, lFiles, cFiles
                    End If
                End If
            End If
            lPos = lNext
        Loop
    End With
End Sub

'--- a block has the place of its file, the number of its lines and its size, then the offset and the number of each line
Private Sub pvCollectBlocks(ByVal lObject As Long, ByVal lBlock As Long, ByVal lEnd As Long, ByVal lAddress As Long, ByVal lTexts As Long, ByVal lFiles As Long, cFiles As Collection)
    Dim lFile           As Long
    Dim lIdx            As Long
    Dim lLine           As Long

    With m_aObjects(lObject)
        Do While lBlock + 12 <= lEnd
            lFile = pvGetCodeViewFile(lObject, lTexts, lFiles + pvGetLong(.Buffer, lBlock), cFiles)
            If lFile > 0 Then
                For lIdx = 0 To pvGetLong(.Buffer, lBlock + 4) - 1
                    lLine = pvGetLong(.Buffer, lBlock + 16 + lIdx * 8) And LNG_MAX_LINE
                    If lLine < LNG_NO_LINE Then
                        AddPdbLine lAddress + pvGetLong(.Buffer, lBlock + 12 + lIdx * 8), lFile, lLine
                    End If
                Next
            End If
            If pvGetLong(.Buffer, lBlock + 8) <= 0 Then
                Exit Do
            End If
            lBlock = lBlock + pvGetLong(.Buffer, lBlock + 8)
        Loop
    End With
End Sub

Private Function pvIsPlaced(ByVal lSymbol As Long) As Boolean
    If m_aSymbols(lSymbol).Section > 0 Then
        pvIsPlaced = m_aSections(m_aSymbols(lSymbol).Section).IsUsed
    End If
End Function

'--- the symbol of the relocation at this place. The search goes on from the last one, they are almost in order
Private Function pvFindRelocation(ByVal lSection As Long, ByVal lOffset As Long, lReloc As Long) As Long
    Dim lIdx            As Long
    Dim lPos            As Long

    With m_aSections(lSection)
        For lIdx = 1 To .RelocCount
            lPos = .RelocStart + lReloc * ucsCrcRelocSize
            If pvGetLong(m_aObjects(.Object).Buffer, lPos) = lOffset Then
                pvFindRelocation = m_aObjects(.Object).FirstSymbol + pvGetLong(m_aObjects(.Object).Buffer, lPos + ucsCrcRelocSymbol) + 1
                Exit For
            End If
            lReloc = (lReloc + 1) Mod .RelocCount
        Next
    End With
End Function

'--- the number of the .veb file, 0 for the C code of the runtime. Place has the offset of its name
Private Function pvGetCodeViewFile(ByVal lObject As Long, ByVal lTexts As Long, ByVal lPlace As Long, cFiles As Collection) As Long
    Dim vElem           As Variant
    Dim lName           As Long

    For Each vElem In cFiles
        If vElem(0) = lPlace Then
            pvGetCodeViewFile = vElem(1)
            Exit Function
        End If
    Next
    lName = lTexts + pvGetLong(m_aObjects(lObject).Buffer, lPlace)
    pvGetCodeViewFile = GetLineFile(pvGetText(m_aObjects(lObject).Buffer, lName, m_aObjects(lObject).Buffer.Size - lName))
    cFiles.Add Array(lPlace, pvGetCodeViewFile)
End Function

'--- the headers of the sections are in the image that was just written
Private Sub pvSavePdb(uImage As UcsBufferType)
    Dim lCount          As Long
    Dim lStart          As Long
    Dim baHeaders()     As Byte

    lCount = pvGetWord(uImage, LNG_DOS_SIZE + ucsPehSections)
    lStart = LNG_DOS_SIZE + ucsPehOptional + pvGetWord(uImage, LNG_DOS_SIZE + ucsPehOptionalSize)
    ReDim baHeaders(0 To lCount * ucsShdSize - 1) As Byte
    Call CopyMemory(VarPtr(baHeaders(0)), VarPtr(uImage.Data(lStart)), lCount * ucsShdSize)
    If Not SavePdb(baHeaders, lCount) Then
        m_sError = "the PDB file cannot be written"
    End If
End Sub

'--- the parts of the program have all that is needed from the files
Private Sub pvReleaseObjects()
    Dim lIdx            As Long
    Dim uEmpty          As UcsBufferType

    For lIdx = 1 To m_lObjects
        m_aObjects(lIdx).Buffer = uEmpty
    Next
End Sub

'--- a program of 32 bits gets 4 GB of memory from Windows of 64 bits instead of 2
Public Sub SetLargeAddressAware(baImage() As Byte)
    Const LNG_HEADER_PLACE As Long = &H3C
    Const LNG_FLAGS_OFFSET As Long = 22
    Dim lPlace          As Long

    Call CopyMemory(VarPtr(lPlace), VarPtr(baImage(LNG_HEADER_PLACE)), LenB(lPlace))
    lPlace = lPlace + LNG_FLAGS_OFFSET
    baImage(lPlace) = baImage(lPlace) Or IMAGE_FILE_LARGE_ADDRESS_AWARE
End Sub

'--- as in VB6, memory with data can be executed. Programs with machine code of their own have it in arrays and strings too
Public Sub SetExecutableData(baImage() As Byte)
    Const LNG_HEADER_PLACE As Long = &H3C
    Const LNG_FLAGS_OFFSET As Long = 94
    Dim lPlace          As Long

    Call CopyMemory(VarPtr(lPlace), VarPtr(baImage(LNG_HEADER_PLACE)), LenB(lPlace))
    lPlace = lPlace + LNG_FLAGS_OFFSET + 1
    baImage(lPlace) = baImage(lPlace) And Not IMAGE_DLL_NX_COMPAT \ &H100
End Sub

'--- the addresses of the functions of object files, which the C code knows as vb_links
Public Sub AddFunctionLinks(cFunctions As Collection)
    Dim lPlace          As Long
    Dim lData           As Long
    Dim lIdx            As Long
    Dim vElem           As Variant

    If cFunctions.Count > 0 Then
        lPlace = GetPointerSize()
        lData = pvAddExtraSection(vbNullString, LNG_PART_DATA, String$(2 * cFunctions.Count * lPlace, "0"))
        '--- TCC writes the name without a line in front, as all compilers do for x64
        For Each vElem In Array(STR_LINKS, "_" & STR_LINKS)
            pvAddSymbol CStr(vElem), LNG_OBJECT_EXTRA, m_aSymbols(lData).Section, m_aSymbols(lData).Value, IMAGE_SYM_CLASS_EXTERNAL
        Next
        For Each vElem In cFunctions
            pvAddFixup m_aSymbols(lData).Section, lIdx * lPlace, ucsFixAddress, pvFindName(CStr(vElem))
            lIdx = lIdx + 1
        Next
    End If
End Sub

'--- reading object files

'--- a file made with /bigobj has another header and numbers of sections with 32 bits
Private Sub pvReadHeader(ByVal lObject As Long)
    Dim lMachine        As Long
    Dim lSections       As Long
    Dim lSymbols        As Long
    Dim lTable          As Long
    Dim lStart          As Long
    Dim lSymbolSize     As Long

    m_aObjects(lObject).IsBig = False
    lSymbolSize = ucsCrcSymbolSize
    With m_aObjects(lObject).Buffer
        If .Size < ucsCofSize Then
            m_sError = "it is not an object file"
            Exit Sub
        End If
        lMachine = pvGetWord(m_aObjects(lObject).Buffer, 0)
        lSections = pvGetWord(m_aObjects(lObject).Buffer, ucsCofSectionCount)
        If lMachine = 0 And lSections = &HFFFF& Then
            If Not pvIsBigObject(m_aObjects(lObject).Buffer) Then
                m_sError = "object files made with /GL are not supported"
                Exit Sub
            End If
            m_aObjects(lObject).IsBig = True
            lSymbolSize = LNG_BIG_SYMBOL_SIZE
            lMachine = pvGetWord(m_aObjects(lObject).Buffer, ucsBigMachine)
            lSections = pvGetLong(m_aObjects(lObject).Buffer, ucsBigSectionCount)
            lTable = pvGetLong(m_aObjects(lObject).Buffer, ucsBigSymbols)
            lSymbols = pvGetLong(m_aObjects(lObject).Buffer, ucsBigSymbolCount)
            lStart = ucsBigSize
        Else
            lTable = pvGetLong(m_aObjects(lObject).Buffer, ucsCofSymbols)
            lSymbols = pvGetLong(m_aObjects(lObject).Buffer, ucsCofSymbolCount)
            lStart = ucsCofSize + pvGetWord(m_aObjects(lObject).Buffer, ucsCofOptionalSize)
        End If
        If lMachine <> pvGetMachine() Then
            m_sError = "it is not an object file for " & IIf(g_bX64, "x64", "x86")
            Exit Sub
        End If
        If lTable < 0 Or lSymbols < 0 Or lSymbols > .Size \ lSymbolSize Or lSections < 0 Or lSections > .Size \ ucsShdSize Then
            m_sError = "the file is damaged"
            Exit Sub
        ElseIf lStart + lSections * ucsShdSize > .Size Or lTable + lSymbols * lSymbolSize > .Size Then
            m_sError = "the file is damaged"
            Exit Sub
        End If
    End With
    pvReadSections lObject, lStart, lSections, lTable + lSymbols * lSymbolSize
    pvReadSymbols lObject, lTable, lSymbols
End Sub

Private Function pvIsBigObject(uBuffer As UcsBufferType) As Boolean
    Dim lIdx            As Long

    If uBuffer.Size < ucsBigSize Then
        Exit Function
    ElseIf pvGetWord(uBuffer, ucsBigVersion) < 2 Then
        Exit Function
    End If
    For lIdx = 0 To Len(STR_BIG_CLASS_ID) \ 2 - 1
        If uBuffer.Data(ucsBigClassId + lIdx) <> CByte("&H" & Mid$(STR_BIG_CLASS_ID, 2 * lIdx + 1, 2)) Then
            Exit Function
        End If
    Next
    pvIsBigObject = True
End Function

Private Sub pvReadSections(ByVal lObject As Long, ByVal lStart As Long, ByVal lCount As Long, ByVal lTexts As Long)
    Dim lIdx            As Long
    Dim sName           As String
    Dim lAlign          As Long

    For lIdx = 1 To lCount
        pvAddSection lObject
        sName = pvGetName(m_aObjects(lObject).Buffer, lStart, lTexts, True)
        With m_aSections(m_lSections)
            .Size = pvGetLong(m_aObjects(lObject).Buffer, lStart + ucsShdRawSize)
            .Start = pvGetLong(m_aObjects(lObject).Buffer, lStart + ucsShdRawStart)
            .RelocStart = pvGetLong(m_aObjects(lObject).Buffer, lStart + ucsShdRelocStart)
            .RelocCount = pvGetWord(m_aObjects(lObject).Buffer, lStart + ucsShdRelocCount)
            .Flags = pvGetLong(m_aObjects(lObject).Buffer, lStart + ucsShdFlags)
            If (.Flags And IMAGE_SCN_LNK_NRELOC_OVFL) <> 0 Then
                '--- the first one holds the real count
                .RelocCount = pvGetLong(m_aObjects(lObject).Buffer, .RelocStart) - 1
                .RelocStart = .RelocStart + ucsCrcRelocSize
            End If
            lAlign = (.Flags And IMAGE_SCN_ALIGN_MASK) \ IMAGE_SCN_ALIGN_1BYTES
            .Align = LNG_DEFAULT_ALIGN
            If lAlign > 0 Then
                .Align = 2 ^ (lAlign - 1)
            End If
            If (.Flags And IMAGE_SCN_MEM_EXECUTE) <> 0 Then
                .Part = LNG_PART_CODE
            ElseIf (.Flags And IMAGE_SCN_MEM_WRITE) <> 0 Then
                .Part = LNG_PART_DATA
            Else
                .Part = LNG_PART_CONST
            End If
            If (.Flags And IMAGE_SCN_CNT_UNINITIALIZED_DATA) <> 0 Then
                .Start = 0
            ElseIf .Start < 0 Or .Size < 0 Or .Start + .Size > m_aObjects(lObject).Buffer.Size Or .RelocCount < 0 Or .RelocStart < 0 Or .RelocStart + .RelocCount * ucsCrcRelocSize > m_aObjects(lObject).Buffer.Size Then
                m_sError = "the file is damaged"
                Exit Sub
            End If
            .IsDropped = ((.Flags And (IMAGE_SCN_LNK_INFO Or IMAGE_SCN_LNK_REMOVE Or IMAGE_SCN_MEM_DISCARDABLE)) <> 0)
        End With
        If sName = STR_JUMP_SECTION Then
            m_aSections(m_lSections).Part = LNG_PART_CODE
        ElseIf Left$(sName, 6) = ".pdata" Then
            m_aSections(m_lSections).Part = LNG_PART_EXCEPTIONS
        ElseIf sName = STR_CODEVIEW Then
            m_aSections(m_lSections).Lines = ucsLinCodeView
        ElseIf sName = STR_LINE_SECTION Then
            m_aSections(m_lSections).Lines = ucsLinTable
        ElseIf Left$(sName, 4) = ".tls" Then
            m_sError = "thread-local variables are not supported"
        ElseIf Left$(sName, 5) = ".CRT$" Or Left$(sName, 6) = ".ctors" Then
            m_sError = "code that runs before the program starts is not supported"
        End If
        lStart = lStart + ucsShdSize
    Next
End Sub

Private Sub pvAddSection(ByVal lObject As Long)
    Dim uEmpty          As UcsSectionType

    m_lSections = m_lSections + 1
    If m_lSections > UBound(m_aSections) Then
        ReDim Preserve m_aSections(1 To 2 * m_lSections) As UcsSectionType
    End If
    m_aSections(m_lSections) = uEmpty
    m_aSections(m_lSections).Object = lObject
End Sub

Private Sub pvReadSymbols(ByVal lObject As Long, ByVal lTable As Long, ByVal lCount As Long)
    Dim lTexts          As Long
    Dim lIdx            As Long
    Dim lSkip           As Long
    Dim lPos            As Long
    Dim lSection        As Long
    Dim lSymbolSize     As Long
    Dim lExtra          As Long

    lSymbolSize = ucsCrcSymbolSize
    If m_aObjects(lObject).IsBig Then
        lSymbolSize = LNG_BIG_SYMBOL_SIZE
        lExtra = LNG_BIG_EXTRA
    End If
    lTexts = lTable + lCount * lSymbolSize
    If m_lSymbols + lCount > UBound(m_aSymbols) Then
        ReDim Preserve m_aSymbols(1 To pvCalcGrowth(m_lSymbols + lCount)) As UcsLinkSymbolType
    End If
    For lIdx = 0 To lCount - 1
        lPos = lTable + lIdx * lSymbolSize
        '--- the numbers of symbols count the additional records too
        pvAddSymbol vbNullString, lObject, LNG_SECTION_NONE, 0, 0
        If lSkip > 0 Then
            lSkip = lSkip - 1
        Else
            lSkip = m_aObjects(lObject).Buffer.Data(lPos + lExtra + ucsCrcAuxCount)
            With m_aSymbols(m_lSymbols)
                .Name = pvGetName(m_aObjects(lObject).Buffer, lPos, lTexts, False)
                .Value = pvGetLong(m_aObjects(lObject).Buffer, lPos + ucsCrcValue)
                .Class = m_aObjects(lObject).Buffer.Data(lPos + lExtra + ucsCrcClass)
                If m_aObjects(lObject).IsBig Then
                    lSection = pvGetLong(m_aObjects(lObject).Buffer, lPos + ucsCrcSection)
                Else
                    lSection = pvGetWord(m_aObjects(lObject).Buffer, lPos + ucsCrcSection)
                    If lSection >= LNG_FIRST_SPECIAL Then
                        lSection = LNG_SECTION_ABSOLUTE
                    End If
                End If
                If lSection < 0 Then
                    .Section = LNG_SECTION_ABSOLUTE
                ElseIf lSection > 0 Then
                    .Section = m_aObjects(lObject).FirstSection + lSection
                End If
                If .Class = IMAGE_SYM_CLASS_WEAK_EXTERNAL And lSkip > 0 Then
                    '--- the symbol to use when no other file has this one
                    .Target = m_aObjects(lObject).FirstSymbol + pvGetLong(m_aObjects(lObject).Buffer, lPos + lSymbolSize) + 1
                ElseIf .Class = IMAGE_SYM_CLASS_STATIC And .Value = 0 And .Section > 0 And lSkip > 0 Then
                    m_aSections(.Section).Selection = m_aObjects(lObject).Buffer.Data(lPos + lSymbolSize + ucsCrcAuxSelection)
                End If
                If .Name Like "*__CxxFrameHand*" Or .Name Like "*_CxxThrowException*" Then
                    m_sError = "C++ exceptions are not supported"
                End If
            End With
        End If
    Next
End Sub

Private Function pvAddSymbol(sName As String, ByVal lObject As Long, ByVal lSection As Long, ByVal lValue As Long, ByVal lClass As Long) As Long
    Dim uEmpty          As UcsLinkSymbolType

    m_lSymbols = m_lSymbols + 1
    If m_lSymbols > UBound(m_aSymbols) Then
        ReDim Preserve m_aSymbols(1 To pvCalcGrowth(m_lSymbols)) As UcsLinkSymbolType
    End If
    m_aSymbols(m_lSymbols) = uEmpty
    With m_aSymbols(m_lSymbols)
        .Name = sName
        .Object = lObject
        .Section = lSection
        .Value = lValue
        .Class = lClass
    End With
    pvAddSymbol = m_lSymbols
End Function

'--- a short name is in place, a long one in the table at lTexts. For a section its position is text after a slash
Private Function pvGetName(uBuffer As UcsBufferType, ByVal lPos As Long, ByVal lTexts As Long, ByVal bSection As Boolean) As String
    Dim lSize           As Long

    lSize = LNG_NAME_SIZE
    If Not bSection And pvGetLong(uBuffer, lPos) = 0 Then
        lPos = lTexts + pvGetLong(uBuffer, lPos + ucsCrcLongName)
        lSize = uBuffer.Size - lPos
    ElseIf bSection And uBuffer.Data(lPos) = LNG_SLASH Then
        lPos = lTexts + Val(Mid$(pvGetText(uBuffer, lPos, LNG_NAME_SIZE), 2))
        lSize = uBuffer.Size - lPos
    End If
    If lPos >= 0 And lSize > 0 Then
        pvGetName = pvGetText(uBuffer, lPos, lSize)
    End If
End Function

Private Function pvGetText(uBuffer As UcsBufferType, ByVal lPos As Long, ByVal lSize As Long) As String
    Dim lIdx            As Long

    Do While lIdx < lSize
        If uBuffer.Data(lPos + lIdx) = 0 Then
            Exit Do
        End If
        lIdx = lIdx + 1
    Loop
    pvGetText = DecodeText(0, uBuffer.Data, lPos, lIdx)
End Function

Private Function pvGetFileName(sFile As String) As String
    pvGetFileName = Mid$(sFile, InStrRev(sFile, "\") + 1)
End Function

'--- names

Private Function pvGetBucket(sName As String) As Long
    Dim lIdx            As Long

    For lIdx = 1 To Len(sName)
        pvGetBucket = (pvGetBucket * LNG_HASH_FACTOR + Asc(Mid$(sName, lIdx, 1))) Mod LNG_BUCKETS
    Next
End Function

Private Sub pvLinkName(ByVal lSymbol As Long)
    Dim lBucket         As Long

    lBucket = pvGetBucket(m_aSymbols(lSymbol).Name)
    m_aSymbols(lSymbol).NextSymbol = m_aBuckets(lBucket)
    m_aBuckets(lBucket) = lSymbol
End Sub

Private Function pvFindName(sName As String) As Long
    pvFindName = m_aBuckets(pvGetBucket(sName))
    Do While pvFindName <> 0
        If m_aSymbols(pvFindName).Name = sName Then
            Exit Do
        End If
        pvFindName = m_aSymbols(pvFindName).NextSymbol
    Loop
End Function

Private Sub pvDefineSymbols()
    Dim lIdx            As Long
    Dim lOther          As Long
    Dim lLast           As Long

    lLast = m_lSymbols
    For lIdx = m_lResolved + 1 To lLast
        If m_aSymbols(lIdx).Class = IMAGE_SYM_CLASS_EXTERNAL And m_aSymbols(lIdx).Section <> LNG_SECTION_NONE Then
            lOther = pvFindName(m_aSymbols(lIdx).Name)
            If lOther = 0 Then
                pvLinkName lIdx
            ElseIf m_aSymbols(lIdx).Section > 0 Then
                '--- the same inline function or constant can be in several files
                If m_aSections(m_aSymbols(lIdx).Section).Selection > 1 Then
                    m_aSections(m_aSymbols(lIdx).Section).IsDropped = True
                Else
                    m_sError = "'" & pvGetPlainName(m_aSymbols(lIdx).Name) & "' is in both " & pvGetFileName(m_aObjects(m_aSymbols(lOther).Object).File) & " and " & pvGetFileName(m_aObjects(m_aSymbols(lIdx).Object).File)
                End If
            End If
        End If
    Next
    For lIdx = m_lResolved + 1 To lLast
        If m_aSymbols(lIdx).Class = IMAGE_SYM_CLASS_EXTERNAL And m_aSymbols(lIdx).Section = LNG_SECTION_NONE And m_aSymbols(lIdx).Value > 0 Then
            pvDefineCommon lIdx
        End If
    Next
End Sub

'--- a variable without an initial value can be in several files, the largest one counts
Private Sub pvDefineCommon(ByVal lSymbol As Long)
    Dim sName           As String
    Dim lOther          As Long

    sName = m_aSymbols(lSymbol).Name
    lOther = pvFindName(sName)
    If lOther = 0 Then
        pvAddSection LNG_OBJECT_EXTRA
        m_aSections(m_lSections).Part = LNG_PART_DATA
        m_aSections(m_lSections).Align = LNG_DEFAULT_ALIGN
        m_aSections(m_lSections).Flags = IMAGE_SCN_CNT_UNINITIALIZED_DATA
        lOther = pvAddSymbol(sName, m_aSymbols(lSymbol).Object, m_lSections, 0, IMAGE_SYM_CLASS_STATIC)
        pvLinkName lOther
    End If
    If m_aSymbols(lOther).Class = IMAGE_SYM_CLASS_STATIC And m_aSymbols(lOther).Section > 0 Then
        With m_aSections(m_aSymbols(lOther).Section)
            If .Object = LNG_OBJECT_EXTRA And .Size < m_aSymbols(lSymbol).Value Then
                .Size = m_aSymbols(lSymbol).Value
            End If
        End With
    End If
End Sub

'--- without the decoration of its calling convention
Private Function pvGetPlainName(sName As String) As String
    Dim lPos            As Long

    pvGetPlainName = sName
    If Left$(sName, 1) = "_" And Not g_bX64 Then
        pvGetPlainName = Mid$(sName, 2)
        lPos = InStrRev(pvGetPlainName, "@")
        If lPos > 1 Then
            If IsNumeric(Mid$(pvGetPlainName, lPos + 1)) Then
                pvGetPlainName = Left$(pvGetPlainName, lPos - 1)
            End If
        End If
    End If
End Function

'--- the symbol that has the address, 0 when there is none
Private Function pvResolveSymbol(ByVal lSymbol As Long) As Long
    Dim lTarget         As Long
    Dim sName           As String

    With m_aSymbols(lSymbol)
        If .Class <> IMAGE_SYM_CLASS_EXTERNAL And .Class <> IMAGE_SYM_CLASS_WEAK_EXTERNAL Then
            pvResolveSymbol = lSymbol
            Exit Function
        End If
        lTarget = .Target
        If lTarget <> 0 And .Class = IMAGE_SYM_CLASS_EXTERNAL Then
            pvResolveSymbol = lTarget
            Exit Function
        End If
    End With
    sName = m_aSymbols(lSymbol).Name
    pvResolveSymbol = pvFindName(sName)
    If pvResolveSymbol = 0 And lTarget <> 0 Then
        pvResolveSymbol = pvResolveSymbol(lTarget)
    End If
    If pvResolveSymbol = 0 Then
        pvResolveSymbol = pvAddHelper(sName)
    End If
    If pvResolveSymbol = 0 Then
        pvResolveSymbol = pvAddImportSymbol(sName)
    End If
    If m_aSymbols(lSymbol).Class = IMAGE_SYM_CLASS_EXTERNAL Then
        m_aSymbols(lSymbol).Target = pvResolveSymbol
    End If
End Function

'--- what Visual C++ expects from its library besides ordinary functions
Private Function pvAddHelper(sName As String) As Long
    If g_bX64 Then
        pvAddHelper = pvAddHelper64(sName)
        Exit Function
    End If
    Select Case sName
    Case "__fltused", "@feat.00"
        pvAddHelper = pvAddSymbol(sName, LNG_OBJECT_EXTRA, LNG_SECTION_ABSOLUTE, 0, IMAGE_SYM_CLASS_STATIC)
    Case "___security_cookie"
        pvAddHelper = pvAddExtraSection(sName, LNG_PART_DATA, "4EE640BB")
    Case "@__security_check_cookie@4"
        '--- cmp ecx, [cookie]: jne $+3: ret: int 3
        pvAddHelper = pvAddExtraSection(sName, LNG_PART_CODE, "3B0D000000007501C3CC")
        pvAddFixup m_aSymbols(pvAddHelper).Section, 2, ucsFixAddress, pvAddSymbol("___security_cookie", LNG_OBJECT_EXTRA, LNG_SECTION_NONE, 0, IMAGE_SYM_CLASS_EXTERNAL)
    End Select
    If pvAddHelper <> 0 Then
        pvLinkName pvAddHelper
    End If
End Function

'--- the names have no additional underscore, and the cookie has 64 bits
Private Function pvAddHelper64(sName As String) As Long
    Select Case sName
    Case "_fltused", "@feat.00"
        pvAddHelper64 = pvAddSymbol(sName, LNG_OBJECT_EXTRA, LNG_SECTION_ABSOLUTE, 0, IMAGE_SYM_CLASS_STATIC)
    Case "__ImageBase"
        pvAddHelper64 = pvAddSymbol(sName, LNG_OBJECT_EXTRA, LNG_SECTION_STUB, 0, IMAGE_SYM_CLASS_STATIC)
    Case "__security_cookie"
        pvAddHelper64 = pvAddExtraSection(sName, LNG_PART_DATA, "32A2DF2D992B0000")
    Case "__security_check_cookie"
        '--- cmp rcx, [cookie]: jne $+3: ret: int 3
        pvAddHelper64 = pvAddExtraSection(sName, LNG_PART_CODE, "483B0D000000007501C3CC")
        pvAddFixup m_aSymbols(pvAddHelper64).Section, 3, ucsFixRelative, pvAddSymbol("__security_cookie", LNG_OBJECT_EXTRA, LNG_SECTION_NONE, 0, IMAGE_SYM_CLASS_EXTERNAL)
    Case "__GSHandlerCheck"
        '--- mov eax, ExceptionContinueSearch: ret
        pvAddHelper64 = pvAddExtraSection(sName, LNG_PART_CODE, "B801000000C3")
    End Select
    If pvAddHelper64 <> 0 Then
        pvLinkName pvAddHelper64
    End If
End Function

Private Function pvAddExtraSection(sName As String, ByVal lPart As Long, sBytes As String) As Long
    Dim lIdx            As Long

    pvAddSection LNG_OBJECT_EXTRA
    With m_aSections(m_lSections)
        .Part = lPart
        .Align = IIf(g_bX64 And lPart <> LNG_PART_EXCEPTIONS, LNG_DEFAULT_ALIGN, 4)
        .Size = Len(sBytes) \ 2
        '--- a start of 0 means that there is no data
        If m_aObjects(LNG_OBJECT_EXTRA).Buffer.Size = 0 Then
            pvAddLong m_aObjects(LNG_OBJECT_EXTRA).Buffer, 0
        End If
        .Start = m_aObjects(LNG_OBJECT_EXTRA).Buffer.Size
    End With
    For lIdx = 1 To Len(sBytes) Step 2
        pvAddByte m_aObjects(LNG_OBJECT_EXTRA).Buffer, CByte("&H" & Mid$(sBytes, lIdx, 2))
    Next
    pvAddExtraSection = pvAddSymbol(sName, LNG_OBJECT_EXTRA, m_lSections, 0, IMAGE_SYM_CLASS_STATIC)
End Function

'--- a function in a DLL: from the Declare statements of the program, or from msvcrt.dll
Private Function pvAddImportSymbol(sName As String) As Long
    Dim sPlain          As String
    Dim sPointer        As String
    Dim lIdx            As Long
    Dim sLibrary        As String

    If sName = STR_TCC_STACK Then
        pvAddImportSymbol = pvAddExtraSection(sName, LNG_PART_CODE, IIf(g_bX64, STR_TCC_STACK_CODE64, STR_TCC_STACK_CODE))
        pvLinkName pvAddImportSymbol
        Exit Function
    End If
    If Left$(sName, 6) = "__imp_" Then
        sPointer = sName
        sPlain = pvGetPlainName(Mid$(sName, 7))
    Else
        sPointer = "__imp_" & sName
        sPlain = pvGetPlainName(sName)
        lIdx = pvFindName(sPointer)
        If lIdx <> 0 Then
            pvAddImportSymbol = pvAddThunk(sName, lIdx)
            Exit Function
        End If
    End If
    For lIdx = 1 To m_lKnown
        If m_aKnown(lIdx).Name = sPlain Then
            sLibrary = m_aKnown(lIdx).Library
            Exit For
        End If
    Next
    If LenB(sLibrary) = 0 Then
        If g_bX64 And (sPlain = "__chkstk" Or sPlain = "___chkstk_ms") Then
            '--- GCC has its own name for the same function
            sPlain = "__chkstk"
            sLibrary = "ntdll.dll"
        ElseIf FindLibraryFunction("msvcrt.dll", sPlain) <> 0 Then
            sLibrary = "msvcrt.dll"
        ElseIf sPlain Like "_all*" Or sPlain Like "_aull*" Or sPlain = "_chkstk" Then
            '--- arithmetic with 64-bit integers and large local variables
            If FindLibraryFunction("ntdll.dll", sPlain) <> 0 Then
                sLibrary = "ntdll.dll"
            End If
        End If
    End If
    If LenB(sLibrary) = 0 Then
        m_sError = "'" & sPlain & "' is not in the object files, msvcrt.dll or a Declare statement"
        Exit Function
    End If
    If InStr(sLibrary, ".") = 0 Then
        sLibrary = sLibrary & ".dll"
    End If
    m_lImports = m_lImports + 1
    If m_lImports > UBound(m_aImports) Then
        ReDim Preserve m_aImports(1 To 2 * m_lImports) As UcsImportType
    End If
    m_aImports(m_lImports).Library = sLibrary
    m_aImports(m_lImports).Name = sPlain
    lIdx = pvAddSymbol(sPointer, LNG_OBJECT_EXTRA, LNG_SECTION_IMPORT, m_lImports, IMAGE_SYM_CLASS_STATIC)
    pvLinkName lIdx
    If sPointer <> sName Then
        lIdx = pvAddThunk(sName, lIdx)
    End If
    pvAddImportSymbol = lIdx
End Function

'--- jmp [pointer]
Private Function pvAddThunk(sName As String, ByVal lPointer As Long) As Long
    pvAddThunk = pvAddExtraSection(sName, LNG_PART_CODE, "FF2500000000")
    pvLinkName pvAddThunk
    pvAddFixup m_aSymbols(pvAddThunk).Section, 2, pvGetCodeKind(), lPointer
End Function

'--- what mdNative expects in a built file: a header, the addresses of the functions and the data of the callbacks. Then
'--- the code of the callbacks
Private Sub pvAddNativeSections(cFunctions As Collection, ByVal lCallbacks As Long, ByVal lBindings As Long, ByVal lCount As Long)
    Dim lPlace          As Long
    Dim lEntryData      As Long
    Dim lData           As Long
    Dim lIdx            As Long
    Dim vElem           As Variant
    Dim lEntries        As Long
    Dim sCode           As String
    Dim lCode           As Long

    lPlace = GetPointerSize()
    lEntryData = (LNG_NATIVE_HEADER + cFunctions.Count) * lPlace
    lData = pvAddExtraSection(vbNullString, LNG_PART_DATA, String$(2 * (lEntryData + lCount * LNG_ENTRY_SIZE), "0"))
    m_lHeadSection = m_aSymbols(lData).Section
    pvUseSection m_lHeadSection
    pvSetLong m_aObjects(LNG_OBJECT_EXTRA).Buffer, m_aSections(m_lHeadSection).Start + LNG_NATIVE_FUNCTIONS * lPlace, cFunctions.Count
    pvSetLong m_aObjects(LNG_OBJECT_EXTRA).Buffer, m_aSections(m_lHeadSection).Start + LNG_NATIVE_CALLBACKS * lPlace, lCallbacks
    pvSetLong m_aObjects(LNG_OBJECT_EXTRA).Buffer, m_aSections(m_lHeadSection).Start + LNG_NATIVE_BINDINGS * lPlace, lBindings
    lIdx = LNG_NATIVE_HEADER
    For Each vElem In cFunctions
        pvAddFixup m_lHeadSection, lIdx * lPlace, ucsFixAddress, pvFindName(CStr(vElem))
        lIdx = lIdx + 1
    Next
    If LenB(m_sLibrary) <> 0 Then
        If g_bX64 Then
            pvAddLibraryCode64 lData
        Else
            pvAddLibraryCode lData
        End If
    End If
    If lCount = 0 Then
        Exit Sub
    ElseIf g_bX64 Then
        pvAddEntryCode64 lData, lEntryData, lCount
        Exit Sub
    End If
    lEntries = lCount * LNG_ENTRY_SIZE
    sCode = String$(2 * lEntries, "0")
    For lIdx = 0 To lCount - 1
        Mid$(sCode, 2 * lIdx * LNG_ENTRY_SIZE + 1) = GetEntryCode(lEntryData + lIdx * LNG_ENTRY_SIZE, lEntries - lIdx * LNG_ENTRY_SIZE)
    Next
    lCode = pvAddExtraSection(vbNullString, LNG_PART_CODE, sCode & GetCommonCode(0))
    pvAddFixup m_lHeadSection, LNG_NATIVE_CODE * lPlace, ucsFixAddress, lCode
    For lIdx = 0 To lCount - 1
        pvAddFixup m_aSymbols(lCode).Section, lIdx * LNG_ENTRY_SIZE + 7, ucsFixAddress, lData
    Next
    For Each vElem In Array(14, 35, 60)
        pvAddFixup m_aSymbols(lCode).Section, lEntries + vElem, ucsFixAddress, lData
    Next
End Sub

'--- the functions that Windows calls in a DLL. The first call starts the stub with its own DllGetClassObject, which
'--- needs no real class for that. Then the stub sets the addresses that these functions jump to
Private Sub pvAddLibraryCode(ByVal lData As Long)
    Dim sCode           As String
    Dim vElem           As Variant
    Dim lIdx            As Long
    Dim lOffset         As Long
    Dim lCode           As Long
    Dim lSection        As Long
    Dim lGuid           As Long

    '--- mov [started], 1 / push 0 / push esp / push guid / push guid / call original / pop eax / ret
    sCode = "C70500000000010000006A005468000000006800000000E80000000058C3CCCC"
    '--- mov eax, E_UNEXPECTED / ret, until the stub has set its own addresses
    For Each vElem In Array("0C", "08", "00", "00")
        sCode = sCode & "B8FFFF0080C2" & vElem & "00"
    Next
    '--- cmp [started], 0 / jne ready / call start / ready: jmp [handler]
    For lIdx = 0 To 3
        sCode = sCode & "833D00000000007505E8" & Right$("0" & Hex$(256 - (14 + 64 + lIdx * 24)), 2) & "FFFFFFFF2500000000CCCCCCCC"
    Next
    '--- mov eax, [started] / ret
    sCode = sCode & "A100000000C3"
    lCode = pvAddExtraSection(vbNullString, LNG_PART_CODE, sCode)
    lSection = m_aSymbols(lCode).Section
    pvUseSection lSection
    lGuid = pvAddExtraSection(vbNullString, LNG_PART_CONST, "0000000000000000C000000000000046")
    lOffset = LNG_NATIVE_STARTED * 4
    pvAddPlaceFixup lSection, 2, lOffset, lData
    pvAddPlaceFixup lSection, 14, 0, lGuid
    pvAddPlaceFixup lSection, 19, 0, lGuid
    pvAddFixup lSection, 24, ucsFixRelative, pvAddSymbol(vbNullString, LNG_OBJECT_EXTRA, LNG_SECTION_STUB, pvFindStubExport(STR_LIBRARY_START), IMAGE_SYM_CLASS_STATIC)
    For lIdx = 0 To 3
        pvSetLong m_aObjects(LNG_OBJECT_EXTRA).Buffer, m_aSections(m_lHeadSection).Start + (LNG_NATIVE_HANDLERS + lIdx) * 4, 32 + lIdx * 8
        pvAddFixup m_lHeadSection, (LNG_NATIVE_HANDLERS + lIdx) * 4, ucsFixAddress, lCode
        pvAddPlaceFixup lSection, 64 + lIdx * 24 + 2, lOffset, lData
        pvAddPlaceFixup lSection, 64 + lIdx * 24 + 16, (LNG_NATIVE_HANDLERS + lIdx) * 4, lData
        pvAddSymbol CStr(Split("DllGetClassObject DllInstall DllRegisterServer DllUnregisterServer")(lIdx)), LNG_OBJECT_EXTRA, lSection, 64 + lIdx * 24, IMAGE_SYM_CLASS_EXTERNAL
    Next
    pvAddPlaceFixup lSection, 161, lOffset, lData
    pvAddSymbol "DllCanUnloadNow", LNG_OBJECT_EXTRA, lSection, 160, IMAGE_SYM_CLASS_EXTERNAL
End Sub

'--- the same functions for x64. The arguments of the first call are kept in the place that its caller has for them
Private Sub pvAddLibraryCode64(ByVal lData As Long)
    Const LNG_START_SIZE As Long = 73
    Const LNG_DEFAULTS  As Long = 80
    Const LNG_JUMPS     As Long = 112
    Const LNG_JUMP_SIZE As Long = 24
    Const LNG_UNLOAD    As Long = 208
    Dim sCode           As String
    Dim lIdx            As Long
    Dim lCode           As Long
    Dim lSection        As Long
    Dim lGuid           As Long
    Dim lStarted        As Long

    '--- mov [rsp+10h], rcx / mov [rsp+18h], rdx / mov [rsp+20h], r8 / sub rsp, 30h / mov [started], 1 / lea rcx, [guid]
    sCode = "48894C2410 4889542418 4C89442420 4883EC30 C7050000000001000000 488D0D00000000"
    '--- mov rdx, rcx / lea r8, [rsp+28h] / and qword [r8], 0 / call original / add rsp, 30h
    sCode = sCode & "488BD1 4C8D442428 49832000 E800000000 4883C430"
    '--- mov rcx, [rsp+10h] / mov rdx, [rsp+18h] / mov r8, [rsp+20h] / ret
    sCode = sCode & "488B4C2410 488B542418 4C8B442420 C3 CCCCCCCCCCCCCC"
    '--- mov eax, E_UNEXPECTED / ret, until the stub has set its own addresses
    For lIdx = 0 To 3
        sCode = sCode & "B8FFFF0080 C3 CCCC"
    Next
    '--- cmp [started], 0 / jne ready / call start / ready: jmp [handler]
    For lIdx = 0 To 3
        sCode = sCode & "833D0000000000 7505 E800000000 FF2500000000 CCCCCCCC"
    Next
    '--- mov eax, [started] / ret
    sCode = sCode & "8B0500000000 C3"
    lCode = pvAddExtraSection(vbNullString, LNG_PART_CODE, Replace(sCode, " ", vbNullString))
    lSection = m_aSymbols(lCode).Section
    pvUseSection lSection
    pvAddUnwindInfo lCode, 0, LNG_START_SIZE, "0113010013520000"
    lGuid = pvAddExtraSection(vbNullString, LNG_PART_CONST, "0000000000000000C000000000000046")
    lStarted = LNG_NATIVE_STARTED * GetPointerSize()
    pvAddPlaceFixup lSection, 21, lStarted, lData, Extra:=4
    pvAddPlaceFixup lSection, 32, 0, lGuid
    pvAddFixup lSection, 49, ucsFixRelative, pvAddSymbol(vbNullString, LNG_OBJECT_EXTRA, LNG_SECTION_STUB, pvFindStubExport(STR_LIBRARY_START), IMAGE_SYM_CLASS_STATIC)
    For lIdx = 0 To 3
        pvAddPlaceFixup m_lHeadSection, (LNG_NATIVE_HANDLERS + lIdx) * GetPointerSize(), LNG_DEFAULTS + lIdx * 8, lCode, Kind:=ucsFixAddress
        pvAddPlaceFixup lSection, LNG_JUMPS + lIdx * LNG_JUMP_SIZE + 2, lStarted, lData, Extra:=1
        pvAddPlaceFixup lSection, LNG_JUMPS + lIdx * LNG_JUMP_SIZE + 10, 0, lCode
        pvAddPlaceFixup lSection, LNG_JUMPS + lIdx * LNG_JUMP_SIZE + 16, (LNG_NATIVE_HANDLERS + lIdx) * GetPointerSize(), lData
        pvAddSymbol CStr(Split("DllGetClassObject DllInstall DllRegisterServer DllUnregisterServer")(lIdx)), LNG_OBJECT_EXTRA, lSection, LNG_JUMPS + lIdx * LNG_JUMP_SIZE, IMAGE_SYM_CLASS_EXTERNAL
    Next
    pvAddPlaceFixup lSection, LNG_UNLOAD + 2, lStarted, lData
    pvAddSymbol "DllCanUnloadNow", LNG_OBJECT_EXTRA, lSection, LNG_UNLOAD, IMAGE_SYM_CLASS_EXTERNAL
End Sub

'--- the code of the callbacks for x64, see mdNative.GetCommonCode64
Private Sub pvAddEntryCode64(ByVal lData As Long, ByVal lEntryData As Long, ByVal lCount As Long)
    Dim lEntries        As Long
    Dim sCode           As String
    Dim lIdx            As Long
    Dim lCode           As Long
    Dim lSection        As Long

    lEntries = lCount * LNG_ENTRY_SIZE
    sCode = String$(2 * lEntries, "0")
    For lIdx = 0 To lCount - 1
        Mid$(sCode, 2 * lIdx * LNG_ENTRY_SIZE + 1) = GetEntryCode64(0, lEntries - lIdx * LNG_ENTRY_SIZE)
    Next
    lCode = pvAddExtraSection(vbNullString, LNG_PART_CODE, sCode & GetCommonCode64(0))
    lSection = m_aSymbols(lCode).Section
    pvAddFixup m_lHeadSection, LNG_NATIVE_CODE * GetPointerSize(), ucsFixAddress, lCode
    pvAddUnwindInfo lCode, lEntries, LNG_COMMON_SIZE64, STR_COMMON_UNWIND64
    For lIdx = 0 To lCount - 1
        pvAddPlaceFixup lSection, lIdx * LNG_ENTRY_SIZE + 3, lEntryData + lIdx * LNG_ENTRY_SIZE, lData
    Next
    pvAddPlaceFixup lSection, lEntries + 43, LNG_NATIVE_THREAD * GetPointerSize(), lData
    pvAddPlaceFixup lSection, lEntries + 87, LNG_NATIVE_ENTRY * GetPointerSize(), lData
    pvAddPlaceFixup lSection, lEntries + 110, LNG_NATIVE_REFUSED * GetPointerSize(), lData
End Sub

'--- what Windows needs to find the caller of a function that moves the stack
Private Sub pvAddUnwindInfo(ByVal lCode As Long, ByVal lOffset As Long, ByVal lSize As Long, sInfo As String)
    Dim lTable          As Long

    lTable = m_aSymbols(pvAddExtraSection(vbNullString, LNG_PART_EXCEPTIONS, String$(2 * LNG_EXCEPTION_SIZE, "0"))).Section
    pvUseSection lTable
    pvAddPlaceFixup lTable, 0, lOffset, lCode, Kind:=ucsFixOffset
    pvAddPlaceFixup lTable, 4, lOffset + lSize, lCode, Kind:=ucsFixOffset
    pvAddPlaceFixup lTable, 8, 0, pvAddExtraSection(vbNullString, LNG_PART_CONST, sInfo), Kind:=ucsFixOffset
End Sub

'--- the address of a place in the section of the symbol
Private Sub pvAddPlaceFixup(ByVal lSection As Long, ByVal lOffset As Long, ByVal lPlace As Long, ByVal lSymbol As Long, Optional ByVal Kind As UcsFixupEnum, Optional ByVal Extra As Long)
    pvSetLong m_aObjects(LNG_OBJECT_EXTRA).Buffer, m_aSections(lSection).Start + lOffset, lPlace
    pvAddFixup lSection, lOffset, IIf(Kind = ucsFixNone, pvGetCodeKind(), Kind), lSymbol, Extra:=Extra
End Sub

'--- how instructions have the addresses of data
Private Function pvGetCodeKind() As UcsFixupEnum
    pvGetCodeKind = IIf(g_bX64, ucsFixRelative, ucsFixAddress)
End Function

Private Function pvGetMachine() As Long
    pvGetMachine = IIf(g_bX64, IMAGE_FILE_MACHINE_AMD64, IMAGE_FILE_MACHINE_I386)
End Function

'--- sections that are needed

Private Sub pvUseSection(ByVal lSection As Long)
    If m_aSections(lSection).IsUsed Or m_aSections(lSection).IsDropped Then
        Exit Sub
    End If
    m_aSections(lSection).IsUsed = True
    m_lWaiting = m_lWaiting + 1
    If m_lWaiting > UBound(m_aWaiting) Then
        ReDim Preserve m_aWaiting(1 To 2 * m_lWaiting) As Long
    End If
    m_aWaiting(m_lWaiting) = lSection
End Sub

'--- nothing refers to the entries for exceptions, they are needed together with their functions
Private Sub pvUseExceptions()
    Dim lIdx            As Long
    Dim lSymbol         As Long

    For lIdx = 1 To m_lSections
        With m_aSections(lIdx)
            If .Part = LNG_PART_EXCEPTIONS And Not .IsUsed And .RelocCount > 0 Then
                lSymbol = m_aObjects(.Object).FirstSymbol + pvGetLong(m_aObjects(.Object).Buffer, .RelocStart + ucsCrcRelocSymbol) + 1
                If lSymbol > 0 And lSymbol <= m_lSymbols Then
                    If m_aSymbols(lSymbol).Section > 0 Then
                        If m_aSections(m_aSymbols(lSymbol).Section).IsUsed Then
                            pvUseSection lIdx
                        End If
                    End If
                End If
            End If
        End With
    Next
End Sub

Private Sub pvReadRelocations(ByVal lSection As Long)
    Dim lIdx            As Long
    Dim lPos            As Long
    Dim lObject         As Long
    Dim lSymbol         As Long
    Dim lExtra          As Long
    Dim eKind           As UcsFixupEnum

    lObject = m_aSections(lSection).Object
    lPos = m_aSections(lSection).RelocStart
    If m_lFixups + m_aSections(lSection).RelocCount > UBound(m_aFixups) Then
        ReDim Preserve m_aFixups(1 To pvCalcGrowth(m_lFixups + m_aSections(lSection).RelocCount)) As UcsFixupType
    End If
    For lIdx = 1 To m_aSections(lSection).RelocCount
        lSymbol = m_aObjects(lObject).FirstSymbol + pvGetLong(m_aObjects(lObject).Buffer, lPos + ucsCrcRelocSymbol) + 1
        If lSymbol <= m_aObjects(lObject).FirstSymbol Or lSymbol > m_lSymbols Then
            m_sError = pvGetFileName(m_aObjects(lObject).File) & ": the file is damaged"
            Exit Sub
        End If
        eKind = pvGetFixupKind(pvGetWord(m_aObjects(lObject).Buffer, lPos + ucsCrcRelocKind), lExtra)
        If eKind <> ucsFixNone Then
            pvAddFixup lSection, pvGetLong(m_aObjects(lObject).Buffer, lPos), eKind, lSymbol, Extra:=lExtra
        End If
        If LenB(m_sError) <> 0 Then
            m_sError = pvGetFileName(m_aObjects(lObject).File) & ": " & m_sError
            Exit Sub
        End If
        lPos = lPos + ucsCrcRelocSize
    Next
End Sub

'--- only debug information uses the number of a section and the offsets in it
Private Function pvGetFixupKind(ByVal lReloc As Long, lExtra As Long) As UcsFixupEnum
    lExtra = 0
    If g_bX64 Then
        Select Case lReloc
        Case IMAGE_REL_AMD64_ADDR64
            pvGetFixupKind = ucsFixAddress
        Case IMAGE_REL_AMD64_ADDR32NB
            pvGetFixupKind = ucsFixOffset
        Case IMAGE_REL_AMD64_REL32 To IMAGE_REL_AMD64_REL32_5
            pvGetFixupKind = ucsFixRelative
            lExtra = lReloc - IMAGE_REL_AMD64_REL32
        Case IMAGE_REL_AMD64_ABSOLUTE, IMAGE_REL_AMD64_SECTION, IMAGE_REL_AMD64_SECREL
            pvGetFixupKind = ucsFixNone
        Case Else
            m_sError = "relocation " & lReloc & " is not supported"
        End Select
    Else
        Select Case lReloc
        Case IMAGE_REL_I386_DIR32
            pvGetFixupKind = ucsFixAddress
        Case IMAGE_REL_I386_DIR32NB
            pvGetFixupKind = ucsFixOffset
        Case IMAGE_REL_I386_REL32
            pvGetFixupKind = ucsFixRelative
        Case IMAGE_REL_I386_ABSOLUTE, IMAGE_REL_I386_SECTION, IMAGE_REL_I386_SECREL
            pvGetFixupKind = ucsFixNone
        Case Else
            m_sError = "relocation " & lReloc & " is not supported"
        End Select
    End If
End Function

Private Sub pvAddFixup(ByVal lSection As Long, ByVal lOffset As Long, ByVal eKind As UcsFixupEnum, ByVal lSymbol As Long, Optional ByVal Extra As Long)
    Dim lTarget         As Long

    lTarget = pvResolveSymbol(lSymbol)
    If lTarget = 0 Then
        Exit Sub
    End If
    m_lFixups = m_lFixups + 1
    If m_lFixups > UBound(m_aFixups) Then
        ReDim Preserve m_aFixups(1 To pvCalcGrowth(m_lFixups)) As UcsFixupType
    End If
    With m_aFixups(m_lFixups)
        .Section = lSection
        .Offset = lOffset
        .Kind = eKind
        .Symbol = lTarget
        .Extra = Extra
    End With
    If m_aSymbols(lTarget).Section > 0 Then
        pvUseSection m_aSymbols(lTarget).Section
    End If
End Sub

'--- addresses, all of them are counted from the start of the image

Private Sub pvPlaceSections()
    Dim lIdx            As Long
    Dim uEmpty          As UcsPartType

    For lIdx = 0 To UBound(m_aParts)
        m_aParts(lIdx) = uEmpty
    Next
    m_aParts(LNG_PART_CODE).Address = m_lStart
    pvPlacePart LNG_PART_CODE, Uninitialized:=False
    pvFinishPart LNG_PART_CODE
    m_aParts(LNG_PART_CONST).Address = pvAlign(m_lStart + m_aParts(LNG_PART_CODE).Size, LNG_PAGE_SIZE)
    pvPlacePart LNG_PART_CONST, Uninitialized:=False
    pvPlaceExceptions
    If Not m_bProgram And Not m_bNative Then
        pvAddImportTable m_aParts(LNG_PART_CONST).Buffer, m_aParts(LNG_PART_CONST).Address
    End If
    If (Not m_bProgram And Not m_bNative) Or LenB(m_sLibrary) <> 0 Then
        pvAddExportTable m_aParts(LNG_PART_CONST).Buffer, m_aParts(LNG_PART_CONST).Address
    End If
    m_lDebug = 0
    If m_bNative And HasPdb() Then
        pvAddDebugDirectory m_aParts(LNG_PART_CONST)
    End If
    pvFinishPart LNG_PART_CONST
    m_aParts(LNG_PART_DATA).Address = pvAlign(m_aParts(LNG_PART_CONST).Address + m_aParts(LNG_PART_CONST).Size, LNG_PAGE_SIZE)
    pvPlacePart LNG_PART_DATA, Uninitialized:=False
    If m_bProgram Or m_bNative Then
        '--- Windows XP writes the addresses without making a section writable that the stub does not have
        pvAddImportTable m_aParts(LNG_PART_DATA).Buffer, m_aParts(LNG_PART_DATA).Address
    End If
    pvFinishPart LNG_PART_DATA
    '--- variables without initial values take no place in the file
    pvPlacePart LNG_PART_DATA, Uninitialized:=True
    m_aParts(LNG_PART_RELOC).Address = pvAlign(m_aParts(LNG_PART_DATA).Address + m_aParts(LNG_PART_DATA).Size, LNG_PAGE_SIZE)
    If m_bNative Then
        With m_aParts(LNG_PART_RESOURCE)
            .Address = m_aParts(LNG_PART_RELOC).Address
            WriteResources .Address, .Buffer.Data, .Buffer.Size
            .Size = .Buffer.Size
            m_aParts(LNG_PART_RELOC).Address = pvAlign(.Address + .Size, LNG_PAGE_SIZE)
        End With
    End If
End Sub

'--- tells debuggers which PDB file belongs to the program. The constants are in the file after the code
Private Sub pvAddDebugDirectory(uPart As UcsPartType)
    Dim uRecord         As UcsBufferType
    Dim lFileStart      As Long

    GetPdbRecord uRecord.Data
    uRecord.Size = UBound(uRecord.Data) + 1
    lFileStart = LNG_HEADER_SIZE + pvAlign(m_aParts(LNG_PART_CODE).Buffer.Size, LNG_FILE_ALIGN)
    pvAlignBuffer uPart.Buffer, 4
    m_lDebug = uPart.Address + uPart.Buffer.Size
    pvAddZeros uPart.Buffer, 12
    pvAddLong uPart.Buffer, IMAGE_DEBUG_TYPE_CODEVIEW
    pvAddLong uPart.Buffer, uRecord.Size
    pvAddLong uPart.Buffer, uPart.Address + uPart.Buffer.Size + 8
    pvAddLong uPart.Buffer, lFileStart + uPart.Buffer.Size + 4
    pvAddData uPart.Buffer, uRecord, 0, uRecord.Size
End Sub

Private Sub pvPlacePart(ByVal lPart As Long, ByVal Uninitialized As Boolean)
    Dim lIdx            As Long

    If m_lHeadSection <> 0 Then
        pvPlaceSection m_lHeadSection, lPart, Uninitialized
    End If
    For lIdx = 1 To m_lSections
        If lIdx <> m_lHeadSection Then
            pvPlaceSection lIdx, lPart, Uninitialized
        End If
    Next
End Sub

Private Sub pvPlaceSection(ByVal lSection As Long, ByVal lPart As Long, ByVal bUninitialized As Boolean)
    Dim lOffset         As Long

    With m_aSections(lSection)
        If .IsUsed And .Part = lPart And (.Start = 0) = bUninitialized Then
            If bUninitialized Then
                lOffset = pvAlign(m_aParts(lPart).Size, .Align)
                m_aParts(lPart).Size = lOffset + .Size
            Else
                pvAlignBuffer m_aParts(lPart).Buffer, .Align
                lOffset = m_aParts(lPart).Buffer.Size
                pvAddData m_aParts(lPart).Buffer, m_aObjects(.Object).Buffer, .Start, .Size
            End If
            .Address = m_aParts(lPart).Address + lOffset
        End If
    End With
End Sub

'--- one table of all functions after the constants, with the ones of the stub first
Private Sub pvPlaceExceptions()
    Dim lIdx            As Long
    Dim lStub           As Long

    m_lExceptions = 0
    m_lExceptionsSize = 0
    For lIdx = 1 To m_lSections
        If m_aSections(lIdx).Part = LNG_PART_EXCEPTIONS And m_aSections(lIdx).IsUsed Then
            If m_lExceptions = 0 Then
                pvAlignBuffer m_aParts(LNG_PART_CONST).Buffer, 4
                m_lExceptions = m_aParts(LNG_PART_CONST).Address + m_aParts(LNG_PART_CONST).Buffer.Size
                If m_bProgram Then
                    lStub = pvGetStubHeader() + LNG_DIRECTORIES64
                    If pvGetLong(m_uStub, lStub + ucsPehExceptionsSize) > 0 Then
                        pvAddData m_aParts(LNG_PART_CONST).Buffer, m_uStub, pvFindStubPlace(pvGetLong(m_uStub, lStub + ucsPehExceptions)), pvGetLong(m_uStub, lStub + ucsPehExceptionsSize)
                    End If
                End If
            End If
            m_aSections(lIdx).Part = LNG_PART_CONST
            pvPlaceSection lIdx, LNG_PART_CONST, bUninitialized:=False
        End If
    Next
    If m_lExceptions <> 0 Then
        m_lExceptionsSize = m_aParts(LNG_PART_CONST).Address + m_aParts(LNG_PART_CONST).Buffer.Size - m_lExceptions
    End If
End Sub

'--- Windows looks for a function with a binary search. They are almost in order
Private Sub pvSortExceptions()
    Dim lStart          As Long
    Dim lCount          As Long
    Dim aEntries()      As Long
    Dim lIdx            As Long
    Dim lJdx            As Long
    Dim lKdx            As Long
    Dim aEntry(0 To 2)  As Long

    lCount = m_lExceptionsSize \ LNG_EXCEPTION_SIZE
    If lCount = 0 Then
        Exit Sub
    End If
    lStart = m_lExceptions - m_aParts(LNG_PART_CONST).Address
    ReDim aEntries(0 To lCount * 3 - 1) As Long
    Call CopyMemory(VarPtr(aEntries(0)), VarPtr(m_aParts(LNG_PART_CONST).Buffer.Data(lStart)), m_lExceptionsSize)
    For lIdx = 1 To lCount - 1
        If aEntries(lIdx * 3) < aEntries(lIdx * 3 - 3) Then
            For lKdx = 0 To 2
                aEntry(lKdx) = aEntries(lIdx * 3 + lKdx)
            Next
            lJdx = lIdx
            Do While lJdx > 0
                If aEntries(lJdx * 3 - 3) <= aEntry(0) Then
                    Exit Do
                End If
                For lKdx = 0 To 2
                    aEntries(lJdx * 3 + lKdx) = aEntries(lJdx * 3 - 3 + lKdx)
                Next
                lJdx = lJdx - 1
            Loop
            For lKdx = 0 To 2
                aEntries(lJdx * 3 + lKdx) = aEntry(lKdx)
            Next
        End If
    Next
    Call CopyMemory(VarPtr(m_aParts(LNG_PART_CONST).Buffer.Data(lStart)), VarPtr(aEntries(0)), m_lExceptionsSize)
End Sub

Private Sub pvFinishPart(ByVal lPart As Long)
    m_aParts(lPart).Size = m_aParts(lPart).Buffer.Size
End Sub

Private Function pvGetSymbolAddress(ByVal lSymbol As Long) As Long
    With m_aSymbols(lSymbol)
        If .Section > 0 Then
            pvGetSymbolAddress = m_aSections(.Section).Address + .Value
        ElseIf .Section = LNG_SECTION_IMPORT Then
            pvGetSymbolAddress = m_aImports(.Value).Address
        ElseIf .Section = LNG_SECTION_STUB Then
            pvGetSymbolAddress = .Value
        End If
    End With
End Function

Private Sub pvApplyFixups()
    Dim lIdx            As Long
    Dim lPart           As Long
    Dim lPos            As Long
    Dim lValue          As Long
    Dim lTarget         As Long
    Dim aPlaces()       As Long
    Dim lPlaces         As Long

    ReDim aPlaces(0 To m_lFixups) As Long
    For lIdx = 1 To m_lFixups
        lPart = m_aSections(m_aFixups(lIdx).Section).Part
        lPos = m_aSections(m_aFixups(lIdx).Section).Address - m_aParts(lPart).Address + m_aFixups(lIdx).Offset
        lValue = pvGetLong(m_aParts(lPart).Buffer, lPos)
        lTarget = pvGetSymbolAddress(m_aFixups(lIdx).Symbol)
        Select Case m_aFixups(lIdx).Kind
        Case ucsFixAddress
            If m_aSymbols(m_aFixups(lIdx).Symbol).Section = LNG_SECTION_ABSOLUTE Then
                pvSetLong m_aParts(lPart).Buffer, lPos, lValue + m_aSymbols(m_aFixups(lIdx).Symbol).Value
            Else
                pvSetLong m_aParts(lPart).Buffer, lPos, lValue + lTarget + m_lImageBase
                If g_bX64 Then
                    pvSetLong m_aParts(lPart).Buffer, lPos + 4, m_lImageBaseHigh
                End If
                aPlaces(lPlaces) = m_aParts(lPart).Address + lPos
                lPlaces = lPlaces + 1
            End If
        Case ucsFixOffset
            pvSetLong m_aParts(lPart).Buffer, lPos, lValue + lTarget
        Case ucsFixRelative
            pvSetLong m_aParts(lPart).Buffer, lPos, lValue + lTarget - (m_aParts(lPart).Address + lPos + 4 + m_aFixups(lIdx).Extra)
        End Select
    Next
    pvSortExceptions
    If Not m_bProgram Then
        pvAddRelocations aPlaces, lPlaces
    ElseIf pvGetLong(m_uStub, pvGetStubDirectory(ucsPehRelocations)) <> 0 Then
        '--- the ones of the stub, then those of the new sections
        pvAddData m_aParts(LNG_PART_RELOC).Buffer, m_uStub, pvFindStubPlace(pvGetLong(m_uStub, pvGetStubDirectory(ucsPehRelocations))), pvGetLong(m_uStub, pvGetStubDirectory(ucsPehRelocationsSize))
        pvAddRelocations aPlaces, lPlaces
    End If
End Sub

'--- places that change when the DLL is loaded at another address, in blocks for each page
Private Sub pvAddRelocations(aPlaces() As Long, ByVal lCount As Long)
    Dim lPages          As Long
    Dim aFirst()        As Long
    Dim aNext()         As Long
    Dim lIdx            As Long
    Dim lPage           As Long
    Dim lSize           As Long
    Dim lStart          As Long

    lPages = m_aParts(LNG_PART_RELOC).Address \ LNG_PAGE_SIZE
    ReDim aFirst(0 To lPages) As Long
    ReDim aNext(0 To lCount) As Long
    For lIdx = 1 To lCount
        lPage = aPlaces(lIdx - 1) \ LNG_PAGE_SIZE
        aNext(lIdx) = aFirst(lPage)
        aFirst(lPage) = lIdx
    Next
    With m_aParts(LNG_PART_RELOC)
        For lPage = 0 To lPages
            If aFirst(lPage) <> 0 Then
                lStart = .Buffer.Size
                pvAddLong .Buffer, lPage * LNG_PAGE_SIZE
                pvAddLong .Buffer, 0
                lIdx = aFirst(lPage)
                Do While lIdx <> 0
                    pvAddWord .Buffer, IIf(g_bX64, LNG_DIR64, LNG_HIGHLOW) + (aPlaces(lIdx - 1) And (LNG_PAGE_SIZE - 1))
                    lIdx = aNext(lIdx)
                Loop
                pvAlignBuffer .Buffer, 4
                lSize = .Buffer.Size - lStart
                pvSetLong .Buffer, lStart + 4, lSize
            End If
        Next
        If .Buffer.Size = 0 Then
            pvAddLong .Buffer, 0
            pvAddLong .Buffer, 8
        End If
        .Size = .Buffer.Size
    End With
End Sub

'--- tables

Private Sub pvAddImportTable(uBuffer As UcsBufferType, ByVal lBase As Long)
    Dim cLibraries      As Collection
    Dim lIdx            As Long
    Dim vElem           As Variant
    Dim lTable          As Long
    Dim lCount          As Long
    Dim lNames          As Long
    Dim lOld            As Long
    Dim lPlace          As Long

    lPlace = GetPointerSize()
    m_lImportTable = 0
    If m_lImports = 0 Then
        Exit Sub
    End If
    Set cLibraries = New Collection
    For lIdx = 1 To m_lImports
        If Not pvHasText(cLibraries, m_aImports(lIdx).Library) Then
            cLibraries.Add m_aImports(lIdx).Library
        End If
    Next
    pvAlignBuffer uBuffer, 4
    lTable = uBuffer.Size
    m_lImportTable = lBase + lTable
    If m_bProgram Then
        '--- the ones of the stub stay first
        lOld = pvCountStubImports()
        pvAddData uBuffer, m_uStub, pvFindStubPlace(pvGetLong(m_uStub, pvGetStubDirectory(ucsPehImports))), lOld * ucsImtSize
        lTable = uBuffer.Size
    End If
    m_lImportSize = (lOld + cLibraries.Count + 1) * ucsImtSize
    pvAddZeros uBuffer, (cLibraries.Count + 1) * ucsImtSize
    For Each vElem In cLibraries
        lCount = 0
        For lIdx = 1 To m_lImports
            If StrComp(m_aImports(lIdx).Library, vElem, vbTextCompare) = 0 Then
                lCount = lCount + 1
            End If
        Next
        '--- two equal lists of names, the loader puts addresses in the second one
        pvAlignBuffer uBuffer, lPlace
        lNames = uBuffer.Size
        pvAddZeros uBuffer, 2 * (lCount + 1) * lPlace
        pvSetLong uBuffer, lTable, lBase + lNames
        pvSetLong uBuffer, lTable + ucsImtName, lBase + uBuffer.Size
        pvSetLong uBuffer, lTable + ucsImtAddresses, lBase + lNames + (lCount + 1) * lPlace
        pvAddText uBuffer, CStr(vElem)
        For lIdx = 1 To m_lImports
            If StrComp(m_aImports(lIdx).Library, vElem, vbTextCompare) = 0 Then
                pvAlignBuffer uBuffer, 2
                pvSetLong uBuffer, lNames, lBase + uBuffer.Size
                pvSetLong uBuffer, lNames + (lCount + 1) * lPlace, lBase + uBuffer.Size
                m_aImports(lIdx).Address = lBase + lNames + (lCount + 1) * lPlace
                pvAddWord uBuffer, 0
                pvAddText uBuffer, m_aImports(lIdx).Name
                lNames = lNames + lPlace
            End If
        Next
        pvAlignBuffer uBuffer, 4
        lTable = lTable + ucsImtSize
    Next
End Sub

Private Function pvHasText(cTexts As Collection, sText As String) As Boolean
    Dim vElem           As Variant

    For Each vElem In cTexts
        If StrComp(vElem, sText, vbTextCompare) = 0 Then
            pvHasText = True
            Exit Function
        End If
    Next
End Function

'--- all public functions, so the DLL is the same whichever of them are declared. A program exports only its own
Private Sub pvAddExportTable(uBuffer As UcsBufferType, ByVal lBase As Long)
    Dim aNames()        As String
    Dim aAddresses()    As Long
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lTable          As Long

    ReDim aNames(0 To m_lSymbols) As String
    ReDim aAddresses(0 To m_lSymbols) As Long
    For lIdx = 1 To m_lSymbols
        If m_aSymbols(lIdx).Class = IMAGE_SYM_CLASS_EXTERNAL And m_aSymbols(lIdx).Section > 0 And (LenB(m_sLibrary) = 0 Or m_aSymbols(lIdx).Object = LNG_OBJECT_EXTRA) Then
            If m_aSections(m_aSymbols(lIdx).Section).IsUsed And m_aSections(m_aSymbols(lIdx).Section).Part = LNG_PART_CODE Then
                pvInsertName aNames, aAddresses, lCount, m_aSymbols(lIdx).Name, pvGetSymbolAddress(lIdx)
                lCount = lCount + 1
            End If
        End If
    Next
    pvAlignBuffer uBuffer, 4
    lTable = uBuffer.Size
    m_lExportTable = lBase + lTable
    pvAddZeros uBuffer, ucsExtSize + lCount * 10
    pvSetLong uBuffer, lTable + ucsExtName, lBase + uBuffer.Size
    pvAddText uBuffer, IIf(LenB(m_sLibrary) <> 0, m_sLibrary, "objects.dll")
    pvSetLong uBuffer, lTable + ucsExtBase, 1
    pvSetLong uBuffer, lTable + ucsExtAddressCount, lCount
    pvSetLong uBuffer, lTable + ucsExtNameCount, lCount
    pvSetLong uBuffer, lTable + ucsExtAddresses, lBase + lTable + ucsExtSize
    pvSetLong uBuffer, lTable + ucsExtNames, lBase + lTable + ucsExtSize + lCount * 4
    pvSetLong uBuffer, lTable + ucsExtOrdinals, lBase + lTable + ucsExtSize + lCount * 8
    For lIdx = 0 To lCount - 1
        pvSetLong uBuffer, lTable + ucsExtSize + lIdx * 4, aAddresses(lIdx)
        pvSetLong uBuffer, lTable + ucsExtSize + lCount * 4 + lIdx * 4, lBase + uBuffer.Size
        Call CopyMemory(VarPtr(uBuffer.Data(lTable + ucsExtSize + lCount * 8 + lIdx * 2)), VarPtr(lIdx), 2)
        pvAddText uBuffer, aNames(lIdx)
    Next
    m_lExportSize = uBuffer.Size - lTable
End Sub

'--- the loader looks for names with a binary search
Private Sub pvInsertName(aNames() As String, aAddresses() As Long, ByVal lCount As Long, sName As String, ByVal lAddress As Long)
    Dim lIdx            As Long

    lIdx = lCount
    Do While lIdx > 0
        If StrComp(aNames(lIdx - 1), sName, vbBinaryCompare) <= 0 Then
            Exit Do
        End If
        aNames(lIdx) = aNames(lIdx - 1)
        aAddresses(lIdx) = aAddresses(lIdx - 1)
        lIdx = lIdx - 1
    Loop
    aNames(lIdx) = sName
    aAddresses(lIdx) = lAddress
End Sub

'--- the file

Private Sub pvWriteImage(uImage As UcsBufferType)
    Dim lIdx            As Long
    Dim lCount          As Long
    Dim bProgram        As Boolean
    Dim lEntry          As Long
    Dim lStart          As Long
    Dim uEmpty          As UcsBufferType

    For lIdx = 0 To UBound(m_aParts)
        If m_aParts(lIdx).Size > 0 Then
            lCount = lCount + 1
        End If
    Next
    bProgram = (m_bNative And LenB(m_sLibrary) = 0)
    If bProgram Then
        lEntry = pvGetSymbolAddress(m_lNativeStart)
    ElseIf m_lLibraryMain <> 0 Then
        lEntry = pvGetSymbolAddress(m_lLibraryMain)
    End If
    '--- the header for DOS
    pvAddWord uImage, IMAGE_DOS_SIGNATURE
    pvAddZeros uImage, LNG_DOS_NEW_HEADER - 2
    pvAddLong uImage, LNG_DOS_SIZE
    pvAddLong uImage, IMAGE_NT_SIGNATURE
    pvAddWord uImage, pvGetMachine()
    pvAddWord uImage, lCount
    pvAddZeros uImage, ucsCofOptionalSize - 4
    pvAddWord uImage, IIf(g_bX64, IMAGE_SIZEOF_OPTIONAL_HEADER64, IMAGE_SIZEOF_OPTIONAL_HEADER)
    pvAddWord uImage, IMAGE_FILE_EXECUTABLE_IMAGE Or IIf(g_bX64, IMAGE_FILE_LARGE_ADDRESS_AWARE, IMAGE_FILE_32BIT_MACHINE) Or IIf(bProgram, 0, IMAGE_FILE_DLL)
    '--- the optional header
    pvAddWord uImage, IIf(g_bX64, IMAGE_NT_OPTIONAL_HDR64_MAGIC, IMAGE_NT_OPTIONAL_HDR_MAGIC)
    pvAddWord uImage, LNG_LINKER_VERSION
    pvAddLong uImage, pvAlign(m_aParts(LNG_PART_CODE).Size, LNG_FILE_ALIGN)
    pvAddLong uImage, pvAlign(m_aParts(LNG_PART_CONST).Size, LNG_FILE_ALIGN) + pvAlign(m_aParts(LNG_PART_DATA).Size, LNG_FILE_ALIGN)
    pvAddZeros uImage, 4
    pvAddLong uImage, lEntry
    pvAddLong uImage, m_aParts(LNG_PART_CODE).Address
    If g_bX64 Then
        pvAddLong uImage, m_lImageBase
        pvAddLong uImage, m_lImageBaseHigh
    Else
        pvAddLong uImage, m_aParts(LNG_PART_CONST).Address
        pvAddLong uImage, m_lImageBase
    End If
    pvAddLong uImage, LNG_PAGE_SIZE
    pvAddLong uImage, LNG_FILE_ALIGN
    pvAddLong uImage, IIf(g_bX64, LNG_WINDOWS_VERSION64, LNG_WINDOWS_VERSION)
    pvAddLong uImage, 0
    pvAddLong uImage, IIf(g_bX64, LNG_WINDOWS_VERSION64, LNG_WINDOWS_VERSION)
    pvAddLong uImage, 0
    pvAddLong uImage, pvAlign(m_aParts(LNG_PART_RELOC).Address + m_aParts(LNG_PART_RELOC).Size, LNG_PAGE_SIZE)
    pvAddLong uImage, LNG_HEADER_SIZE
    pvAddLong uImage, 0
    '--- a program with windows that can be loaded anywhere, its data is not executable
    pvAddWord uImage, IMAGE_SUBSYSTEM_WINDOWS_GUI
    pvAddWord uImage, IMAGE_DLL_DYNAMIC_BASE Or IMAGE_DLL_NX_COMPAT Or IIf(g_bX64, IMAGE_DLL_HIGH_ENTROPY_VA, 0)
    For lIdx = 0 To 3
        '--- the stack, then the heap
        pvAddLong uImage, IIf((lIdx And 1) = 0, IIf(lIdx = 0 And bProgram, LNG_NATIVE_STACK, LNG_STACK_RESERVE), LNG_STACK_COMMIT)
        If g_bX64 Then
            pvAddLong uImage, 0
        End If
    Next
    pvAddLong uImage, 0
    pvAddLong uImage, IMAGE_NUMBEROF_DIRECTORY_ENTRIES
    '--- data directories: exports, imports and relocations
    lStart = uImage.Size - ucsPehExports
    pvAddZeros uImage, IMAGE_NUMBEROF_DIRECTORY_ENTRIES * 8
    pvSetLong uImage, lStart + ucsPehExports, m_lExportTable
    pvSetLong uImage, lStart + ucsPehExportsSize, m_lExportSize
    If m_lImportTable <> 0 Then
        pvSetLong uImage, lStart + ucsPehImports, m_lImportTable
        pvSetLong uImage, lStart + ucsPehImportsSize, m_lImportSize
    End If
    pvSetLong uImage, lStart + ucsPehResources, m_aParts(LNG_PART_RESOURCE).Address
    pvSetLong uImage, lStart + ucsPehResourcesSize, m_aParts(LNG_PART_RESOURCE).Size
    pvSetLong uImage, lStart + ucsPehRelocations, m_aParts(LNG_PART_RELOC).Address
    pvSetLong uImage, lStart + ucsPehRelocationsSize, m_aParts(LNG_PART_RELOC).Size
    pvSetLong uImage, lStart + ucsPehExceptions, m_lExceptions
    pvSetLong uImage, lStart + ucsPehExceptionsSize, m_lExceptionsSize
    If m_lDebug <> 0 Then
        pvSetLong uImage, lStart + ucsPehDebug, m_lDebug
        pvSetLong uImage, lStart + ucsPehDebugSize, IMAGE_SIZEOF_DEBUG_DIRECTORY
    End If
    '--- sections
    lStart = LNG_HEADER_SIZE
    For lIdx = 0 To UBound(m_aParts)
        lStart = lStart + pvAlign(m_aParts(lIdx).Buffer.Size, LNG_FILE_ALIGN)
    Next
    ReDim Preserve uImage.Data(0 To lStart) As Byte
    lStart = LNG_HEADER_SIZE
    pvAddSectionHeader uImage, ".text", LNG_PART_CODE, IMAGE_SCN_CNT_CODE Or IMAGE_SCN_MEM_EXECUTE Or IMAGE_SCN_MEM_READ, lStart
    pvAddSectionHeader uImage, ".rdata", LNG_PART_CONST, IMAGE_SCN_CNT_INITIALIZED_DATA Or IMAGE_SCN_MEM_READ, lStart
    pvAddSectionHeader uImage, ".data", LNG_PART_DATA, IMAGE_SCN_CNT_INITIALIZED_DATA Or IMAGE_SCN_MEM_READ Or IMAGE_SCN_MEM_WRITE, lStart
    pvAddSectionHeader uImage, ".rsrc", LNG_PART_RESOURCE, IMAGE_SCN_CNT_INITIALIZED_DATA Or IMAGE_SCN_MEM_READ, lStart
    pvAddSectionHeader uImage, ".reloc", LNG_PART_RELOC, IMAGE_SCN_CNT_INITIALIZED_DATA Or IMAGE_SCN_MEM_READ Or IMAGE_SCN_MEM_DISCARDABLE, lStart
    pvAddZeros uImage, LNG_HEADER_SIZE - uImage.Size
    For lIdx = 0 To UBound(m_aParts)
        pvAddData uImage, m_aParts(lIdx).Buffer, 0, m_aParts(lIdx).Buffer.Size
        pvAlignBuffer uImage, LNG_FILE_ALIGN
        m_aParts(lIdx).Buffer = uEmpty
    Next
End Sub

Private Sub pvAddSectionHeader(uImage As UcsBufferType, sName As String, ByVal lPart As Long, ByVal lFlags As Long, lStart As Long)
    Dim lFileSize       As Long

    If m_aParts(lPart).Size = 0 Then
        Exit Sub
    End If
    lFileSize = pvAlign(m_aParts(lPart).Buffer.Size, LNG_FILE_ALIGN)
    pvAddText uImage, sName
    pvAddZeros uImage, LNG_NAME_SIZE - 1 - Len(sName)
    pvAddLong uImage, m_aParts(lPart).Size
    pvAddLong uImage, m_aParts(lPart).Address
    pvAddLong uImage, lFileSize
    pvAddLong uImage, IIf(lFileSize = 0, 0, lStart)
    pvAddZeros uImage, ucsShdFlags - ucsShdRelocStart
    pvAddLong uImage, lFlags
    lStart = lStart + lFileSize
End Sub

'--- the stub up to its resources, then the new sections
Private Sub pvWriteProgram(uResources As UcsBufferType, ByVal bWindowed As Boolean, uImage As UcsBufferType)
    Dim lHeader         As Long
    Dim lDirectories    As Long
    Dim lIdx            As Long
    Dim vElem           As Variant
    Dim lPlace          As Long

    lHeader = pvGetStubHeader()
    lDirectories = lHeader + IIf(g_bX64, LNG_DIRECTORIES64, 0)
    pvAddData uImage, m_uStub, 0, pvGetLong(m_uStub, m_lStubEnd + ucsShdRawStart)
    lPlace = m_lStubEnd
    '--- the headers that the stub has after this one are cleared
    For lIdx = lPlace To pvGetLong(uImage, lHeader + ucsPehHeadersSize) - 1
        uImage.Data(lIdx) = 0
    Next
    pvAddProgramSection uImage, lPlace, ".rsrc", uResources, pvGetLong(m_uStub, m_lStubEnd + ucsShdAddress), uResources.Size, IMAGE_SCN_CNT_INITIALIZED_DATA Or IMAGE_SCN_MEM_READ
    pvSetLong uImage, lDirectories + ucsPehResources, pvGetLong(m_uStub, m_lStubEnd + ucsShdAddress)
    pvSetLong uImage, lDirectories + ucsPehResourcesSize, uResources.Size
    For Each vElem In Array(LNG_PART_CODE, LNG_PART_CONST, LNG_PART_DATA)
        If m_aParts(vElem).Size > 0 Then
            Select Case vElem
            Case LNG_PART_CODE
                pvAddProgramSection uImage, lPlace, ".vebc", m_aParts(vElem).Buffer, m_aParts(vElem).Address, m_aParts(vElem).Size, IMAGE_SCN_CNT_CODE Or IMAGE_SCN_MEM_EXECUTE Or IMAGE_SCN_MEM_READ
            Case LNG_PART_CONST
                pvAddProgramSection uImage, lPlace, ".vebr", m_aParts(vElem).Buffer, m_aParts(vElem).Address, m_aParts(vElem).Size, IMAGE_SCN_CNT_INITIALIZED_DATA Or IMAGE_SCN_MEM_READ
            Case LNG_PART_DATA
                pvAddProgramSection uImage, lPlace, STR_NATIVE_SECTION, m_aParts(vElem).Buffer, m_aParts(vElem).Address, m_aParts(vElem).Size, IMAGE_SCN_CNT_INITIALIZED_DATA Or IMAGE_SCN_MEM_READ Or IMAGE_SCN_MEM_WRITE
            End Select
        End If
    Next
    If m_lImportTable <> 0 Then
        pvSetLong uImage, lDirectories + ucsPehImports, m_lImportTable
        pvSetLong uImage, lDirectories + ucsPehImportsSize, m_lImportSize
    End If
    If m_aParts(LNG_PART_RELOC).Size > 0 Then
        pvAddProgramSection uImage, lPlace, ".reloc", m_aParts(LNG_PART_RELOC).Buffer, m_aParts(LNG_PART_RELOC).Address, m_aParts(LNG_PART_RELOC).Size, IMAGE_SCN_CNT_INITIALIZED_DATA Or IMAGE_SCN_MEM_READ Or IMAGE_SCN_MEM_DISCARDABLE
        pvSetLong uImage, lDirectories + ucsPehRelocations, m_aParts(LNG_PART_RELOC).Address
        pvSetLong uImage, lDirectories + ucsPehRelocationsSize, m_aParts(LNG_PART_RELOC).Size
    End If
    If LenB(m_sLibrary) <> 0 Then
        pvSetLong uImage, lDirectories + ucsPehExports, m_lExportTable
        pvSetLong uImage, lDirectories + ucsPehExportsSize, m_lExportSize
        bWindowed = True
    End If
    If m_lExceptions <> 0 Then
        pvSetLong uImage, lDirectories + ucsPehExceptions, m_lExceptions
        pvSetLong uImage, lDirectories + ucsPehExceptionsSize, m_lExceptionsSize
    End If
    '--- the times of the DLLs on the computer where the stub was made
    pvSetLong uImage, lDirectories + ucsPehBoundImports, 0
    pvSetLong uImage, lDirectories + ucsPehBoundImportsSize, 0
    uImage.Data(lHeader + ucsPehSubsystem) = IIf(bWindowed, IMAGE_SUBSYSTEM_WINDOWS_GUI, IMAGE_SUBSYSTEM_WINDOWS_CUI)
End Sub

'--- lPlace is where the header of the section goes
Private Sub pvAddProgramSection(uImage As UcsBufferType, lPlace As Long, sName As String, uData As UcsBufferType, ByVal lAddress As Long, ByVal lSize As Long, ByVal lFlags As Long)
    Dim lHeader         As Long
    Dim baName()        As Byte
    Dim lFileAlign      As Long

    lHeader = pvGetStubHeader()
    lFileAlign = pvGetLong(uImage, lHeader + ucsPehFileAlign)
    If lPlace + ucsShdSize > pvGetLong(uImage, lHeader + ucsPehHeadersSize) Then
        m_sError = "the stub has no place for another section"
        Exit Sub
    End If
    baName = StrConv(sName, vbFromUnicode)
    Call CopyMemory(VarPtr(uImage.Data(lPlace)), VarPtr(baName(0)), UBound(baName) + 1)
    pvSetLong uImage, lPlace + ucsShdVirtualSize, lSize
    pvSetLong uImage, lPlace + ucsShdAddress, lAddress
    pvSetLong uImage, lPlace + ucsShdRawSize, pvAlign(uData.Size, lFileAlign)
    pvSetLong uImage, lPlace + ucsShdRawStart, IIf(uData.Size > 0, uImage.Size, 0)
    pvSetLong uImage, lPlace + ucsShdFlags, lFlags
    pvAddData uImage, uData, 0, uData.Size
    pvAlignBuffer uImage, lFileAlign
    lPlace = lPlace + ucsShdSize
    '--- the number of sections and the size in memory
    uImage.Data(lHeader + ucsPehSections) = (lPlace - lHeader - ucsPehOptional - pvGetWord(uImage, lHeader + ucsPehOptionalSize)) \ ucsShdSize
    pvSetLong uImage, lHeader + ucsPehImageSize, pvAlign(lAddress + lSize, LNG_PAGE_SIZE)
End Sub

'--- a DLL with the same content is used again, so the name depends on it
Private Function pvSaveImage(uImage As UcsBufferType, sFile As String) As Boolean
    ReDim Preserve uImage.Data(0 To uImage.Size - 1) As Byte
    pvSaveImage = SaveTemporaryFile(uImage.Data, ".dll", sFile)
End Function

'--- reading the stub

Private Function pvGetStubHeader() As Long
    pvGetStubHeader = pvGetLong(m_uStub, LNG_DOS_NEW_HEADER)
End Function

'--- the place of its header in the file
Private Function pvFindStubSection(sName As String) As Long
    Dim lIdx            As Long

    pvFindStubSection = pvGetStubHeader() + ucsPehOptional + pvGetWord(m_uStub, pvGetStubHeader() + ucsPehOptionalSize)
    For lIdx = 1 To pvGetWord(m_uStub, pvGetStubHeader() + ucsPehSections)
        If pvGetText(m_uStub, pvFindStubSection, LNG_NAME_SIZE) = sName Then
            Exit For
        End If
        pvFindStubSection = pvFindStubSection + ucsShdSize
    Next
End Function

'--- the place in the file of an address in the image
Private Function pvFindStubPlace(ByVal lAddress As Long) As Long
    Dim lSection        As Long
    Dim lIdx            As Long

    lSection = pvGetStubHeader() + ucsPehOptional + pvGetWord(m_uStub, pvGetStubHeader() + ucsPehOptionalSize)
    For lIdx = 1 To pvGetWord(m_uStub, pvGetStubHeader() + ucsPehSections)
        If lAddress >= pvGetLong(m_uStub, lSection + ucsShdAddress) And lAddress < pvGetLong(m_uStub, lSection + ucsShdAddress) + pvGetLong(m_uStub, lSection + ucsShdRawSize) Then
            pvFindStubPlace = lAddress - pvGetLong(m_uStub, lSection + ucsShdAddress) + pvGetLong(m_uStub, lSection + ucsShdRawStart)
            Exit For
        End If
        lSection = lSection + ucsShdSize
    Next
End Function

Private Function pvFindStubExport(sName As String) As Long
    Dim lTable          As Long
    Dim lNames          As Long
    Dim lIdx            As Long
    Dim lOrdinal        As Long

    lTable = pvFindStubPlace(pvGetLong(m_uStub, pvGetStubDirectory(ucsPehExports)))
    lNames = pvFindStubPlace(pvGetLong(m_uStub, lTable + ucsExtNames))
    For lIdx = 0 To pvGetLong(m_uStub, lTable + ucsExtNameCount) - 1
        If pvGetText(m_uStub, pvFindStubPlace(pvGetLong(m_uStub, lNames + lIdx * 4)), Len(sName) + 1) = sName Then
            lOrdinal = pvGetWord(m_uStub, pvFindStubPlace(pvGetLong(m_uStub, lTable + ucsExtOrdinals)) + lIdx * 2)
            pvFindStubExport = pvGetLong(m_uStub, pvFindStubPlace(pvGetLong(m_uStub, lTable + ucsExtAddresses)) + lOrdinal * 4)
            Exit For
        End If
    Next
End Function

'--- where a data directory has its address or its size
Private Function pvGetStubDirectory(ByVal ePlace As UcsProgramHeaderEnum) As Long
    pvGetStubDirectory = pvGetStubHeader() + ePlace + IIf(g_bX64, LNG_DIRECTORIES64, 0)
End Function

Private Function pvCountStubImports() As Long
    Dim lPlace          As Long

    lPlace = pvFindStubPlace(pvGetLong(m_uStub, pvGetStubDirectory(ucsPehImports)))
    Do While pvGetLong(m_uStub, lPlace + ucsImtName) <> 0
        pvCountStubImports = pvCountStubImports + 1
        lPlace = lPlace + ucsImtSize
    Loop
End Function

'--- bytes

'--- twice as much is too much when a program has hundreds of MB
Private Function pvCalcGrowth(ByVal lSize As Long) As Long
    pvCalcGrowth = lSize + IIf(lSize < LNG_FULL_GROWTH, lSize, lSize \ 8)
End Function

Private Function pvAlign(ByVal lSize As Long, ByVal lAlign As Long) As Long
    pvAlign = ((lSize + lAlign - 1) \ lAlign) * lAlign
End Function

Private Function pvGetWord(uBuffer As UcsBufferType, ByVal lPos As Long) As Long
    pvGetWord = uBuffer.Data(lPos) + uBuffer.Data(lPos + 1) * &H100&
End Function

Private Function pvGetLong(uBuffer As UcsBufferType, ByVal lPos As Long) As Long
    Dim lValue          As Long

    Call CopyMemory(VarPtr(lValue), VarPtr(uBuffer.Data(lPos)), 4)
    pvGetLong = lValue
End Function

Private Sub pvSetLong(uBuffer As UcsBufferType, ByVal lPos As Long, ByVal lValue As Long)
    Call CopyMemory(VarPtr(uBuffer.Data(lPos)), VarPtr(lValue), 4)
End Sub

Private Sub pvAddZeros(uBuffer As UcsBufferType, ByVal lSize As Long)
    With uBuffer
        If .Size = 0 Then
            ReDim .Data(0 To 255 + lSize) As Byte
        ElseIf .Size + lSize > UBound(.Data) Then
            ReDim Preserve .Data(0 To pvCalcGrowth(.Size + lSize)) As Byte
        End If
        .Size = .Size + lSize
    End With
End Sub

Private Sub pvAlignBuffer(uBuffer As UcsBufferType, ByVal lAlign As Long)
    pvAddZeros uBuffer, pvAlign(uBuffer.Size, lAlign) - uBuffer.Size
End Sub

Private Sub pvAddByte(uBuffer As UcsBufferType, ByVal bytValue As Byte)
    pvAddZeros uBuffer, 1
    uBuffer.Data(uBuffer.Size - 1) = bytValue
End Sub

Private Sub pvAddWord(uBuffer As UcsBufferType, ByVal lValue As Long)
    pvAddZeros uBuffer, 2
    Call CopyMemory(VarPtr(uBuffer.Data(uBuffer.Size - 2)), VarPtr(lValue), 2)
End Sub

Private Sub pvAddLong(uBuffer As UcsBufferType, ByVal lValue As Long)
    pvAddZeros uBuffer, 4
    pvSetLong uBuffer, uBuffer.Size - 4, lValue
End Sub

'--- with a zero at the end
Private Sub pvAddText(uBuffer As UcsBufferType, sText As String)
    Dim baText()        As Byte
    Dim lSize           As Long

    baText = StrConv(sText, vbFromUnicode)
    lSize = UBound(baText) + 1
    pvAddZeros uBuffer, lSize + 1
    Call CopyMemory(VarPtr(uBuffer.Data(uBuffer.Size - lSize - 1)), VarPtr(baText(0)), lSize)
End Sub

Private Sub pvAddData(uBuffer As UcsBufferType, uFrom As UcsBufferType, ByVal lStart As Long, ByVal lSize As Long)
    If lSize > 0 Then
        pvAddZeros uBuffer, lSize
        Call CopyMemory(VarPtr(uBuffer.Data(uBuffer.Size - lSize)), VarPtr(uFrom.Data(lStart)), lSize)
    End If
End Sub
