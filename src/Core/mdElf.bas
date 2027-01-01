Attribute VB_Name = "mdElf"
'=========================================================================
'
' VeryBasic
'
' Turns an ELF object file for x86 or x64, as TCC makes them, into a COFF one
' for the linker
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- machines
Private Const EM_386                        As Long = 3
Private Const EM_X86_64                     As Long = 62
Private Const IMAGE_FILE_MACHINE_I386       As Long = &H14C
Private Const IMAGE_FILE_MACHINE_AMD64      As Long = &H8664&
'--- types of ELF sections
Private Const SHT_SYMTAB                    As Long = 2
Private Const SHT_RELA                      As Long = 4
Private Const SHT_NOBITS                    As Long = 8
Private Const SHT_REL                       As Long = 9
'--- flags of ELF sections
Private Const SHF_WRITE                     As Long = 1
Private Const SHF_ALLOC                     As Long = 2
Private Const SHF_EXECINSTR                 As Long = 4
'--- instead of the section of an ELF symbol
Private Const SHN_LORESERVE                 As Long = &HFF00&
Private Const SHN_ABS                       As Long = &HFFF1&
'--- ELF relocations
Private Const R_386_32                      As Long = 1
Private Const R_386_PC32                    As Long = 2
Private Const R_386_PLT32                   As Long = 4
Private Const R_X86_64_64                   As Long = 1
Private Const R_X86_64_PC32                 As Long = 2
Private Const R_X86_64_PLT32                As Long = 4
Private Const R_X86_64_RELATIVE             As Long = 8
'--- flags of COFF sections
Private Const IMAGE_SCN_CNT_CODE            As Long = &H20
Private Const IMAGE_SCN_CNT_INITIALIZED_DATA As Long = &H40
Private Const IMAGE_SCN_CNT_UNINITIALIZED_DATA As Long = &H80
Private Const IMAGE_SCN_LNK_REMOVE          As Long = &H800
Private Const IMAGE_SCN_ALIGN_1BYTES        As Long = &H100000
Private Const IMAGE_SCN_LNK_NRELOC_OVFL     As Long = &H1000000
Private Const IMAGE_SCN_MEM_EXECUTE         As Long = &H20000000
Private Const IMAGE_SCN_MEM_READ            As Long = &H40000000
Private Const IMAGE_SCN_MEM_WRITE           As Long = &H80000000
'--- stabs
Private Const N_FUN                         As Long = &H24
Private Const N_SLINE                       As Long = &H44
Private Const N_SO                          As Long = &H64
Private Const N_SOL                         As Long = &H84
'--- classes of COFF symbols
Private Const IMAGE_SYM_CLASS_EXTERNAL      As Long = 2
Private Const IMAGE_SYM_CLASS_STATIC        As Long = 3
'--- COFF relocations
Private Const IMAGE_REL_I386_DIR32          As Long = 6
Private Const IMAGE_REL_I386_REL32          As Long = 20
Private Const IMAGE_REL_AMD64_ADDR64        As Long = 1
Private Const IMAGE_REL_AMD64_ADDR32NB      As Long = 3
Private Const IMAGE_REL_AMD64_REL32         As Long = 4

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

'--- errors
Private Const STR_ERR_DAMAGED           As String = "the file is damaged"
Private Const STR_ERR_MACHINE           As String = "it is not an object file for x86 or x64"
Private Const STR_ERR_RELOCATION        As String = "relocation %1 of ELF is not supported"
'--- names
Private Const STR_STACK                 As String = "__chkstk"
Public Const STR_TCC_STACK              As String = "__tccstk"
Private Const STR_EXCEPTIONS            As String = ".pdata"
Private Const STR_STABS                 As String = ".stab"
Public Const STR_LINE_SECTION           As String = ".vblines"
Public Const STR_JUMP_SECTION           As String = ".vbjump"
Private Const LNG_STAB_SIZE             As Long = 12
'--- header
Private Const LNG_ELF_SIGNATURE         As Long = &H464C457F
Private Const LNG_ELF_32_BITS           As Long = 1
Private Const LNG_ELF_64_BITS           As Long = 2
Private Const LNG_MAX_ALIGN             As Long = 14

'--- input
Private m_baFile()                  As Byte
Private m_lFile                     As Long
Private m_aSections()               As UcsElfSectionType
Private m_lSections                 As Long
Private m_bX64                      As Boolean
Private m_uLayout                   As UcsElfLayoutType
'--- output
Private m_baOut()                   As Byte
Private m_lOut                      As Long

Private Enum UcsElfHeaderEnum
    ucsElfClass = 4
    ucsElfMachine = 18
    ucsElfSize = 52
End Enum

Private Enum UcsElfSectionHeaderEnum
    ucsEshName = 0
    ucsEshKind = 4
    ucsEshFlags = 8
End Enum

'--- places that are not the same in files of 32 and 64 bits
Private Type UcsElfLayoutType
    Sections            As Long
    SectionCount        As Long
    SectionNames        As Long
    SectionOffset       As Long
    SectionBytes        As Long
    SectionLink         As Long
    SectionInfo         As Long
    SectionAlign        As Long
    SectionSize         As Long
    SymbolValue         As Long
    SymbolBytes         As Long
    SymbolInfo          As Long
    SymbolSection       As Long
    SymbolSize          As Long
    RelocSize           As Long
End Type

'--- Number is the one in the COFF file, 0 for a section that the program does not need
Private Type UcsElfSectionType
    Name                As Long
    Kind                As Long
    Flags               As Long
    Offset              As Long
    Size                As Long
    Link                As Long
    Info                As Long
    Align               As Long
    Number              As Long
End Type

'=========================================================================
' Functions
'=========================================================================

Public Function IsElfFile(baFile() As Byte) As Boolean
    If UBound(baFile) >= ucsElfSize Then
        IsElfFile = (pvReadLong(baFile, 0) = LNG_ELF_SIGNATURE)
    End If
End Function

'--- replaces the content of the file. The result is what is wrong, empty if nothing is
Public Function ConvertElfFile(baFile() As Byte) As String
    Dim lIdx            As Long
    Dim lPos            As Long
    Dim lCount          As Long
    Dim lSymbols        As Long
    Dim lStabs          As Long
    Dim lHeader         As Long

    m_baFile = baFile
    Erase baFile
    m_lFile = UBound(m_baFile) + 1
    m_lOut = 0
    m_bX64 = (pvGetWord(ucsElfMachine) = EM_X86_64)
    If m_baFile(ucsElfClass) <> IIf(m_bX64, LNG_ELF_64_BITS, LNG_ELF_32_BITS) Or (Not m_bX64 And pvGetWord(ucsElfMachine) <> EM_386) Then
        ConvertElfFile = STR_ERR_MACHINE
        Exit Function
    End If
    pvFillLayout
    lPos = pvGetLong(m_uLayout.Sections)
    m_lSections = pvGetWord(m_uLayout.SectionCount)
    If lPos <= 0 Or m_lSections = 0 Or lPos + m_lSections * m_uLayout.SectionSize > m_lFile Then
        ConvertElfFile = STR_ERR_DAMAGED
        Exit Function
    End If
    ReDim m_aSections(0 To m_lSections - 1) As UcsElfSectionType
    For lIdx = 0 To m_lSections - 1
        With m_aSections(lIdx)
            .Name = pvGetLong(lPos + ucsEshName)
            .Kind = pvGetLong(lPos + ucsEshKind)
            .Flags = pvGetLong(lPos + ucsEshFlags)
            .Offset = pvGetLong(lPos + m_uLayout.SectionOffset)
            .Size = pvGetLong(lPos + m_uLayout.SectionBytes)
            .Link = pvGetLong(lPos + m_uLayout.SectionLink)
            .Info = pvGetLong(lPos + m_uLayout.SectionInfo)
            .Align = pvGetLong(lPos + m_uLayout.SectionAlign)
            If .Kind <> SHT_NOBITS And (.Offset < 0 Or .Size < 0 Or .Offset + .Size > m_lFile) Then
                ConvertElfFile = STR_ERR_DAMAGED
                Exit Function
            End If
            If (.Flags And SHF_ALLOC) <> 0 And .Kind <> SHT_REL And .Kind <> SHT_RELA Then
                lCount = lCount + 1
                .Number = lCount
            ElseIf .Kind = SHT_SYMTAB Then
                lSymbols = lIdx
            End If
        End With
        lPos = lPos + m_uLayout.SectionSize
    Next
    If HasPdb() Then
        For lIdx = 1 To m_lSections - 1
            If m_aSections(lIdx).Number = 0 And m_aSections(lIdx).Size > 0 Then
                If pvIsNamed(m_aSections(lIdx), STR_STABS) Then
                    lStabs = lIdx
                End If
            End If
        Next
    End If
    If lSymbols = 0 Then
        ConvertElfFile = STR_ERR_DAMAGED
        Exit Function
    End If
    ReDim m_baOut(0 To pvCalcSize(lSymbols, lCount, lStabs) - 1) As Byte
    pvAddWord IIf(m_bX64, IMAGE_FILE_MACHINE_AMD64, IMAGE_FILE_MACHINE_I386)
    pvAddWord lCount + Abs(lStabs <> 0)
    For lIdx = 1 To ucsCofSize \ 4 - 1
        pvAddLong 0
    Next
    lHeader = m_lOut
    For lIdx = 1 To (lCount + Abs(lStabs <> 0)) * ucsShdSize \ 4
        pvAddLong 0
    Next
    For lIdx = 0 To m_lSections - 1
        If m_aSections(lIdx).Number <> 0 Then
            ConvertElfFile = pvAddSection(lIdx, lHeader + (m_aSections(lIdx).Number - 1) * ucsShdSize)
            If LenB(ConvertElfFile) <> 0 Then
                Exit Function
            End If
        End If
    Next
    If lStabs <> 0 Then
        pvAddLines lStabs, m_aSections(lSymbols), lHeader + lCount * ucsShdSize
    End If
    pvRenameHelper m_aSections(m_aSections(lSymbols).Link)
    pvSetLong ucsCofSymbols, m_lOut
    pvSetLong ucsCofSymbolCount, m_aSections(lSymbols).Size \ m_uLayout.SymbolSize
    pvAddSymbols m_aSections(lSymbols)
    Erase m_baFile
    If UBound(m_baOut) >= m_lOut Then
        ReDim Preserve m_baOut(0 To m_lOut - 1) As Byte
    End If
    baFile = m_baOut
    Erase m_baOut
End Function

'--- the file of a large program has hundreds of MB, so the buffer has its final size from the start. A line needs as much as
'--- its stab
Private Function pvCalcSize(ByVal lSymbols As Long, ByVal lCount As Long, ByVal lStabs As Long) As Long
    Dim lIdx            As Long

    pvCalcSize = ucsCofSize + lCount * ucsShdSize + (m_aSections(lSymbols).Size \ m_uLayout.SymbolSize) * ucsCrcSymbolSize + 4 + m_aSections(m_aSections(lSymbols).Link).Size
    If lStabs <> 0 Then
        pvCalcSize = pvCalcSize + ucsShdSize + 4 + m_aSections(lStabs).Size
    End If
    For lIdx = 0 To m_lSections - 1
        With m_aSections(lIdx)
            If .Kind = SHT_REL Or .Kind = SHT_RELA Then
                pvCalcSize = pvCalcSize + (.Size \ m_uLayout.RelocSize + 1) * ucsCrcRelocSize
            ElseIf .Number <> 0 And .Kind <> SHT_NOBITS Then
                pvCalcSize = pvCalcSize + .Size
            End If
        End With
    Next
End Function

Private Sub pvFillLayout()
    With m_uLayout
        .Sections = IIf(m_bX64, 40, 32)
        .SectionCount = IIf(m_bX64, 60, 48)
        .SectionNames = .SectionCount + 2
        .SectionOffset = IIf(m_bX64, 24, 16)
        .SectionBytes = IIf(m_bX64, 32, 20)
        .SectionLink = IIf(m_bX64, 40, 24)
        .SectionInfo = .SectionLink + 4
        .SectionAlign = .SectionLink + 8
        .SectionSize = IIf(m_bX64, 64, 40)
        .SymbolValue = IIf(m_bX64, 8, 4)
        .SymbolBytes = IIf(m_bX64, 16, 8)
        .SymbolInfo = IIf(m_bX64, 4, 12)
        .SymbolSection = .SymbolInfo + 2
        .SymbolSize = IIf(m_bX64, 24, 16)
        .RelocSize = IIf(m_bX64, 24, 8)
    End With
End Sub

'--- a function of TCC does more than the one of other compilers that has the same name
Private Sub pvRenameHelper(uNames As UcsElfSectionType)
    Dim lPos            As Long
    Dim baNames()       As Byte
    Dim baNew()         As Byte
    Dim lIdx            As Long

    If uNames.Size < Len(STR_TCC_STACK) Then
        Exit Sub
    End If
    ReDim baNames(0 To uNames.Size - 1) As Byte
    For lIdx = 0 To uNames.Size - 1
        baNames(lIdx) = m_baFile(uNames.Offset + lIdx)
    Next
    lPos = InStrB(1, baNames, StrConv(vbNullChar & STR_STACK & vbNullChar, vbFromUnicode))
    If lPos > 0 Then
        baNew = StrConv(STR_TCC_STACK, vbFromUnicode)
        For lIdx = 0 To UBound(baNew)
            m_baFile(uNames.Offset + lPos + lIdx) = baNew(lIdx)
        Next
    End If
End Sub

Private Function pvAddSection(ByVal lSection As Long, ByVal lHeader As Long) As String
    Dim lFlags          As Long
    Dim lAlign          As Long
    Dim lStart          As Long
    Dim lIdx            As Long

    With m_aSections(lSection)
        lFlags = IMAGE_SCN_MEM_READ
        If (.Flags And SHF_EXECINSTR) <> 0 Or pvIsNamed(m_aSections(lSection), STR_JUMP_SECTION) Then
            lFlags = lFlags Or IMAGE_SCN_CNT_CODE Or IMAGE_SCN_MEM_EXECUTE
        ElseIf .Kind = SHT_NOBITS Then
            lFlags = lFlags Or IMAGE_SCN_CNT_UNINITIALIZED_DATA
        Else
            lFlags = lFlags Or IMAGE_SCN_CNT_INITIALIZED_DATA
        End If
        If (.Flags And SHF_WRITE) <> 0 Then
            lFlags = lFlags Or IMAGE_SCN_MEM_WRITE
        End If
        lAlign = 1
        Do While 2 ^ (lAlign - 1) < .Align And lAlign < LNG_MAX_ALIGN
            lAlign = lAlign + 1
        Loop
        If pvIsNamed(m_aSections(lSection), STR_EXCEPTIONS) Then
            '--- the linker knows this one by its name
            For lIdx = 1 To Len(STR_EXCEPTIONS)
                m_baOut(lHeader + lIdx - 1) = Asc(Mid$(STR_EXCEPTIONS, lIdx, 1))
            Next
        End If
        pvSetLong lHeader + ucsShdRawSize, .Size
        pvSetLong lHeader + ucsShdFlags, lFlags Or lAlign * IMAGE_SCN_ALIGN_1BYTES
        If .Kind <> SHT_NOBITS And .Size > 0 Then
            lStart = m_lOut
            pvSetLong lHeader + ucsShdRawStart, lStart
            pvGrow .Size
            Call CopyMemory(VarPtr(m_baOut(lStart)), VarPtr(m_baFile(.Offset)), .Size)
        End If
    End With
    For lIdx = 0 To m_lSections - 1
        If m_aSections(lIdx).Kind = IIf(m_bX64, SHT_RELA, SHT_REL) And m_aSections(lIdx).Info = lSection Then
            pvAddSection = pvAddRelocations(m_aSections(lIdx), lHeader, lStart, m_aSections(lSection).Size)
        ElseIf (m_aSections(lIdx).Kind = SHT_REL Or m_aSections(lIdx).Kind = SHT_RELA) And m_aSections(lIdx).Info = lSection Then
            pvAddSection = Replace(STR_ERR_RELOCATION, "%1", IIf(m_bX64, "REL", "RELA"))
        End If
        If LenB(pvAddSection) <> 0 Then
            Exit Function
        End If
    Next
End Function

'--- a section for the linker with the lines of the C code: the number of the section with the code, then for each line its
'--- offset there, its file and its number
Private Sub pvAddLines(ByVal lStabs As Long, uSymbols As UcsElfSectionType, ByVal lHeader As Long)
    Dim lIdx            As Long
    Dim lRelocs         As Long
    Dim lRelocsEnd      As Long
    Dim lStart          As Long
    Dim lPos            As Long
    Dim lFile           As Long
    Dim lSymbol         As Long
    Dim lFunction       As Long
    Dim lSection        As Long

    For lIdx = 1 To m_lSections - 1
        If (m_aSections(lIdx).Kind = SHT_REL Or m_aSections(lIdx).Kind = SHT_RELA) And m_aSections(lIdx).Info = lStabs Then
            lRelocs = m_aSections(lIdx).Offset
            lRelocsEnd = lRelocs + m_aSections(lIdx).Size
        End If
    Next
    For lIdx = 1 To Len(STR_LINE_SECTION)
        m_baOut(lHeader + lIdx - 1) = Asc(Mid$(STR_LINE_SECTION, lIdx, 1))
    Next
    lStart = m_lOut
    pvAddLong 0
    For lIdx = 0 To m_aSections(lStabs).Size \ LNG_STAB_SIZE - 1
        lPos = m_aSections(lStabs).Offset + lIdx * LNG_STAB_SIZE
        Select Case m_baFile(lPos + 4)
        Case N_SO, N_SOL
            lFile = GetLineFile(pvGetText(m_aSections(m_aSections(lStabs).Link).Offset + pvGetLong(lPos)))
        Case N_FUN
            '--- its address is that of the symbol in the relocation
            Do While lRelocs < lRelocsEnd
                If pvGetLong(lRelocs) >= lPos + 8 - m_aSections(lStabs).Offset Then
                    Exit Do
                End If
                lRelocs = lRelocs + m_uLayout.RelocSize
            Loop
            If lRelocs < lRelocsEnd Then
                If m_bX64 Then
                    lSymbol = pvGetLong(lRelocs + 12)
                Else
                    lSymbol = (pvGetLong(lRelocs + 4) And &HFFFFFF00) \ 256
                End If
                lSymbol = uSymbols.Offset + lSymbol * m_uLayout.SymbolSize
                lFunction = pvGetLong(lSymbol + m_uLayout.SymbolValue)
                lSection = pvGetWord(lSymbol + m_uLayout.SymbolSection)
                If lSection > 0 And lSection < m_lSections Then
                    pvSetLong lStart, m_aSections(lSection).Number
                End If
            End If
        Case N_SLINE
            If lFile > 0 Then
                pvAddLong lFunction + pvGetLong(lPos + 8)
                pvAddLong lFile
                pvAddLong pvGetWord(lPos + 6)
            End If
        End Select
    Next
    pvSetLong lHeader + ucsShdRawSize, m_lOut - lStart
    pvSetLong lHeader + ucsShdRawStart, lStart
    pvSetLong lHeader + ucsShdFlags, IMAGE_SCN_LNK_REMOVE Or IMAGE_SCN_CNT_INITIALIZED_DATA Or IMAGE_SCN_ALIGN_1BYTES
End Sub

'--- a name with a zero at the end
Private Function pvGetText(ByVal lPos As Long) As String
    Dim lSize           As Long

    Do While lPos + lSize < m_lFile
        If m_baFile(lPos + lSize) = 0 Then
            Exit Do
        End If
        lSize = lSize + 1
    Loop
    pvGetText = DecodeText(0, m_baFile, lPos, lSize)
End Function

Private Function pvIsNamed(uSection As UcsElfSectionType, sName As String) As Boolean
    Dim lNames          As Long
    Dim lPos            As Long
    Dim lIdx            As Long

    lNames = pvGetWord(m_uLayout.SectionNames)
    If lNames >= m_lSections Then
        Exit Function
    End If
    lPos = m_aSections(lNames).Offset + uSection.Name
    If uSection.Name < 0 Or lPos + Len(sName) >= m_lFile Then
        Exit Function
    End If
    For lIdx = 1 To Len(sName)
        If m_baFile(lPos + lIdx - 1) <> Asc(Mid$(sName, lIdx, 1)) Then
            Exit Function
        End If
    Next
    pvIsNamed = (m_baFile(lPos + Len(sName)) = 0)
End Function

Private Function pvAddRelocations(uTable As UcsElfSectionType, ByVal lHeader As Long, ByVal lStart As Long, ByVal lSize As Long) As String
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lPos            As Long
    Dim lOffset         As Long
    Dim lKind           As Long
    Dim lSymbol         As Long

    lCount = uTable.Size \ m_uLayout.RelocSize
    pvSetLong lHeader + ucsShdRelocStart, m_lOut
    If lCount >= &HFFFF& Then
        '--- the first one holds the real count
        pvSetLong lHeader + ucsShdRelocCount, &HFFFF&
        pvSetLong lHeader + ucsShdFlags, pvReadLong(m_baOut, lHeader + ucsShdFlags) Or IMAGE_SCN_LNK_NRELOC_OVFL
        pvAddLong lCount + 1
        pvAddLong 0
        pvAddWord 0
    Else
        pvSetLong lHeader + ucsShdRelocCount, lCount
    End If
    For lIdx = 0 To lCount - 1
        lPos = uTable.Offset + lIdx * m_uLayout.RelocSize
        lOffset = pvGetLong(lPos)
        If m_bX64 Then
            lKind = pvGetLong(lPos + 8)
            lSymbol = pvGetLong(lPos + 12)
        Else
            lKind = pvGetLong(lPos + 4) And &HFF
            lSymbol = (pvGetLong(lPos + 4) And &HFFFFFF00) \ 256
        End If
        If lOffset < 0 Or lOffset + 4 > lSize Or lStart = 0 Then
            pvAddRelocations = STR_ERR_DAMAGED
            Exit Function
        End If
        pvAddLong lOffset
        pvAddLong lSymbol
        If m_bX64 Then
            Select Case lKind
            Case R_X86_64_64
                pvAddToPlace lStart + lOffset, lPos + 16, 8
                pvAddWord IMAGE_REL_AMD64_ADDR64
            Case R_X86_64_RELATIVE
                pvAddToPlace lStart + lOffset, lPos + 16, 4
                pvAddWord IMAGE_REL_AMD64_ADDR32NB
            Case R_X86_64_PC32, R_X86_64_PLT32
                pvAddToPlace lStart + lOffset, lPos + 16, 4
                pvSetLong lStart + lOffset, pvReadLong(m_baOut, lStart + lOffset) + 4
                pvAddWord IMAGE_REL_AMD64_REL32
            Case Else
                pvAddRelocations = Replace(STR_ERR_RELOCATION, "%1", lKind)
                Exit Function
            End Select
        Else
            Select Case lKind
            Case R_386_32
                pvAddWord IMAGE_REL_I386_DIR32
            Case R_386_PC32, R_386_PLT32
                '--- counted from the place and not from the end of it
                pvSetLong lStart + lOffset, pvReadLong(m_baOut, lStart + lOffset) + 4
                pvAddWord IMAGE_REL_I386_REL32
            Case Else
                pvAddRelocations = Replace(STR_ERR_RELOCATION, "%1", lKind)
                Exit Function
            End Select
        End If
    Next
End Function

'--- files of 64 bits have the number that is added to the address beside the relocation, COFF has it in the code
Private Sub pvAddToPlace(ByVal lPlace As Long, ByVal lPos As Long, ByVal lSize As Long)
    Dim cyValue         As Currency
    Dim cyExtra         As Currency

    Call CopyMemory(VarPtr(cyValue), VarPtr(m_baOut(lPlace)), lSize)
    Call CopyMemory(VarPtr(cyExtra), VarPtr(m_baFile(lPos)), 8)
    cyValue = cyValue + cyExtra
    Call CopyMemory(VarPtr(m_baOut(lPlace)), VarPtr(cyValue), lSize)
End Sub

'--- they have the same numbers, and their names stay in the same table
Private Sub pvAddSymbols(uTable As UcsElfSectionType)
    Dim lIdx            As Long
    Dim lPos            As Long
    Dim lSection        As Long
    Dim lValue          As Long
    Dim lStart          As Long

    For lIdx = 0 To uTable.Size \ m_uLayout.SymbolSize - 1
        lPos = uTable.Offset + lIdx * m_uLayout.SymbolSize
        lSection = pvGetWord(lPos + m_uLayout.SymbolSection)
        lValue = pvGetLong(lPos + m_uLayout.SymbolValue)
        If lSection > 0 And lSection < m_lSections Then
            lSection = m_aSections(lSection).Number
        ElseIf lSection = SHN_ABS Then
            lSection = &HFFFF&
        ElseIf lSection >= SHN_LORESERVE Then
            '--- a variable that the linker places has its size as the value
            lSection = 0
            lValue = pvGetLong(lPos + m_uLayout.SymbolBytes)
        End If
        pvAddLong 0
        pvAddLong pvGetLong(lPos) + 4
        pvAddLong lValue
        pvAddWord lSection
        pvAddWord 0
        pvAddWord IIf(m_baFile(lPos + m_uLayout.SymbolInfo) \ 16 = 0, IMAGE_SYM_CLASS_STATIC, IMAGE_SYM_CLASS_EXTERNAL)
    Next
    '--- the size of the table is in front of the names
    With m_aSections(uTable.Link)
        pvAddLong .Size + 4
        lStart = m_lOut
        pvGrow .Size
        Call CopyMemory(VarPtr(m_baOut(lStart)), VarPtr(m_baFile(.Offset)), .Size)
    End With
End Sub

Private Function pvGetWord(ByVal lPos As Long) As Long
    pvGetWord = m_baFile(lPos) + m_baFile(lPos + 1) * 256&
End Function

Private Function pvGetLong(ByVal lPos As Long) As Long
    pvGetLong = pvReadLong(m_baFile, lPos)
End Function

Private Function pvReadLong(baBuffer() As Byte, ByVal lPos As Long) As Long
    If lPos >= 0 And lPos + 3 <= UBound(baBuffer) Then
        Call CopyMemory(VarPtr(pvReadLong), VarPtr(baBuffer(lPos)), 4)
    End If
End Function

Private Sub pvSetLong(ByVal lPos As Long, ByVal lValue As Long)
    Call CopyMemory(VarPtr(m_baOut(lPos)), VarPtr(lValue), 4)
End Sub

Private Sub pvGrow(ByVal lSize As Long)
    m_lOut = m_lOut + lSize
    If m_lOut > UBound(m_baOut) + 1 Then
        ReDim Preserve m_baOut(0 To 2 * m_lOut) As Byte
    End If
End Sub

Private Sub pvAddWord(ByVal lValue As Long)
    pvGrow 2
    m_baOut(m_lOut - 2) = lValue And &HFF
    m_baOut(m_lOut - 1) = (lValue And &HFF00&) \ 256
End Sub

Private Sub pvAddLong(ByVal lValue As Long)
    pvGrow 4
    pvSetLong m_lOut - 4, lValue
End Sub
