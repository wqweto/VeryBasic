Attribute VB_Name = "mdElf"
'=========================================================================
'
' VeryBasic
'
' Turns an ELF object file for x86, as TCC makes them, into a COFF one for
' the linker
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- machines
Private Const EM_386                        As Long = 3
Private Const IMAGE_FILE_MACHINE_I386       As Long = &H14C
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
'--- flags of COFF sections
Private Const IMAGE_SCN_CNT_CODE            As Long = &H20
Private Const IMAGE_SCN_CNT_INITIALIZED_DATA As Long = &H40
Private Const IMAGE_SCN_CNT_UNINITIALIZED_DATA As Long = &H80
Private Const IMAGE_SCN_ALIGN_1BYTES        As Long = &H100000
Private Const IMAGE_SCN_LNK_NRELOC_OVFL     As Long = &H1000000
Private Const IMAGE_SCN_MEM_EXECUTE         As Long = &H20000000
Private Const IMAGE_SCN_MEM_READ            As Long = &H40000000
Private Const IMAGE_SCN_MEM_WRITE           As Long = &H80000000
'--- classes of COFF symbols
Private Const IMAGE_SYM_CLASS_EXTERNAL      As Long = 2
Private Const IMAGE_SYM_CLASS_STATIC        As Long = 3
'--- COFF relocations
Private Const IMAGE_REL_I386_DIR32          As Long = 6
Private Const IMAGE_REL_I386_REL32          As Long = 20

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_ERR_DAMAGED           As String = "the file is damaged"
Private Const STR_ERR_MACHINE           As String = "it is not an object file for x86"
Private Const STR_ERR_RELOCATION        As String = "relocation %1 of ELF is not supported"
Private Const STR_STACK                 As String = "__chkstk"
Public Const STR_TCC_STACK              As String = "__tccstk"

'--- Number is the one in the COFF file, 0 for a section that the program does not need
Private Type UcsElfSectionType
    Kind                As Long
    Flags               As Long
    Offset              As Long
    Size                As Long
    Link                As Long
    Info                As Long
    Align               As Long
    Number              As Long
End Type

Private m_baFile()                  As Byte
Private m_lFile                     As Long
Private m_baOut()                   As Byte
Private m_lOut                      As Long
Private m_aSections()               As UcsElfSectionType
Private m_lSections                 As Long

'=========================================================================
' Functions
'=========================================================================

Public Function IsElfFile(baFile() As Byte) As Boolean
    If UBound(baFile) >= 52 Then
        '--- 7F "ELF"
        IsElfFile = (baFile(0) = &H7F And baFile(1) = 69 And baFile(2) = 76 And baFile(3) = 70)
    End If
End Function

'--- replaces the content of the file. The result is what is wrong, empty if nothing is
Public Function ConvertElfFile(baFile() As Byte) As String
    Dim lIdx            As Long
    Dim lPos            As Long
    Dim lCount          As Long
    Dim lSymbols        As Long
    Dim lHeader         As Long

    m_baFile = baFile
    m_lFile = UBound(m_baFile) + 1
    ReDim m_baOut(0 To m_lFile + 1023) As Byte
    m_lOut = 0
    If pvGetWord(18) <> EM_386 Or m_baFile(4) <> 1 Then
        ConvertElfFile = STR_ERR_MACHINE
        Exit Function
    End If
    lPos = pvGetLong(32)
    m_lSections = pvGetWord(48)
    If lPos <= 0 Or m_lSections = 0 Or lPos + m_lSections * 40 > m_lFile Then
        ConvertElfFile = STR_ERR_DAMAGED
        Exit Function
    End If
    ReDim m_aSections(0 To m_lSections - 1) As UcsElfSectionType
    For lIdx = 0 To m_lSections - 1
        With m_aSections(lIdx)
            .Kind = pvGetLong(lPos + 4)
            .Flags = pvGetLong(lPos + 8)
            .Offset = pvGetLong(lPos + 16)
            .Size = pvGetLong(lPos + 20)
            .Link = pvGetLong(lPos + 24)
            .Info = pvGetLong(lPos + 28)
            .Align = pvGetLong(lPos + 32)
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
        lPos = lPos + 40
    Next
    If lSymbols = 0 Then
        ConvertElfFile = STR_ERR_DAMAGED
        Exit Function
    End If
    pvAddWord IMAGE_FILE_MACHINE_I386
    pvAddWord lCount
    For lIdx = 1 To 4
        pvAddLong 0
    Next
    lHeader = m_lOut
    For lIdx = 1 To lCount * 10
        pvAddLong 0
    Next
    For lIdx = 0 To m_lSections - 1
        If m_aSections(lIdx).Number <> 0 Then
            ConvertElfFile = pvAddSection(lIdx, lHeader + (m_aSections(lIdx).Number - 1) * 40)
            If LenB(ConvertElfFile) <> 0 Then
                Exit Function
            End If
        End If
    Next
    pvRenameHelper m_aSections(m_aSections(lSymbols).Link)
    pvSetLong 8, m_lOut
    pvSetLong 12, m_aSections(lSymbols).Size \ 16
    pvAddSymbols m_aSections(lSymbols)
    ReDim Preserve m_baOut(0 To m_lOut - 1) As Byte
    baFile = m_baOut
    Erase m_baFile
    Erase m_baOut
End Function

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
        If (.Flags And SHF_EXECINSTR) <> 0 Then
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
        Do While 2 ^ (lAlign - 1) < .Align And lAlign < 14
            lAlign = lAlign + 1
        Loop
        pvSetLong lHeader + 16, .Size
        pvSetLong lHeader + 36, lFlags Or lAlign * IMAGE_SCN_ALIGN_1BYTES
        If .Kind <> SHT_NOBITS And .Size > 0 Then
            lStart = m_lOut
            pvSetLong lHeader + 20, lStart
            pvGrow .Size
            Call CopyMemory(VarPtr(m_baOut(lStart)), VarPtr(m_baFile(.Offset)), .Size)
        End If
    End With
    For lIdx = 0 To m_lSections - 1
        If m_aSections(lIdx).Kind = SHT_REL And m_aSections(lIdx).Info = lSection Then
            pvAddSection = pvAddRelocations(m_aSections(lIdx), lHeader, lStart, m_aSections(lSection).Size)
        ElseIf m_aSections(lIdx).Kind = SHT_RELA And m_aSections(lIdx).Info = lSection Then
            pvAddSection = Replace(STR_ERR_RELOCATION, "%1", "RELA")
        End If
        If LenB(pvAddSection) <> 0 Then
            Exit Function
        End If
    Next
End Function

Private Function pvAddRelocations(uTable As UcsElfSectionType, ByVal lHeader As Long, ByVal lStart As Long, ByVal lSize As Long) As String
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lOffset         As Long
    Dim lInfo           As Long

    lCount = uTable.Size \ 8
    pvSetLong lHeader + 24, m_lOut
    If lCount >= &HFFFF& Then
        '--- the first one holds the real count
        pvSetLong lHeader + 32, &HFFFF&
        pvSetLong lHeader + 36, pvReadLong(m_baOut, lHeader + 36) Or IMAGE_SCN_LNK_NRELOC_OVFL
        pvAddLong lCount + 1
        pvAddLong 0
        pvAddWord 0
    Else
        pvSetLong lHeader + 32, lCount
    End If
    For lIdx = 0 To lCount - 1
        lOffset = pvGetLong(uTable.Offset + lIdx * 8)
        lInfo = pvGetLong(uTable.Offset + lIdx * 8 + 4)
        If lOffset < 0 Or lOffset + 4 > lSize Or lStart = 0 Then
            pvAddRelocations = STR_ERR_DAMAGED
            Exit Function
        End If
        pvAddLong lOffset
        pvAddLong (lInfo And &HFFFFFF00) \ 256
        Select Case lInfo And &HFF
        Case R_386_32
            pvAddWord IMAGE_REL_I386_DIR32
        Case R_386_PC32, R_386_PLT32
            '--- counted from the place and not from the end of it
            pvSetLong lStart + lOffset, pvReadLong(m_baOut, lStart + lOffset) + 4
            pvAddWord IMAGE_REL_I386_REL32
        Case Else
            pvAddRelocations = Replace(STR_ERR_RELOCATION, "%1", lInfo And &HFF)
            Exit Function
        End Select
    Next
End Function

'--- they have the same numbers, and their names stay in the same table
Private Sub pvAddSymbols(uTable As UcsElfSectionType)
    Dim lIdx            As Long
    Dim lPos            As Long
    Dim lSection        As Long
    Dim lValue          As Long
    Dim lStart          As Long

    For lIdx = 0 To uTable.Size \ 16 - 1
        lPos = uTable.Offset + lIdx * 16
        lSection = pvGetWord(lPos + 14)
        lValue = pvGetLong(lPos + 4)
        If lSection > 0 And lSection < m_lSections Then
            lSection = m_aSections(lSection).Number
        ElseIf lSection = SHN_ABS Then
            lSection = &HFFFF&
        ElseIf lSection >= SHN_LORESERVE Then
            '--- a variable that the linker places has its size as the value
            lSection = 0
            lValue = pvGetLong(lPos + 8)
        End If
        pvAddLong 0
        pvAddLong pvGetLong(lPos) + 4
        pvAddLong lValue
        pvAddWord lSection
        pvAddWord 0
        pvAddWord IIf(m_baFile(lPos + 12) \ 16 = 0, IMAGE_SYM_CLASS_STATIC, IMAGE_SYM_CLASS_EXTERNAL)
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
