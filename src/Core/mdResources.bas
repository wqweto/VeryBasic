Attribute VB_Name = "mdResources"
'=========================================================================
'
' VeryBasic
'
' Resources of a built file: the program, icon and version information
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- types of resources
Public Const RT_ICON                        As Long = 3
Public Const RT_RCDATA                      As Long = 10
Public Const RT_GROUP_ICON                  As Long = 14
Public Const RT_VERSION                     As Long = 16

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_LANGUAGE              As Long = 1033
Private Const LNG_NAMED_FLAG            As Long = &H80000000

'--- a type can have a name instead of a number
Private Type UcsResourceType
    Kind                As Long
    KindName            As String
    Id                  As Long
    Data()              As Byte
    Size                As Long
End Type

Private m_aItems()                  As UcsResourceType
Private m_lItems                    As Long
Private m_uOutput                   As UcsMessage

'=========================================================================
' Functions
'=========================================================================

Public Sub InitResources()
    m_lItems = 0
    ReDim m_aItems(1 To 16) As UcsResourceType
End Sub

'--- keeps them in the order that the table needs: types with a name, then by type and number
Public Sub AddResource(ByVal lKind As Long, ByVal lId As Long, baData() As Byte, ByVal lSize As Long, Optional KindName As String)
    Dim lIdx            As Long

    m_lItems = m_lItems + 1
    If m_lItems > UBound(m_aItems) Then
        ReDim Preserve m_aItems(1 To 2 * m_lItems) As UcsResourceType
    End If
    lIdx = m_lItems
    Do While lIdx > 1
        If m_aItems(lIdx - 1).Kind < lKind Or (m_aItems(lIdx - 1).Kind = lKind And m_aItems(lIdx - 1).Id < lId) Then
            Exit Do
        End If
        m_aItems(lIdx) = m_aItems(lIdx - 1)
        lIdx = lIdx - 1
    Loop
    With m_aItems(lIdx)
        .Kind = lKind
        .KindName = KindName
        .Id = lId
        .Data = baData
        .Size = lSize
    End With
End Sub

'--- the section with all resources, for its address in the image
Public Sub WriteResources(ByVal lAddress As Long, baOutput() As Byte, lSize As Long)
    Dim lTypes          As Long
    Dim lNamed          As Long
    Dim lIdx            As Long
    Dim lTypePlace      As Long
    Dim lItemPlace      As Long
    Dim lEntryPlace     As Long
    Dim lDataPlace      As Long
    Dim lCount          As Long

    For lIdx = 1 To m_lItems
        If pvIsFirst(lIdx) Then
            lTypes = lTypes + 1
            lNamed = lNamed + Abs(LenB(m_aItems(lIdx).KindName) <> 0)
        End If
    Next
    '--- three levels of directories, the last one is for languages, then the entries with sizes and the names
    lTypePlace = 16 + 8 * lTypes
    lItemPlace = lTypePlace + 16 * lTypes + 8 * m_lItems
    lEntryPlace = lItemPlace + 24 * m_lItems
    lDataPlace = lEntryPlace + 16 * m_lItems
    ClearMessage m_uOutput
    pvAddDirectory lNamed, lTypes - lNamed
    For lIdx = 1 To m_lItems
        If pvIsFirst(lIdx) Then
            If LenB(m_aItems(lIdx).KindName) <> 0 Then
                AddLong m_uOutput, LNG_NAMED_FLAG Or lDataPlace
                lDataPlace = lDataPlace + pvAlign(2 + LenB(m_aItems(lIdx).KindName))
            Else
                AddLong m_uOutput, m_aItems(lIdx).Kind
            End If
            AddLong m_uOutput, LNG_NAMED_FLAG Or lTypePlace
            lTypePlace = lTypePlace + 16 + 8 * pvCountItems(lIdx)
        End If
    Next
    For lIdx = 1 To m_lItems
        If pvIsFirst(lIdx) Then
            pvAddDirectory 0, pvCountItems(lIdx)
        End If
        AddLong m_uOutput, m_aItems(lIdx).Id
        AddLong m_uOutput, LNG_NAMED_FLAG Or (lItemPlace + (lIdx - 1) * 24)
    Next
    For lIdx = 1 To m_lItems
        pvAddDirectory 0, 1
        AddLong m_uOutput, LNG_LANGUAGE
        AddLong m_uOutput, lEntryPlace + (lIdx - 1) * 16
    Next
    For lIdx = 1 To m_lItems
        AddLong m_uOutput, lAddress + lDataPlace
        AddLong m_uOutput, m_aItems(lIdx).Size
        AddLong m_uOutput, 0
        AddLong m_uOutput, 0
        lDataPlace = lDataPlace + pvAlign(m_aItems(lIdx).Size)
    Next
    For lIdx = 1 To m_lItems
        If pvIsFirst(lIdx) And LenB(m_aItems(lIdx).KindName) <> 0 Then
            AddWord m_uOutput, Len(m_aItems(lIdx).KindName)
            AddBytes m_uOutput, StrPtr(m_aItems(lIdx).KindName), LenB(m_aItems(lIdx).KindName)
            pvAlignOutput
        End If
    Next
    For lIdx = 1 To m_lItems
        lCount = m_aItems(lIdx).Size
        AddBytes m_uOutput, VarPtr(m_aItems(lIdx).Data(0)), lCount
        pvAlignOutput
    Next
    baOutput = m_uOutput.Buffer
    lSize = m_uOutput.Size
End Sub

Private Function pvIsFirst(ByVal lItem As Long) As Boolean
    pvIsFirst = True
    If lItem > 1 Then
        pvIsFirst = (m_aItems(lItem).Kind <> m_aItems(lItem - 1).Kind)
    End If
End Function

'--- items of the same type from this one on
Private Function pvCountItems(ByVal lFirst As Long) As Long
    Dim lIdx            As Long

    For lIdx = lFirst To m_lItems
        If m_aItems(lIdx).Kind <> m_aItems(lFirst).Kind Then
            Exit For
        End If
        pvCountItems = pvCountItems + 1
    Next
End Function

Private Sub pvAddDirectory(ByVal lNamed As Long, ByVal lNumbered As Long)
    AddLong m_uOutput, 0
    AddLong m_uOutput, 0
    AddLong m_uOutput, 0
    AddWord m_uOutput, lNamed
    AddWord m_uOutput, lNumbered
End Sub

Private Function pvAlign(ByVal lSize As Long) As Long
    pvAlign = (lSize + 7) And Not 7
End Function

Private Sub pvAlignOutput()
    Dim baZeros(0 To 7) As Byte

    AddBytes m_uOutput, VarPtr(baZeros(0)), pvAlign(m_uOutput.Size) - m_uOutput.Size
End Sub

'--- icon

'--- all sizes of the icon in an .ico file. False if it is not one
Public Function AddIconFile(sFile As String) As Boolean
    Dim baFile()        As Byte
    Dim lCount          As Long
    Dim uGroup          As UcsMessage
    Dim lIdx            As Long
    Dim lEntry          As Long
    Dim lSize           As Long
    Dim lStart          As Long
    Dim baImage()       As Byte

    If Not ReadBinaryFile(sFile, baFile) Then
        Exit Function
    ElseIf UBound(baFile) < 21 Then
        Exit Function
    ElseIf baFile(0) <> 0 Or baFile(1) <> 0 Or baFile(2) <> 1 Or baFile(3) <> 0 Then
        Exit Function
    End If
    lCount = baFile(4) + baFile(5) * &H100&
    If lCount = 0 Or 6 + lCount * 16 > UBound(baFile) + 1 Then
        Exit Function
    End If
    ClearMessage uGroup
    AddBytes uGroup, VarPtr(baFile(0)), 6
    For lIdx = 1 To lCount
        lEntry = 6 + (lIdx - 1) * 16
        Call CopyMemory(VarPtr(lSize), VarPtr(baFile(lEntry + 8)), 4)
        Call CopyMemory(VarPtr(lStart), VarPtr(baFile(lEntry + 12)), 4)
        If lSize <= 0 Or lStart < 0 Or lSize > UBound(baFile) + 1 Or lStart > UBound(baFile) + 1 - lSize Then
            Exit Function
        End If
        ReDim baImage(0 To lSize - 1) As Byte
        Call CopyMemory(VarPtr(baImage(0)), VarPtr(baFile(lStart)), lSize)
        AddResource RT_ICON, lIdx, baImage, lSize
        '--- the entry has the number of the icon instead of its place in the file
        AddBytes uGroup, VarPtr(baFile(lEntry)), 12
        AddWord uGroup, lIdx
    Next
    AddResource RT_GROUP_ICON, 1, uGroup.Buffer, uGroup.Size
    AddIconFile = True
End Function

'--- version

'--- Version has up to four numbers. Texts has names and values, one after the other
Public Sub AddVersionInfo(sVersion As String, ByVal bLibrary As Boolean, cTexts As Collection)
    Dim aParts()        As String
    Dim uInfo           As UcsMessage
    Dim lHigh           As Long
    Dim lLow            As Long
    Dim lTable          As Long
    Dim lStrings        As Long
    Dim lIdx            As Long
    Dim lBlock          As Long
    Dim lRoot           As Long

    aParts = Split(sVersion & "....", ".")
    lHigh = pvJoinWords(Val(aParts(0)), Val(aParts(1)))
    lLow = pvJoinWords(Val(aParts(2)), Val(aParts(3)))
    ClearMessage uInfo
    lRoot = pvStartBlock(uInfo, "VS_VERSION_INFO", 52, 0)
    '--- VS_FIXEDFILEINFO: signature, its version, file version, product version, flags, for Windows NT, EXE or DLL
    AddLong uInfo, &HFEEF04BD
    AddLong uInfo, &H10000
    For lIdx = 1 To 2
        AddLong uInfo, lHigh
        AddLong uInfo, lLow
    Next
    AddLong uInfo, &H3F
    AddLong uInfo, 0
    AddLong uInfo, &H40004
    AddLong uInfo, IIf(bLibrary, 2, 1)
    For lIdx = 1 To 3
        AddLong uInfo, 0
    Next
    lStrings = pvStartBlock(uInfo, "StringFileInfo", 0, 1)
    lTable = pvStartBlock(uInfo, "040904B0", 0, 1)
    For lIdx = 1 To cTexts.Count Step 2
        lBlock = pvStartBlock(uInfo, CStr(cTexts.Item(lIdx)), Len(cTexts.Item(lIdx + 1)) + 1, 1)
        AddBytes uInfo, StrPtr(CStr(cTexts.Item(lIdx + 1)) & vbNullChar), 2 * Len(cTexts.Item(lIdx + 1)) + 2
        pvEndBlock uInfo, lBlock
    Next
    pvEndBlock uInfo, lTable
    pvEndBlock uInfo, lStrings
    lTable = pvStartBlock(uInfo, "VarFileInfo", 0, 1)
    lBlock = pvStartBlock(uInfo, "Translation", 4, 0)
    AddLong uInfo, &H4B00409
    pvEndBlock uInfo, lBlock
    pvEndBlock uInfo, lTable
    pvEndBlock uInfo, lRoot
    AddResource RT_VERSION, 1, uInfo.Buffer, uInfo.Size
End Sub

Private Function pvJoinWords(ByVal lHigh As Long, ByVal lLow As Long) As Long
    pvJoinWords = (lHigh And &H7FFF&) * &H10000 Or (lLow And &HFFFF&)
End Function

'--- the size of the block is filled in at its end. lKind is 1 for text
Private Function pvStartBlock(uInfo As UcsMessage, sName As String, ByVal lValueSize As Long, ByVal lKind As Long) As Long
    pvAlignInfo uInfo
    pvStartBlock = uInfo.Size
    AddWord uInfo, 0
    AddWord uInfo, lValueSize
    AddWord uInfo, lKind
    AddBytes uInfo, StrPtr(sName & vbNullChar), LenB(sName) + 2
    pvAlignInfo uInfo
End Function

Private Sub pvEndBlock(uInfo As UcsMessage, ByVal lStart As Long)
    Dim lSize           As Long

    lSize = uInfo.Size - lStart
    Call CopyMemory(VarPtr(uInfo.Buffer(lStart)), VarPtr(lSize), 2)
End Sub

Private Sub pvAlignInfo(uInfo As UcsMessage)
    If (uInfo.Size And 3) <> 0 Then
        AddWord uInfo, 0
    End If
End Sub
