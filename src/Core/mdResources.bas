Attribute VB_Name = "mdResources"
'=========================================================================
'
' VeryBasic
'
' Resources of a built file: the program, icon and version information. The
' same list can be written as a .res file
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- number of the manifest
Private Const CREATEPROCESS_MANIFEST_RESOURCE_ID As Long = 1
Private Const ISOLATIONAWARE_MANIFEST_RESOURCE_ID As Long = 2

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

'--- names and languages
Private Const STR_DEFAULT_ICON          As String = "VEB"
Private Const STR_MANIFEST_NAMESPACE    As String = "urn:schemas-microsoft-com:asm.v1"
Private Const LNG_LANGUAGE              As Long = 1033
'--- entries
Private Const LNG_NAMED_FLAG            As Long = &H80000000
Private Const LNG_NUMBER_MARK           As Long = &HFFFF&
Private Const LNG_MEMORY_FLAGS          As Long = &H1030
Private Const LNG_EMPTY_HEADER          As Long = 32
Private Const LNG_DIRECTORY_SIZE        As Long = 16
Private Const LNG_DIRECTORY_ENTRY       As Long = 8
Private Const LNG_DATA_ENTRY            As Long = 16
'--- icons
Private Const LNG_DIB_HEADER            As Long = 40
Private Const LNG_DIB_PLANES            As Long = 12
Private Const LNG_PIXEL_BITS            As Long = 32
Private Const LNG_FULL_SIZE             As Long = 256
'--- version
Private Const LNG_VERSION_SIGNATURE     As Long = &HFEEF04BD
Private Const LNG_VERSION_STRUCTURE     As Long = &H10000
Private Const LNG_VERSION_SIZE          As Long = 52
Private Const LNG_VERSION_FLAGS_MASK    As Long = &H3F
Private Const LNG_VERSION_NT_WINDOWS    As Long = &H40004
Private Const LNG_VERSION_PROGRAM       As Long = 1
Private Const LNG_VERSION_LIBRARY       As Long = 2
Private Const LNG_VERSION_TRANSLATION   As Long = &H4B00409

Private m_aItems()                  As UcsResource
Private m_lItems                    As Long
Private m_uOutput                   As UcsMessage

Private Enum UcsIconGroupEnum
    ucsIgrKind = 2
    ucsIgrCount = 4
    ucsIgrHeader = 6
    ucsIgrHotspot = 4
    ucsIgrBytes = 8
    ucsIgrPlace = 12
    ucsIgrFileEntry = 16
    ucsIgrEntry = 14
End Enum

'=========================================================================
' Functions
'=========================================================================

Public Sub InitResources()
    m_lItems = 0
    ReDim m_aItems(1 To 16) As UcsResource
End Sub

Public Sub AddResource(ByVal lKind As Long, ByVal lId As Long, baData() As Byte, ByVal lSize As Long, Optional KindName As String)
    Dim uItem           As UcsResource

    With uItem
        .Kind = lKind
        .KindName = KindName
        .Id = lId
        .Language = LNG_LANGUAGE
        .Data = baData
        .Size = lSize
    End With
    pvInsertItem uItem
End Sub

'--- all resources of a .res file, the version comes from App.Version. False if the same one is there twice
Public Function AddResourceFile(sFile As String) As Boolean
    Dim aItems()        As UcsResource
    Dim lCount          As Long
    Dim lIdx            As Long

    If ReadResourceFile(sFile, aItems, lCount) Then
        AddResourceFile = True
        For lIdx = 1 To lCount
            If aItems(lIdx).Kind <> RT_VERSION Then
                If Not pvInsertItem(aItems(lIdx)) Then
                    AddResourceFile = False
                End If
            End If
        Next
    End If
End Function

'--- those of the projects that the program imports, after its own
Public Sub AddProjectResources(sFiles As String)
    Dim aFiles()        As String
    Dim lFile           As Long
    Dim aItems()        As UcsResource
    Dim lCount          As Long
    Dim sSame           As String
    Dim lIdx            As Long

    aFiles = Split(sFiles, STR_FILE_SEPARATOR)
    For lFile = 1 To UBound(aFiles)
        If ReadProjectResources(aFiles(lFile), m_aItems, m_lItems, aItems, lCount, sSame) Then
            For lIdx = 1 To lCount
                pvInsertItem aItems(lIdx)
            Next
        End If
    Next
End Sub

'--- a resource with all of its fields. False if the same one is there already
Public Function AddResourceItem(uItem As UcsResource) As Boolean
    AddResourceItem = pvInsertItem(uItem)
End Function

Public Function HasResource(ByVal lKind As Long, ByVal lId As Long, Optional KindName As String) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_lItems
        If m_aItems(lIdx).Kind = lKind And m_aItems(lIdx).KindName = KindName And m_aItems(lIdx).Id = lId And LenB(m_aItems(lIdx).IdName) = 0 Then
            HasResource = True
            Exit For
        End If
    Next
End Function

Public Function HasResourceKind(ByVal lKind As Long) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_lItems
        If m_aItems(lIdx).Kind = lKind And LenB(m_aItems(lIdx).KindName) = 0 Then
            HasResourceKind = True
            Exit For
        End If
    Next
End Function

'--- True if a .res file has the same resources. Another version of Windows can compress the same data to other bytes
Public Function HasSameResources(sFile As String) As Boolean
    Dim aItems()        As UcsResource
    Dim lCount          As Long
    Dim lIdx            As Long

    If Not ReadResourceFile(sFile, aItems, lCount) Then
        Exit Function
    ElseIf lCount <> m_lItems Then
        Exit Function
    End If
    For lIdx = 1 To lCount
        If Not pvIsSameItem(aItems(lIdx), m_aItems(lIdx)) Then
            Exit Function
        End If
    Next
    HasSameResources = True
End Function

Private Function pvIsSameItem(uLeft As UcsResource, uRight As UcsResource) As Boolean
    Dim baLeft()        As Byte
    Dim baRight()       As Byte

    If pvCompareNames(uLeft.KindName, uLeft.Kind, uRight.KindName, uRight.Kind) <> 0 Then
        Exit Function
    ElseIf pvCompareNames(uLeft.IdName, uLeft.Id, uRight.IdName, uRight.Id) <> 0 Or uLeft.Language <> uRight.Language Then
        Exit Function
    ElseIf uLeft.Size = 0 Or uRight.Size = 0 Then
        pvIsSameItem = (uLeft.Size = uRight.Size)
        Exit Function
    End If
    baLeft = uLeft.Data
    ReDim Preserve baLeft(0 To uLeft.Size - 1) As Byte
    baRight = uRight.Data
    ReDim Preserve baRight(0 To uRight.Size - 1) As Byte
    pvIsSameItem = pvIsSameData(baLeft, baRight)
    If Not pvIsSameItem And IsCompressedData(baLeft) And IsCompressedData(baRight) Then
        If ExpandData(baLeft) And ExpandData(baRight) Then
            pvIsSameItem = pvIsSameData(baLeft, baRight)
        End If
    End If
End Function

Private Function pvIsSameData(baLeft() As Byte, baRight() As Byte) As Boolean
    If UBound(baLeft) = UBound(baRight) Then
        pvIsSameData = (InStrB(1, baLeft, baRight, vbBinaryCompare) = 1)
    End If
End Function

'--- all resources as a 32-bit resource file
Public Function WriteResourceFile(sFile As String) As Boolean
    Dim uFile           As UcsMessage
    Dim lIdx            As Long
    Dim uHeader         As UcsMessage

    ClearMessage uFile
    '--- it starts with an empty resource
    AddLong uFile, 0
    AddLong uFile, LNG_EMPTY_HEADER
    AddLong uFile, LNG_NUMBER_MARK
    AddLong uFile, LNG_NUMBER_MARK
    For lIdx = 1 To 4
        AddLong uFile, 0
    Next
    For lIdx = 1 To m_lItems
        ClearMessage uHeader
        pvAddIdentifier uHeader, m_aItems(lIdx).KindName, m_aItems(lIdx).Kind
        pvAddIdentifier uHeader, m_aItems(lIdx).IdName, m_aItems(lIdx).Id
        If uHeader.Size Mod 4 <> 0 Then
            AddWord uHeader, 0
        End If
        AddLong uHeader, 0
        AddWord uHeader, LNG_MEMORY_FLAGS
        AddWord uHeader, m_aItems(lIdx).Language
        AddLong uHeader, 0
        AddLong uHeader, 0
        AddLong uFile, m_aItems(lIdx).Size
        AddLong uFile, uHeader.Size + 8
        AddMessage uFile, uHeader
        If m_aItems(lIdx).Size > 0 Then
            AddBytes uFile, VarPtr(m_aItems(lIdx).Data(0)), m_aItems(lIdx).Size
            Do While uFile.Size Mod 4 <> 0
                AddBytes uFile, StrPtr(vbNullChar), 1
            Loop
        End If
    Next
    WriteResourceFile = WriteBinaryFile(sFile, uFile.Buffer, uFile.Size)
End Function

'--- a name that ends with a zero, or a number after &HFFFF
Private Sub pvAddIdentifier(uMessage As UcsMessage, sName As String, ByVal lId As Long)
    If LenB(sName) <> 0 Then
        AddBytes uMessage, StrPtr(sName), LenB(sName) + 2
    Else
        AddWord uMessage, LNG_NUMBER_MARK
        AddWord uMessage, lId
    End If
End Sub

'--- keeps them in the order that the table needs: by type, then by name and by language
Private Function pvInsertItem(uItem As UcsResource) As Boolean
    Dim lIdx            As Long
    Dim lOrder          As Long

    m_lItems = m_lItems + 1
    If m_lItems > UBound(m_aItems) Then
        ReDim Preserve m_aItems(1 To 2 * m_lItems) As UcsResource
    End If
    pvInsertItem = True
    lIdx = m_lItems
    Do While lIdx > 1
        lOrder = pvCompareNames(m_aItems(lIdx - 1).KindName, m_aItems(lIdx - 1).Kind, uItem.KindName, uItem.Kind)
        If lOrder = 0 Then
            lOrder = pvCompareNames(m_aItems(lIdx - 1).IdName, m_aItems(lIdx - 1).Id, uItem.IdName, uItem.Id)
        End If
        If lOrder = 0 Then
            lOrder = m_aItems(lIdx - 1).Language - uItem.Language
            pvInsertItem = pvInsertItem And lOrder <> 0
        End If
        If lOrder <= 0 Then
            Exit Do
        End If
        m_aItems(lIdx) = m_aItems(lIdx - 1)
        lIdx = lIdx - 1
    Loop
    m_aItems(lIdx) = uItem
End Function

'--- names come before numbers
Private Function pvCompareNames(sLeft As String, ByVal lLeft As Long, sRight As String, ByVal lRight As Long) As Long
    If LenB(sLeft) <> 0 And LenB(sRight) <> 0 Then
        pvCompareNames = StrComp(sLeft, sRight, vbBinaryCompare)
    ElseIf LenB(sLeft) = 0 And LenB(sRight) = 0 Then
        pvCompareNames = lLeft - lRight
    Else
        pvCompareNames = IIf(LenB(sLeft) <> 0, -1, 1)
    End If
End Function

'--- the section with all resources, for its address in the image
Public Sub WriteResources(ByVal lAddress As Long, baOutput() As Byte, lSize As Long)
    Dim lTypes          As Long
    Dim lNamedTypes     As Long
    Dim lNames          As Long
    Dim lNamed          As Long
    Dim lIdx            As Long
    Dim lTypePlace      As Long
    Dim lNamePlace      As Long
    Dim lEntryPlace     As Long
    Dim lDataPlace      As Long

    pvCountNames 1, m_lItems, lNames, lNamed
    For lIdx = 1 To m_lItems
        If pvIsFirstOfType(lIdx) Then
            lTypes = lTypes + 1
            lNamedTypes = lNamedTypes + Abs(LenB(m_aItems(lIdx).KindName) <> 0)
        End If
    Next
    '--- three levels of directories, the last one is for languages, then the entries with sizes and the names
    lTypePlace = LNG_DIRECTORY_SIZE + LNG_DIRECTORY_ENTRY * lTypes
    lNamePlace = lTypePlace + LNG_DIRECTORY_SIZE * lTypes + LNG_DIRECTORY_ENTRY * lNames
    lEntryPlace = lNamePlace + LNG_DIRECTORY_SIZE * lNames + LNG_DIRECTORY_ENTRY * m_lItems
    lDataPlace = lEntryPlace + LNG_DATA_ENTRY * m_lItems
    ClearMessage m_uOutput
    pvAddDirectory lNamedTypes, lTypes - lNamedTypes
    For lIdx = 1 To m_lItems
        If pvIsFirstOfType(lIdx) Then
            pvAddNameEntry m_aItems(lIdx).KindName, m_aItems(lIdx).Kind, lTypePlace, lDataPlace
            pvCountNames lIdx, pvFindLastOfType(lIdx), lNames, lNamed
            lTypePlace = lTypePlace + LNG_DIRECTORY_SIZE + LNG_DIRECTORY_ENTRY * lNames
        End If
    Next
    For lIdx = 1 To m_lItems
        If pvIsFirstOfType(lIdx) Then
            pvCountNames lIdx, pvFindLastOfType(lIdx), lNames, lNamed
            pvAddDirectory lNamed, lNames - lNamed
        End If
        If pvIsFirstOfName(lIdx) Then
            pvAddNameEntry m_aItems(lIdx).IdName, m_aItems(lIdx).Id, lNamePlace, lDataPlace
            lNamePlace = lNamePlace + LNG_DIRECTORY_SIZE + LNG_DIRECTORY_ENTRY * (pvFindLastOfName(lIdx) - lIdx + 1)
        End If
    Next
    For lIdx = 1 To m_lItems
        If pvIsFirstOfName(lIdx) Then
            pvAddDirectory 0, pvFindLastOfName(lIdx) - lIdx + 1
        End If
        AddLong m_uOutput, m_aItems(lIdx).Language
        AddLong m_uOutput, lEntryPlace + (lIdx - 1) * LNG_DATA_ENTRY
    Next
    For lIdx = 1 To m_lItems
        AddLong m_uOutput, lAddress + lDataPlace
        AddLong m_uOutput, m_aItems(lIdx).Size
        AddLong m_uOutput, 0
        AddLong m_uOutput, 0
        lDataPlace = lDataPlace + pvAlign(m_aItems(lIdx).Size)
    Next
    For lIdx = 1 To m_lItems
        If pvIsFirstOfType(lIdx) Then
            pvAddName m_aItems(lIdx).KindName
        End If
    Next
    For lIdx = 1 To m_lItems
        If pvIsFirstOfName(lIdx) Then
            pvAddName m_aItems(lIdx).IdName
        End If
    Next
    For lIdx = 1 To m_lItems
        If m_aItems(lIdx).Size > 0 Then
            AddBytes m_uOutput, VarPtr(m_aItems(lIdx).Data(0)), m_aItems(lIdx).Size
            pvAlignOutput
        End If
    Next
    baOutput = m_uOutput.Buffer
    lSize = m_uOutput.Size
End Sub

Private Function pvIsFirstOfType(ByVal lItem As Long) As Boolean
    pvIsFirstOfType = True
    If lItem > 1 Then
        pvIsFirstOfType = (pvCompareNames(m_aItems(lItem).KindName, m_aItems(lItem).Kind, m_aItems(lItem - 1).KindName, m_aItems(lItem - 1).Kind) <> 0)
    End If
End Function

Private Function pvFindLastOfType(ByVal lItem As Long) As Long
    pvFindLastOfType = lItem
    Do While pvFindLastOfType < m_lItems
        If pvIsFirstOfType(pvFindLastOfType + 1) Then
            Exit Do
        End If
        pvFindLastOfType = pvFindLastOfType + 1
    Loop
End Function

Private Function pvIsFirstOfName(ByVal lItem As Long) As Boolean
    pvIsFirstOfName = pvIsFirstOfType(lItem)
    If Not pvIsFirstOfName Then
        pvIsFirstOfName = (pvCompareNames(m_aItems(lItem).IdName, m_aItems(lItem).Id, m_aItems(lItem - 1).IdName, m_aItems(lItem - 1).Id) <> 0)
    End If
End Function

Private Function pvFindLastOfName(ByVal lItem As Long) As Long
    pvFindLastOfName = lItem
    Do While pvFindLastOfName < m_lItems
        If pvIsFirstOfName(pvFindLastOfName + 1) Then
            Exit Do
        End If
        pvFindLastOfName = pvFindLastOfName + 1
    Loop
End Function

'--- a resource in more than one language counts once. Named is a part of all
Private Sub pvCountNames(ByVal lFirst As Long, ByVal lLast As Long, lNames As Long, lNamed As Long)
    Dim lIdx            As Long

    lNames = 0
    lNamed = 0
    For lIdx = lFirst To lLast
        If pvIsFirstOfName(lIdx) Then
            lNames = lNames + 1
            lNamed = lNamed + Abs(LenB(m_aItems(lIdx).IdName) <> 0)
        End If
    Next
End Sub

Private Sub pvAddDirectory(ByVal lNamed As Long, ByVal lNumbered As Long)
    AddLong m_uOutput, 0
    AddLong m_uOutput, 0
    AddLong m_uOutput, 0
    AddWord m_uOutput, lNamed
    AddWord m_uOutput, lNumbered
End Sub

'--- lTextPlace is where its name will be, and moves behind it
Private Sub pvAddNameEntry(sName As String, ByVal lNumber As Long, ByVal lDirectory As Long, lTextPlace As Long)
    If LenB(sName) <> 0 Then
        AddLong m_uOutput, LNG_NAMED_FLAG Or lTextPlace
        lTextPlace = lTextPlace + pvAlign(2 + LenB(sName))
    Else
        AddLong m_uOutput, lNumber
    End If
    AddLong m_uOutput, LNG_NAMED_FLAG Or lDirectory
End Sub

Private Sub pvAddName(sName As String)
    If LenB(sName) <> 0 Then
        AddWord m_uOutput, Len(sName)
        AddBytes m_uOutput, StrPtr(sName), LenB(sName)
        pvAlignOutput
    End If
End Sub
Private Function pvAlign(ByVal lSize As Long) As Long
    pvAlign = (lSize + 7) And Not 7
End Function

Private Sub pvAlignOutput()
    Dim baZeros(0 To 7) As Byte

    AddBytes m_uOutput, VarPtr(baZeros(0)), pvAlign(m_uOutput.Size) - m_uOutput.Size
End Sub

'--- icon

'--- the icon of the program
Public Function AddIconFile(sFile As String) As Boolean
    Dim uGroup          As UcsResource

    uGroup.Kind = RT_GROUP_ICON
    uGroup.Id = 1
    uGroup.Language = LNG_LANGUAGE
    AddIconFile = ReadPictureFile(sFile, uGroup)
    If AddIconFile Then
        pvInsertItem uGroup
    End If
End Function

'--- Windows looks for number 1 in an EXE and 2 in a DLL. It does not start a program with a wrong manifest, so False for that
Public Function AddManifestFile(sFile As String, ByVal bLibrary As Boolean) As Boolean
    Dim baFile()        As Byte
    Dim oDocument       As Object

    If ReadBinaryFile(sFile, baFile) Then
        Set oDocument = CreateObject("MSXML2.DOMDocument")
        oDocument.async = False
        If oDocument.Load(sFile) Then
            If oDocument.documentElement.baseName = "assembly" And oDocument.documentElement.namespaceURI = STR_MANIFEST_NAMESPACE Then
                AddResource RT_MANIFEST, IIf(bLibrary, ISOLATIONAWARE_MANIFEST_RESOURCE_ID, CREATEPROCESS_MANIFEST_RESOURCE_ID), baFile, UBound(baFile) + 1
                AddManifestFile = True
            End If
        End If
    End If
End Function

'--- the icon of veb.exe, for a program that has no other
Public Sub AddDefaultIcon()
    Dim baGroup()       As Byte
    Dim lIdx            As Long
    Dim lEntry          As Long
    Dim baImage()       As Byte
    Dim lSize           As Long
    Dim lId             As Long

    baGroup = LoadResData(STR_DEFAULT_ICON, RT_GROUP_ICON)
    For lIdx = 1 To baGroup(ucsIgrCount)
        lEntry = ucsIgrHeader + (lIdx - 1) * ucsIgrEntry
        baImage = LoadResData(baGroup(lEntry + ucsIgrPlace) + baGroup(lEntry + ucsIgrPlace + 1) * &H100&, RT_ICON)
        Call CopyMemory(VarPtr(lSize), VarPtr(baGroup(lEntry + ucsIgrBytes)), 4)
        lId = pvFindFreeId(RT_ICON, lId)
        AddResource RT_ICON, lId, baImage, lSize
        Call CopyMemory(VarPtr(baGroup(lEntry + ucsIgrPlace)), VarPtr(lId), 2)
    Next
    AddResource RT_GROUP_ICON, 1, baGroup, ucsIgrHeader + baGroup(ucsIgrCount) * ucsIgrEntry
End Sub

'--- adds all sizes in an .ico or a .cur file, with numbers that are free, and fills the data of the group. False if it is not one
Public Function ReadPictureFile(sFile As String, uGroup As UcsResource) As Boolean
    Dim baFile()        As Byte
    Dim bCursor         As Boolean
    Dim lCount          As Long
    Dim uData           As UcsMessage
    Dim lIdx            As Long
    Dim lId             As Long
    Dim lEntry          As Long
    Dim lSize           As Long
    Dim lStart          As Long
    Dim uImage          As UcsMessage

    bCursor = (uGroup.Kind = RT_GROUP_CURSOR)
    If Not ReadBinaryFile(sFile, baFile) Then
        Exit Function
    ElseIf UBound(baFile) < ucsIgrHeader + ucsIgrFileEntry - 1 Then
        Exit Function
    ElseIf baFile(0) <> 0 Or baFile(1) <> 0 Or baFile(ucsIgrKind) <> IIf(bCursor, 2, 1) Or baFile(ucsIgrKind + 1) <> 0 Then
        Exit Function
    End If
    lCount = baFile(ucsIgrCount) + baFile(ucsIgrCount + 1) * &H100&
    If lCount = 0 Or ucsIgrHeader + lCount * ucsIgrFileEntry > UBound(baFile) + 1 Then
        Exit Function
    End If
    ClearMessage uData
    AddBytes uData, VarPtr(baFile(0)), ucsIgrHeader
    For lIdx = 1 To lCount
        lEntry = ucsIgrHeader + (lIdx - 1) * ucsIgrFileEntry
        Call CopyMemory(VarPtr(lSize), VarPtr(baFile(lEntry + ucsIgrBytes)), 4)
        Call CopyMemory(VarPtr(lStart), VarPtr(baFile(lEntry + ucsIgrPlace)), 4)
        If lSize <= 0 Or lStart < 0 Or lSize > UBound(baFile) + 1 Or lStart > UBound(baFile) + 1 - lSize Then
            Exit Function
        End If
        lId = pvFindFreeId(IIf(bCursor, RT_CURSOR, RT_ICON), lId)
        ClearMessage uImage
        If bCursor Then
            '--- the point of a cursor is in front of its picture
            AddBytes uImage, VarPtr(baFile(lEntry + ucsIgrHotspot)), 4
            pvAddCursorEntry uData, baFile, lEntry, lStart, lSize
        Else
            AddBytes uData, VarPtr(baFile(lEntry)), ucsIgrPlace
        End If
        AddBytes uImage, VarPtr(baFile(lStart)), lSize
        AddResource IIf(bCursor, RT_CURSOR, RT_ICON), lId, uImage.Buffer, uImage.Size
        '--- the entry has the number of the picture instead of its place in the file
        AddWord uData, lId
    Next
    uGroup.Data = uData.Buffer
    uGroup.Size = uData.Size
    ReadPictureFile = True
End Function

'--- the next number that no resource of this type has
Private Function pvFindFreeId(ByVal lKind As Long, ByVal lLast As Long) As Long
    pvFindFreeId = lLast + 1
    Do While HasResource(lKind, pvFindFreeId)
        pvFindFreeId = pvFindFreeId + 1
    Loop
End Function

'--- a file has bytes for the size, where 0 is 256, a resource words, with the height of the picture and its mask
Private Sub pvAddCursorEntry(uGroup As UcsMessage, baFile() As Byte, ByVal lEntry As Long, ByVal lStart As Long, ByVal lSize As Long)
    AddWord uGroup, IIf(baFile(lEntry) = 0, LNG_FULL_SIZE, baFile(lEntry))
    AddWord uGroup, 2 * IIf(baFile(lEntry + 1) = 0, LNG_FULL_SIZE, baFile(lEntry + 1))
    If lSize >= LNG_DIB_PLANES + 4 And baFile(lStart) = LNG_DIB_HEADER Then
        '--- planes and bits of the DIB
        AddBytes uGroup, VarPtr(baFile(lStart + LNG_DIB_PLANES)), 4
    Else
        AddWord uGroup, 1
        AddWord uGroup, LNG_PIXEL_BITS
    End If
    AddLong uGroup, lSize + 4
End Sub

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
    lRoot = pvStartBlock(uInfo, "VS_VERSION_INFO", LNG_VERSION_SIZE, 0)
    '--- VS_FIXEDFILEINFO: signature, its version, file version, product version, flags, for Windows NT, EXE or DLL
    AddLong uInfo, LNG_VERSION_SIGNATURE
    AddLong uInfo, LNG_VERSION_STRUCTURE
    For lIdx = 1 To 2
        AddLong uInfo, lHigh
        AddLong uInfo, lLow
    Next
    AddLong uInfo, LNG_VERSION_FLAGS_MASK
    AddLong uInfo, 0
    AddLong uInfo, LNG_VERSION_NT_WINDOWS
    AddLong uInfo, IIf(bLibrary, LNG_VERSION_LIBRARY, LNG_VERSION_PROGRAM)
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
    AddLong uInfo, LNG_VERSION_TRANSLATION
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
