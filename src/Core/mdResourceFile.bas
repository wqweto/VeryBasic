Attribute VB_Name = "mdResourceFile"
'=========================================================================
'
' VeryBasic
'
' Resources of the running program: strings, data and pictures. They are in
' the built file, before that in the .res file of App.ResFile
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

'--- a type or a resource with a name has no number. Names are in upper case
Public Type UcsResource
    Kind                As Long
    KindName            As String
    Id                  As Long
    IdName              As String
    Language            As Long
    Data()              As Byte
    Size                As Long
End Type

'=========================================================================
' API
'=========================================================================

'--- types of resources
Public Const RT_CURSOR                      As Long = 1
Public Const RT_BITMAP                      As Long = 2
Public Const RT_ICON                        As Long = 3
Public Const RT_STRING                      As Long = 6
Public Const RT_RCDATA                      As Long = 10
Public Const RT_GROUP_CURSOR                As Long = 12
Public Const RT_GROUP_ICON                  As Long = 14
Public Const RT_VERSION                     As Long = 16
Public Const RT_MANIFEST                    As Long = 24
'--- for DIB headers
Private Const BITMAPCOREHEADER_SIZE         As Long = 12
Private Const BITMAPINFOHEADER_SIZE         As Long = 40
Private Const BI_BITFIELDS                  As Long = 3
Private Const BITMAPFILEHEADER_SIZE         As Long = 14
Private Const BITMAP_SIGNATURE              As Long = &H4D42
'--- for GlobalAlloc
Private Const GMEM_MOVEABLE                 As Long = &H2
'--- for LookupIconIdFromDirectoryEx and CreateIconFromResourceEx
Private Const LR_DEFAULTSIZE                As Long = &H40
Private Const ICON_FORMAT_VERSION           As Long = &H30000
'--- for PICTDESC
Private Const PICTYPE_ICON                  As Long = 3

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)
Private Declare Function CreateIconFromResourceEx Lib "user32" (ByVal presbits As LongPtr, ByVal dwResSize As Long, ByVal fIcon As Long, ByVal dwVer As Long, ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal Flags As Long) As LongPtr
Private Declare Function CreateStreamOnHGlobal Lib "ole32" (ByVal hGlobal As LongPtr, ByVal fDeleteOnRelease As Long, ppstm As LongPtr) As Long
Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As LongPtr) As Long
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare Function LookupIconIdFromDirectoryEx Lib "user32" (ByVal presbits As LongPtr, ByVal fIcon As Long, ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal Flags As Long) As Long
Private Declare Function OleCreatePictureIndirect Lib "oleaut32" (lpPictDesc As PICTDESC, riid As Any, ByVal fOwn As Long, lplpvObj As LongPtr) As Long
Private Declare Function OleLoadPicture Lib "oleaut32" (ByVal lpstream As LongPtr, ByVal lSize As Long, ByVal fRunmode As Long, riid As Any, lplpvObj As LongPtr) As Long
#If STUB Then
Private Declare Function FindResource Lib "kernel32" Alias "FindResourceW" (ByVal hModule As LongPtr, ByVal lpName As LongPtr, ByVal lpType As LongPtr) As LongPtr
Private Declare Function LoadResource Lib "kernel32" (ByVal hModule As LongPtr, ByVal hResInfo As LongPtr) As LongPtr
Private Declare Function LockResource Lib "kernel32" (ByVal hResData As LongPtr) As LongPtr
Private Declare Function SizeofResource Lib "kernel32" (ByVal hModule As LongPtr, ByVal hResInfo As LongPtr) As Long
#Else
Private Declare Function GetUserDefaultUILanguage Lib "kernel32" () As Integer
#End If

Private Type PICTDESC
    cbSizeofstruct      As Long
    picType             As Long
    hIcon               As LongPtr
    Reserved            As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

'--- strings and numbers
Private Const LNG_STRINGS               As Long = 16
Private Const LNG_MIN_WORD              As Long = -32768
Private Const LNG_MAX_WORD              As Long = 65535
'--- bitmaps
Private Const LNG_MAX_PALETTE_BITS      As Long = 8
Private Const LNG_MAX_COLORS            As Long = 256
Private Const LNG_CORE_BITS             As Long = 10
Private Const LNG_INFO_BITS             As Long = 14
Private Const LNG_INFO_COMPRESSION      As Long = 16
Private Const LNG_INFO_COLORS           As Long = 32

#If STUB = 0 Then
'--- entries
Private Const LNG_ENTRY_SIZE            As Long = 32
Private Const LNG_NUMBER_MARK           As Long = &HFFFF&
Private Const LNG_AFTER_NAMES           As Long = 16
Private Const LNG_LANGUAGE_PLACE        As Long = 6
Public Const STR_FILE_SEPARATOR         As String = "|"
'--- groups of icons and cursors
Private Const LNG_GROUP_FIRST           As Long = 18
Private Const LNG_GROUP_ENTRY           As Long = 14
'--- languages
Private Const LNG_ENGLISH               As Long = 9
Private Const LNG_ENGLISH_US            As Long = 1033
Private Const LNG_PRIMARY_MASK          As Long = &H3FF

Private m_sFile                     As String
Private m_bRead                     As Boolean
Private m_aItems()                  As UcsResource
Private m_lItems                    As Long
#End If

'=========================================================================
' Functions
'=========================================================================

'--- LoadResString. A string that is empty is not in the file
Public Function GetResourceString(ByVal lId As Long, sResult As String) As UcsErrorEnum
    Dim lpData          As LongPtr
    Dim lSize           As Long
    Dim lpEnd           As LongPtr
    Dim lIdx            As Long
    Dim lChars          As Long

    If Not pvIsWord(lId) Then
        GetResourceString = ucsErrInvalidCall
        Exit Function
    End If
    lId = lId And &HFFFF&
    If pvFindData(RT_STRING, vbNullString, lId \ LNG_STRINGS + 1, vbNullString, lpData, lSize) Then
        lpEnd = lpData + lSize
        For lIdx = 0 To lId Mod LNG_STRINGS
            lpData = lpData + 2 * lChars
            If lpData + 2 > lpEnd Then
                lChars = 0
                Exit For
            End If
            lChars = g_uMem.Ints(lpData \ 2) And &HFFFF&
            lpData = lpData + 2
        Next
        If lChars > 0 And lpData + 2 * lChars <= lpEnd Then
            sResult = String$(lChars, 0)
            Call CopyMemory(StrPtr(sResult), lpData, 2 * lChars)
            Exit Function
        End If
    End If
    GetResourceString = pvReportMissing(CStr(lId))
End Function

'--- LoadResData: a String for strings, otherwise an array of Byte. What veb res has compressed comes as it was before
Public Function GetResourceData(vId As Variant, vKind As Variant, vResult As Variant) As UcsErrorEnum
    Dim lId             As Long
    Dim sId             As String
    Dim lKind           As Long
    Dim sKind           As String
    Dim sText           As String
    Dim lpData          As LongPtr
    Dim lSize           As Long
    Dim baData()        As Byte

    GetResourceData = pvGetIdentifier(vId, lId, sId)
    If GetResourceData = ucsErrNone Then
        GetResourceData = pvGetIdentifier(vKind, lKind, sKind)
    End If
    If GetResourceData <> ucsErrNone Then
        Exit Function
    End If
    If lKind = RT_STRING And LenB(sKind) = 0 And LenB(sId) = 0 Then
        GetResourceData = GetResourceString(lId, sText)
        vResult = sText
    ElseIf pvFindData(lKind, sKind, lId, sId, lpData, lSize) Then
        If lSize > 0 Then
            ReDim baData(0 To lSize - 1) As Byte
            Call CopyMemory(VarPtr(baData(0)), lpData, lSize)
            If Not ExpandData(baData) Then
                GetResourceData = ucsErrBadResource
                Exit Function
            End If
        Else
            baData = vbNullString
        End If
        vResult = baData
    Else
        GetResourceData = pvReportMissing(IIf(VarType(vId) = vbString, sId, CStr(lId)))
    End If
End Function

'--- LoadResPicture. The caller owns the reference in lpPicture
Public Function GetResourcePicture(vId As Variant, ByVal lFormat As Long, lpPicture As LongPtr) As UcsErrorEnum
    Dim lId             As Long
    Dim sId             As String
    Dim lpData          As LongPtr
    Dim lSize           As Long
    Dim bIcon           As Boolean

    If lFormat < vbResBitmap Or lFormat > vbResCursor Then
        GetResourcePicture = ucsErrInvalidPictureType
        Exit Function
    End If
    GetResourcePicture = pvGetIdentifier(vId, lId, sId)
    If GetResourcePicture <> ucsErrNone Then
        Exit Function
    End If
    bIcon = (lFormat = vbResIcon)
    If lFormat = vbResBitmap Then
        If pvFindData(RT_BITMAP, vbNullString, lId, sId, lpData, lSize) Then
            lpPicture = pvMakeBitmap(lpData, lSize)
        End If
    ElseIf pvFindData(IIf(bIcon, RT_GROUP_ICON, RT_GROUP_CURSOR), vbNullString, lId, sId, lpData, lSize) Then
        '--- the group knows the number of the picture with the best size
        If pvFindData(IIf(bIcon, RT_ICON, RT_CURSOR), vbNullString, LookupIconIdFromDirectoryEx(lpData, Abs(bIcon), 0, 0, LR_DEFAULTSIZE), vbNullString, lpData, lSize) Then
            lpPicture = pvMakeIcon(lpData, lSize, bIcon)
        End If
    End If
    If lpData = 0 Then
        GetResourcePicture = pvReportMissing(IIf(VarType(vId) = vbString, sId, CStr(lId)))
    ElseIf lpPicture = 0 Then
        GetResourcePicture = ucsErrInvalidPicture
    End If
End Function

'--- identifiers

Private Function pvIsWord(ByVal lValue As Long) As Boolean
    pvIsWord = (lValue >= LNG_MIN_WORD And lValue <= LNG_MAX_WORD)
End Function

'--- a String is a name, anything else a number
Private Function pvGetIdentifier(vValue As Variant, lId As Long, sName As String) As UcsErrorEnum
    If IsNull(vValue) Then
        pvGetIdentifier = ucsErrTypeMismatch
    ElseIf VarType(vValue) = vbString Then
        sName = vValue
    Else
        lId = CLng(vValue)
        If pvIsWord(lId) Then
            lId = lId And &HFFFF&
        Else
            pvGetIdentifier = ucsErrInvalidCall
        End If
    End If
End Function

Private Function pvReportMissing(sId As String) As UcsErrorEnum
    SetError ucsErrNoResource, g_uErr.Line
    g_uErr.Description = Replace(GetErrorText(ucsErrNoResource), "%1", sId)
    g_uErr.IsRaised = True
    pvReportMissing = ucsErrNoResource
End Function

'--- pictures

'--- Windows reads a DIB only with the header that it has in a file
Private Function pvMakeBitmap(ByVal lpData As LongPtr, ByVal lSize As Long) As LongPtr
    Dim lHeader         As Long
    Dim uFile           As UcsMessage
    Dim hMemory         As LongPtr
    Dim lpStream        As LongPtr
    Dim aPictureId(0 To 3) As Long

    lHeader = pvGetHeaderSize(lpData, lSize)
    If lHeader = 0 Then
        Exit Function
    End If
    ClearMessage uFile
    AddWord uFile, BITMAP_SIGNATURE
    AddLong uFile, BITMAPFILEHEADER_SIZE + lSize
    AddLong uFile, 0
    AddLong uFile, BITMAPFILEHEADER_SIZE + lHeader
    AddBytes uFile, lpData, lSize
    hMemory = GlobalAlloc(GMEM_MOVEABLE, uFile.Size)
    If hMemory = 0 Then
        Exit Function
    End If
    Call CopyMemory(GlobalLock(hMemory), VarPtr(uFile.Buffer(0)), uFile.Size)
    Call GlobalUnlock(hMemory)
    If CreateStreamOnHGlobal(hMemory, 1, lpStream) <> 0 Then
        Call GlobalFree(hMemory)
        Exit Function
    End If
    pvInitPictureId aPictureId
    If OleLoadPicture(lpStream, uFile.Size, 1, aPictureId(0), pvMakeBitmap) <> 0 Then
        pvMakeBitmap = 0
    End If
    ReleaseValue ucsTypObj, VarPtr(lpStream) \ 4
End Function

'--- where the pixels of a DIB start, 0 if it is not one
Private Function pvGetHeaderSize(ByVal lpData As LongPtr, ByVal lSize As Long) As Long
    Dim lBits           As Long
    Dim lColors         As Long

    If lSize < BITMAPINFOHEADER_SIZE Then
        Exit Function
    End If
    pvGetHeaderSize = g_uMem.Longs(lpData \ 4)
    If pvGetHeaderSize = BITMAPCOREHEADER_SIZE Then
        lBits = g_uMem.Ints((lpData + LNG_CORE_BITS) \ 2)
        If lBits >= 1 And lBits <= LNG_MAX_PALETTE_BITS Then
            pvGetHeaderSize = pvGetHeaderSize + 3 * 2 ^ lBits
        End If
    ElseIf pvGetHeaderSize >= BITMAPINFOHEADER_SIZE And pvGetHeaderSize < lSize Then
        lBits = g_uMem.Ints((lpData + LNG_INFO_BITS) \ 2)
        lColors = g_uMem.Longs((lpData + LNG_INFO_COLORS) \ 4)
        If lColors = 0 And lBits >= 1 And lBits <= LNG_MAX_PALETTE_BITS Then
            lColors = 2 ^ lBits
        End If
        If lColors >= 0 And lColors <= LNG_MAX_COLORS Then
            If g_uMem.Longs((lpData + LNG_INFO_COMPRESSION) \ 4) = BI_BITFIELDS And pvGetHeaderSize = BITMAPINFOHEADER_SIZE Then
                lColors = lColors + 3
            End If
            pvGetHeaderSize = pvGetHeaderSize + 4 * lColors
        End If
    Else
        pvGetHeaderSize = 0
    End If
    If pvGetHeaderSize > lSize Then
        pvGetHeaderSize = 0
    End If
End Function

Private Function pvMakeIcon(ByVal lpData As LongPtr, ByVal lSize As Long, ByVal bIcon As Boolean) As LongPtr
    Dim uPicture        As PICTDESC
    Dim aPictureId(0 To 3) As Long

    uPicture.cbSizeofstruct = LenB(uPicture)
    uPicture.picType = PICTYPE_ICON
    uPicture.hIcon = CreateIconFromResourceEx(lpData, lSize, Abs(bIcon), ICON_FORMAT_VERSION, 0, 0, 0)
    If uPicture.hIcon = 0 Then
        Exit Function
    End If
    pvInitPictureId aPictureId
    If OleCreatePictureIndirect(uPicture, aPictureId(0), 1, pvMakeIcon) <> 0 Then
        Call DestroyIcon(uPicture.hIcon)
        pvMakeIcon = 0
    End If
End Function

'--- IID_IPictureDisp
Private Sub pvInitPictureId(aId() As Long)
    aId(0) = &H7BF80981
    aId(1) = &H101ABF32
    aId(2) = &HAA00BB8B
    aId(3) = &HAB0C3000
End Sub

'--- places

#If STUB Then
'--- with a name the number is not used
Private Function pvFindData(ByVal lKind As Long, sKind As String, ByVal lId As Long, sId As String, lpData As LongPtr, lSize As Long) As Boolean
    Dim hResource       As LongPtr

    lpData = 0
    hResource = FindResource(pvGetInstance(), IIf(LenB(sId) <> 0, StrPtr(sId), lId), IIf(LenB(sKind) <> 0, StrPtr(sKind), lKind))
    If hResource <> 0 Then
        lSize = SizeofResource(pvGetInstance(), hResource)
        lpData = LockResource(LoadResource(pvGetInstance(), hResource))
        pvFindData = (lpData <> 0)
    End If
End Function

Private Function pvGetInstance() As LongPtr
#If OWN Then
    pvGetInstance = GetInstanceHandle()
#Else
    pvGetInstance = App.hInstance
#End If
End Function
#Else
'--- the file of the next program, read when it is needed
Public Sub SetResourceFile(sFile As String)
    m_sFile = sFile
    m_bRead = False
    m_lItems = 0
    Erase m_aItems
End Sub

'--- finds the same resource as Windows does in a built file. With a name the number is not used
Private Function pvFindData(ByVal lKind As Long, sKind As String, ByVal lId As Long, sId As String, lpData As LongPtr, lSize As Long) As Boolean
    Dim sSame           As String
    Dim lIdx            As Long
    Dim lRank           As Long
    Dim lBest           As Long

    lpData = 0
    If Not m_bRead And LenB(m_sFile) <> 0 Then
        m_bRead = True
        ReadResourceFiles m_sFile, m_aItems, m_lItems, sSame
    End If
    For lIdx = 1 To m_lItems
        If pvIsSame(lKind, sKind, m_aItems(lIdx).Kind, m_aItems(lIdx).KindName) Then
            If pvIsSame(lId, sId, m_aItems(lIdx).Id, m_aItems(lIdx).IdName) And m_aItems(lIdx).Size > 0 Then
                lRank = pvGetRank(m_aItems(lIdx).Language)
                If lpData = 0 Or lRank < lBest Then
                    lpData = VarPtr(m_aItems(lIdx).Data(0))
                    lSize = m_aItems(lIdx).Size
                    lBest = lRank
                End If
            End If
        End If
    Next
    pvFindData = (lpData <> 0)
End Function

'--- a name such as #12 is a number too
Private Function pvIsSame(ByVal lNumber As Long, sName As String, ByVal lItemNumber As Long, sItemName As String) As Boolean
    If LenB(sName) = 0 Then
        pvIsSame = (LenB(sItemName) = 0 And lNumber = lItemNumber)
    ElseIf Left$(sName, 1) = "#" Then
        pvIsSame = (LenB(sItemName) = 0 And Val(Mid$(sName, 2)) = lItemNumber)
    Else
        pvIsSame = (UCase$(sName) = sItemName)
    End If
End Function

'--- the language of the user, no language, English, then the lowest number
Private Function pvGetRank(ByVal lLanguage As Long) As Long
    Dim lUser           As Long

    lUser = GetUserDefaultUILanguage() And &HFFFF&
    If lLanguage = lUser Then
        pvGetRank = 0
    ElseIf lLanguage = (lUser And LNG_PRIMARY_MASK) Then
        pvGetRank = 1
    ElseIf lLanguage = 0 Then
        pvGetRank = 2
    ElseIf lLanguage = LNG_ENGLISH_US Then
        pvGetRank = 3
    ElseIf lLanguage = LNG_ENGLISH Then
        pvGetRank = 4
    Else
        pvGetRank = 5 + lLanguage
    End If
End Function

'--- file

'--- the file of the program, which can be empty, and those of its projects. sSame has the resources of the last file that are
'--- left out because others have their numbers
Public Sub ReadResourceFiles(sFiles As String, aItems() As UcsResource, lCount As Long, sSame As String)
    Dim aFiles()        As String
    Dim lIdx            As Long
    Dim aOthers()       As UcsResource
    Dim lOthers         As Long
    Dim lItem           As Long

    aFiles = Split(sFiles, STR_FILE_SEPARATOR)
    If Not ReadResourceFile(aFiles(0), aItems, lCount) Then
        lCount = 0
        ReDim aItems(1 To 16) As UcsResource
    End If
    For lIdx = 1 To UBound(aFiles)
        If ReadProjectResources(aFiles(lIdx), aItems, lCount, aOthers, lOthers, sSame) Then
            For lItem = 1 To lOthers
                lCount = lCount + 1
                If lCount > UBound(aItems) Then
                    ReDim Preserve aItems(1 To 2 * lCount) As UcsResource
                End If
                aItems(lCount) = aOthers(lItem)
            Next
        End If
    Next
End Sub

'--- what a file adds to the resources that are there already. The pictures of icons and cursors get other numbers, which only
'--- their groups know
Public Function ReadProjectResources(sFile As String, aBase() As UcsResource, ByVal lBase As Long, aItems() As UcsResource, lCount As Long, sSame As String) As Boolean
    Dim lIdx            As Long
    Dim lKept           As Long

    sSame = vbNullString
    If Not ReadResourceFile(sFile, aItems, lCount) Then
        Exit Function
    End If
    pvMovePictures RT_ICON, RT_GROUP_ICON, aBase, lBase, aItems, lCount
    pvMovePictures RT_CURSOR, RT_GROUP_CURSOR, aBase, lBase, aItems, lCount
    For lIdx = 1 To lCount
        If aItems(lIdx).Kind = RT_VERSION Or aItems(lIdx).Kind = RT_MANIFEST Then
            '--- of the DLL that the project would be
        ElseIf pvHasItem(aBase, lBase, aItems(lIdx), sSame) Then
            '--- it is there, or its strings are in the other block now
        Else
            lKept = lKept + 1
            If lKept < lIdx Then
                aItems(lKept) = aItems(lIdx)
            End If
        End If
    Next
    lCount = lKept
    ReadProjectResources = True
End Function

Private Function pvGetItemText(ByVal lNumber As Long, sName As String) As String
    pvGetItemText = IIf(LenB(sName) <> 0, sName, CStr(lNumber))
End Function

'--- True if it is not needed any more. sSame gets its name when the other one is different
Private Function pvHasItem(aBase() As UcsResource, ByVal lBase As Long, uItem As UcsResource, sSame As String) As Boolean
    Dim lIdx            As Long
    Dim sNames          As String

    For lIdx = 1 To lBase
        If aBase(lIdx).Kind = uItem.Kind And aBase(lIdx).Id = uItem.Id Then
            If aBase(lIdx).KindName = uItem.KindName And aBase(lIdx).IdName = uItem.IdName Then
                pvHasItem = True
                If uItem.Kind = RT_STRING And LenB(uItem.KindName) = 0 Then
                    sNames = pvMergeStrings(aBase(lIdx), uItem)
                ElseIf Not pvIsSameData(aBase(lIdx), uItem) Then
                    sNames = pvGetItemText(uItem.Kind, uItem.KindName) & " " & pvGetItemText(uItem.Id, uItem.IdName)
                End If
            End If
        End If
    Next
    If LenB(sNames) <> 0 Then
        sSame = sSame & IIf(LenB(sSame) <> 0, ", ", vbNullString) & sNames
    End If
End Function

Private Function pvIsSameData(uLeft As UcsResource, uRight As UcsResource) As Boolean
    If uLeft.Size = uRight.Size Then
        pvIsSameData = True
        If uLeft.Size > 0 Then
            pvIsSameData = (InStrB(1, uLeft.Data, uRight.Data, vbBinaryCompare) = 1)
        End If
    End If
End Function

'--- 16 strings are one resource. Those that the first one does not have are added to it, the numbers of others are returned
Private Function pvMergeStrings(uBase As UcsResource, uItem As UcsResource) As String
    Dim aBase()         As String
    Dim aItem()         As String
    Dim lIdx            As Long
    Dim sText           As String

    aBase = pvSplitStrings(uBase)
    aItem = pvSplitStrings(uItem)
    For lIdx = 0 To LNG_STRINGS - 1
        If LenB(aBase(lIdx)) = 0 Then
            aBase(lIdx) = aItem(lIdx)
        ElseIf LenB(aItem(lIdx)) <> 0 And aItem(lIdx) <> aBase(lIdx) Then
            pvMergeStrings = pvMergeStrings & IIf(LenB(pvMergeStrings) <> 0, ", ", vbNullString) & "string " & (uItem.Id - 1) * LNG_STRINGS + lIdx
        End If
        sText = sText & ChrW$(Len(aBase(lIdx))) & aBase(lIdx)
    Next
    uBase.Data = sText
    uBase.Size = LenB(sText)
End Function

Private Function pvSplitStrings(uItem As UcsResource) As String()
    Dim aTexts(0 To LNG_STRINGS - 1) As String
    Dim lIdx            As Long
    Dim lPlace          As Long
    Dim lSize           As Long

    For lIdx = 0 To LNG_STRINGS - 1
        If lPlace + 2 > uItem.Size Then
            Exit For
        End If
        lSize = pvGetWord(uItem.Data, lPlace)
        lPlace = lPlace + 2
        If lSize > 0 And lPlace + 2 * lSize <= uItem.Size Then
            aTexts(lIdx) = String$(lSize, 0)
            Call CopyMemory(StrPtr(aTexts(lIdx)), VarPtr(uItem.Data(lPlace)), 2 * lSize)
        End If
        lPlace = lPlace + 2 * lSize
    Next
    pvSplitStrings = aTexts
End Function

'--- by the highest number that is used, in the pictures and in the entries of the groups
Private Sub pvMovePictures(ByVal lKind As Long, ByVal lGroup As Long, aBase() As UcsResource, ByVal lBase As Long, aItems() As UcsResource, ByVal lCount As Long)
    Dim lIdx            As Long
    Dim lLast           As Long
    Dim lPlace          As Long
    Dim lId             As Long

    For lIdx = 1 To lBase
        If aBase(lIdx).Kind = lKind And LenB(aBase(lIdx).KindName) = 0 And aBase(lIdx).Id > lLast Then
            lLast = aBase(lIdx).Id
        End If
    Next
    If lLast = 0 Then
        Exit Sub
    End If
    For lIdx = 1 To lCount
        If LenB(aItems(lIdx).KindName) <> 0 Then
            '--- a type of the program
        ElseIf aItems(lIdx).Kind = lKind Then
            aItems(lIdx).Id = aItems(lIdx).Id + lLast
        ElseIf aItems(lIdx).Kind = lGroup Then
            For lPlace = LNG_GROUP_FIRST To aItems(lIdx).Size - 2 Step LNG_GROUP_ENTRY
                lId = pvGetWord(aItems(lIdx).Data, lPlace) + lLast
                Call CopyMemory(VarPtr(aItems(lIdx).Data(lPlace)), VarPtr(lId), 2)
            Next
        End If
    Next
End Sub

'--- False if it is not a 32-bit resource file. The items have numbers from 1
Public Function ReadResourceFile(sFile As String, aItems() As UcsResource, lCount As Long) As Boolean
    Dim baFile()        As Byte
    Dim lPos            As Long
    Dim lData           As Long
    Dim lHeader         As Long
    Dim lNext           As Long
    Dim uItem           As UcsResource

    lCount = 0
    If Not ReadBinaryFile(sFile, baFile) Then
        Exit Function
    ElseIf UBound(baFile) < LNG_ENTRY_SIZE - 1 Then
        Exit Function
    ElseIf pvGetLong(baFile, 0) <> 0 Or pvGetLong(baFile, 4) <> LNG_ENTRY_SIZE Or pvGetLong(baFile, 8) <> LNG_NUMBER_MARK Then
        '--- it starts with an empty resource
        Exit Function
    End If
    ReDim aItems(1 To 16) As UcsResource
    Do While lPos + LNG_ENTRY_SIZE <= UBound(baFile) + 1
        lData = pvGetLong(baFile, lPos)
        lHeader = pvGetLong(baFile, lPos + 4)
        If lHeader < LNG_ENTRY_SIZE Or lHeader > UBound(baFile) + 1 - lPos Then
            Exit Function
        ElseIf lData < 0 Or lData > UBound(baFile) + 1 - lPos - lHeader Then
            Exit Function
        End If
        lNext = lPos + 8
        If Not pvReadName(baFile, lNext, lPos + lHeader, uItem.Kind, uItem.KindName) Then
            Exit Function
        ElseIf Not pvReadName(baFile, lNext, lPos + lHeader, uItem.Id, uItem.IdName) Then
            Exit Function
        End If
        lNext = pvAlign(lNext)
        If lNext + LNG_AFTER_NAMES > lPos + lHeader Then
            Exit Function
        End If
        uItem.Language = pvGetWord(baFile, lNext + LNG_LANGUAGE_PLACE)
        uItem.Size = lData
        uItem.Data = vbNullString
        If lData > 0 Then
            ReDim uItem.Data(0 To lData - 1) As Byte
            Call CopyMemory(VarPtr(uItem.Data(0)), VarPtr(baFile(lPos + lHeader)), lData)
        End If
        If uItem.Kind <> 0 Or LenB(uItem.KindName) <> 0 Then
            lCount = lCount + 1
            If lCount > UBound(aItems) Then
                ReDim Preserve aItems(1 To 2 * lCount) As UcsResource
            End If
            aItems(lCount) = uItem
        End If
        lPos = pvAlign(lPos + lHeader + lData)
    Loop
    ReadResourceFile = True
End Function

'--- a number after &HFFFF, or a text that ends with a zero
Private Function pvReadName(baFile() As Byte, lPos As Long, ByVal lEnd As Long, lNumber As Long, sName As String) As Boolean
    Dim lFirst          As Long

    lNumber = 0
    sName = vbNullString
    If lPos + 4 > lEnd Then
        Exit Function
    End If
    If pvGetWord(baFile, lPos) = LNG_NUMBER_MARK Then
        lNumber = pvGetWord(baFile, lPos + 2)
        lPos = lPos + 4
    Else
        lFirst = lPos
        Do While pvGetWord(baFile, lPos) <> 0
            lPos = lPos + 2
            If lPos + 2 > lEnd Then
                Exit Function
            End If
        Loop
        If lPos = lFirst Then
            Exit Function
        End If
        sName = String$((lPos - lFirst) \ 2, 0)
        Call CopyMemory(StrPtr(sName), VarPtr(baFile(lFirst)), lPos - lFirst)
        sName = UCase$(sName)
        lPos = lPos + 2
    End If
    pvReadName = True
End Function

Private Function pvAlign(ByVal lSize As Long) As Long
    pvAlign = (lSize + 3) And Not 3
End Function

Private Function pvGetWord(baFile() As Byte, ByVal lPos As Long) As Long
    pvGetWord = baFile(lPos) + baFile(lPos + 1) * &H100&
End Function

Private Function pvGetLong(baFile() As Byte, ByVal lPos As Long) As Long
    Call CopyMemory(VarPtr(pvGetLong), VarPtr(baFile(lPos)), 4)
End Function
#End If
