Attribute VB_Name = "mdTypeLibs"
'=========================================================================
'
' VeryBasic
'
' Reads COM type libraries for the compiler. A library stays loaded until
' the end of the process
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

'--- a parameter of a method that is called through the table of its interface, or a field of a UDT. Flags are those
'--- that it would have in a Declare, IsKnown is False when its type cannot be used
Public Type UcsLibraryParam
    Name                As String
    Offset              As Long
    DataType            As UcsDataTypeEnum
    TypeName            As String
    Flags               As Long
    Bounds()            As Long
    DimCount            As Long
    Value               As Variant
    IsKnown             As Boolean
End Type

'--- a member of an interface. Kind is one of UcsMemberEnum, TypeName is set when the value is an object from a library.
'--- Offset is the place in the table for a direct one, Params has its parameters and the last one is for the result
Public Type UcsLibraryMember
    Name                As String
    Id                  As Long
    Kind                As UcsMemberEnum
    DataType            As UcsDataTypeEnum
    TypeName            As String
    ParamNames()        As String
    ParamIsByRef()      As Boolean
    ParamCount          As Long
    RequiredCount       As Long
    HasParamArray       As Boolean
    IsDirect            As Boolean
    Offset              As Long
    HasStatus           As Boolean
    HasResult           As Boolean
    Params()            As UcsLibraryParam
End Type

'--- ClassId is empty if objects cannot be created. Info is for the members, EventInfo for the events of a class.
'--- IsDirect is set for an interface without IDispatch, IsRecord for a UDT
Public Type UcsLibraryType
    Name                As String
    DataType            As UcsDataTypeEnum
    IsObject            As Boolean
    IsDirect            As Boolean
    IsRecord            As Boolean
    ClassId             As String
    InterfaceId         As String
    EventId             As String
    Info                As LongPtr
    EventInfo           As LongPtr
    IsOpen              As Boolean
    Members()           As UcsLibraryMember
    MemberCount         As Long
End Type

'=========================================================================
' API
'=========================================================================

'--- registry
Private Const KEY_READ                      As Long = &H20019
Private Const HKEY_CLASSES_ROOT             As Long = &H80000000
'--- kinds of types
Private Const TKIND_ENUM                    As Long = 0
Private Const TKIND_RECORD                  As Long = 1
Private Const TKIND_INTERFACE               As Long = 3
Private Const TKIND_DISPATCH                As Long = 4
Private Const TKIND_COCLASS                 As Long = 5
Private Const TKIND_ALIAS                   As Long = 6
'--- flags of types
Private Const TYPEFLAG_FCANCREATE           As Long = &H2
Private Const TYPEFLAG_FDUAL                As Long = &H40
Private Const TYPEFLAG_FNONEXTENSIBLE       As Long = &H80
'--- flags of the interfaces of a class
Private Const IMPLTYPEFLAG_FDEFAULT         As Long = 1
Private Const IMPLTYPEFLAG_FSOURCE          As Long = 2
'--- flags of functions, variables and parameters
Private Const FUNCFLAG_FRESTRICTED          As Long = 1
Private Const PARAMFLAG_FRETVAL             As Long = 8
Private Const PARAMFLAG_FOPT                As Long = &H10
Private Const PARAMFLAG_FHASDEFAULT         As Long = &H20
Private Const VAR_PERINSTANCE               As Long = 0
Private Const VAR_CONST                     As Long = 2
Private Const DESCKIND_VARDESC              As Long = 2
Private Const VARFLAG_FREADONLY             As Long = 1
'--- types of values
Private Const VT_ERROR                      As Long = 10
Private Const VT_I1                         As Long = 16
Private Const VT_UI2                        As Long = 18
Private Const VT_UI4                        As Long = 19
Private Const VT_I8                         As Long = 20
Private Const VT_UI8                        As Long = 21
Private Const VT_INT                        As Long = 22
Private Const VT_UINT                       As Long = 23
Private Const VT_VOID                       As Long = 24
Private Const VT_HRESULT                    As Long = 25
Private Const VT_PTR                        As Long = 26
Private Const VT_SAFEARRAY                  As Long = 27
Private Const VT_CARRAY                     As Long = 28
Private Const VT_USERDEFINED                As Long = 29
Private Const VT_LPSTR                      As Long = 30
Private Const VT_LPWSTR                     As Long = 31
Private Const VT_INT_PTR                    As Long = 37
Private Const VT_UINT_PTR                   As Long = 38
'--- for LoadTypeLibEx
Private Const REGKIND_NONE                  As Long = 2
Private Const SYS_WIN32                     As Long = 1

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)
Private Declare Function LHashValOfNameSys Lib "oleaut32" (ByVal syskind As Long, ByVal lcid As Long, ByVal szName As LongPtr) As Long
Private Declare Function LoadTypeLibEx Lib "oleaut32" (ByVal szFile As LongPtr, ByVal regkind As Long, lpTypeLib As LongPtr) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As LongPtr) As Long
Private Declare Function RegEnumKeyEx Lib "advapi32" Alias "RegEnumKeyExW" (ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpName As LongPtr, lpcchName As Long, ByVal lpReserved As LongPtr, ByVal lpClass As LongPtr, ByVal lpcchClass As LongPtr, ByVal lpftLastWriteTime As LongPtr) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32" Alias "RegOpenKeyExW" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal ulOptions As Long, ByVal samDesired As Long, hResult As LongPtr) As Long
Private Declare Function RegQueryValueEx Lib "advapi32" Alias "RegQueryValueExW" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, ByVal lpReserved As LongPtr, lpType As Long, ByVal lpData As LongPtr, lpcbData As Long) As Long
Private Declare Function StringFromGUID2 Lib "ole32" (ByVal rguid As LongPtr, ByVal lpsz As LongPtr, ByVal cchMax As Long) As Long
Private Declare Function VariantCopy Lib "oleaut32" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

'--- places in the table of ITypeInfo
Private Const LNG_GET_TYPE_ATTR         As Long = 3
Private Const LNG_GET_FUNC_DESC         As Long = 5
Private Const LNG_GET_VAR_DESC          As Long = 6
Private Const LNG_GET_NAMES             As Long = 7
Private Const LNG_GET_REF_TYPE_OF_IMPL  As Long = 8
Private Const LNG_GET_IMPL_TYPE_FLAGS   As Long = 9
Private Const LNG_GET_DOCUMENTATION     As Long = 12
Private Const LNG_GET_REF_TYPE_INFO     As Long = 14
Private Const LNG_GET_CONTAINING_LIB    As Long = 18
Private Const LNG_RELEASE_TYPE_ATTR     As Long = 19
Private Const LNG_RELEASE_FUNC_DESC     As Long = 20
Private Const LNG_RELEASE_VAR_DESC      As Long = 21
'--- places in the table of ITypeLib and ITypeComp
Private Const LNG_LIB_GET_TYPE_COMP     As Long = 8
Private Const LNG_LIB_GET_DOCUMENTATION As Long = 9
Private Const LNG_BIND                  As Long = 3
Private Const LNG_BIND_TYPE             As Long = 4
Private Const LNG_MAX_NAMES             As Long = 64
Private Const LNG_MAX_KEY               As Long = 260
Private Const LNG_MAX_VALUE             As Long = 1024
Private Const LNG_GUID_TEXT             As Long = 38
Private Const STR_IID_IUNKNOWN          As String = "{00000000-0000-0000-C000-000000000046}"
Public Const STR_IUNKNOWN               As String = "IUnknown"
Private Const STR_IID_IDISPATCH         As String = "{00020400-0000-0000-C000-000000000046}"

Private Enum UcsTypeAttrEnum
    ucsTatSize = 36
    ucsTatKind = 40
    ucsTatFuncCount = 44
    ucsTatVarCount = 46
    ucsTatImplCount = 48
    ucsTatFlags = 54
    ucsTatAliasPointer = 60
    ucsTatAliasKind = 64
End Enum

Private Enum UcsFuncDescEnum
    ucsFdcParams = 8
    ucsFdcKind = 16
    ucsFdcParamCount = 24
    ucsFdcOptionalCount = 26
    ucsFdcOffset = 28
    ucsFdcResultPointer = 32
    ucsFdcResultKind = 36
    ucsFdcFlags = 48
End Enum

Private Enum UcsVarDescEnum
    ucsVdcValue = 8
    ucsVdcTypePointer = 12
    ucsVdcTypeKind = 16
    ucsVdcFlags = 28
    ucsVdcKind = 32
End Enum

Private Enum UcsElemDescEnum
    ucsEdcKind = 4
    ucsEdcDefault = 8
    ucsEdcFlags = 12
    ucsEdcSize = 16
End Enum

'--- of a C array, and of the default value of a parameter
Private Enum UcsArrayDescEnum
    ucsAdcDimCount = 8
    ucsAdcBounds = 12
    ucsAdcBoundSize = 8
    ucsAdcDefaultValue = 8
End Enum

'--- IsImported is set by the program that is compiled now, IsShared if its names need no prefix
Private Type UcsTypeLibraryType
    Source              As String
    Name                As String
    Prefix              As String
    Library             As LongPtr
    Comp                As LongPtr
    IsImported          As Boolean
    IsShared            As Boolean
End Type

Private Type UcsTypeAttr
    Id                  As String
    Kind                As Long
    FuncCount           As Long
    VarCount            As Long
    ImplCount           As Long
    Flags               As Long
    AliasPointer        As LongPtr
    AliasKind           As Long
    Size                As Long
End Type

Private m_aLibraries()              As UcsTypeLibraryType
Private m_lLibraries                As Long
Private m_aTypes()                  As UcsLibraryType
Private m_lTypes                    As Long

'=========================================================================
' Functions
'=========================================================================

'--- before each compilation
Public Sub InitTypeLibs()
    Dim lIdx            As Long

    If m_lLibraries = 0 Then
        ReDim m_aLibraries(1 To 8) As UcsTypeLibraryType
    End If
    If m_lTypes = 0 Then
        '--- without a library too, so its members are none
        m_lTypes = 1
        ReDim m_aTypes(1 To 32) As UcsLibraryType
        m_aTypes(1).Name = STR_IUNKNOWN
        m_aTypes(1).DataType = ucsTypObj
        m_aTypes(1).IsObject = True
        m_aTypes(1).IsDirect = True
        m_aTypes(1).InterfaceId = STR_IID_IUNKNOWN
        ReDim m_aTypes(1).Members(1 To 1) As UcsLibraryMember
    End If
    For lIdx = 1 To m_lLibraries
        m_aLibraries(lIdx).IsImported = False
    Next
End Sub

'--- the source is a description from the registry, a file or a GUID. Without a prefix its names can be used alone
Public Function ImportTypeLibrary(sSource As String, sFile As String, sPrefix As String) As Boolean
    Dim lIdx            As Long
    Dim lpLibrary       As LongPtr

    For lIdx = 1 To m_lLibraries
        If StrComp(m_aLibraries(lIdx).Source, sSource, vbTextCompare) = 0 Then
            Exit For
        End If
    Next
    If lIdx > m_lLibraries Then
        lpLibrary = pvOpenLibrary(sSource, sFile)
        If lpLibrary = 0 Then
            Exit Function
        End If
        lIdx = pvAddLibrary(lpLibrary)
        m_aLibraries(lIdx).Source = sSource
    End If
    With m_aLibraries(lIdx)
        If Not .IsImported Then
            .IsShared = False
        End If
        .IsImported = True
        If LenB(sPrefix) = 0 Then
            .IsShared = True
        Else
            .Prefix = sPrefix
        End If
    End With
    ImportTypeLibrary = True
End Function

'--- 0 if no imported library has the name
Public Function FindTypeLibrary(sName As String) As Long
    Dim lIdx            As Long

    For lIdx = 1 To m_lLibraries
        If m_aLibraries(lIdx).IsImported Then
            If StrComp(m_aLibraries(lIdx).Name, sName, vbTextCompare) = 0 Or StrComp(m_aLibraries(lIdx).Prefix, sName, vbTextCompare) = 0 Then
                FindTypeLibrary = lIdx
                Exit Function
            End If
        End If
    Next
End Function

'--- the number of a type, 0 if there is none. Without a library all imported ones are searched
Public Function FindLibraryType(ByVal lLibrary As Long, sName As String) As Long
    Dim lIdx            As Long
    Dim lHash           As Long
    Dim lpInfo          As LongPtr
    Dim lpComp          As LongPtr

    lHash = LHashValOfNameSys(SYS_WIN32, 0, StrPtr(sName))
    For lIdx = 1 To m_lLibraries
        If lIdx = lLibrary Or (lLibrary = 0 And m_aLibraries(lIdx).IsImported And m_aLibraries(lIdx).IsShared) Then
            lpInfo = 0
            If CallInterface(m_aLibraries(lIdx).Comp, LNG_BIND_TYPE, StrPtr(sName), lHash, VarPtr(lpInfo), VarPtr(lpComp)) = 0 Then
                If lpInfo <> 0 Then
                    FindLibraryType = pvAddType(lpInfo)
                    Exit Function
                End If
            End If
        End If
    Next
End Function

Public Sub GetLibraryType(ByVal lType As Long, uType As UcsLibraryType)
    uType = m_aTypes(lType)
End Sub

'--- the type with the full name, as it is in the table of types of the program
Public Function FindTypeByName(sName As String) As Long
    Dim lIdx            As Long

    For lIdx = 1 To m_lTypes
        If m_aTypes(lIdx).Name = sName Then
            FindTypeByName = lIdx
            Exit Function
        End If
    Next
End Function

'--- the value of an enum or a module. With a name of an enum only that one is searched
Public Function FindLibraryConstant(ByVal lLibrary As Long, sEnum As String, sName As String, vValue As Variant) As Boolean
    Dim lIdx            As Long
    Dim lHash           As Long
    Dim lpInfo          As LongPtr
    Dim lKind           As Long
    Dim lpDesc          As LongPtr
    Dim lpValue         As LongPtr

    lHash = LHashValOfNameSys(SYS_WIN32, 0, StrPtr(sName))
    For lIdx = 1 To m_lLibraries
        If lIdx = lLibrary Or (lLibrary = 0 And m_aLibraries(lIdx).IsImported And m_aLibraries(lIdx).IsShared) Then
            lKind = 0
            lpDesc = 0
            If CallInterface(m_aLibraries(lIdx).Comp, LNG_BIND, StrPtr(sName), lHash, 0&, VarPtr(lpInfo), VarPtr(lKind), VarPtr(lpDesc)) = 0 And lKind = DESCKIND_VARDESC Then
                If pvGetLong(lpDesc + ucsVdcKind) = VAR_CONST And (LenB(sEnum) = 0 Or StrComp(pvGetName(lpInfo), sEnum, vbTextCompare) = 0) Then
                    lpValue = pvGetLong(lpDesc + ucsVdcValue)
                    Call VariantCopy(VarPtr(vValue), lpValue)
                    FindLibraryConstant = True
                End If
                CallInterface lpInfo, LNG_RELEASE_VAR_DESC, lpDesc
                CallInterface lpInfo, IDX_RELEASE
                If FindLibraryConstant Then
                    Exit Function
                End If
            End If
        End If
    Next
End Function

'--- Kinds has one or more bits of UcsMemberEnum. Without a name it is the default member
Public Function FindLibraryMember(ByVal lType As Long, sName As String, ByVal lKinds As Long, uMember As UcsLibraryMember) As Boolean
    Dim lIdx            As Long

    pvLoadMembers lType
    With m_aTypes(lType)
        For lIdx = 1 To .MemberCount
            If (.Members(lIdx).Kind And lKinds) <> 0 Then
                If LenB(sName) = 0 And .Members(lIdx).Id = 0 Or StrComp(.Members(lIdx).Name, sName, vbTextCompare) = 0 Then
                    uMember = .Members(lIdx)
                    FindLibraryMember = True
                    Exit Function
                End If
            End If
        Next
    End With
End Function

'--- the members by numbers from 1, False after the last one
Public Function GetLibraryMember(ByVal lType As Long, ByVal lIndex As Long, uMember As UcsLibraryMember) As Boolean
    pvLoadMembers lType
    If lIndex <= m_aTypes(lType).MemberCount Then
        uMember = m_aTypes(lType).Members(lIndex)
        GetLibraryMember = True
    End If
End Function

'--- the fields of a UDT by numbers from 1, False after the last one
Public Function GetLibraryField(ByVal lType As Long, ByVal lIndex As Long, uField As UcsLibraryParam) As Boolean
    Dim lpInfo          As LongPtr
    Dim lpDesc          As LongPtr
    Dim lDepth          As Long
    Dim uEmpty          As UcsLibraryParam
    Dim sName           As String
    Dim lNames          As Long

    lpInfo = m_aTypes(lType).Info
    If CallInterface(lpInfo, LNG_GET_VAR_DESC, lIndex - 1, VarPtr(lpDesc)) <> 0 Then
        Exit Function
    End If
    uField = uEmpty
    pvResolveParam lpInfo, pvGetWord(lpDesc + ucsVdcTypeKind), pvGetLong(lpDesc + ucsVdcTypePointer), uField, lDepth
    pvSetValueType uField, lDepth
    CallInterface lpInfo, LNG_GET_NAMES, pvGetLong(lpDesc), VarPtr(sName), 1&, VarPtr(lNames)
    uField.Name = sName
    uField.Offset = pvGetLong(lpDesc + ucsVdcValue)
    If pvGetLong(lpDesc + ucsVdcKind) <> VAR_PERINSTANCE Then
        uField.IsKnown = False
    End If
    CallInterface lpInfo, LNG_RELEASE_VAR_DESC, lpDesc
    GetLibraryField = True
End Function

Public Function GetLibrarySize(ByVal lType As Long) As Long
    Dim uAttr           As UcsTypeAttr

    pvGetAttributes m_aTypes(lType).Info, uAttr
    GetLibrarySize = uAttr.Size
End Function

'--- the events of a class as members of a type of their own, 0 if it has none
Public Function FindEventType(ByVal lType As Long) As Long
    If m_aTypes(lType).EventInfo <> 0 Then
        FindEventType = pvAddType(m_aTypes(lType).EventInfo)
    End If
End Function

'--- finding a library

Private Function pvOpenLibrary(sSource As String, sFile As String) As LongPtr
    Dim lpLibrary       As LongPtr
    Dim sPath           As String

    If Left$(sSource, 1) = "{" Then
        sPath = pvFindRegistered(sSource, vbNullString)
    ElseIf LCase$(Right$(sSource, 4)) Like ".[a-z][a-z][a-z]" Then
        If LoadTypeLibEx(StrPtr(GetFullPath(CombinePath(sFile, sSource))), REGKIND_NONE, lpLibrary) = 0 Then
            pvOpenLibrary = lpLibrary
            Exit Function
        End If
        sPath = sSource
    Else
        sPath = pvFindRegistered(vbNullString, sSource)
    End If
    If LenB(sPath) <> 0 Then
        If LoadTypeLibEx(StrPtr(sPath), REGKIND_NONE, lpLibrary) = 0 Then
            pvOpenLibrary = lpLibrary
        End If
    End If
End Function

'--- the file of the newest version of a library with this GUID or this description
Private Function pvFindRegistered(sId As String, sTitle As String) As String
    Dim hRoot           As LongPtr
    Dim lIndex          As Long
    Dim sKey            As String

    If RegOpenKeyEx(HKEY_CLASSES_ROOT, StrPtr("TypeLib"), 0, KEY_READ, hRoot) <> 0 Then
        Exit Function
    End If
    If LenB(sId) <> 0 Then
        pvFindRegistered = pvFindVersion(hRoot, sId, vbNullString)
    Else
        Do While pvEnumKey(hRoot, lIndex, sKey) And LenB(pvFindRegistered) = 0
            pvFindRegistered = pvFindVersion(hRoot, sKey, sTitle)
            lIndex = lIndex + 1
        Loop
    End If
    Call RegCloseKey(hRoot)
End Function

Private Function pvFindVersion(ByVal hRoot As LongPtr, sId As String, sTitle As String) As String
    Dim hKey            As LongPtr
    Dim lIndex          As Long
    Dim sVersion        As String
    Dim lPos            As Long
    Dim dblVersion      As Double
    Dim dblBest         As Double
    Dim sBest           As String

    If RegOpenKeyEx(hRoot, StrPtr(sId), 0, KEY_READ, hKey) <> 0 Then
        Exit Function
    End If
    dblBest = -1
    Do While pvEnumKey(hKey, lIndex, sVersion)
        lPos = InStr(sVersion, ".")
        If lPos > 0 Then
            '--- both parts are hexadecimal
            dblVersion = Val("&H" & Left$(sVersion, lPos - 1)) * 65536# + Val("&H" & Mid$(sVersion, lPos + 1) & "&")
            If dblVersion > dblBest Then
                If LenB(sTitle) = 0 Or StrComp(pvReadValue(hKey, sVersion), sTitle, vbTextCompare) = 0 Then
                    dblBest = dblVersion
                    sBest = sVersion
                End If
            End If
        End If
        lIndex = lIndex + 1
    Loop
    If LenB(sBest) <> 0 Then
        pvFindVersion = pvFindFile(hKey, sBest)
    End If
    Call RegCloseKey(hKey)
End Function

'--- below the version there is a key for each language
Private Function pvFindFile(ByVal hRoot As LongPtr, sVersion As String) As String
    Dim hKey            As LongPtr
    Dim lIndex          As Long
    Dim sLanguage       As String

    If RegOpenKeyEx(hRoot, StrPtr(sVersion), 0, KEY_READ, hKey) <> 0 Then
        Exit Function
    End If
    Do While pvEnumKey(hKey, lIndex, sLanguage) And LenB(pvFindFile) = 0
        pvFindFile = pvReadValue(hKey, sLanguage & "\win32")
        lIndex = lIndex + 1
    Loop
    Call RegCloseKey(hKey)
End Function

Private Function pvEnumKey(ByVal hKey As LongPtr, ByVal lIndex As Long, sName As String) As Boolean
    Dim lSize           As Long

    sName = String$(LNG_MAX_KEY, 0)
    lSize = Len(sName)
    pvEnumKey = (RegEnumKeyEx(hKey, lIndex, StrPtr(sName), lSize, 0, 0, 0, 0) = 0)
    sName = Left$(sName, lSize)
End Function

Private Function pvReadValue(ByVal hRoot As LongPtr, sKey As String) As String
    Dim hKey            As LongPtr
    Dim lType           As Long
    Dim sText           As String
    Dim lSize           As Long

    If RegOpenKeyEx(hRoot, StrPtr(sKey), 0, KEY_READ, hKey) <> 0 Then
        Exit Function
    End If
    sText = String$(LNG_MAX_VALUE, 0)
    lSize = LenB(sText)
    If RegQueryValueEx(hKey, 0, 0, lType, StrPtr(sText), lSize) = 0 Then
        pvReadValue = Left$(sText, InStr(sText & vbNullChar, vbNullChar) - 1)
    End If
    Call RegCloseKey(hKey)
End Function

Private Function pvAddLibrary(ByVal lpLibrary As LongPtr) As Long
    Dim lIdx            As Long
    Dim sName           As String

    CallInterface lpLibrary, LNG_LIB_GET_DOCUMENTATION, -1&, VarPtr(sName), 0&, 0&, 0&
    For lIdx = 1 To m_lLibraries
        If m_aLibraries(lIdx).Library = lpLibrary Or m_aLibraries(lIdx).Name = sName Then
            pvAddLibrary = lIdx
            Exit Function
        End If
    Next
    m_lLibraries = m_lLibraries + 1
    If m_lLibraries > UBound(m_aLibraries) Then
        ReDim Preserve m_aLibraries(1 To 2 * m_lLibraries) As UcsTypeLibraryType
    End If
    With m_aLibraries(m_lLibraries)
        .Name = sName
        .Library = lpLibrary
        CallInterface lpLibrary, LNG_LIB_GET_TYPE_COMP, VarPtr(.Comp)
    End With
    pvAddLibrary = m_lLibraries
End Function

'--- types

Private Function pvGetLong(ByVal lpAddress As LongPtr) As Long
    Dim lValue          As Long

    Call CopyMemory(VarPtr(lValue), lpAddress, 4)
    pvGetLong = lValue
End Function

Private Function pvGetWord(ByVal lpAddress As LongPtr) As Long
    Dim lValue          As Long

    Call CopyMemory(VarPtr(lValue), lpAddress, 2)
    pvGetWord = lValue
End Function

Private Function pvGetName(ByVal lpInfo As LongPtr) As String
    Dim sName           As String

    CallInterface lpInfo, LNG_GET_DOCUMENTATION, -1&, VarPtr(sName), 0&, 0&, 0&
    pvGetName = sName
End Function

Private Sub pvGetAttributes(ByVal lpInfo As LongPtr, uAttr As UcsTypeAttr)
    Dim lpAttr          As LongPtr

    If CallInterface(lpInfo, LNG_GET_TYPE_ATTR, VarPtr(lpAttr)) = 0 Then
        uAttr.Id = String$(LNG_GUID_TEXT, 0)
        Call StringFromGUID2(lpAttr, StrPtr(uAttr.Id), Len(uAttr.Id) + 1)
        uAttr.Kind = pvGetLong(lpAttr + ucsTatKind)
        uAttr.FuncCount = pvGetWord(lpAttr + ucsTatFuncCount)
        uAttr.VarCount = pvGetWord(lpAttr + ucsTatVarCount)
        uAttr.ImplCount = pvGetWord(lpAttr + ucsTatImplCount)
        uAttr.Flags = pvGetWord(lpAttr + ucsTatFlags)
        uAttr.AliasPointer = pvGetLong(lpAttr + ucsTatAliasPointer)
        uAttr.AliasKind = pvGetWord(lpAttr + ucsTatAliasKind)
        uAttr.Size = pvGetLong(lpAttr + ucsTatSize)
        CallInterface lpInfo, LNG_RELEASE_TYPE_ATTR, lpAttr
    End If
End Sub

'--- keeps the reference to the type
Private Function pvAddType(ByVal lpInfo As LongPtr) As Long
    Dim sName           As String
    Dim lpLibrary       As LongPtr
    Dim lIndex          As Long
    Dim uType           As UcsLibraryType
    Dim uAttr           As UcsTypeAttr
    Dim lIdx            As Long
    Dim lFlags          As Long
    Dim lpInterface     As LongPtr

    If CallInterface(lpInfo, LNG_GET_CONTAINING_LIB, VarPtr(lpLibrary), VarPtr(lIndex)) = 0 Then
        sName = m_aLibraries(pvAddLibrary(lpLibrary)).Name & "."
    End If
    sName = sName & pvGetName(lpInfo)
    pvAddType = FindTypeByName(sName)
    If pvAddType <> 0 Then
        Exit Function
    End If
    uType.Name = sName
    uType.DataType = ucsTypNone
    ReDim uType.Members(1 To 1) As UcsLibraryMember
    pvGetAttributes lpInfo, uAttr
    If uAttr.Id = STR_IID_IUNKNOWN Then
        pvAddType = FindTypeByName(STR_IUNKNOWN)
        Exit Function
    End If
    Select Case uAttr.Kind
    Case TKIND_ENUM
        uType.DataType = ucsTypLong
    Case TKIND_RECORD
        uType.IsRecord = True
        uType.Info = lpInfo
    Case TKIND_ALIAS
        uType.DataType = pvGetDataType(lpInfo, uAttr.AliasKind, uAttr.AliasPointer, sName)
        If LenB(sName) <> 0 And uType.DataType = ucsTypObj Then
            pvAddType = FindTypeByName(sName)
            Exit Function
        End If
    Case TKIND_COCLASS
        If (uAttr.Flags And TYPEFLAG_FCANCREATE) <> 0 Then
            uType.ClassId = uAttr.Id
        End If
        For lIdx = 0 To uAttr.ImplCount - 1
            CallInterface lpInfo, LNG_GET_IMPL_TYPE_FLAGS, lIdx, VarPtr(lFlags)
            lpInterface = pvGetInterface(lpInfo, lIdx)
            If (lFlags And IMPLTYPEFLAG_FSOURCE) = 0 Then
                If uType.Info = 0 Or (lFlags And IMPLTYPEFLAG_FDEFAULT) <> 0 Then
                    pvSetInterface uType, lpInterface
                End If
            ElseIf uType.EventInfo = 0 Or (lFlags And IMPLTYPEFLAG_FDEFAULT) <> 0 Then
                uType.EventInfo = lpInterface
            End If
        Next
        If uType.EventInfo <> 0 Then
            pvGetAttributes uType.EventInfo, uAttr
            uType.EventId = uAttr.Id
        End If
    Case TKIND_INTERFACE, TKIND_DISPATCH
        If uAttr.Id = STR_IID_IDISPATCH Then
            uType.DataType = ucsTypObj
        Else
            pvSetInterface uType, lpInfo
        End If
    End Select
    m_lTypes = m_lTypes + 1
    If m_lTypes > UBound(m_aTypes) Then
        ReDim Preserve m_aTypes(1 To 2 * m_lTypes) As UcsLibraryType
    End If
    m_aTypes(m_lTypes) = uType
    pvAddType = m_lTypes
End Function

Private Function pvGetInterface(ByVal lpInfo As LongPtr, ByVal lIndex As Long) As LongPtr
    Dim lReference      As Long
    Dim lpInterface     As LongPtr

    If CallInterface(lpInfo, LNG_GET_REF_TYPE_OF_IMPL, lIndex, VarPtr(lReference)) = 0 Then
        CallInterface lpInfo, LNG_GET_REF_TYPE_INFO, lReference, VarPtr(lpInterface)
    End If
    pvGetInterface = lpInterface
End Function

'--- calls go through IDispatch when the interface has it
Private Sub pvSetInterface(uType As UcsLibraryType, ByVal lpInfo As LongPtr)
    Dim uAttr           As UcsTypeAttr

    pvGetAttributes lpInfo, uAttr
    uType.InterfaceId = uAttr.Id
    If uAttr.Kind = TKIND_INTERFACE And (uAttr.Flags And TYPEFLAG_FDUAL) <> 0 Then
        '--- the other view of the same interface, as IDispatch sees it
        lpInfo = pvGetInterface(lpInfo, -1)
        pvGetAttributes lpInfo, uAttr
    End If
    uType.Info = lpInfo
    uType.IsObject = True
    uType.IsDirect = (uAttr.Kind = TKIND_INTERFACE)
    uType.IsOpen = (Not uType.IsDirect And (uAttr.Flags And TYPEFLAG_FNONEXTENSIBLE) = 0)
    uType.DataType = ucsTypObj
End Sub

'--- the type of the program for a type of the library, sName is set for a class or an interface of a library
Private Function pvGetDataType(ByVal lpInfo As LongPtr, ByVal lKind As Long, ByVal lpNext As LongPtr, sName As String) As UcsDataTypeEnum
    Dim lpOther         As LongPtr
    Dim lType           As Long

    sName = vbNullString
    Select Case lKind
    Case VT_PTR
        pvGetDataType = pvGetDataType(lpInfo, pvGetWord(lpNext + ucsEdcKind), pvGetLong(lpNext), sName)
    Case VT_USERDEFINED
        pvGetDataType = ucsTypVar
        If CallInterface(lpInfo, LNG_GET_REF_TYPE_INFO, lpNext, VarPtr(lpOther)) = 0 Then
            lType = pvAddType(lpOther)
            If lType <> 0 Then
                If m_aTypes(lType).IsObject Then
                    pvGetDataType = ucsTypObj
                    sName = m_aTypes(lType).Name
                ElseIf m_aTypes(lType).DataType <> ucsTypNone Then
                    pvGetDataType = m_aTypes(lType).DataType
                End If
            End If
        End If
    Case VT_HRESULT, vbLong, VT_UI4, VT_INT, VT_UINT
        pvGetDataType = ucsTypLong
    Case vbInteger, VT_UI2
        pvGetDataType = ucsTypInt
    Case vbByte, VT_I1
        pvGetDataType = ucsTypByte
    Case vbSingle
        pvGetDataType = ucsTypSng
    Case vbDouble
        pvGetDataType = ucsTypDbl
    Case vbCurrency
        pvGetDataType = ucsTypCur
    Case vbDate
        pvGetDataType = ucsTypDate
    Case vbString
        pvGetDataType = ucsTypStr
    Case vbBoolean
        pvGetDataType = ucsTypBool
    Case vbObject, vbDataObject
        pvGetDataType = ucsTypObj
    Case VT_VOID
        pvGetDataType = ucsTypNone
    Case Else
        '--- arrays too
        pvGetDataType = ucsTypVar
    End Select
End Function

'--- members

Private Sub pvLoadMembers(ByVal lType As Long)
    Dim uType           As UcsLibraryType
    Dim uAttr           As UcsTypeAttr
    Dim lIdx            As Long

    If m_aTypes(lType).MemberCount <> 0 Or m_aTypes(lType).Info = 0 Then
        Exit Sub
    End If
    uType = m_aTypes(lType)
    If uType.IsDirect Then
        pvAddDirectMembers uType, uType.Info
        If uType.MemberCount = 0 Then
            uType.MemberCount = 1
        End If
        m_aTypes(lType) = uType
        Exit Sub
    End If
    pvGetAttributes uType.Info, uAttr
    ReDim uType.Members(1 To uAttr.FuncCount + 2 * uAttr.VarCount + 1) As UcsLibraryMember
    For lIdx = 0 To uAttr.FuncCount - 1
        pvAddFunction uType, lIdx
    Next
    For lIdx = 0 To uAttr.VarCount - 1
        pvAddVariable uType, lIdx
    Next
    If uType.MemberCount = 0 Then
        '--- so that it is not loaded again
        uType.MemberCount = 1
    End If
    m_aTypes(lType) = uType
End Sub

Private Sub pvAddFunction(uType As UcsLibraryType, ByVal lIndex As Long)
    Dim lpDesc          As LongPtr
    Dim uMember         As UcsLibraryMember
    Dim aNames(0 To LNG_MAX_NAMES - 1) As String
    Dim lNames          As Long
    Dim lIdx            As Long
    Dim lpParam         As LongPtr
    Dim lOptional       As Long

    If CallInterface(uType.Info, LNG_GET_FUNC_DESC, lIndex, VarPtr(lpDesc)) <> 0 Then
        Exit Sub
    End If
    If (pvGetWord(lpDesc + ucsFdcFlags) And FUNCFLAG_FRESTRICTED) = 0 Then
        uMember.Id = pvGetLong(lpDesc)
        uMember.Kind = pvGetLong(lpDesc + ucsFdcKind)
        uMember.ParamCount = pvGetWord(lpDesc + ucsFdcParamCount)
        CallInterface uType.Info, LNG_GET_NAMES, uMember.Id, VarPtr(aNames(0)), LNG_MAX_NAMES, VarPtr(lNames)
        uMember.Name = aNames(0)
        ReDim uMember.ParamNames(0 To uMember.ParamCount) As String
        ReDim uMember.ParamIsByRef(0 To uMember.ParamCount) As Boolean
        lOptional = pvGetWord(lpDesc + ucsFdcOptionalCount)
        If lOptional = &HFFFF& Then
            uMember.HasParamArray = True
            lOptional = 1
        End If
        For lIdx = 0 To uMember.ParamCount - 1
            If lIdx + 1 < lNames Then
                uMember.ParamNames(lIdx) = aNames(lIdx + 1)
            End If
            lpParam = pvGetLong(lpDesc + ucsFdcParams) + lIdx * ucsEdcSize
            uMember.ParamIsByRef(lIdx) = pvIsReference(uType.Info, pvGetWord(lpParam + ucsEdcKind), pvGetLong(lpParam))
            If (pvGetWord(lpParam + ucsEdcFlags) And PARAMFLAG_FOPT) = 0 And lIdx < uMember.ParamCount - lOptional Then
                uMember.RequiredCount = lIdx + 1
            End If
        Next
        If uMember.Kind = ucsMbrLet Or uMember.Kind = ucsMbrSet Then
            '--- the value is not one of the arguments
            uMember.ParamCount = uMember.ParamCount - 1
            If uMember.RequiredCount > uMember.ParamCount Then
                uMember.RequiredCount = uMember.ParamCount
            End If
            uMember.DataType = ucsTypVar
        Else
            uMember.DataType = pvGetDataType(uType.Info, pvGetWord(lpDesc + ucsFdcResultKind), pvGetLong(lpDesc + ucsFdcResultPointer), uMember.TypeName)
        End If
        uType.MemberCount = uType.MemberCount + 1
        uType.Members(uType.MemberCount) = uMember
    End If
    CallInterface uType.Info, LNG_RELEASE_FUNC_DESC, lpDesc
End Sub

'--- those of an interface without IDispatch, then those of the ones it extends
Private Sub pvAddDirectMembers(uType As UcsLibraryType, ByVal lpInfo As LongPtr)
    Dim uAttr           As UcsTypeAttr
    Dim lIdx            As Long

    pvGetAttributes lpInfo, uAttr
    If uAttr.Id = STR_IID_IUNKNOWN Or uAttr.Id = STR_IID_IDISPATCH Then
        Exit Sub
    End If
    ReDim Preserve uType.Members(1 To uType.MemberCount + uAttr.FuncCount + 1) As UcsLibraryMember
    For lIdx = 0 To uAttr.FuncCount - 1
        pvAddDirectFunction uType, lpInfo, lIdx
    Next
    If uAttr.ImplCount > 0 Then
        lpInfo = pvGetInterface(lpInfo, 0)
        If lpInfo <> 0 Then
            pvAddDirectMembers uType, lpInfo
        End If
    End If
End Sub

Private Sub pvAddDirectFunction(uType As UcsLibraryType, ByVal lpInfo As LongPtr, ByVal lIndex As Long)
    Dim lpDesc          As LongPtr
    Dim uMember         As UcsLibraryMember
    Dim aNames(0 To LNG_MAX_NAMES - 1) As String
    Dim lNames          As Long
    Dim lCount          As Long
    Dim uResult         As UcsLibraryParam
    Dim lDepth          As Long
    Dim lpParam         As LongPtr
    Dim lIdx            As Long

    If CallInterface(lpInfo, LNG_GET_FUNC_DESC, lIndex, VarPtr(lpDesc)) <> 0 Then
        Exit Sub
    End If
    If (pvGetWord(lpDesc + ucsFdcFlags) And FUNCFLAG_FRESTRICTED) = 0 Then
        uMember.IsDirect = True
        uMember.Id = pvGetLong(lpDesc)
        uMember.Kind = pvGetLong(lpDesc + ucsFdcKind)
        uMember.Offset = pvGetWord(lpDesc + ucsFdcOffset)
        CallInterface lpInfo, LNG_GET_NAMES, uMember.Id, VarPtr(aNames(0)), LNG_MAX_NAMES, VarPtr(lNames)
        uMember.Name = aNames(0)
        lCount = pvGetWord(lpDesc + ucsFdcParamCount)
        uMember.HasStatus = (pvGetWord(lpDesc + ucsFdcResultKind) = VT_HRESULT)
        If Not uMember.HasStatus Then
            pvResolveParam lpInfo, pvGetWord(lpDesc + ucsFdcResultKind), pvGetLong(lpDesc + ucsFdcResultPointer), uResult, lDepth
            pvSetValueType uResult, lDepth
            uResult.IsKnown = (uResult.IsKnown And uResult.DataType <> ucsTypRec)
        ElseIf lCount > 0 Then
            lpParam = pvGetLong(lpDesc + ucsFdcParams) + (lCount - 1) * ucsEdcSize
            If (pvGetWord(lpParam + ucsEdcFlags) And PARAMFLAG_FRETVAL) <> 0 Then
                lCount = lCount - 1
                uMember.HasResult = True
                pvResolveParam lpInfo, pvGetWord(lpParam + ucsEdcKind), pvGetLong(lpParam), uResult, lDepth
                pvSetValueType uResult, lDepth - 1
            End If
        End If
        If uMember.HasStatus And Not uMember.HasResult Then
            uResult.DataType = ucsTypNone
            uResult.IsKnown = True
        End If
        uMember.DataType = uResult.DataType
        uMember.TypeName = uResult.TypeName
        ReDim uMember.Params(0 To lCount) As UcsLibraryParam
        uMember.Params(lCount) = uResult
        ReDim uMember.ParamNames(0 To lCount) As String
        ReDim uMember.ParamIsByRef(0 To lCount) As Boolean
        For lIdx = 0 To lCount - 1
            If lIdx + 1 < lNames Then
                uMember.ParamNames(lIdx) = aNames(lIdx + 1)
            End If
            uMember.Params(lIdx).Name = uMember.ParamNames(lIdx)
            pvSetDirectParam lpInfo, pvGetLong(lpDesc + ucsFdcParams) + lIdx * ucsEdcSize, uMember.Params(lIdx)
            uMember.ParamIsByRef(lIdx) = ((uMember.Params(lIdx).Flags And (ucsFlgByVal Or ucsFlgBuffer)) = 0)
            If (uMember.Params(lIdx).Flags And ucsFlgOptional) = 0 Then
                uMember.RequiredCount = lIdx + 1
            End If
        Next
        uMember.ParamCount = lCount
        If uMember.Kind = ucsMbrLet Or uMember.Kind = ucsMbrSet Then
            '--- the value is not one of the arguments
            uMember.ParamCount = lCount - 1
            If uMember.RequiredCount > uMember.ParamCount Then
                uMember.RequiredCount = uMember.ParamCount
            End If
        End If
        uType.MemberCount = uType.MemberCount + 1
        uType.Members(uType.MemberCount) = uMember
    End If
    CallInterface lpInfo, LNG_RELEASE_FUNC_DESC, lpDesc
End Sub

'--- what the parameter would be in a Declare
Private Sub pvSetDirectParam(ByVal lpInfo As LongPtr, ByVal lpParam As LongPtr, uParam As UcsLibraryParam)
    Dim lDepth          As Long
    Dim lFlags          As Long
    Dim vValue          As Variant

    pvResolveParam lpInfo, pvGetWord(lpParam + ucsEdcKind), pvGetLong(lpParam), uParam, lDepth
    If lDepth = 1 And uParam.DataType = ucsTypStr And (uParam.Flags And ucsFlgBuffer) <> 0 Then
        '--- the memory of the text belongs to nobody that is known here
        uParam.DataType = ucsTypLong
        uParam.Flags = 0
    ElseIf lDepth > 1 Or uParam.DimCount > 0 Or (lDepth > 0 And Not uParam.IsKnown) Then
        uParam.IsKnown = True
        uParam.DataType = ucsTypLong
        uParam.TypeName = vbNullString
        uParam.DimCount = 0
        uParam.Flags = ucsFlgAny Or ucsFlgByVal
    ElseIf lDepth = 0 And (uParam.DataType = ucsTypStr Or (uParam.Flags And ucsFlgArray) <> 0) Then
        uParam.Flags = uParam.Flags Or ucsFlgBuffer
    ElseIf lDepth = 0 Then
        uParam.Flags = ucsFlgByVal
        uParam.IsKnown = (uParam.IsKnown And uParam.DataType <> ucsTypRec)
    End If
    lFlags = pvGetWord(lpParam + ucsEdcFlags)
    If (lFlags And (PARAMFLAG_FOPT Or PARAMFLAG_FHASDEFAULT)) <> 0 Then
        uParam.Flags = uParam.Flags Or ucsFlgOptional
    End If
    If (lFlags And PARAMFLAG_FHASDEFAULT) <> 0 And uParam.DataType <> ucsTypObj Then
        Call VariantCopy(VarPtr(vValue), pvGetLong(lpParam + ucsEdcDefault) + ucsAdcDefaultValue)
        Select Case VarType(vValue)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDate, vbString, vbBoolean, vbByte
            uParam.Value = vValue
        End Select
    End If
End Sub

'--- for a field, a result or an element of an array. Memory that is not described enough is only an address
Private Sub pvSetValueType(uParam As UcsLibraryParam, ByVal lDepth As Long)
    If lDepth > 0 Or (uParam.DataType = ucsTypStr And (uParam.Flags And ucsFlgBuffer) <> 0) Then
        uParam.IsKnown = True
        uParam.DataType = ucsTypLong
        uParam.TypeName = vbNullString
        uParam.DimCount = 0
        uParam.Flags = 0
    End If
End Sub

'--- finds the type behind addresses and other names. Depth is the number of addresses, one less for an object, which
'--- is an address itself. A text that is not a BSTR has ucsFlgBuffer
Private Sub pvResolveParam(ByVal lpInfo As LongPtr, ByVal lKind As Long, ByVal lpNext As LongPtr, uParam As UcsLibraryParam, lDepth As Long)
    Dim sName           As String

    uParam.IsKnown = True
    uParam.DataType = ucsTypLong
    Select Case lKind
    Case VT_PTR
        lDepth = lDepth + 1
        pvResolveParam lpInfo, pvGetWord(lpNext + ucsEdcKind), pvGetLong(lpNext), uParam, lDepth
    Case VT_USERDEFINED
        pvResolveUserType lpInfo, lpNext, uParam, lDepth
    Case VT_SAFEARRAY
        pvResolveElement lpInfo, lpNext, uParam
    Case VT_CARRAY
        pvResolveElement lpInfo, lpNext, uParam
        pvReadBounds lpNext, uParam
    Case VT_LPWSTR
        uParam.DataType = ucsTypStr
        uParam.Flags = ucsFlgBuffer
    Case vbDataObject
        uParam.DataType = ucsTypObj
        uParam.TypeName = STR_IUNKNOWN
    Case VT_I8, VT_UI8
        uParam.DataType = ucsTypCur
    Case VT_ERROR, VT_LPSTR, VT_INT_PTR, VT_UINT_PTR
        '--- four bytes too
    Case vbVariant
        uParam.DataType = ucsTypVar
    Case Else
        uParam.DataType = pvGetDataType(lpInfo, lKind, lpNext, sName)
        If uParam.DataType = ucsTypVar Then
            uParam.IsKnown = False
        ElseIf uParam.DataType = ucsTypNone Then
            uParam.IsKnown = (lDepth = 0)
        End If
    End Select
End Sub

Private Sub pvResolveUserType(ByVal lpInfo As LongPtr, ByVal lReference As Long, uParam As UcsLibraryParam, lDepth As Long)
    Dim lpOther         As LongPtr
    Dim uAttr           As UcsTypeAttr
    Dim lpAttr          As LongPtr
    Dim lType           As Long

    uParam.IsKnown = False
    If CallInterface(lpInfo, LNG_GET_REF_TYPE_INFO, lReference, VarPtr(lpOther)) <> 0 Then
        Exit Sub
    End If
    pvGetAttributes lpOther, uAttr
    Select Case uAttr.Kind
    Case TKIND_ENUM
        uParam.IsKnown = True
    Case TKIND_ALIAS
        If CallInterface(lpOther, LNG_GET_TYPE_ATTR, VarPtr(lpAttr)) = 0 Then
            pvResolveParam lpOther, pvGetWord(lpAttr + ucsTatAliasKind), pvGetLong(lpAttr + ucsTatAliasPointer), uParam, lDepth
            CallInterface lpOther, LNG_RELEASE_TYPE_ATTR, lpAttr
        End If
    Case TKIND_RECORD
        uParam.IsKnown = True
        uParam.DataType = ucsTypRec
        uParam.TypeName = m_aTypes(pvAddType(lpOther)).Name
    Case TKIND_INTERFACE, TKIND_DISPATCH, TKIND_COCLASS
        lDepth = lDepth - 1
        uParam.IsKnown = (lDepth >= 0)
        uParam.DataType = ucsTypObj
        lType = pvAddType(lpOther)
        If m_aTypes(lType).IsObject Then
            uParam.TypeName = m_aTypes(lType).Name
        End If
    End Select
End Sub

'--- the type of the elements of an array becomes that of the parameter
Private Sub pvResolveElement(ByVal lpInfo As LongPtr, ByVal lpElement As LongPtr, uParam As UcsLibraryParam)
    Dim uElement        As UcsLibraryParam
    Dim lDepth          As Long

    pvResolveParam lpInfo, pvGetWord(lpElement + ucsEdcKind), pvGetLong(lpElement), uElement, lDepth
    pvSetValueType uElement, lDepth
    uParam.IsKnown = (uElement.IsKnown And uElement.DataType <> ucsTypNone And (uElement.Flags And ucsFlgArray) = 0)
    uParam.DataType = uElement.DataType
    uParam.TypeName = uElement.TypeName
    uParam.Flags = ucsFlgArray
End Sub

Private Sub pvReadBounds(ByVal lpArray As LongPtr, uParam As UcsLibraryParam)
    Dim lIdx            As Long
    Dim lpBound         As LongPtr

    uParam.DimCount = pvGetWord(lpArray + ucsAdcDimCount)
    ReDim uParam.Bounds(0 To 2 * uParam.DimCount + 1) As Long
    For lIdx = 0 To uParam.DimCount - 1
        '--- the last dimension of C is the first one here
        lpBound = lpArray + ucsAdcBounds + (uParam.DimCount - 1 - lIdx) * ucsAdcBoundSize
        uParam.Bounds(2 * lIdx) = pvGetLong(lpBound + 4)
        uParam.Bounds(2 * lIdx + 1) = uParam.Bounds(2 * lIdx) + pvGetLong(lpBound) - 1
    Next
End Sub

'--- True for the address of a variable, but not for an object, which is an address itself
Private Function pvIsReference(ByVal lpInfo As LongPtr, ByVal lKind As Long, ByVal lpNext As LongPtr) As Boolean
    Dim lNext           As Long
    Dim sName           As String

    If lKind = VT_PTR Then
        lNext = pvGetWord(lpNext + ucsEdcKind)
        pvIsReference = True
        If lNext = VT_USERDEFINED Then
            pvIsReference = (pvGetDataType(lpInfo, lNext, pvGetLong(lpNext), sName) <> ucsTypObj)
        End If
    End If
End Function

'--- a property without parameters
Private Sub pvAddVariable(uType As UcsLibraryType, ByVal lIndex As Long)
    Dim lpDesc          As LongPtr
    Dim uMember         As UcsLibraryMember
    Dim sName           As String
    Dim lNames          As Long

    If CallInterface(uType.Info, LNG_GET_VAR_DESC, lIndex, VarPtr(lpDesc)) <> 0 Then
        Exit Sub
    End If
    uMember.Id = pvGetLong(lpDesc)
    uMember.Kind = ucsMbrGet
    CallInterface uType.Info, LNG_GET_NAMES, uMember.Id, VarPtr(sName), 1&, VarPtr(lNames)
    uMember.Name = sName
    ReDim uMember.ParamNames(0 To 0) As String
    ReDim uMember.ParamIsByRef(0 To 0) As Boolean
    uMember.DataType = pvGetDataType(uType.Info, pvGetWord(lpDesc + ucsVdcTypeKind), pvGetLong(lpDesc + ucsVdcTypePointer), uMember.TypeName)
    uType.MemberCount = uType.MemberCount + 1
    uType.Members(uType.MemberCount) = uMember
    If (pvGetWord(lpDesc + ucsVdcFlags) And VARFLAG_FREADONLY) = 0 Then
        uMember.Kind = ucsMbrLet Or ucsMbrSet
        uType.MemberCount = uType.MemberCount + 1
        uType.Members(uType.MemberCount) = uMember
    End If
    CallInterface uType.Info, LNG_RELEASE_VAR_DESC, lpDesc
End Sub
