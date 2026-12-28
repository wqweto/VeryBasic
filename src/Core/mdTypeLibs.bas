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

'--- a member of an interface. Kind is one of UcsMemberEnum, TypeName is set when the value is an object from a library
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
End Type

'--- ClassId is empty if objects cannot be created. Info is for the members, EventInfo for the events of a class
Public Type UcsLibraryType
    Name                As String
    DataType            As UcsDataTypeEnum
    IsObject            As Boolean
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
Private Const PARAMFLAG_FOPT                As Long = &H10
Private Const VAR_CONST                     As Long = 2
Private Const DESCKIND_VARDESC              As Long = 2
Private Const VARFLAG_FREADONLY             As Long = 1
'--- types of values
Private Const VT_I1                         As Long = 16
Private Const VT_UI2                        As Long = 18
Private Const VT_UI4                        As Long = 19
Private Const VT_INT                        As Long = 22
Private Const VT_UINT                       As Long = 23
Private Const VT_VOID                       As Long = 24
Private Const VT_HRESULT                    As Long = 25
Private Const VT_PTR                        As Long = 26
Private Const VT_SAFEARRAY                  As Long = 27
Private Const VT_USERDEFINED                As Long = 29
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

Private Enum UcsTypeAttrEnum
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
    ucsEdcFlags = 12
    ucsEdcSize = 16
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
        ReDim m_aTypes(1 To 32) As UcsLibraryType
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
    Select Case uAttr.Kind
    Case TKIND_ENUM
        uType.DataType = ucsTypLong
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
        pvSetInterface uType, lpInfo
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

'--- calls go through IDispatch, so an interface without it leaves the type without members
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
    uType.IsObject = (uAttr.Kind = TKIND_DISPATCH)
    uType.IsOpen = ((uAttr.Flags And TYPEFLAG_FNONEXTENSIBLE) = 0)
    If uType.IsObject Then
        uType.DataType = ucsTypObj
    End If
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
