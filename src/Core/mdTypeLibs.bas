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
'--- Offset is the place in the table for a direct one, Params has its parameters and the last one is for the result.
'--- Owner is only for a function of a DLL that a module describes, with the names of the library and the module. Info and
'--- Index are its place in the library, see GetMemberText
Public Type UcsLibraryMember
    Name                As String
    Owner               As String
    DllName             As String
    EntryName           As String
    IsAnsi              As Boolean
    IsCDecl             As Boolean
    Id                  As Long
    Kind                As UcsMemberEnum
    DataType            As UcsDataTypeEnum
    TypeName            As String
    ParamNames()        As String
    ParamIsByRef()      As Boolean
    ParamTypes()        As UcsDataTypeEnum
    ValueType           As UcsDataTypeEnum
    ParamCount          As Long
    RequiredCount       As Long
    HasParamArray       As Boolean
    IsDirect            As Boolean
    Offset              As Long
    HasStatus           As Boolean
    HasResult           As Boolean
    IsResultFirst       As Boolean
    Params()            As UcsLibraryParam
    Info                As ITypeInfo
    Index               As Long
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
    Info                As ITypeInfo
    EventInfo           As ITypeInfo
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
Private Const REG_EXPAND_SZ                 As Long = 2
'--- calling conventions
Private Const CC_CDECL                      As Long = 1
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

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)
Private Declare Function ExpandEnvironmentStrings Lib "kernel32" Alias "ExpandEnvironmentStringsW" (ByVal lpSrc As LongPtr, ByVal lpDst As LongPtr, ByVal nSize As Long) As Long
Private Declare Function LHashValOfNameSys Lib "oleaut32" (ByVal eSysKind As SYSKIND, ByVal lcid As Long, ByVal szName As LongPtr) As Long
Private Declare Function LoadTypeLibEx Lib "oleaut32" (ByVal szFile As LongPtr, ByVal eRegKind As REGKIND, pTypeLib As ITypeLib) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As LongPtr) As Long
Private Declare Function RegEnumKeyEx Lib "advapi32" Alias "RegEnumKeyExW" (ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpName As LongPtr, lpcchName As Long, ByVal lpReserved As LongPtr, ByVal lpClass As LongPtr, ByVal lpcchClass As LongPtr, ByVal lpftLastWriteTime As LongPtr) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32" Alias "RegOpenKeyExW" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal ulOptions As Long, ByVal samDesired As Long, hResult As LongPtr) As Long
Private Declare Function RegQueryValueEx Lib "advapi32" Alias "RegQueryValueExW" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, ByVal lpReserved As LongPtr, lpType As Long, ByVal lpData As LongPtr, lpcbData As Long) As Long
Private Declare Function StringFromGUID2 Lib "ole32" (ByVal rguid As LongPtr, ByVal lpsz As LongPtr, ByVal cchMax As Long) As Long
Private Declare Function GetModuleFileName Lib "kernel32" Alias "GetModuleFileNameW" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long
Private Declare Function VariantCopy Lib "oleaut32" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

'--- limits
Private Const LNG_MAX_NAMES             As Long = 64
Private Const LNG_MAX_KEY               As Long = 260
Private Const LNG_MAX_VALUE             As Long = 1024
Private Const LNG_GUID_TEXT             As Long = 38
'--- types
Private Const STR_COM_TYPES             As String = "ComTypes"
Private Const STR_LONG_PTR              As String = "LONG_PTR"
Private Const LNG_PARAM_ARRAY           As Long = -1
'--- controls
Private Const STR_CONTROL_SUFFIX        As String = "Ctl"
Private Const STR_CONTROL_CATEGORY      As String = "{40FC6ED4-2438-11CF-A3DB-080036F12502}"
'--- interfaces
Private Const STR_IID_IUNKNOWN          As String = "{00000000-0000-0000-C000-000000000046}"
Public Const STR_IUNKNOWN               As String = "IUnknown"
Private Const STR_IID_IDISPATCH         As String = "{00020400-0000-0000-C000-000000000046}"

'--- libraries
Private m_aLibraries()              As UcsTypeLibraryType
Private m_lLibraries                As Long
Private m_aTypes()                  As UcsLibraryType
Private m_lTypes                    As Long
Private m_aTypeNames()              As Long
Private m_lNamed                    As Long
Private m_aSeen()                   As UcsSeenLibraryType
Private m_lSeen                     As Long
'--- members of one type
Private m_aTable()                  As UcsLibraryMember
Private m_lTable                    As Long
Private m_lTableType                As Long
Private m_lTableFirst               As Long

'--- a library whose names need no prefix in the files of a project, in the order of the imports
Private Type UcsSeenLibraryType
    Library             As Long
    Project             As Long
End Type

'--- IsImported is set by the program that is compiled now, IsShared if its names need no prefix
Private Type UcsTypeLibraryType
    Source              As String
    Name                As String
    Prefix              As String
    Library             As ITypeLib
    Comp                As ITypeComp
    IsImported          As Boolean
    IsShared            As Boolean
    HasAppTypes         As Boolean
    AppTypes            As Collection
End Type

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
        ReDim m_aTypeNames(1 To 1024) As Long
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
    ReDim m_aSeen(1 To 8) As UcsSeenLibraryType
    m_lSeen = 0
End Sub

'--- the source is a description from the registry, a file or a GUID. Without a prefix its names can be used alone in the files of
'--- the project, or in all files when it is below 0
Public Function ImportTypeLibrary(sSource As String, sFile As String, sPrefix As String, ByVal lProject As Long) As Boolean
    Dim lIdx            As Long
    Dim pLibrary        As ITypeLib

    For lIdx = 1 To m_lLibraries
        If StrComp(m_aLibraries(lIdx).Source, sSource, vbTextCompare) = 0 Then
            Exit For
        End If
    Next
    If lIdx > m_lLibraries Then
        Set pLibrary = pvOpenLibrary(sSource, sFile)
        If pLibrary Is Nothing Then
            Exit Function
        End If
        lIdx = pvAddLibrary(pLibrary)
        m_aLibraries(lIdx).Source = sSource
    End If
    With m_aLibraries(lIdx)
        If Not .IsImported Then
            .IsShared = False
        End If
        .IsImported = True
        If LenB(sPrefix) = 0 Then
            .IsShared = True
            pvAddSeen lIdx, lProject
        Else
            .Prefix = sPrefix
        End If
    End With
    ImportTypeLibrary = True
End Function

Private Sub pvAddSeen(ByVal lLibrary As Long, ByVal lProject As Long)
    Dim lIdx            As Long

    For lIdx = 1 To m_lSeen
        If m_aSeen(lIdx).Library = lLibrary And m_aSeen(lIdx).Project = lProject Then
            Exit Sub
        End If
    Next
    m_lSeen = m_lSeen + 1
    If m_lSeen > UBound(m_aSeen) Then
        ReDim Preserve m_aSeen(1 To 2 * m_lSeen) As UcsSeenLibraryType
    End If
    m_aSeen(m_lSeen).Library = lLibrary
    m_aSeen(m_lSeen).Project = lProject
End Sub

'--- how many places have to be searched, one for a library that is given
Private Function pvCountSeen(ByVal lLibrary As Long) As Long
    pvCountSeen = IIf(lLibrary <> 0, 1, m_lSeen)
End Function

'--- the library at a place, or 0 if the current file does not see it without a prefix
Private Function pvGetSeen(ByVal lPlace As Long, ByVal lLibrary As Long) As Long
    pvGetSeen = lLibrary
    If lLibrary = 0 Then
        pvGetSeen = m_aSeen(lPlace).Library
        If g_lUnit > 0 And g_lUnit <= g_lUnits And m_aSeen(lPlace).Project >= 0 Then
            If g_aUnits(g_lUnit).Project <> m_aSeen(lPlace).Project And Not g_aUnits(g_lUnit).IsLibrary Then
                pvGetSeen = 0
            End If
        End If
    End If
End Function

'--- 0 if no imported library has the name
Public Function FindTypeLibrary(sName As String) As Long
    Dim lIdx            As Long

    For lIdx = 1 To m_lLibraries
        If m_aLibraries(lIdx).IsImported Then
            If StrComp(m_aLibraries(lIdx).Name, sName, vbTextCompare) = 0 Or StrComp(m_aLibraries(lIdx).Prefix, sName, vbTextCompare) = 0 Then
                FindTypeLibrary = lIdx
                Exit Function
            ElseIf StrComp(m_aLibraries(lIdx).Name & STR_CONTROL_SUFFIX, sName, vbTextCompare) = 0 Then
                If pvHasControlName(m_aLibraries(lIdx).Library) Then
                    FindTypeLibrary = lIdx
                    Exit Function
                End If
            End If
        End If
    Next
End Function

'--- VB6 adds Ctl to the name of a library that it offers both as a reference and as a component. One with only
'--- controls has a flag, which hides it from the references
Private Function pvHasControlName(ByVal pLibrary As ITypeLib) As Boolean
    Dim lpAttr          As LongPtr
    Dim uLibrary        As TLIBATTR
    Dim lIdx            As Long
    Dim uAttr           As TYPEATTR

    lpAttr = pLibrary.GetLibAttr
    Call CopyMemory(VarPtr(uLibrary), lpAttr, LenB(uLibrary))
    pLibrary.ReleaseTLibAttr lpAttr
    If (uLibrary.wLibFlags And (LIBFLAG_FRESTRICTED Or LIBFLAG_FCONTROL Or LIBFLAG_FHIDDEN)) <> 0 Then
        Exit Function
    End If
    For lIdx = 0 To pLibrary.GetTypeInfoCount - 1
        If pLibrary.GetTypeInfoType(lIdx) = TKIND_COCLASS Then
            pvGetAttributes pLibrary.GetTypeInfo(lIdx), uAttr
            If (uAttr.wTypeFlags And TYPEFLAG_FCONTROL) <> 0 Then
                pvHasControlName = True
            ElseIf pvIsControl(pvGetId(uAttr)) Then
                pvHasControlName = True
            End If
            If pvHasControlName Then
                Exit Function
            End If
        End If
    Next
End Function

'--- the ActiveX controls of a library with a GUID: their names and the text of their ids. Name is that of the library as
'--- forms of VB6 use it
Public Function GetLibraryControls(sSource As String, sFile As String, sName As String, cNames As Collection, cIds As Collection) As Boolean
    Dim pLibrary        As ITypeLib
    Dim lIdx            As Long
    Dim pInfo           As ITypeInfo
    Dim uAttr           As TYPEATTR

    Set pLibrary = pvOpenLibrary(sSource, sFile)
    If pLibrary Is Nothing Then
        Exit Function
    End If
    pLibrary.GetDocumentation -1, sName, 0, 0, 0
    If pvHasControlName(pLibrary) Then
        sName = sName & STR_CONTROL_SUFFIX
    End If
    Set cNames = New Collection
    Set cIds = New Collection
    For lIdx = 0 To pLibrary.GetTypeInfoCount - 1
        If pLibrary.GetTypeInfoType(lIdx) = TKIND_COCLASS Then
            Set pInfo = pLibrary.GetTypeInfo(lIdx)
            pvGetAttributes pInfo, uAttr
            If (uAttr.wTypeFlags And TYPEFLAG_FCONTROL) <> 0 Or pvIsControl(pvGetId(uAttr)) Then
                cNames.Add pvGetName(pInfo)
                cIds.Add pvGetId(uAttr)
            End If
        End If
    Next
    GetLibraryControls = (cNames.Count > 0)
End Function

Private Function pvIsControl(sId As String) As Boolean
    Dim vElem           As Variant
    Dim hKey            As LongPtr

    For Each vElem In Array("Control", "Implemented Categories\" & STR_CONTROL_CATEGORY)
        If RegOpenKeyEx(HKEY_CLASSES_ROOT, StrPtr("CLSID\" & sId & "\" & vElem), 0, KEY_READ, hKey) = 0 Then
            Call RegCloseKey(hKey)
            pvIsControl = True
        End If
    Next
End Function

'--- the number of a type, 0 if there is none. Without a library all imported ones are searched
Public Function FindLibraryType(ByVal lLibrary As Long, sName As String) As Long
    Dim lPlace          As Long
    Dim lIdx            As Long
    Dim lHash           As Long
    Dim pInfo           As ITypeInfo
    Dim pComp           As ITypeComp

    lHash = LHashValOfNameSys(SYS_WIN32, 0, StrPtr(sName))
    For lPlace = 1 To pvCountSeen(lLibrary)
        lIdx = pvGetSeen(lPlace, lLibrary)
        If lIdx <> 0 Then
            If m_aLibraries(lIdx).Comp.BindType(sName, lHash, pInfo, pComp) = 0 Then
                If Not pInfo Is Nothing Then
                    FindLibraryType = pvAddType(pInfo)
                    Exit Function
                End If
            End If
        End If
    Next
End Function

Public Sub GetLibraryType(ByVal lType As Long, uType As UcsLibraryType)
    uType = m_aTypes(lType)
End Sub

Public Function GetLibraryTypeName(ByVal lType As Long) As String
    GetLibraryTypeName = m_aTypes(lType).Name
End Function

'--- the libraries by numbers from 1, False after the last one. Nothing for one that this program does not import
Public Function GetImportedLibrary(ByVal lIndex As Long, sName As String, pLibrary As ITypeLib) As Boolean
    sName = vbNullString
    Set pLibrary = Nothing
    If lIndex <= m_lLibraries Then
        GetImportedLibrary = True
        If m_aLibraries(lIndex).IsImported Then
            sName = m_aLibraries(lIndex).Name
            Set pLibrary = m_aLibraries(lIndex).Library
        End If
    End If
End Function

'--- the type with a name, or the enum or module with a member. First in the libraries whose names need no prefix
Public Function FindLibraryPlace(sName As String, sType As String, sMember As String) As Boolean
    Dim lPass           As Long
    Dim lIdx            As Long
    Dim lHash           As Long
    Dim pInfo           As ITypeInfo
    Dim pComp           As ITypeComp
    Dim eKind           As DESCKIND
    Dim lpDesc          As LongPtr

    lHash = LHashValOfNameSys(SYS_WIN32, 0, StrPtr(sName))
    For lPass = 1 To 2
        For lIdx = 1 To m_lLibraries
            If m_aLibraries(lIdx).IsImported And m_aLibraries(lIdx).IsShared = (lPass = 1) Then
                Set pInfo = Nothing
                sMember = vbNullString
                If m_aLibraries(lIdx).Comp.BindType(sName, lHash, pInfo, pComp) <> 0 Or pInfo Is Nothing Then
                    eKind = DESCKIND_NONE
                    sMember = sName
                    If m_aLibraries(lIdx).Comp.Bind(sName, lHash, 0, pInfo, eKind, lpDesc) = 0 Then
                        If eKind = DESCKIND_FUNCDESC Then
                            pInfo.ReleaseFuncDesc lpDesc
                        ElseIf eKind = DESCKIND_VARDESC Then
                            pInfo.ReleaseVarDesc lpDesc
                        Else
                            Set pInfo = Nothing
                        End If
                    End If
                End If
                If Not pInfo Is Nothing Then
                    sType = m_aLibraries(lIdx).Name & "." & pvGetName(pInfo)
                    FindLibraryPlace = True
                    Exit Function
                End If
            End If
        Next
    Next
End Function

'--- the type with the full name, as it is in the table of types of the program
Public Function FindTypeByName(sName As String) As Long
    Dim lName           As Long
    Dim lIdx            As Long

    lName = InternName(sName)
    If lName > UBound(m_aTypeNames) Then
        ReDim Preserve m_aTypeNames(1 To 2 * lName) As Long
    End If
    '--- types are only added
    For m_lNamed = m_lNamed + 1 To m_lTypes
        lIdx = InternName(m_aTypes(m_lNamed).Name)
        If lIdx > UBound(m_aTypeNames) Then
            ReDim Preserve m_aTypeNames(1 To 2 * lIdx) As Long
        End If
        If m_aTypeNames(lIdx) = 0 Then
            m_aTypeNames(lIdx) = m_lNamed
        End If
    Next
    m_lNamed = m_lTypes
    FindTypeByName = m_aTypeNames(lName)
End Function

'--- True if a library has objects whose members are visible without the name of the object
Public Function HasAppObjects() As Boolean
    Dim lPlace          As Long
    Dim lIdx            As Long

    For lPlace = 1 To m_lSeen
        lIdx = pvGetSeen(lPlace, 0)
        If lIdx <> 0 And Not HasAppObjects Then
            If Not m_aLibraries(lIdx).HasAppTypes Then
                pvLoadAppTypes lIdx
            End If
            HasAppObjects = (m_aLibraries(lIdx).AppTypes.Count > 0)
        End If
    Next
End Function

'--- the class of such an object by its own name or by the name of a member, 0 if there is none
Public Function FindAppObject(sName As String, Optional ByVal IsMember As Boolean) As Long
    Dim lPlace          As Long
    Dim lIdx            As Long
    Dim vElem           As Variant
    Dim uMember         As UcsLibraryMember

    If Not HasAppObjects() Then
        Exit Function
    End If
    For lPlace = 1 To m_lSeen
        lIdx = pvGetSeen(lPlace, 0)
        If lIdx <> 0 Then
            If Not m_aLibraries(lIdx).HasAppTypes Then
                pvLoadAppTypes lIdx
            End If
            For Each vElem In m_aLibraries(lIdx).AppTypes
                If IsMember Then
                    If FindLibraryMember(vElem, sName, ucsMbrMethod Or ucsMbrGet Or ucsMbrLet Or ucsMbrSet, uMember) Then
                        FindAppObject = vElem
                        Exit Function
                    End If
                ElseIf StrComp(m_aTypes(vElem).Name, m_aLibraries(lIdx).Name & "." & sName, vbTextCompare) = 0 Then
                    FindAppObject = vElem
                    Exit Function
                ElseIf StrComp(m_aTypes(vElem).Name, sName, vbTextCompare) = 0 Then
                    FindAppObject = vElem
                    Exit Function
                End If
            Next
        End If
    Next
End Function

Private Sub pvLoadAppTypes(ByVal lLibrary As Long)
    Dim pLibrary        As ITypeLib
    Dim cTypes          As Collection
    Dim lIdx            As Long
    Dim uAttr           As TYPEATTR

    Set pLibrary = m_aLibraries(lLibrary).Library
    Set cTypes = New Collection
    For lIdx = 0 To pLibrary.GetTypeInfoCount - 1
        If pLibrary.GetTypeInfoType(lIdx) = TKIND_COCLASS Then
            pvGetAttributes pLibrary.GetTypeInfo(lIdx), uAttr
            If (uAttr.wTypeFlags And TYPEFLAG_FAPPOBJECT) <> 0 And (uAttr.wTypeFlags And TYPEFLAG_FCANCREATE) <> 0 Then
                cTypes.Add pvAddType(pLibrary.GetTypeInfo(lIdx))
            End If
        End If
    Next
    Set m_aLibraries(lLibrary).AppTypes = cTypes
    m_aLibraries(lLibrary).HasAppTypes = True
End Sub

'--- the value of an enum or a module. With a name of an enum only that one is searched
Public Function FindLibraryConstant(ByVal lLibrary As Long, sEnum As String, sName As String, vValue As Variant) As Boolean
    Dim lPlace          As Long
    Dim lIdx            As Long
    Dim lHash           As Long
    Dim pInfo           As ITypeInfo
    Dim eKind           As DESCKIND
    Dim lpDesc          As LongPtr
    Dim uDesc           As VARDESC

    lHash = LHashValOfNameSys(SYS_WIN32, 0, StrPtr(sName))
    For lPlace = 1 To pvCountSeen(lLibrary)
        lIdx = pvGetSeen(lPlace, lLibrary)
        If lIdx <> 0 Then
            Set pInfo = Nothing
            eKind = DESCKIND_NONE
            If m_aLibraries(lIdx).Comp.Bind(sName, lHash, 0, pInfo, eKind, lpDesc) = 0 And eKind = DESCKIND_VARDESC Then
                Call CopyMemory(VarPtr(uDesc), lpDesc, LenB(uDesc))
                If uDesc.varkind = VAR_CONST And (LenB(sEnum) = 0 Or StrComp(pvGetName(pInfo), sEnum, vbTextCompare) = 0) Then
                    Call VariantCopy(VarPtr(vValue), uDesc.lpvarValue)
                    FindLibraryConstant = True
                End If
                pInfo.ReleaseVarDesc lpDesc
                If FindLibraryConstant Then
                    Exit Function
                End If
            ElseIf eKind = DESCKIND_FUNCDESC Then
                pInfo.ReleaseFuncDesc lpDesc
            End If
            If LenB(sEnum) <> 0 Then
                '--- the name can be first in another enum of the same library
                If pvFindEnumConstant(lIdx, sEnum, sName, vValue) Then
                    FindLibraryConstant = True
                    Exit Function
                End If
            End If
        End If
    Next
End Function

Private Function pvFindEnumConstant(ByVal lLibrary As Long, sEnum As String, sName As String, vValue As Variant) As Boolean
    Dim pInfo           As ITypeInfo
    Dim pComp           As ITypeComp
    Dim uAttr           As TYPEATTR
    Dim lIdx            As Long
    Dim lpDesc          As LongPtr
    Dim uDesc           As VARDESC
    Dim sFound          As String

    If m_aLibraries(lLibrary).Comp.BindType(sEnum, LHashValOfNameSys(SYS_WIN32, 0, StrPtr(sEnum)), pInfo, pComp) <> 0 Then
        Exit Function
    ElseIf pInfo Is Nothing Then
        Exit Function
    End If
    pvGetAttributes pInfo, uAttr
    For lIdx = 0 To (uAttr.cVars And &HFFFF&) - 1
        If Not pvFindEnumConstant And pInfo.GetVarDesc(lIdx, lpDesc) = 0 Then
            Call CopyMemory(VarPtr(uDesc), lpDesc, LenB(uDesc))
            pInfo.GetNames uDesc.memid, sFound, 1
            If uDesc.varkind = VAR_CONST And StrComp(sFound, sName, vbTextCompare) = 0 Then
                Call VariantCopy(VarPtr(vValue), uDesc.lpvarValue)
                pvFindEnumConstant = True
            End If
            pInfo.ReleaseVarDesc lpDesc
        End If
    Next
End Function

'--- a function of a DLL. With a name of a module only that one is searched. Kind is for one that is a property
Public Function FindModuleFunction(ByVal lLibrary As Long, sModule As String, sName As String, uMember As UcsLibraryMember, Optional ByVal Kind As Long) As Boolean
    Dim lPlace          As Long
    Dim lIdx            As Long
    Dim lHash           As Long
    Dim pInfo           As ITypeInfo
    Dim eKind           As DESCKIND
    Dim lpDesc          As LongPtr
    Dim uDesc           As FUNCDESC

    lHash = LHashValOfNameSys(SYS_WIN32, 0, StrPtr(sName))
    For lPlace = 1 To pvCountSeen(lLibrary)
        lIdx = pvGetSeen(lPlace, lLibrary)
        If lIdx <> 0 Then
            Set pInfo = Nothing
            eKind = DESCKIND_NONE
            If m_aLibraries(lIdx).Comp.Bind(sName, lHash, Kind, pInfo, eKind, lpDesc) = 0 Then
                If eKind = DESCKIND_FUNCDESC Then
                    Call CopyMemory(VarPtr(uDesc), lpDesc, LenB(uDesc))
                    If uDesc.funckind = FUNC_STATIC And (Kind = 0 Or (uDesc.invkind And Kind) <> 0) And (LenB(sModule) = 0 Or StrComp(pvGetName(pInfo), sModule, vbTextCompare) = 0) Then
                        pvReadModuleFunction pInfo, uDesc, uMember
                        uMember.Owner = m_aLibraries(lIdx).Name & "." & pvGetName(pInfo)
                        FindModuleFunction = True
                    End If
                    pInfo.ReleaseFuncDesc lpDesc
                ElseIf eKind = DESCKIND_VARDESC Then
                    pInfo.ReleaseVarDesc lpDesc
                End If
                If FindModuleFunction Then
                    Exit Function
                End If
            End If
        End If
    Next
End Function

Private Sub pvReadModuleFunction(ByVal pInfo As ITypeInfo, uDesc As FUNCDESC, uMember As UcsLibraryMember)
    Dim uEmpty          As UcsLibraryMember
    Dim nOrdinal        As Integer
    Dim lIdx            As Long
    Dim lTexts          As Long
    Dim uParam          As ELEMDESC

    uMember = uEmpty
    pvReadDirectFunction pInfo, uDesc, uMember
    uMember.IsCDecl = (uDesc.callconv = CC_CDECL)
    pInfo.GetDllEntry uDesc.memid, uDesc.invkind, uMember.DllName, uMember.EntryName, nOrdinal
    If LenB(uMember.EntryName) = 0 Then
        uMember.EntryName = "#" & (nOrdinal And &HFFFF&)
    End If
    For lIdx = 0 To uMember.ParamCount - 1
        If uMember.Params(lIdx).DataType = ucsTypStr Then
            lTexts = lTexts + 1
        End If
    Next
    For lIdx = 0 To uMember.ParamCount - 1
        uParam = pvReadParam(uDesc, lIdx)
        If pvIsAnsiText(pInfo, uParam.tdesc) And (lTexts = 0 Or (uParam.wParamFlags And PARAMFLAG_FOUT) = 0) Then
            '--- ANSI is for all texts of a call. With a Unicode one the compiler converts the others itself, which are only read
            uMember.IsAnsi = (lTexts = 0)
            uMember.Params(lIdx).DataType = ucsTypStr
            uMember.Params(lIdx).Flags = (uMember.Params(lIdx).Flags And ucsFlgOptional) Or ucsFlgBuffer Or IIf(lTexts > 0, ucsFlgAnsi, 0)
        End If
    Next
End Sub

Private Function pvIsAnsiText(ByVal pInfo As ITypeInfo, uDesc As TYPEDESC) As Boolean
    Dim pOther          As ITypeInfo
    Dim lpAttr          As LongPtr
    Dim uAttr           As TYPEATTR

    pvIsAnsiText = (uDesc.vt = VT_LPSTR)
    If uDesc.vt = VT_USERDEFINED Then
        If pInfo.GetRefTypeInfo(pvGetNumber(uDesc.lptdesc), pOther) = 0 Then
            lpAttr = pOther.GetTypeAttr
            Call CopyMemory(VarPtr(uAttr), lpAttr, LenB(uAttr))
            If uAttr.typekind = TKIND_ALIAS Then
                pvIsAnsiText = pvIsAnsiText(pOther, uAttr.tdescAlias)
            End If
            pOther.ReleaseTypeAttr lpAttr
        End If
    End If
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

'--- the methods of an interface by their places in its table, from 1 after those of IUnknown or IDispatch, False after the
'--- last one. A method without a name is hidden from programs. FirstMethod is 0 when the interface has no table
Public Function GetInterfaceMethod(ByVal lType As Long, ByVal lIndex As Long, uMember As UcsLibraryMember, lFirstMethod As Long) As Boolean
    Dim uEmpty          As UcsLibraryMember

    If m_lTableType <> lType Then
        pvLoadTable lType
    End If
    lFirstMethod = m_lTableFirst
    uMember = uEmpty
    If lIndex <= m_lTable Then
        uMember = m_aTable(lIndex)
        GetInterfaceMethod = True
    End If
End Function

Private Sub pvLoadTable(ByVal lType As Long)
    Dim uAttr           As TYPEATTR
    Dim pInfo           As ITypeInfo

    m_lTableType = lType
    m_lTableFirst = 0
    m_lTable = 0
    ReDim m_aTable(1 To 1) As UcsLibraryMember
    Set pInfo = m_aTypes(lType).Info
    If pInfo Is Nothing Then
        Exit Sub
    End If
    pvGetAttributes pInfo, uAttr
    If uAttr.typekind = TKIND_DISPATCH Then
        If (uAttr.wTypeFlags And TYPEFLAG_FDUAL) = 0 Then
            Exit Sub
        End If
        '--- the view with the table
        Set pInfo = pvGetInterface(pInfo, -1)
    End If
    If Not pInfo Is Nothing Then
        pvAddTableMethods pInfo
    End If
End Sub

'--- first those of the interface that this one extends
Private Sub pvAddTableMethods(ByVal pInfo As ITypeInfo)
    Dim uAttr           As TYPEATTR
    Dim pBase           As ITypeInfo
    Dim lIdx            As Long
    Dim lpDesc          As LongPtr
    Dim uDesc           As FUNCDESC
    Dim uMember         As UcsLibraryMember
    Dim uEmpty          As UcsLibraryMember
    Dim lPlace          As Long

    pvGetAttributes pInfo, uAttr
    If pvGetId(uAttr) = STR_IID_IUNKNOWN Then
        m_lTableFirst = IDX_RELEASE + 1
        Exit Sub
    ElseIf pvGetId(uAttr) = STR_IID_IDISPATCH Then
        m_lTableFirst = IDX_INVOKE + 1
        Exit Sub
    End If
    If uAttr.cImplTypes > 0 Then
        Set pBase = pvGetInterface(pInfo, 0)
    End If
    If Not pBase Is Nothing Then
        pvAddTableMethods pBase
    End If
    If m_lTableFirst = 0 Then
        Exit Sub
    End If
    For lIdx = 0 To uAttr.cFuncs - 1
        If pInfo.GetFuncDesc(lIdx, lpDesc) = 0 Then
            Call CopyMemory(VarPtr(uDesc), lpDesc, LenB(uDesc))
            uMember = uEmpty
            pvReadDirectFunction pInfo, uDesc, uMember
            pvRefusePlainTexts uDesc, uMember
            If (uDesc.wFuncFlags And FUNCFLAG_FRESTRICTED) <> 0 Then
                uMember.Name = vbNullString
            End If
            lPlace = uMember.Offset \ GetPointerSize() - m_lTableFirst + 1
            If lPlace > m_lTable Then
                m_lTable = lPlace
                ReDim Preserve m_aTable(1 To m_lTable) As UcsLibraryMember
            End If
            If lPlace > 0 Then
                m_aTable(lPlace) = uMember
            End If
            pInfo.ReleaseFuncDesc lpDesc
        End If
    Next
End Sub

'--- a text that is not a BSTR comes from the caller without its length, so a procedure cannot have it as a String. An address
'--- of one is only an address
Private Sub pvRefusePlainTexts(uDesc As FUNCDESC, uMember As UcsLibraryMember)
    Dim lIdx            As Long
    Dim uParam          As ELEMDESC

    For lIdx = 0 To UBound(uMember.Params) - 1
        uParam = pvReadParam(uDesc, lIdx)
        If uParam.tdesc.vt = VT_LPWSTR Or uParam.tdesc.vt = VT_LPSTR Then
            uMember.Params(lIdx).IsKnown = False
        ElseIf uParam.tdesc.vt = VT_PTR Then
            If pvReadType(uParam.tdesc.lptdesc).vt = VT_LPWSTR Then
                uMember.Params(lIdx).DataType = GetPointerType()
            End If
        End If
    Next
End Sub

'--- the fields of a UDT by numbers from 1, False after the last one
Public Function GetLibraryField(ByVal lType As Long, ByVal lIndex As Long, uField As UcsLibraryParam) As Boolean
    Dim pInfo           As ITypeInfo
    Dim lpDesc          As LongPtr
    Dim uDesc           As VARDESC
    Dim lDepth          As Long
    Dim uEmpty          As UcsLibraryParam
    Dim sName           As String

    Set pInfo = m_aTypes(lType).Info
    If pInfo.GetVarDesc(lIndex - 1, lpDesc) <> 0 Then
        Exit Function
    End If
    Call CopyMemory(VarPtr(uDesc), lpDesc, LenB(uDesc))
    uField = uEmpty
    pvResolveParam pInfo, uDesc.elemdescVar.tdesc, uField, lDepth
    pvSetValueType uField, lDepth
    pInfo.GetNames uDesc.memid, sName, 1
    uField.Name = sName
    uField.Offset = pvGetNumber(uDesc.lpvarValue)
    If uDesc.varkind <> VAR_PERINSTANCE Then
        uField.IsKnown = False
    End If
    pInfo.ReleaseVarDesc lpDesc
    GetLibraryField = True
End Function

'--- 1 or 2 when the fields of a UDT are closer together than VB puts them, otherwise 0
Public Function GetLibraryPack(ByVal lType As Long) As Long
    Dim uAttr           As TYPEATTR

    pvGetAttributes m_aTypes(lType).Info, uAttr
    If uAttr.cbAlignment < 4 Then
        GetLibraryPack = uAttr.cbAlignment
    End If
End Function

Public Function GetLibrarySize(ByVal lType As Long) As Long
    Dim uAttr           As TYPEATTR

    pvGetAttributes m_aTypes(lType).Info, uAttr
    GetLibrarySize = uAttr.cbSizeInstance
End Function

'--- the events of a class as members of a type of their own, 0 if it has none
Public Function FindEventType(ByVal lType As Long) As Long
    If Not m_aTypes(lType).EventInfo Is Nothing Then
        FindEventType = pvAddType(m_aTypes(lType).EventInfo)
    End If
End Function

'--- finding a library

'--- the file of the one that is registered, empty if there is none
Public Function FindRegisteredFile(sId As String, sVersion As String) As String
    FindRegisteredFile = pvFindRegistered(sId, sVersion, vbNullString)
End Function

'--- the file has the library with this GUID
Public Function HasLibraryId(sFile As String, sId As String) As Boolean
    Dim pLibrary        As ITypeLib
    Dim lpAttr          As LongPtr
    Dim uLibrary        As TLIBATTR
    Dim sFound          As String

    If LoadTypeLibEx(StrPtr(sFile), REGKIND_NONE, pLibrary) = 0 Then
        lpAttr = pLibrary.GetLibAttr
        Call CopyMemory(VarPtr(uLibrary), lpAttr, LenB(uLibrary))
        pLibrary.ReleaseTLibAttr lpAttr
        sFound = String$(LNG_GUID_TEXT, 0)
        Call StringFromGUID2(VarPtr(uLibrary), StrPtr(sFound), Len(sFound) + 1)
        HasLibraryId = (StrComp(Left$(sFound, Len(sId)), sId, vbTextCompare) = 0)
    End If
End Function

Private Function pvOpenLibrary(sSource As String, sFile As String) As ITypeLib
    Dim pLibrary        As ITypeLib
    Dim sPath           As String
    Dim aParts()        As String

    If StrComp(sSource, STR_COM_TYPES, vbTextCompare) = 0 Then
        '--- a resource of this program
        sPath = String$(LNG_MAX_VALUE, 0)
        sPath = Left$(sPath, GetModuleFileName(0, StrPtr(sPath), Len(sPath)))
    ElseIf Left$(sSource, 1) = "{" Then
        '--- the version can be after the GUID
        aParts = Split(sSource & "#", "#")
        sPath = pvFindRegistered(aParts(0), aParts(1), vbNullString)
    ElseIf LCase$(Right$(sSource, 4)) Like ".[a-z][a-z][a-z]" Then
        If LoadTypeLibEx(StrPtr(GetFullPath(CombinePath(sFile, sSource))), REGKIND_NONE, pLibrary) = 0 Then
            Set pvOpenLibrary = pLibrary
            Exit Function
        End If
        sPath = sSource
    Else
        sPath = pvFindRegistered(vbNullString, vbNullString, sSource)
    End If
    If LenB(sPath) <> 0 Then
        If LoadTypeLibEx(StrPtr(sPath), REGKIND_NONE, pLibrary) = 0 Then
            Set pvOpenLibrary = pLibrary
        End If
    End If
End Function

'--- the file of a library with this GUID or this description. Without the wanted version it is the newest one
Private Function pvFindRegistered(sId As String, sWanted As String, sTitle As String) As String
    Dim hRoot           As LongPtr
    Dim lIndex          As Long
    Dim sKey            As String

    If RegOpenKeyEx(HKEY_CLASSES_ROOT, StrPtr("TypeLib"), 0, KEY_READ, hRoot) <> 0 Then
        Exit Function
    End If
    If LenB(sId) <> 0 Then
        pvFindRegistered = pvFindVersion(hRoot, sId, sWanted, vbNullString)
    Else
        Do While pvEnumKey(hRoot, lIndex, sKey) And LenB(pvFindRegistered) = 0
            pvFindRegistered = pvFindVersion(hRoot, sKey, vbNullString, sTitle)
            lIndex = lIndex + 1
        Loop
    End If
    Call RegCloseKey(hRoot)
End Function

Private Function pvFindVersion(ByVal hRoot As LongPtr, sId As String, sWanted As String, sTitle As String) As String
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
    If LenB(sWanted) <> 0 Then
        pvFindVersion = pvFindFile(hKey, sWanted)
    End If
    dblBest = -1
    Do While pvEnumKey(hKey, lIndex, sVersion) And LenB(pvFindVersion) = 0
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
        pvFindFile = pvReadValue(hKey, sLanguage & IIf(g_bX64, "\win64", "\win32"))
        If LenB(pvFindFile) = 0 Then
            pvFindFile = pvReadValue(hKey, sLanguage & IIf(g_bX64, "\win32", "\win64"))
        End If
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
        If lType = REG_EXPAND_SZ Then
            sText = String$(LNG_MAX_VALUE, 0)
            Call ExpandEnvironmentStrings(StrPtr(pvReadValue), StrPtr(sText), Len(sText))
            pvReadValue = Left$(sText, InStr(sText & vbNullChar, vbNullChar) - 1)
        End If
    End If
    Call RegCloseKey(hKey)
End Function

Private Function pvAddLibrary(ByVal pLibrary As ITypeLib) As Long
    Dim lIdx            As Long
    Dim sName           As String

    pLibrary.GetDocumentation -1, sName, 0, 0, 0
    For lIdx = 1 To m_lLibraries
        If m_aLibraries(lIdx).Library Is pLibrary Or m_aLibraries(lIdx).Name = sName Then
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
        Set .Library = pLibrary
        Set .Comp = pLibrary.GetTypeComp
    End With
    pvAddLibrary = m_lLibraries
End Function

'--- types

Private Function pvGetName(ByVal pInfo As ITypeInfo) As String
    Dim sName           As String

    pInfo.GetDocumentation -1, sName, 0, 0, 0
    pvGetName = sName
End Function

Private Sub pvGetAttributes(ByVal pInfo As ITypeInfo, uAttr As TYPEATTR)
    Dim lpAttr          As LongPtr

    lpAttr = pInfo.GetTypeAttr
    Call CopyMemory(VarPtr(uAttr), lpAttr, LenB(uAttr))
    pInfo.ReleaseTypeAttr lpAttr
End Sub

Private Function pvGetId(uAttr As TYPEATTR) As String
    pvGetId = String$(LNG_GUID_TEXT, 0)
    Call StringFromGUID2(VarPtr(uAttr.guid), StrPtr(pvGetId), Len(pvGetId) + 1)
End Function

'--- keeps the reference to the type
Private Function pvAddType(ByVal pInfo As ITypeInfo) As Long
    Dim sName           As String
    Dim pLibrary        As ITypeLib
    Dim lIndex          As Long
    Dim uType           As UcsLibraryType
    Dim uAttr           As TYPEATTR
    Dim lpAttr          As LongPtr
    Dim lIdx            As Long
    Dim lFlags          As Long
    Dim pInterface      As ITypeInfo

    If pInfo.GetContainingTypeLib(pLibrary, lIndex) = 0 Then
        sName = m_aLibraries(pvAddLibrary(pLibrary)).Name & "."
    End If
    sName = sName & pvGetName(pInfo)
    pvAddType = FindTypeByName(sName)
    If pvAddType <> 0 Then
        Exit Function
    End If
    uType.Name = sName
    uType.DataType = ucsTypNone
    ReDim uType.Members(1 To 1) As UcsLibraryMember
    pvGetAttributes pInfo, uAttr
    If pvGetId(uAttr) = STR_IID_IUNKNOWN Then
        If Not pvHasOpenMethods(pInfo) Then
            pvAddType = FindTypeByName(STR_IUNKNOWN)
            Exit Function
        End If
    End If
    Select Case uAttr.typekind
    Case TKIND_ENUM
        uType.DataType = ucsTypLong
    Case TKIND_RECORD
        uType.IsRecord = True
        Set uType.Info = pInfo
    Case TKIND_ALIAS
        '--- it has the types that the alias leads to
        lpAttr = pInfo.GetTypeAttr
        Call CopyMemory(VarPtr(uAttr), lpAttr, LenB(uAttr))
        uType.DataType = pvGetDataType(pInfo, uAttr.tdescAlias, sName)
        pInfo.ReleaseTypeAttr lpAttr
        If LenB(sName) <> 0 And uType.DataType = ucsTypObj Then
            pvAddType = FindTypeByName(sName)
            Exit Function
        End If
    Case TKIND_COCLASS
        If (uAttr.wTypeFlags And TYPEFLAG_FCANCREATE) <> 0 Then
            uType.ClassId = pvGetId(uAttr)
        End If
        For lIdx = 0 To uAttr.cImplTypes - 1
            lFlags = pInfo.GetImplTypeFlags(lIdx)
            Set pInterface = pvGetInterface(pInfo, lIdx)
            If (lFlags And IMPLTYPEFLAG_FSOURCE) = 0 Then
                If uType.Info Is Nothing Or (lFlags And IMPLTYPEFLAG_FDEFAULT) <> 0 Then
                    pvSetInterface uType, pInterface
                End If
            ElseIf uType.EventInfo Is Nothing Or (lFlags And IMPLTYPEFLAG_FDEFAULT) <> 0 Then
                Set uType.EventInfo = pInterface
            End If
        Next
        If Not uType.EventInfo Is Nothing Then
            pvGetAttributes uType.EventInfo, uAttr
            uType.EventId = pvGetId(uAttr)
        End If
    Case TKIND_INTERFACE, TKIND_DISPATCH
        If pvGetId(uAttr) = STR_IID_IDISPATCH And Not pvHasOpenMethods(pInfo) Then
            uType.DataType = ucsTypObj
        Else
            pvSetInterface uType, pInfo
        End If
    End Select
    m_lTypes = m_lTypes + 1
    If m_lTypes > UBound(m_aTypes) Then
        ReDim Preserve m_aTypes(1 To 2 * m_lTypes) As UcsLibraryType
    End If
    m_aTypes(m_lTypes) = uType
    pvAddType = m_lTypes
End Function

'--- another description of IDispatch, whose methods a program can call
Private Function pvHasOpenMethods(ByVal pInfo As ITypeInfo) As Boolean
    Dim uAttr           As TYPEATTR
    Dim lpDesc          As LongPtr
    Dim uDesc           As FUNCDESC

    pvGetAttributes pInfo, uAttr
    If uAttr.typekind = TKIND_INTERFACE And uAttr.cFuncs > 0 Then
        If pInfo.GetFuncDesc(0, lpDesc) = 0 Then
            Call CopyMemory(VarPtr(uDesc), lpDesc, LenB(uDesc))
            pvHasOpenMethods = ((uDesc.wFuncFlags And FUNCFLAG_FRESTRICTED) = 0)
            pInfo.ReleaseFuncDesc lpDesc
        End If
    End If
End Function

Private Function pvGetInterface(ByVal pInfo As ITypeInfo, ByVal lIndex As Long) As ITypeInfo
    Dim hReference      As Long
    Dim pInterface      As ITypeInfo

    If pInfo.GetRefTypeOfImplType(lIndex, hReference) = 0 Then
        If pInfo.GetRefTypeInfo(hReference, pInterface) = 0 Then
            Set pvGetInterface = pInterface
        End If
    End If
End Function

'--- calls go through IDispatch when the interface has it
Private Sub pvSetInterface(uType As UcsLibraryType, ByVal pInfo As ITypeInfo)
    Dim uAttr           As TYPEATTR

    pvGetAttributes pInfo, uAttr
    uType.InterfaceId = pvGetId(uAttr)
    If uAttr.typekind = TKIND_INTERFACE And (uAttr.wTypeFlags And TYPEFLAG_FDUAL) <> 0 Then
        '--- the other view of the same interface, as IDispatch sees it
        Set pInfo = pvGetInterface(pInfo, -1)
        pvGetAttributes pInfo, uAttr
    End If
    Set uType.Info = pInfo
    uType.IsObject = True
    uType.IsDirect = (uAttr.typekind = TKIND_INTERFACE)
    uType.IsOpen = (Not uType.IsDirect And (uAttr.wTypeFlags And TYPEFLAG_FNONEXTENSIBLE) = 0)
    uType.DataType = ucsTypObj
End Sub

'--- a union has a number of 32 bits in the place of an address
Private Function pvGetNumber(ByVal lpValue As LongPtr) As Long
    Call CopyMemory(VarPtr(pvGetNumber), VarPtr(lpValue), 4)
End Function

'--- the type of the program for a type of the library, sName is set for a class or an interface of a library
Private Function pvGetDataType(ByVal pInfo As ITypeInfo, uDesc As TYPEDESC, sName As String) As UcsDataTypeEnum
    Dim pOther          As ITypeInfo
    Dim lType           As Long

    sName = vbNullString
    Select Case uDesc.vt
    Case VT_PTR
        pvGetDataType = pvGetDataType(pInfo, pvReadType(uDesc.lptdesc), sName)
    Case VT_USERDEFINED
        pvGetDataType = ucsTypVar
        If pInfo.GetRefTypeInfo(pvGetNumber(uDesc.lptdesc), pOther) = 0 Then
            lType = pvAddType(pOther)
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
    Dim uAttr           As TYPEATTR
    Dim lIdx            As Long

    If m_aTypes(lType).MemberCount <> 0 Or m_aTypes(lType).Info Is Nothing Then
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
    ReDim uType.Members(1 To uAttr.cFuncs + 2 * uAttr.cVars + 1) As UcsLibraryMember
    For lIdx = 0 To uAttr.cFuncs - 1
        pvAddFunction uType, lIdx
    Next
    For lIdx = 0 To uAttr.cVars - 1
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
    Dim uDesc           As FUNCDESC
    Dim uMember         As UcsLibraryMember
    Dim aNames(0 To LNG_MAX_NAMES - 1) As String
    Dim lNames          As Long
    Dim lOptional       As Long
    Dim lIdx            As Long
    Dim uParam          As ELEMDESC

    If uType.Info.GetFuncDesc(lIndex, lpDesc) <> 0 Then
        Exit Sub
    End If
    Call CopyMemory(VarPtr(uDesc), lpDesc, LenB(uDesc))
    If (uDesc.wFuncFlags And FUNCFLAG_FRESTRICTED) = 0 Then
        uMember.Id = uDesc.memid
        uMember.Kind = uDesc.invkind
        Set uMember.Info = uType.Info
        uMember.Index = lIndex
        uMember.ParamCount = uDesc.cParams
        lNames = uType.Info.GetNames(uMember.Id, aNames(0), LNG_MAX_NAMES)
        uMember.Name = aNames(0)
        ReDim uMember.ParamNames(0 To uMember.ParamCount) As String
        ReDim uMember.ParamIsByRef(0 To uMember.ParamCount) As Boolean
        ReDim uMember.ParamTypes(0 To uMember.ParamCount) As UcsDataTypeEnum
        lOptional = uDesc.cParamsOpt
        If lOptional = LNG_PARAM_ARRAY Then
            uMember.HasParamArray = True
            lOptional = 1
        End If
        If uMember.Kind = ucsMbrLet Or uMember.Kind = ucsMbrSet Then
            '--- the value is not one of the arguments
            uMember.ParamCount = uMember.ParamCount - 1
            uParam = pvReadParam(uDesc, uMember.ParamCount)
            uMember.ValueType = pvGetValueType(uType.Info, uParam.tdesc)
        End If
        For lIdx = 0 To uMember.ParamCount - 1
            If lIdx + 1 < lNames Then
                uMember.ParamNames(lIdx) = aNames(lIdx + 1)
            End If
            uParam = pvReadParam(uDesc, lIdx)
            uMember.ParamIsByRef(lIdx) = pvIsReference(uType.Info, uParam.tdesc)
            uMember.ParamTypes(lIdx) = pvGetValueType(uType.Info, uParam.tdesc)
            If (uParam.wParamFlags And PARAMFLAG_FOPT) = 0 And lIdx < uDesc.cParams - lOptional Then
                uMember.RequiredCount = lIdx + 1
            End If
        Next
        If uMember.Kind = ucsMbrLet Or uMember.Kind = ucsMbrSet Then
            uMember.DataType = ucsTypVar
        Else
            uMember.DataType = pvGetDataType(uType.Info, uDesc.elemdescFunc.tdesc, uMember.TypeName)
        End If
        uType.MemberCount = uType.MemberCount + 1
        uType.Members(uType.MemberCount) = uMember
    End If
    uType.Info.ReleaseFuncDesc lpDesc
End Sub

'--- the type that VB6 gives to a Variant before the call. Variant when the object gets it as it is
Private Function pvGetValueType(ByVal pInfo As ITypeInfo, uDesc As TYPEDESC) As UcsDataTypeEnum
    Dim sName           As String

    pvGetValueType = ucsTypVar
    Select Case uDesc.vt
    Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDate, vbString, vbBoolean, vbByte
        pvGetValueType = pvGetDataType(pInfo, uDesc, sName)
    Case VT_USERDEFINED
        pvGetValueType = pvGetDataType(pInfo, uDesc, sName)
        If pvGetValueType <> ucsTypLong Then
            pvGetValueType = ucsTypVar
        End If
    End Select
End Function

Private Function pvReadType(ByVal lpDesc As LongPtr) As TYPEDESC
    Call CopyMemory(VarPtr(pvReadType), lpDesc, LenB(pvReadType))
End Function

Private Function pvReadParam(uDesc As FUNCDESC, ByVal lIndex As Long) As ELEMDESC
    Call CopyMemory(VarPtr(pvReadParam), uDesc.lprgelemdescParam + lIndex * LenB(pvReadParam), LenB(pvReadParam))
End Function

'--- those of an interface without IDispatch, then those of the ones it extends
Private Sub pvAddDirectMembers(uType As UcsLibraryType, ByVal pInfo As ITypeInfo)
    Dim uAttr           As TYPEATTR
    Dim lIdx            As Long

    '--- those of IUnknown and IDispatch are there too when the library shows them
    pvGetAttributes pInfo, uAttr
    ReDim Preserve uType.Members(1 To uType.MemberCount + uAttr.cFuncs + 1) As UcsLibraryMember
    For lIdx = 0 To uAttr.cFuncs - 1
        pvAddDirectFunction uType, pInfo, lIdx
    Next
    If uAttr.cImplTypes > 0 Then
        Set pInfo = pvGetInterface(pInfo, 0)
        If Not pInfo Is Nothing Then
            pvAddDirectMembers uType, pInfo
        End If
    End If
End Sub

Private Sub pvAddDirectFunction(uType As UcsLibraryType, ByVal pInfo As ITypeInfo, ByVal lIndex As Long)
    Dim lpDesc          As LongPtr
    Dim uDesc           As FUNCDESC
    Dim uMember         As UcsLibraryMember

    If pInfo.GetFuncDesc(lIndex, lpDesc) <> 0 Then
        Exit Sub
    End If
    Call CopyMemory(VarPtr(uDesc), lpDesc, LenB(uDesc))
    If (uDesc.wFuncFlags And FUNCFLAG_FRESTRICTED) = 0 Then
        pvReadDirectFunction pInfo, uDesc, uMember
        Set uMember.Info = pInfo
        uMember.Index = lIndex
        uType.MemberCount = uType.MemberCount + 1
        uType.Members(uType.MemberCount) = uMember
    End If
    pInfo.ReleaseFuncDesc lpDesc
End Sub

Private Sub pvReadDirectFunction(ByVal pInfo As ITypeInfo, uDesc As FUNCDESC, uMember As UcsLibraryMember)
    Dim lNames          As Long
    Dim aNames(0 To LNG_MAX_NAMES - 1) As String
    Dim lCount          As Long
    Dim uResult         As UcsLibraryParam
    Dim lDepth          As Long
    Dim uParam          As ELEMDESC
    Dim lIdx            As Long

    uMember.IsDirect = True
    uMember.Id = uDesc.memid
    uMember.Kind = uDesc.invkind
    uMember.Offset = (uDesc.oVft \ LenB(uDesc.lprgscode)) * GetPointerSize()
    lNames = pInfo.GetNames(uMember.Id, aNames(0), LNG_MAX_NAMES)
    uMember.Name = aNames(0)
    lCount = uDesc.cParams
    uMember.HasStatus = (uDesc.elemdescFunc.tdesc.vt = VT_HRESULT)
    If Not uMember.HasStatus Then
        pvResolveParam pInfo, uDesc.elemdescFunc.tdesc, uResult, lDepth
        pvSetValueType uResult, lDepth
        If uResult.IsKnown And uResult.DataType = ucsTypRec Then
            '--- the caller gives the address for it before the other arguments. A function of a DLL returns a small one
            uMember.HasResult = (uDesc.funckind <> FUNC_STATIC Or GetLibrarySize(FindTypeByName(uResult.TypeName)) > LNG_MAX_RESULT)
            uMember.IsResultFirst = uMember.HasResult
        End If
    End If
    If lCount > 0 And (uMember.HasStatus Or uDesc.elemdescFunc.tdesc.vt = VT_VOID) Then
        uParam = pvReadParam(uDesc, lCount - 1)
        If (uParam.wParamFlags And PARAMFLAG_FRETVAL) <> 0 Then
            lCount = lCount - 1
            uMember.HasResult = True
            pvResolveParam pInfo, uParam.tdesc, uResult, lDepth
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
        pvSetDirectParam pInfo, pvReadParam(uDesc, lIdx), uMember.Params(lIdx)
        If uDesc.cParamsOpt = LNG_PARAM_ARRAY And lIdx = lCount - 1 Then
            uMember.Params(lIdx).Flags = uMember.Params(lIdx).Flags Or ucsFlgParamArray
            uMember.HasParamArray = True
        End If
        uMember.ParamIsByRef(lIdx) = ((uMember.Params(lIdx).Flags And (ucsFlgByVal Or ucsFlgBuffer)) = 0)
        If (uMember.Params(lIdx).Flags And (ucsFlgOptional Or ucsFlgParamArray)) = 0 Then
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
End Sub

'--- what the parameter would be in a Declare
Private Sub pvSetDirectParam(ByVal pInfo As ITypeInfo, uDesc As ELEMDESC, uParam As UcsLibraryParam)
    Dim lDepth          As Long
    Dim uDefault        As PARAMDESCEX
    Dim vValue          As Variant

    pvResolveParam pInfo, uDesc.tdesc, uParam, lDepth
    If lDepth = 0 And uDesc.tdesc.vt = VT_VOID Then
        '--- the same as its address
        lDepth = 1
        uParam.IsKnown = False
    End If
    If lDepth = 1 And uParam.DataType = ucsTypStr And (uParam.Flags And ucsFlgBuffer) <> 0 Then
        If (uDesc.wParamFlags And PARAMFLAG_FOUT) <> 0 Then
            '--- the memory of the text belongs to nobody that is known here
            uParam.DataType = GetPointerType()
        End If
        uParam.Flags = 0
    ElseIf lDepth > 1 Or uParam.DimCount > 0 Or (lDepth > 0 And Not uParam.IsKnown) Then
        uParam.IsKnown = True
        uParam.DataType = GetPointerType()
        uParam.TypeName = vbNullString
        uParam.DimCount = 0
        uParam.Flags = ucsFlgAny Or ucsFlgByVal
    ElseIf lDepth = 0 And (uParam.DataType = ucsTypStr Or (uParam.Flags And ucsFlgArray) <> 0) Then
        uParam.Flags = uParam.Flags Or ucsFlgBuffer
    ElseIf lDepth = 0 Then
        uParam.Flags = ucsFlgByVal
        uParam.IsKnown = (uParam.IsKnown And uParam.DataType <> ucsTypRec)
    End If
    If (uDesc.wParamFlags And (PARAMFLAG_FIN Or PARAMFLAG_FOUT)) = PARAMFLAG_FOUT And uParam.Flags = 0 Then
        uParam.Flags = ucsFlgOutput
    End If
    If (uDesc.wParamFlags And (PARAMFLAG_FOPT Or PARAMFLAG_FHASDEFAULT)) <> 0 Then
        uParam.Flags = uParam.Flags Or ucsFlgOptional
    End If
    If (uDesc.wParamFlags And PARAMFLAG_FHASDEFAULT) <> 0 And uParam.DataType <> ucsTypObj Then
        Call VariantCopy(VarPtr(vValue), uDesc.lpparamdescex + VarPtr(uDefault.varDefaultValue) - VarPtr(uDefault))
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
        uParam.DataType = GetPointerType()
        uParam.TypeName = vbNullString
        uParam.DimCount = 0
        uParam.Flags = 0
    End If
End Sub

'--- finds the type behind addresses and other names. Depth is the number of addresses, one less for an object, which
'--- is an address itself. A text that is not a BSTR has ucsFlgBuffer
Private Sub pvResolveParam(ByVal pInfo As ITypeInfo, uDesc As TYPEDESC, uParam As UcsLibraryParam, lDepth As Long)
    Dim sName           As String

    uParam.IsKnown = True
    uParam.DataType = ucsTypLong
    Select Case uDesc.vt
    Case VT_PTR
        lDepth = lDepth + 1
        pvResolveParam pInfo, pvReadType(uDesc.lptdesc), uParam, lDepth
    Case VT_USERDEFINED
        pvResolveUserType pInfo, pvGetNumber(uDesc.lptdesc), uParam, lDepth
    Case VT_SAFEARRAY
        pvResolveElement pInfo, uDesc.lptdesc, uParam
    Case VT_CARRAY
        pvResolveElement pInfo, uDesc.lptdesc, uParam
        pvReadBounds uDesc.lptdesc, uParam
    Case VT_LPWSTR
        uParam.DataType = ucsTypStr
        uParam.Flags = ucsFlgBuffer
    Case vbDataObject
        uParam.DataType = ucsTypObj
        uParam.TypeName = STR_IUNKNOWN
    Case VT_I8, VT_UI8
        uParam.DataType = ucsTypCur
    Case VT_LPSTR, VT_INT_PTR, VT_UINT_PTR
        uParam.DataType = GetPointerType()
    Case VT_ERROR
        '--- four bytes too
    Case vbVariant
        uParam.DataType = ucsTypVar
    Case Else
        uParam.DataType = pvGetDataType(pInfo, uDesc, sName)
        If uParam.DataType = ucsTypVar Then
            uParam.IsKnown = False
        ElseIf uParam.DataType = ucsTypNone Then
            uParam.IsKnown = (lDepth = 0)
        End If
    End Select
End Sub

Private Sub pvResolveUserType(ByVal pInfo As ITypeInfo, ByVal hReference As Long, uParam As UcsLibraryParam, lDepth As Long)
    Dim pOther          As ITypeInfo
    Dim lpAttr          As LongPtr
    Dim uAttr           As TYPEATTR
    Dim lType           As Long

    uParam.IsKnown = False
    If pInfo.GetRefTypeInfo(hReference, pOther) <> 0 Then
        Exit Sub
    End If
    lpAttr = pOther.GetTypeAttr
    Call CopyMemory(VarPtr(uAttr), lpAttr, LenB(uAttr))
    Select Case uAttr.typekind
    Case TKIND_ENUM
        uParam.IsKnown = True
    Case TKIND_ALIAS
        pvResolveParam pOther, uAttr.tdescAlias, uParam, lDepth
        If pvGetName(pOther) = STR_LONG_PTR Then
            uParam.DataType = GetPointerType()
        End If
    Case TKIND_RECORD
        uParam.IsKnown = True
        uParam.DataType = ucsTypRec
        uParam.TypeName = m_aTypes(pvAddType(pOther)).Name
    Case TKIND_INTERFACE, TKIND_DISPATCH, TKIND_COCLASS
        lDepth = lDepth - 1
        uParam.IsKnown = (lDepth >= 0)
        uParam.DataType = ucsTypObj
        lType = pvAddType(pOther)
        If m_aTypes(lType).IsObject Then
            uParam.TypeName = m_aTypes(lType).Name
        End If
    End Select
    '--- it has the types that the alias leads to
    pOther.ReleaseTypeAttr lpAttr
End Sub

'--- the type of the elements of an array becomes that of the parameter
Private Sub pvResolveElement(ByVal pInfo As ITypeInfo, ByVal lpElement As LongPtr, uParam As UcsLibraryParam)
    Dim uElement        As UcsLibraryParam
    Dim lDepth          As Long

    pvResolveParam pInfo, pvReadType(lpElement), uElement, lDepth
    pvSetValueType uElement, lDepth
    uParam.IsKnown = (uElement.IsKnown And uElement.DataType <> ucsTypNone And (uElement.Flags And ucsFlgArray) = 0)
    uParam.DataType = uElement.DataType
    uParam.TypeName = uElement.TypeName
    uParam.Flags = ucsFlgArray
End Sub

Private Sub pvReadBounds(ByVal lpArray As LongPtr, uParam As UcsLibraryParam)
    Dim uArray          As ARRAYDESC
    Dim lIdx            As Long
    Dim lpBound         As LongPtr

    Call CopyMemory(VarPtr(uArray), lpArray, LenB(uArray))
    uParam.DimCount = uArray.cDims
    lpBound = lpArray + VarPtr(uArray.rgbounds) - VarPtr(uArray)
    ReDim uParam.Bounds(0 To 2 * uParam.DimCount + 1) As Long
    For lIdx = uParam.DimCount - 1 To 0 Step -1
        '--- the last dimension of C is the first one here
        Call CopyMemory(VarPtr(uArray.rgbounds), lpBound, LenB(uArray.rgbounds))
        uParam.Bounds(2 * lIdx) = uArray.rgbounds.lLbound
        uParam.Bounds(2 * lIdx + 1) = uArray.rgbounds.lLbound + uArray.rgbounds.cElements - 1
        lpBound = lpBound + LenB(uArray.rgbounds)
    Next
End Sub

'--- True for the address of a variable, but not for an object, which is an address itself
Private Function pvIsReference(ByVal pInfo As ITypeInfo, uDesc As TYPEDESC) As Boolean
    Dim uNext           As TYPEDESC
    Dim sName           As String

    If uDesc.vt = VT_PTR Then
        uNext = pvReadType(uDesc.lptdesc)
        pvIsReference = True
        If uNext.vt = VT_USERDEFINED Then
            pvIsReference = (pvGetDataType(pInfo, uNext, sName) <> ucsTypObj)
        End If
    End If
End Function

'--- a property without parameters
Private Sub pvAddVariable(uType As UcsLibraryType, ByVal lIndex As Long)
    Dim lpDesc          As LongPtr
    Dim uDesc           As VARDESC
    Dim uMember         As UcsLibraryMember
    Dim sName           As String

    If uType.Info.GetVarDesc(lIndex, lpDesc) <> 0 Then
        Exit Sub
    End If
    Call CopyMemory(VarPtr(uDesc), lpDesc, LenB(uDesc))
    uMember.Id = uDesc.memid
    uMember.Kind = ucsMbrGet
    Set uMember.Info = uType.Info
    uMember.Index = -1 - lIndex
    uType.Info.GetNames uMember.Id, sName, 1
    uMember.Name = sName
    ReDim uMember.ParamNames(0 To 0) As String
    ReDim uMember.ParamIsByRef(0 To 0) As Boolean
    uMember.ValueType = ucsTypVar
    uMember.DataType = pvGetDataType(uType.Info, uDesc.elemdescVar.tdesc, uMember.TypeName)
    uType.MemberCount = uType.MemberCount + 1
    uType.Members(uType.MemberCount) = uMember
    If (uDesc.wVarFlags And VARFLAG_FREADONLY) = 0 Then
        uMember.Kind = ucsMbrLet Or ucsMbrSet
        uType.MemberCount = uType.MemberCount + 1
        uType.Members(uType.MemberCount) = uMember
    End If
    uType.Info.ReleaseVarDesc lpDesc
End Sub
