Attribute VB_Name = "mdTypeLibWriter"
'=========================================================================
'
' VeryBasic
'
' Type library with the classes of a DLL, so that other languages can use
' them early bound
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Const SYS_WIN32                     As Long = 1
'--- kinds of types and their flags
Private Const TKIND_INTERFACE               As Long = 3
Private Const TKIND_COCLASS                 As Long = 5
Private Const TYPEFLAG_FCANCREATE           As Long = 2
Private Const TYPEFLAG_FHIDDEN              As Long = &H10
Private Const TYPEFLAG_FDUAL                As Long = &H40
Private Const TYPEFLAG_FNONEXTENSIBLE       As Long = &H80
Private Const TYPEFLAG_FOLEAUTOMATION       As Long = &H100
Private Const TYPEFLAG_FDISPATCHABLE        As Long = &H1000
Private Const IMPLTYPEFLAG_FDEFAULT         As Long = 1
'--- functions and parameters
Private Const FUNC_PUREVIRTUAL              As Long = 1
Private Const CC_STDCALL                    As Long = 4
Private Const FUNCFLAG_FHIDDEN              As Long = &H40
Private Const PARAMFLAG_FIN                 As Long = 1
Private Const PARAMFLAG_FOUT                As Long = 2
Private Const PARAMFLAG_FRETVAL             As Long = 8
Private Const PARAMFLAG_FOPT                As Long = &H10
Private Const PARAMFLAG_FHASDEFAULT         As Long = &H20
'--- types of values
Private Const VT_UNKNOWN                    As Long = 13
Private Const VT_HRESULT                    As Long = 25
Private Const VT_PTR                        As Long = 26
Private Const VT_SAFEARRAY                  As Long = 27
Private Const VT_USERDEFINED                As Long = 29
'--- for LoadTypeLibEx
Private Const REGKIND_NONE                  As Long = 2
'--- places in the table of ICreateTypeLib and ITypeLib
Private Const IDX_CREATE_TYPE_INFO          As Long = 3
Private Const IDX_SET_LIBRARY_NAME          As Long = 4
Private Const IDX_SET_LIBRARY_VERSION       As Long = 5
Private Const IDX_SET_LIBRARY_GUID          As Long = 6
Private Const IDX_GET_TYPE_INFO_OF_GUID     As Long = 6
Private Const IDX_SET_LIBRARY_TEXT          As Long = 7
Private Const IDX_SET_LCID                  As Long = 10
Private Const IDX_SAVE_ALL_CHANGES          As Long = 12
'--- places in the table of ICreateTypeInfo
Private Const IDX_SET_GUID                  As Long = 3
Private Const IDX_SET_TYPE_FLAGS            As Long = 4
Private Const IDX_SET_VERSION               As Long = 7
Private Const IDX_ADD_REF_TYPE_INFO         As Long = 8
Private Const IDX_ADD_FUNC_DESC             As Long = 9
Private Const IDX_ADD_IMPL_TYPE             As Long = 10
Private Const IDX_SET_IMPL_TYPE_FLAGS       As Long = 11
Private Const IDX_SET_FUNC_AND_PARAM_NAMES  As Long = 15
Private Const IDX_LAY_OUT                   As Long = 25

Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, ByVal pclsid As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)
Private Declare Function CreateTypeLib2 Lib "oleaut32" (ByVal syskind As Long, ByVal szFile As LongPtr, lpTypeLib As LongPtr) As Long
Private Declare Function LoadTypeLibEx Lib "oleaut32" (ByVal szFile As LongPtr, ByVal regkind As Long, lpTypeLib As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_IID_IDISPATCH         As String = "{00020400-0000-0000-C000-000000000046}"
Private Const STR_IID_ITYPEINFO         As String = "{00020401-0000-0000-C000-000000000046}"
Private Const STR_STANDARD_LIBRARY      As String = "stdole2.tlb"
Private Const STR_RESULT_NAME           As String = "RetVal"
Private Const LNG_DISPATCH_METHODS      As Long = 7
Private Const LNG_ENUMERATOR_ID         As Long = -4
Private Const LNG_PARAM_ARRAY           As Long = -65536
Private Const LNG_DEFAULT_SIZE          As Long = 24
Private Const LNG_VARIANT_SIZE          As Long = 16

Private Enum UcsFuncPartEnum
    ucsFprId = 0
    ucsFprParams = 2
    ucsFprKind = 3
    ucsFprInvokeKind = 4
    ucsFprCall = 5
    ucsFprCounts = 6
    ucsFprPlace = 7
    ucsFprResultKind = 9
    ucsFprFlags = 12
End Enum

Private Enum UcsParamPartEnum
    ucsPprPointer = 0
    ucsPprKind = 1
    ucsPprDefault = 2
    ucsPprFlags = 3
    ucsPprSize = 4
End Enum

Private m_uPackage                  As UcsPackage
'--- by the number of the shared class: ICreateTypeInfo and ITypeInfo of its interface
Private m_aInterfaces()             As Long
Private m_aTypeInfos()              As Long
Private m_lpDispatch                As LongPtr
Private m_hResult                   As Long
'--- parts of the description of one function, they have to stay in place until it is added
Private m_aParts(0 To 1023)         As Long
Private m_lParts                    As Long

'=========================================================================
' Functions
'=========================================================================

'--- the result is an HRESULT
Public Function SaveTypeLibrary(uPackage As UcsPackage, sFile As String) As Long
    Dim lpLibrary       As LongPtr
    Dim lpStandard      As LongPtr
    Dim aId(0 To 3)     As Long
    Dim lIdx            As Long

    m_uPackage = uPackage
    m_hResult = 0
    pvCheck CreateTypeLib2(SYS_WIN32, StrPtr(sFile), lpLibrary)
    pvCheck LoadTypeLibEx(StrPtr(STR_STANDARD_LIBRARY), REGKIND_NONE, lpStandard)
    If m_hResult = 0 Then
        Call CLSIDFromString(StrPtr(STR_IID_IDISPATCH), VarPtr(aId(0)))
        pvCheck CallInterface(lpStandard, IDX_GET_TYPE_INFO_OF_GUID, VarPtr(aId(0)), VarPtr(m_lpDispatch))
        Call CLSIDFromString(StrPtr(uPackage.LibraryId), VarPtr(aId(0)))
        pvCheck CallInterface(lpLibrary, IDX_SET_LIBRARY_GUID, VarPtr(aId(0)))
        pvCheck CallInterface(lpLibrary, IDX_SET_LIBRARY_NAME, StrPtr(uPackage.LibraryName))
        pvCheck CallInterface(lpLibrary, IDX_SET_LIBRARY_VERSION, 1, 0)
        pvCheck CallInterface(lpLibrary, IDX_SET_LIBRARY_TEXT, StrPtr(uPackage.Title))
        pvCheck CallInterface(lpLibrary, IDX_SET_LCID, 0)
        ReDim m_aInterfaces(0 To uPackage.ClassCount) As Long
        ReDim m_aTypeInfos(0 To uPackage.ClassCount) As Long
        '--- all interfaces first, because they can use each other
        For lIdx = 1 To uPackage.ClassCount
            pvCreateInterface lpLibrary, lIdx
        Next
        For lIdx = 1 To uPackage.ClassCount
            pvAddMethods lIdx
        Next
        For lIdx = 1 To uPackage.ClassCount
            pvCreateClass lpLibrary, lIdx
        Next
        pvCheck CallInterface(lpLibrary, IDX_SAVE_ALL_CHANGES)
        For lIdx = 1 To uPackage.ClassCount
            pvRelease m_aTypeInfos(lIdx)
            pvRelease m_aInterfaces(lIdx)
        Next
        pvRelease m_lpDispatch
    End If
    pvRelease lpStandard
    pvRelease lpLibrary
    SaveTypeLibrary = m_hResult
End Function

'--- keeps the first error
Private Sub pvCheck(ByVal hResult As Long)
    If m_hResult = 0 And hResult < 0 Then
        m_hResult = hResult
    End If
End Sub

Private Sub pvRelease(ByVal lpObject As LongPtr)
    If lpObject <> 0 Then
        CallInterface lpObject, IDX_RELEASE
    End If
End Sub

Private Sub pvSetGuid(ByVal lpInfo As LongPtr, sGuid As String)
    Dim aId(0 To 3)     As Long

    pvCheck CLSIDFromString(StrPtr(sGuid), VarPtr(aId(0)))
    pvCheck CallInterface(lpInfo, IDX_SET_GUID, VarPtr(aId(0)))
End Sub

Private Function pvCreateType(ByVal lpLibrary As LongPtr, sName As String, ByVal lKind As Long, sGuid As String, ByVal lFlags As Long) As LongPtr
    Dim lpInfo          As LongPtr

    If m_hResult = 0 Then
        pvCheck CallInterface(lpLibrary, IDX_CREATE_TYPE_INFO, StrPtr(sName), lKind, VarPtr(lpInfo))
    End If
    If m_hResult = 0 Then
        pvSetGuid lpInfo, sGuid
        pvCheck CallInterface(lpInfo, IDX_SET_VERSION, 1, 0)
        pvCheck CallInterface(lpInfo, IDX_SET_TYPE_FLAGS, lFlags)
    End If
    pvCreateType = lpInfo
End Function

'--- the number of another type inside this one
Private Function pvAddReference(ByVal lpInfo As LongPtr, ByVal lpOther As LongPtr) As Long
    Dim hReference      As Long

    pvCheck CallInterface(lpInfo, IDX_ADD_REF_TYPE_INFO, lpOther, VarPtr(hReference))
    pvAddReference = hReference
End Function

Private Sub pvCreateInterface(ByVal lpLibrary As LongPtr, ByVal lClass As Long)
    m_aInterfaces(lClass) = pvCreateType(lpLibrary, "_" & m_uPackage.Classes(lClass).Name, TKIND_INTERFACE, m_uPackage.Classes(lClass).InterfaceId, TYPEFLAG_FHIDDEN Or TYPEFLAG_FDUAL Or TYPEFLAG_FNONEXTENSIBLE Or TYPEFLAG_FOLEAUTOMATION Or TYPEFLAG_FDISPATCHABLE)
    If m_hResult = 0 Then
        pvCheck CallInterface(m_aInterfaces(lClass), IDX_ADD_IMPL_TYPE, 0, pvAddReference(m_aInterfaces(lClass), m_lpDispatch))
        m_aTypeInfos(lClass) = QueryObject(m_aInterfaces(lClass), STR_IID_ITYPEINFO)
    End If
End Sub

Private Sub pvCreateClass(ByVal lpLibrary As LongPtr, ByVal lClass As Long)
    Dim lpInfo          As LongPtr

    lpInfo = pvCreateType(lpLibrary, m_uPackage.Classes(lClass).Name, TKIND_COCLASS, m_uPackage.Classes(lClass).ClassId, IIf(m_uPackage.Classes(lClass).IsCreatable, TYPEFLAG_FCANCREATE, 0))
    If m_hResult = 0 Then
        pvCheck CallInterface(lpInfo, IDX_ADD_IMPL_TYPE, 0, pvAddReference(lpInfo, m_aTypeInfos(lClass)))
        pvCheck CallInterface(lpInfo, IDX_SET_IMPL_TYPE_FLAGS, 0, IMPLTYPEFLAG_FDEFAULT)
        pvCheck CallInterface(lpInfo, IDX_LAY_OUT)
    End If
    pvRelease lpInfo
End Sub

Private Sub pvAddMethods(ByVal lClass As Long)
    Dim lIdx            As Long

    If m_hResult = 0 Then
        With m_uPackage.Classes(lClass)
            For lIdx = 0 To .MemberCount - 1
                pvAddMethod lClass, lIdx
            Next
        End With
        pvCheck CallInterface(m_aInterfaces(lClass), IDX_LAY_OUT)
    End If
End Sub

'--- fills FUNCDESC. Each parameter is an ELEMDESC of four places
Private Sub pvAddMethod(ByVal lClass As Long, ByVal lSlot As Long)
    Dim lMember         As Long
    Dim eKind           As UcsMemberEnum
    Dim uProcedure      As UcsProcedure
    Dim eResult         As UcsDataTypeEnum
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim aParams()       As Long
    Dim aNames()        As String
    Dim aPointers()     As Long
    Dim aDefaults()     As Variant
    Dim lFlags          As Long
    Dim lType           As Long
    Dim lOptional       As Long
    Dim aFunction(0 To ucsFprFlags) As Long

    lMember = m_uPackage.Classes(lClass).Members(lSlot)
    eKind = m_uPackage.Classes(lClass).Kinds(lSlot)
    GetSharedMember m_uPackage, lClass, lSlot, uProcedure
    m_lParts = 0
    lCount = uProcedure.ParamCount
    eResult = GetResultType(uProcedure)
    ReDim aParams(0 To ucsPprSize * (lCount + 1) - 1) As Long
    ReDim aNames(0 To lCount) As String
    ReDim aPointers(0 To lCount) As Long
    ReDim aDefaults(0 To lCount) As Variant
    aNames(0) = uProcedure.Name
    aPointers(0) = StrPtr(aNames(0))
    For lIdx = 0 To lCount - 1
        With uProcedure.Locals(lIdx)
            aNames(lIdx + 1) = .Name
            aPointers(lIdx + 1) = StrPtr(aNames(lIdx + 1))
            lType = pvAddTypePart(lClass, .DataType)
            lFlags = PARAMFLAG_FIN
            If .IsByRef Then
                lType = pvAddPart(VT_PTR, VarPtr(m_aParts(lType)))
                lFlags = PARAMFLAG_FIN Or PARAMFLAG_FOUT
            End If
            If .IsOptional Then
                lFlags = lFlags Or PARAMFLAG_FOPT
                If .DataType <> ucsTypVar Or Not IsEmpty(.Value) Then
                    lFlags = lFlags Or PARAMFLAG_FHASDEFAULT
                    aParams(ucsPprSize * lIdx + ucsPprDefault) = pvAddDefault(.DataType, .Value, aDefaults(lIdx))
                End If
            End If
            If .IsParamArray Then
                lOptional = LNG_PARAM_ARRAY
            End If
        End With
        aParams(ucsPprSize * lIdx + ucsPprPointer) = m_aParts(lType)
        aParams(ucsPprSize * lIdx + ucsPprKind) = m_aParts(lType + 1)
        aParams(ucsPprSize * lIdx + ucsPprFlags) = lFlags
    Next
    If eResult <> ucsTypNone Then
        If lMember = LNG_ENUMERATOR_ID Then
            lType = pvAddPart(VT_UNKNOWN, 0)
        Else
            lType = pvAddTypePart(lClass, eResult)
        End If
        ReDim Preserve aNames(0 To lCount + 1) As String
        ReDim Preserve aPointers(0 To lCount + 1) As Long
        aNames(lCount + 1) = STR_RESULT_NAME
        aPointers(lCount + 1) = StrPtr(aNames(lCount + 1))
        aParams(ucsPprSize * lCount + ucsPprPointer) = VarPtr(m_aParts(lType))
        aParams(ucsPprSize * lCount + ucsPprKind) = VT_PTR
        aParams(ucsPprSize * lCount + ucsPprFlags) = PARAMFLAG_FOUT Or PARAMFLAG_FRETVAL
        lCount = lCount + 1
    End If
    aFunction(ucsFprId) = lMember
    aFunction(ucsFprParams) = VarPtr(aParams(0))
    aFunction(ucsFprKind) = FUNC_PUREVIRTUAL
    aFunction(ucsFprInvokeKind) = eKind
    aFunction(ucsFprCall) = CC_STDCALL
    aFunction(ucsFprCounts) = lCount Or lOptional
    aFunction(ucsFprPlace) = (LNG_DISPATCH_METHODS + lSlot) * 4
    aFunction(ucsFprResultKind) = VT_HRESULT
    aFunction(ucsFprFlags) = IIf(lMember = LNG_ENUMERATOR_ID, FUNCFLAG_FHIDDEN, 0)
    pvCheck CallInterface(m_aInterfaces(lClass), IDX_ADD_FUNC_DESC, lSlot, VarPtr(aFunction(0)))
    '--- everything needs a name, only the value of a property that is written cannot have one
    If eKind <> ucsMbrLet And eKind <> ucsMbrSet Then
        lCount = lCount + 1
    End If
    pvCheck CallInterface(m_aInterfaces(lClass), IDX_SET_FUNC_AND_PARAM_NAMES, lSlot, VarPtr(aPointers(0)), lCount)
End Sub

'--- a TYPEDESC, the result is its place in m_aParts
Private Function pvAddPart(ByVal lKind As Long, ByVal lTarget As Long) As Long
    pvAddPart = m_lParts
    m_aParts(m_lParts) = lTarget
    m_aParts(m_lParts + 1) = lKind
    m_lParts = m_lParts + 2
End Function

Private Function pvAddTypePart(ByVal lClass As Long, ByVal eType As UcsDataTypeEnum) As Long
    Dim lShared         As Long

    If GetSlotType(m_uPackage.Program.Types, eType) = ucsTypArr Then
        pvAddTypePart = pvAddPart(VT_SAFEARRAY, VarPtr(m_aParts(pvAddTypePart(lClass, m_uPackage.Program.Types(eType).ElementType))))
        Exit Function
    End If
    lShared = FindSharedClass(m_uPackage, eType)
    If lShared > 0 Then
        pvAddTypePart = pvAddPart(VT_PTR, VarPtr(m_aParts(pvAddPart(VT_USERDEFINED, pvAddReference(m_aInterfaces(lClass), m_aTypeInfos(lShared))))))
    Else
        pvAddTypePart = pvAddPart(GetVariantKind(GetSlotType(m_uPackage.Program.Types, eType)), 0)
    End If
End Function

'--- PARAMDESCEX: its size, then a Variant from the third place on. Value keeps a text until the method is added
Private Function pvAddDefault(ByVal eType As UcsDataTypeEnum, vDefault As Variant, vValue As Variant) As LongPtr
    Select Case GetSlotType(m_uPackage.Program.Types, eType)
    Case ucsTypBool
        vValue = CBool(vDefault)
    Case ucsTypByte
        vValue = CByte(vDefault)
    Case ucsTypInt
        vValue = CInt(vDefault)
    Case ucsTypLong
        vValue = CLng(vDefault)
    Case ucsTypSng
        vValue = CSng(vDefault)
    Case ucsTypDbl
        vValue = CDbl(vDefault)
    Case ucsTypCur
        vValue = CCur(vDefault)
    Case ucsTypDate
        vValue = CDate(vDefault)
    Case ucsTypStr
        vValue = CStr(vDefault)
    Case ucsTypVar
        vValue = vDefault
    Case Else
        Set vValue = Nothing
    End Select
    pvAddDefault = VarPtr(m_aParts(m_lParts))
    m_aParts(m_lParts) = LNG_DEFAULT_SIZE
    Call CopyMemory(VarPtr(m_aParts(m_lParts + 2)), VarPtr(vValue), LNG_VARIANT_SIZE)
    m_lParts = m_lParts + LNG_DEFAULT_SIZE \ 4
End Function
