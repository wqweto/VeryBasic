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

'--- types of values
Private Const VT_UNKNOWN                    As Long = 13
Private Const VT_HRESULT                    As Long = 25
Private Const VT_PTR                        As Long = 26
Private Const VT_SAFEARRAY                  As Long = 27
Private Const VT_USERDEFINED                As Long = 29
'--- calling convention
Private Const CC_STDCALL                    As Long = 4

Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, uId As UUID) As Long
Private Declare Function CreateTypeLib2 Lib "oleaut32" (ByVal eSysKind As SYSKIND, ByVal szFile As LongPtr, pLibrary As ICreateTypeLib) As Long
Private Declare Function LoadTypeLibEx Lib "oleaut32" (ByVal szFile As LongPtr, ByVal eRegKind As REGKIND, pLibrary As ITypeLib) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_IID_IDISPATCH         As String = "{00020400-0000-0000-C000-000000000046}"
Private Const STR_STANDARD_LIBRARY      As String = "stdole2.tlb"
Private Const STR_RESULT_NAME           As String = "RetVal"
Private Const LNG_DISPATCH_METHODS      As Long = 7
Private Const LNG_PARAM_ARRAY           As Long = -1
Private Const LNG_MAX_PARTS             As Long = 511

Private m_uPackage                  As UcsPackage
'--- by the number of the shared class
Private m_aInterfaces()             As ICreateTypeInfo
Private m_pDispatch                 As ITypeInfo
'--- parts of the description of one function, they have to stay in place until it is added
Private m_aParts(0 To LNG_MAX_PARTS) As TYPEDESC
Private m_lParts                    As Long

'=========================================================================
' Functions
'=========================================================================

'--- the result is an HRESULT
Public Function SaveTypeLibrary(uPackage As UcsPackage, sFile As String) As Long
    Dim pLibrary        As ICreateTypeLib
    Dim pStandard       As ITypeLib
    Dim lIdx            As Long

    On Error GoTo EH
    m_uPackage = uPackage
    SaveTypeLibrary = CreateTypeLib2(IIf(g_bX64, SYS_WIN64, SYS_WIN32), StrPtr(sFile), pLibrary)
    If SaveTypeLibrary = 0 Then
        SaveTypeLibrary = LoadTypeLibEx(StrPtr(STR_STANDARD_LIBRARY), REGKIND_NONE, pStandard)
    End If
    If SaveTypeLibrary <> 0 Then
        GoTo QH
    End If
    Set m_pDispatch = pStandard.GetTypeInfoOfGuid(pvGetId(STR_IID_IDISPATCH))
    pLibrary.SetGuid pvGetId(uPackage.LibraryId)
    pLibrary.SetName uPackage.LibraryName
    pLibrary.SetVersion 1, 0
    pLibrary.SetDocString uPackage.Title
    pLibrary.SetLcid 0
    ReDim m_aInterfaces(0 To uPackage.ClassCount) As ICreateTypeInfo
    '--- all interfaces first, because they can use each other
    For lIdx = 1 To uPackage.ClassCount
        pvCreateInterface pLibrary, lIdx
    Next
    For lIdx = 1 To uPackage.ClassCount
        pvAddMethods lIdx
    Next
    For lIdx = 1 To uPackage.ClassCount
        pvCreateClass pLibrary, lIdx
    Next
    pLibrary.SaveAllChanges
QH:
    Erase m_aInterfaces
    Set m_pDispatch = Nothing
    Exit Function
EH:
    SaveTypeLibrary = Err.Number
    Resume QH
End Function

Private Function pvGetId(sGuid As String) As UUID
    Call CLSIDFromString(StrPtr(sGuid), pvGetId)
End Function

Private Function pvCreateType(ByVal pLibrary As ICreateTypeLib, sName As String, ByVal eKind As TYPEKIND, sGuid As String, ByVal eFlags As TYPEFLAGS) As ICreateTypeInfo
    Set pvCreateType = pLibrary.CreateTypeInfo(sName, eKind)
    pvCreateType.SetGuid pvGetId(sGuid)
    pvCreateType.SetVersion 1, 0
    pvCreateType.SetTypeFlags eFlags
End Function

'--- the types that are being created can be read too
Private Function pvGetTypeInfo(ByVal lClass As Long) As ITypeInfo
    Set pvGetTypeInfo = m_aInterfaces(lClass)
End Function

Private Sub pvCreateInterface(ByVal pLibrary As ICreateTypeLib, ByVal lClass As Long)
    Dim pInfo           As ICreateTypeInfo

    With m_uPackage.Classes(lClass)
        Set pInfo = pvCreateType(pLibrary, "_" & .Name, TKIND_INTERFACE, .InterfaceId, TYPEFLAG_FHIDDEN Or TYPEFLAG_FDUAL Or TYPEFLAG_FNONEXTENSIBLE Or TYPEFLAG_FOLEAUTOMATION Or TYPEFLAG_FDISPATCHABLE)
    End With
    pInfo.AddImplType 0, pInfo.AddRefTypeInfo(m_pDispatch)
    Set m_aInterfaces(lClass) = pInfo
End Sub

Private Sub pvCreateClass(ByVal pLibrary As ICreateTypeLib, ByVal lClass As Long)
    Dim pInfo           As ICreateTypeInfo

    With m_uPackage.Classes(lClass)
        Set pInfo = pvCreateType(pLibrary, .Name, TKIND_COCLASS, .ClassId, IIf(.IsCreatable, TYPEFLAG_FCANCREATE, 0))
    End With
    pInfo.AddImplType 0, pInfo.AddRefTypeInfo(pvGetTypeInfo(lClass))
    pInfo.SetImplTypeFlags 0, IMPLTYPEFLAG_FDEFAULT
    pInfo.LayOut
End Sub

Private Sub pvAddMethods(ByVal lClass As Long)
    Dim lIdx            As Long

    For lIdx = 0 To m_uPackage.Classes(lClass).MemberCount - 1
        pvAddMethod lClass, lIdx
    Next
    m_aInterfaces(lClass).LayOut
End Sub

Private Sub pvAddMethod(ByVal lClass As Long, ByVal lSlot As Long)
    Dim lMember         As Long
    Dim eKind           As UcsMemberEnum
    Dim uProcedure      As UcsProcedure
    Dim lCount          As Long
    Dim eResult         As UcsDataTypeEnum
    Dim aParams()       As ELEMDESC
    Dim aNames()        As String
    Dim aPointers()     As LongPtr
    Dim aDefaults()     As PARAMDESCEX
    Dim lIdx            As Long
    Dim lType           As Long
    Dim lFlags          As Long
    Dim lOptional       As Long
    Dim uFunction       As FUNCDESC

    lMember = m_uPackage.Classes(lClass).Members(lSlot)
    eKind = m_uPackage.Classes(lClass).Kinds(lSlot)
    GetSharedMember m_uPackage, lClass, lSlot, uProcedure
    m_lParts = 0
    lCount = uProcedure.ParamCount
    eResult = GetResultType(uProcedure)
    ReDim aParams(0 To lCount) As ELEMDESC
    ReDim aNames(0 To lCount + 1) As String
    ReDim aPointers(0 To lCount + 1) As LongPtr
    ReDim aDefaults(0 To lCount) As PARAMDESCEX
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
                    pvSetDefault .DataType, .Value, aDefaults(lIdx).varDefaultValue
                    aDefaults(lIdx).cBytes = LenB(aDefaults(lIdx))
                    aParams(lIdx).lpparamdescex = VarPtr(aDefaults(lIdx))
                End If
            End If
            If .IsParamArray Then
                lOptional = LNG_PARAM_ARRAY
            End If
        End With
        aParams(lIdx).tdesc = m_aParts(lType)
        aParams(lIdx).wParamFlags = lFlags
    Next
    If eResult <> ucsTypNone Then
        If lMember = DISPID_NEWENUM Then
            lType = pvAddPart(VT_UNKNOWN, 0)
        Else
            lType = pvAddTypePart(lClass, eResult)
        End If
        aNames(lCount + 1) = STR_RESULT_NAME
        aPointers(lCount + 1) = StrPtr(aNames(lCount + 1))
        aParams(lCount).tdesc.lptdesc = VarPtr(m_aParts(lType))
        aParams(lCount).tdesc.vt = VT_PTR
        aParams(lCount).wParamFlags = PARAMFLAG_FOUT Or PARAMFLAG_FRETVAL
        lCount = lCount + 1
    End If
    uFunction.memid = lMember
    uFunction.lprgelemdescParam = VarPtr(aParams(0))
    uFunction.funckind = FUNC_PUREVIRTUAL
    uFunction.invkind = eKind
    uFunction.callconv = CC_STDCALL
    uFunction.cParams = lCount
    uFunction.cParamsOpt = lOptional
    uFunction.oVft = (LNG_DISPATCH_METHODS + lSlot) * GetPointerSize()
    uFunction.elemdescFunc.tdesc.vt = VT_HRESULT
    uFunction.wFuncFlags = IIf(lMember = DISPID_NEWENUM, FUNCFLAG_FHIDDEN, 0)
    m_aInterfaces(lClass).AddFuncDesc lSlot, uFunction
    '--- everything needs a name, only the value of a property that is written cannot have one
    If eKind <> ucsMbrLet And eKind <> ucsMbrSet Then
        lCount = lCount + 1
    End If
    m_aInterfaces(lClass).SetFuncAndParamNames lSlot, aPointers(0), lCount
End Sub

'--- a TYPEDESC, the result is its place in m_aParts
Private Function pvAddPart(ByVal lKind As Long, ByVal lTarget As LongPtr) As Long
    pvAddPart = m_lParts
    m_aParts(m_lParts).lptdesc = lTarget
    m_aParts(m_lParts).vt = lKind
    m_lParts = m_lParts + 1
End Function

Private Function pvAddTypePart(ByVal lClass As Long, ByVal eType As UcsDataTypeEnum) As Long
    Dim lShared         As Long

    If GetSlotType(m_uPackage.Program.Types, eType) = ucsTypArr Then
        pvAddTypePart = pvAddPart(VT_SAFEARRAY, VarPtr(m_aParts(pvAddTypePart(lClass, m_uPackage.Program.Types(eType).ElementType))))
        Exit Function
    End If
    lShared = FindSharedClass(m_uPackage, eType)
    If lShared > 0 Then
        pvAddTypePart = pvAddPart(VT_PTR, VarPtr(m_aParts(pvAddPart(VT_USERDEFINED, m_aInterfaces(lClass).AddRefTypeInfo(pvGetTypeInfo(lShared))))))
    Else
        pvAddTypePart = pvAddPart(GetVariantKind(GetSlotType(m_uPackage.Program.Types, eType)), 0)
    End If
End Function

Private Sub pvSetDefault(ByVal eType As UcsDataTypeEnum, vDefault As Variant, vValue As Variant)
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
End Sub
