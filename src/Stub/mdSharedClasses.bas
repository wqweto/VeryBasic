Attribute VB_Name = "mdSharedClasses"
'=========================================================================
'
' VeryBasic
'
' Classes of the program in a DLL, as other programs see them: the class
' factory and the methods that are called through the table of an object
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Const VT_EMPTY                      As Long = 0
'--- HRESULT
Private Const S_OK                          As Long = 0
Private Const E_NOTIMPL                     As Long = &H80004001
Private Const E_NOINTERFACE                 As Long = &H80004002
Private Const E_FAIL                        As Long = &H80004005
Private Const CLASS_E_NOAGGREGATION         As Long = &H80040110
Private Const CLASS_E_CLASSNOTAVAILABLE     As Long = &H80040111
'--- places in the table of ICreateErrorInfo and ITypeLib
Private Const IDX_SET_SOURCE                As Long = 4
Private Const IDX_SET_DESCRIPTION           As Long = 5
Private Const IDX_SET_HELP_FILE             As Long = 6
Private Const IDX_GET_TYPE_INFO_OF_GUID     As Long = 6
Private Const IDX_SET_HELP_CONTEXT          As Long = 7
'--- places in the table of IClassFactory and ISupportErrorInfo
Private Const IDX_CREATE_INSTANCE           As Long = 3
Private Const IDX_SUPPORTS_ERROR_INFO       As Long = 3
Private Const IDX_LOCK_SERVER               As Long = 4
'--- for LoadTypeLibEx
Private Const REGKIND_NONE                  As Long = 2

Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, ByVal pclsid As LongPtr) As Long
Private Declare Function CreateErrorInfo Lib "oleaut32" (lpError As LongPtr) As Long
Private Declare Function LoadTypeLibEx Lib "oleaut32" (ByVal szFile As LongPtr, ByVal regkind As Long, lpTypeLib As LongPtr) As Long
Private Declare Function SetErrorInfo Lib "oleaut32" (ByVal dwReserved As Long, ByVal lpError As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_IID_IDISPATCH         As String = "{00020400-0000-0000-C000-000000000046}"
Private Const STR_IID_IERRORINFO        As String = "{1CF2B120-547D-101B-8E65-08002B2BD119}"
Private Const STR_IID_ISUPPORTERRORINFO As String = "{DF0B3D60-548F-101B-8E65-08002B2BD119}"

'--- the ids are copies in the form that Windows uses
Private Type UcsClassType
    ClassId(0 To 3)     As Long
    InterfaceId(0 To 3) As Long
    Members()           As UcsProcedure
End Type

'--- an object without references that lives as long as the DLL. Its first value is the address of its methods
Private Type UcsFactoryType
    MethodsAddress      As LongPtr
    ClassIndex          As Long
End Type

Public g_uPackage                   As UcsPackage

Private m_aClasses()                As UcsClassType
Private m_aFactories()              As UcsFactoryType
Private m_aFactoryMethods(0 To IDX_LOCK_SERVER) As LongPtr
Private m_uErrorSupport             As UcsFactoryType
Private m_aSupportMethods(0 To IDX_SUPPORTS_ERROR_INFO) As LongPtr
Private m_aSupportId(0 To 3)        As Long
Private m_lpTypeLibrary             As LongPtr

'=========================================================================
' Functions
'=========================================================================

'--- before there are any objects of the program
Public Sub ShareClasses(uPackage As UcsPackage)
    Dim lClass          As Long
    Dim lSlot           As Long
    Dim lCount          As Long
    Dim aMethods()      As LongPtr

    g_uPackage = uPackage
    m_aFactoryMethods(IDX_QUERY_INTERFACE) = pvGetAddress(AddressOf pvQueryFactory)
    m_aFactoryMethods(IDX_ADD_REF) = pvGetAddress(AddressOf pvKeepObject)
    m_aFactoryMethods(IDX_RELEASE) = pvGetAddress(AddressOf pvKeepObject)
    m_aFactoryMethods(IDX_CREATE_INSTANCE) = pvGetAddress(AddressOf pvCreateInstance)
    m_aFactoryMethods(IDX_LOCK_SERVER) = pvGetAddress(AddressOf pvLockServer)
    m_aSupportMethods(IDX_QUERY_INTERFACE) = pvGetAddress(AddressOf pvQuerySupport)
    m_aSupportMethods(IDX_ADD_REF) = pvGetAddress(AddressOf pvKeepObject)
    m_aSupportMethods(IDX_RELEASE) = pvGetAddress(AddressOf pvKeepObject)
    m_aSupportMethods(IDX_SUPPORTS_ERROR_INFO) = pvGetAddress(AddressOf pvSupportsErrorInfo)
    m_uErrorSupport.MethodsAddress = VarPtr(m_aSupportMethods(0))
    Call CLSIDFromString(StrPtr(STR_IID_ISUPPORTERRORINFO), VarPtr(m_aSupportId(0)))
    ReDim m_aClasses(1 To uPackage.ClassCount) As UcsClassType
    ReDim m_aFactories(1 To uPackage.ClassCount) As UcsFactoryType
    For lClass = 1 To uPackage.ClassCount
        m_aFactories(lClass).MethodsAddress = VarPtr(m_aFactoryMethods(0))
        m_aFactories(lClass).ClassIndex = lClass
        With m_aClasses(lClass)
            Call CLSIDFromString(StrPtr(uPackage.Classes(lClass).ClassId), VarPtr(.ClassId(0)))
            Call CLSIDFromString(StrPtr(uPackage.Classes(lClass).InterfaceId), VarPtr(.InterfaceId(0)))
            ReDim .Members(0 To uPackage.Classes(lClass).MemberCount) As UcsProcedure
            For lSlot = 0 To uPackage.Classes(lClass).MemberCount - 1
                GetSharedMember uPackage, lClass, lSlot, .Members(lSlot)
            Next
        End With
        If uPackage.Classes(lClass).MemberCount > lCount Then
            lCount = uPackage.Classes(lClass).MemberCount
        End If
    Next
    '--- all classes use one table, the entry finds the method by the class of the object
    ReDim aMethods(0 To lCount) As LongPtr
    For lSlot = 0 To lCount - 1
        aMethods(lSlot) = AddMethodEntry(lSlot)
    Next
    AddObjectMethods aMethods, lCount
End Sub

'--- a call through the table of an object. The first argument is the object, the last one the address for the result
Public Sub HandleSharedMethod(ByVal lSlot As Long, ByVal lpArgs As LongPtr, ByVal lpResult As LongPtr)
    Dim lSize           As Long
    Dim lpThis          As LongPtr
    Dim lClass          As Long
    Dim lCount          As Long
    Dim aArgs()         As Variant
    Dim lIdx            As Long
    Dim lpArray         As LongPtr
    Dim lJdx            As Long
    Dim hResult         As Long

    On Error GoTo EH
    lSize = LenB(lpThis)
    hResult = E_NOTIMPL
    lpThis = g_uMem.Pointers(lpArgs \ 4)
    lClass = FindSharedClass(g_uPackage, GetObjectType(lpThis))
    If lClass <> 0 Then
        If lSlot < g_uPackage.Classes(lClass).MemberCount Then
            With m_aClasses(lClass).Members(lSlot)
                lCount = .ParamCount
                For lIdx = 0 To .ParamCount - 1
                    If .Locals(lIdx).IsParamArray Then
                        '--- the caller has packed these arguments, and InvokeMember takes them one by one
                        lpArray = g_uMem.Pointers(g_uMem.Pointers((lpArgs + lSize) \ 4) \ 4)
                        lCount = lCount + CountArrayElements(lpArray) - 1
                    End If
                    lSize = lSize + GetArgumentSize(.Locals(lIdx).DataType, .Locals(lIdx).IsByRef)
                Next
                ReDim aArgs(0 To lCount) As Variant
                lSize = LenB(lpThis)
                For lIdx = 0 To .ParamCount - 1
                    If .Locals(lIdx).IsParamArray Then
                        For lJdx = 0 To CountArrayElements(lpArray) - 1
                            lCount = lCount - 1
                            pvBorrowElement GetItemAddress(lpArray, lJdx), VarPtr(aArgs(lCount)) \ 4
                        Next
                    Else
                        lCount = lCount - 1
#If Win64 Then
                        pvBorrowArgument .Locals(lIdx).DataType, .Locals(lIdx).IsByRef, GetArgumentPlace(.Locals(lIdx).DataType, .Locals(lIdx).IsByRef, lpArgs + lSize, lIdx + 1), VarPtr(aArgs(lCount)) \ 4
#Else
                        pvBorrowArgument .Locals(lIdx).DataType, .Locals(lIdx).IsByRef, lpArgs + lSize, VarPtr(aArgs(lCount)) \ 4
#End If
                    End If
                    lSize = lSize + GetArgumentSize(.Locals(lIdx).DataType, .Locals(lIdx).IsByRef)
                Next
                If .ResultSlot >= 0 Then
                    lSize = lSize + LenB(lpThis)
                    hResult = pvCallMember(lpThis, lClass, lSlot, aArgs, .Locals(.ResultSlot).DataType, g_uMem.Pointers((lpArgs + lSize - LenB(lpThis)) \ 4))
                Else
                    hResult = pvCallMember(lpThis, lClass, lSlot, aArgs, ucsTypNone, 0)
                End If
            End With
        End If
    End If
QH:
    If lSize > LenB(lpThis) Then
        For lIdx = 0 To UBound(aArgs)
            g_uMem.Longs(VarPtr(aArgs(lIdx)) \ 4) = VT_EMPTY
        Next
    End If
    g_uMem.Longs(lpResult \ 4) = hResult
    SetMethodSize lSlot, lSize
    Exit Sub
EH:
    hResult = E_FAIL
    Resume QH
End Sub

'--- a Variant that uses the value on the stack or refers to the variable, without a copy
Private Sub pvBorrowArgument(ByVal eType As UcsDataTypeEnum, ByVal bByRef As Boolean, ByVal lpArg As LongPtr, ByVal lTarget As LongPtr)
    If bByRef Then
        g_uMem.Pointers(lTarget) = g_uMem.Pointers(lpArg \ 4)
        ReferVariant eType, lTarget
    ElseIf eType = ucsTypVar Then
        MoveVariant lTarget, lpArg \ 4
    Else
        g_uMem.Pointers(lTarget) = g_uMem.Pointers(lpArg \ 4)
#If Win64 = 0 Then
        If GetArgumentSize(eType, bByRef) = 8 Then
            g_uMem.Longs(lTarget + 1) = g_uMem.Longs(lpArg \ 4 + 1)
        End If
#End If
        ConvertToVariant eType, lTarget
    End If
End Sub

'--- an element can itself refer to a variable of the caller
Private Sub pvBorrowElement(ByVal lpElement As LongPtr, ByVal lTarget As LongPtr)
    If IsReference(lpElement \ 4) Then
        MoveVariant lTarget, lpElement \ 4
    Else
        g_uMem.Pointers(lTarget) = lpElement
        ReferVariant ucsTypVar, lTarget
    End If
End Sub

Private Function pvCallMember(ByVal lpThis As LongPtr, ByVal lClass As Long, ByVal lSlot As Long, aArgs() As Variant, ByVal eResult As UcsDataTypeEnum, ByVal lpTarget As LongPtr) As Long
    Dim aParams(0 To 3) As LongPtr
    Dim vResult         As Variant
    Dim eError          As UcsErrorEnum
    Dim eSlot           As UcsDataTypeEnum
    Dim lSource         As LongPtr
    Dim lpObject        As LongPtr

    aParams(0) = VarPtr(aArgs(0))
    aParams(2) = UBound(aArgs)
    eError = InvokeMember(lpThis, g_uPackage.Classes(lClass).Targets(lSlot), g_uPackage.Classes(lClass).Kinds(lSlot), VarPtr(aParams(0)), VarPtr(vResult))
    If eError <> ucsErrNone Then
        pvCallMember = ReportError(eError)
        Exit Function
    End If
    If eResult = ucsTypNone Or lpTarget = 0 Then
        Exit Function
    End If
    eSlot = GetSlotType(g_aTypes, eResult)
    lSource = VarPtr(vResult) \ 4
    If eSlot = ucsTypVar Then
        MoveVariant lpTarget \ 4, lSource
    Else
        If eSlot = ucsTypObj And GetTypeKind(g_aTypes, eResult) = ucsKndExternal And g_uMem.Pointers(lSource + LNG_VARIANT_DATA) <> 0 Then
            '--- the type library says IDispatch, only an enumerator does not have it
            lpObject = QueryObject(g_uMem.Pointers(lSource + LNG_VARIANT_DATA), STR_IID_IDISPATCH)
            If lpObject <> 0 Then
                ReleaseReference g_uMem.Pointers(lSource + LNG_VARIANT_DATA)
                g_uMem.Pointers(lSource + LNG_VARIANT_DATA) = lpObject
            End If
        End If
        Call CopyMemory(lpTarget, (lSource + LNG_VARIANT_DATA) * 4, GetTypeSize(g_aTypes, eSlot))
    End If
    g_uMem.Longs(lSource) = VT_EMPTY
End Function

'--- the description for programs that ask for it. The result is an HRESULT
Public Function ReportError(ByVal eError As UcsErrorEnum) As Long
    Dim lpError         As LongPtr
    Dim lpInfo          As LongPtr

    ReportError = eError
    If eError > 0 And eError <= LNG_MAX_ERROR Then
        ReportError = LNG_FACILITY_VB Or eError
    End If
    If CreateErrorInfo(lpError) = S_OK Then
        CallInterface lpError, IDX_SET_SOURCE, StrPtr(g_uErr.Source)
        CallInterface lpError, IDX_SET_DESCRIPTION, StrPtr(g_uErr.Description)
        CallInterface lpError, IDX_SET_HELP_FILE, StrPtr(g_uErr.HelpFile)
        CallInterface lpError, IDX_SET_HELP_CONTEXT, g_uErr.HelpContext
        lpInfo = QueryObject(lpError, STR_IID_IERRORINFO)
        Call SetErrorInfo(0, lpInfo)
        ReleaseReference lpInfo
        ReleaseReference lpError
    End If
End Function

'--- the interfaces of an object of the program besides IDispatch
Public Function FindSharedInterface(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, lpObject As LongPtr) As Boolean
    Dim lClass          As Long

    lClass = FindSharedClass(g_uPackage, GetObjectType(lpThis))
    If lClass <> 0 Then
        If pvIsSameId(m_aClasses(lClass).InterfaceId, lpIid) Then
            AddReference lpThis
            lpObject = lpThis
            FindSharedInterface = True
        ElseIf pvIsSameId(m_aSupportId, lpIid) Then
            lpObject = VarPtr(m_uErrorSupport)
            FindSharedInterface = True
        End If
    End If
End Function

'--- the description of the interface, from the resources of the DLL
Public Function GetSharedTypeInfo(ByVal lpThis As LongPtr, ByVal lpInfo As LongPtr) As Long
    Dim lClass          As Long

    GetSharedTypeInfo = E_NOTIMPL
    lClass = FindSharedClass(g_uPackage, GetObjectType(lpThis))
    If lClass <> 0 Then
        If m_lpTypeLibrary = 0 Then
            GetSharedTypeInfo = LoadTypeLibEx(StrPtr(g_sProgramFile), REGKIND_NONE, m_lpTypeLibrary)
        End If
        If m_lpTypeLibrary <> 0 Then
            GetSharedTypeInfo = CallInterface(m_lpTypeLibrary, IDX_GET_TYPE_INFO_OF_GUID, VarPtr(m_aClasses(lClass).InterfaceId(0)), lpInfo)
        End If
    End If
End Function

Private Function pvIsSameId(aId() As Long, ByVal lpId As LongPtr) As Boolean
    Dim aOther(0 To 3)  As Long

    Call CopyMemory(VarPtr(aOther(0)), lpId, 16)
    pvIsSameId = (aId(0) = aOther(0) And aId(1) = aOther(1) And aId(2) = aOther(2) And aId(3) = aOther(3))
End Function

Private Function pvGetAddress(ByVal lpFunction As LongPtr) As LongPtr
    pvGetAddress = lpFunction
End Function

'--- functions for COM

'--- DllGetClassObject
Public Function GetClassObject(ByVal lpClass As LongPtr, ByVal lpIid As LongPtr, lpObject As LongPtr) As Long
    Dim lIdx            As Long

    lpObject = 0
    GetClassObject = CLASS_E_CLASSNOTAVAILABLE
    For lIdx = 1 To g_uPackage.ClassCount
        If g_uPackage.Classes(lIdx).IsCreatable And pvIsSameId(m_aClasses(lIdx).ClassId, lpClass) Then
            GetClassObject = pvQueryFactory(VarPtr(m_aFactories(lIdx)), lpIid, lpObject)
            Exit For
        End If
    Next
End Function

Private Function pvKeepObject(ByVal lpThis As LongPtr) As Long
    pvKeepObject = 1
End Function

'--- IUnknown and IClassFactory differ only in the first part
Private Function pvQueryFactory(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, lpObject As LongPtr) As Long
    Dim aId(0 To 3)     As Long

    lpObject = 0
    pvQueryFactory = E_NOINTERFACE
    Call CopyMemory(VarPtr(aId(0)), lpIid, 16)
    If (aId(0) = 0 Or aId(0) = 1) And aId(1) = 0 And aId(2) = &HC0& And aId(3) = &H46000000 Then
        lpObject = lpThis
        pvQueryFactory = S_OK
    End If
End Function

Private Function pvCreateInstance(ByVal lpThis As LongPtr, ByVal lpOuter As LongPtr, ByVal lpIid As LongPtr, lpObject As LongPtr) As Long
    Dim lClass          As Long
    Dim lpNew           As LongPtr
    Dim eError          As UcsErrorEnum

    On Error GoTo EH
    lpObject = 0
    If lpOuter <> 0 Then
        pvCreateInstance = CLASS_E_NOAGGREGATION
        Exit Function
    End If
    lClass = g_uMem.Longs((lpThis + LenB(lpThis)) \ 4)
    eError = CreateSharedObject(g_uPackage.Classes(lClass).DataType, lpNew)
    If eError <> ucsErrNone Then
        pvCreateInstance = ReportError(eError)
    Else
        pvCreateInstance = CallInterface(lpNew, IDX_QUERY_INTERFACE, lpIid, VarPtr(lpObject))
        CallInterface lpNew, IDX_RELEASE
    End If
    Exit Function
EH:
    pvCreateInstance = E_FAIL
End Function

Private Function pvLockServer(ByVal lpThis As LongPtr, ByVal lLock As Long) As Long
    pvLockServer = S_OK
End Function

Private Function pvQuerySupport(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, lpObject As LongPtr) As Long
    lpObject = 0
    pvQuerySupport = E_NOINTERFACE
    If pvIsSameId(m_aSupportId, lpIid) Then
        lpObject = lpThis
        pvQuerySupport = S_OK
    End If
End Function

Private Function pvSupportsErrorInfo(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr) As Long
    pvSupportsErrorInfo = S_OK
End Function
