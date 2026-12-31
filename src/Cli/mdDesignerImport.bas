Attribute VB_Name = "mdDesignerImport"
'=========================================================================
'
' VeryBasic
'
' veb import: the object of an ActiveX designer, a .dsr file. The designer
' itself reads its properties, because only it knows them, then it tells
' which class the program uses, what this one loads, and which members the
' user has added. A designer that is not for VB6 alone is its own class
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsDesignerValueEnum
    ucsDsvValue
    ucsDsvData
    ucsDsvGroup
End Enum

'--- Names are those that events can start with. TypeText is empty when only late calls are possible. The members have a name, a type or nothing, the kind of the call and
'--- the parameters. Libraries have an id with a version and a name
Public Type UcsDesignerType
    ClassId             As String
    Names               As Collection
    TypeText            As String
    HasEvents           As Boolean
    IsVisible           As Boolean
    IsOwnClass          As Boolean
    State()             As Byte
    Members             As Collection
    Libraries           As Collection
End Type

'=========================================================================
' API
'=========================================================================

'--- results
Private Const S_OK                          As Long = 0
Private Const E_NOTIMPL                     As Long = &H80004001
Private Const E_NOINTERFACE                 As Long = &H80004002
Private Const E_INVALIDARG                  As Long = &H80070057
'--- objects
Private Const CLSCTX_SERVER                 As Long = 5
Private Const DVASPECT_CONTENT              As Long = 1
Private Const OLEMISC_INVISIBLEATRUNTIME    As Long = &H400
Private Const GMEM_MOVEABLE                 As Long = 2
'--- types
Private Const VT_BYREF                      As Long = &H4000
Private Const VT_UI1                        As Long = 17
Private Const IMPLTYPEFLAG_DEFAULT          As Long = 1
Private Const IMPLTYPEFLAG_SOURCE           As Long = 3
Private Const MEMBERID_NIL                  As Long = -1
Public Const INVOKE_FUNC                    As Long = 1
Public Const INVOKE_PROPERTYGET             As Long = 2
Private Const VT_VOID                       As Long = 24
Private Const VT_HRESULT                    As Long = 25
Private Const VT_PTR                        As Long = 26
Private Const VT_USERDEFINED                As Long = 29

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (lpDst As Any, lpSrc As Any, ByVal ByteLength As LongPtr)
Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenW" (ByVal lpString As LongPtr) As Long
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GlobalSize Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, pclsid As UUID) As Long
Private Declare Function CoCreateInstance Lib "ole32" (rclsid As UUID, ByVal pUnkOuter As LongPtr, ByVal dwClsContext As Long, riid As UUID, lpObject As LongPtr) As Long
Private Declare Function CoGetClassObject Lib "ole32" (rclsid As UUID, ByVal dwClsContext As Long, ByVal pvReserved As LongPtr, riid As UUID, ppv As IClassFactory2) As Long
Private Declare Function CreateStreamOnHGlobal Lib "ole32" (ByVal hGlobal As LongPtr, ByVal fDeleteOnRelease As Long, ppstm As IUnknown) As Long
Private Declare Function GetHGlobalFromStream Lib "ole32" (ByVal pstm As IUnknown, phglobal As LongPtr) As Long
Private Declare Function ProgIDFromCLSID Lib "ole32" (clsid As UUID, lplpszProgID As LongPtr) As Long
Private Declare Sub CoTaskMemFree Lib "ole32" (ByVal pv As LongPtr)
Private Declare Function StringFromGUID2 Lib "ole32" (rguid As UUID, ByVal lpsz As LongPtr, ByVal cchMax As Long) As Long
Private Declare Function VariantChangeType Lib "oleaut32" (ByVal pvargDest As LongPtr, pvarSrc As Variant, ByVal wFlags As Integer, ByVal vt As Integer) As Long
Private Declare Function VariantCopy Lib "oleaut32" (ByVal pvargDest As LongPtr, pvarSrc As Variant) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

'--- interfaces and classes
Private Const STR_IID_ICLASSFACTORY2    As String = "{B196B28F-BAB4-101A-B69C-00AA00341D07}"
Private Const STR_IID_IOLECLIENTSITE    As String = "{00000118-0000-0000-C000-000000000046}"
Private Const STR_IID_IPERSISTSTREAMINIT As String = "{7FD52380-4E07-101B-AE2D-08002B2EC713}"
Private Const STR_IID_IPROPERTYBAG      As String = "{55272A00-42CB-11CE-8135-00AA004BB851}"
Private Const STR_IID_ISTREAM           As String = "{0000000C-0000-0000-C000-000000000046}"
Private Const STR_IID_IUNKNOWN          As String = "{00000000-0000-0000-C000-000000000046}"
Private Const STR_CLSID_ARRAY           As String = "{B1E87400-01F9-11D0-B3DE-00A0C90F2731}"
'--- data of a .dsx file: its size and the class, then what the object has written
Private Const LNG_RECORD_HEADER         As Long = 20
Private Const LNG_ARRAY_HEADER          As Long = 12
Private Const LNG_VALUE_OFFSET          As Long = 8
Private Const LNG_GUID_TEXT             As Long = 39
Private Const LNG_MAX_DEPTH             As Long = 32
Private Const LNG_FIRST_HIDDEN          As Long = &H60000000
Private Const LNG_DISPATCH_SIZE         As Long = 28

'--- values
Private m_aValues()                 As UcsDesignerPropertyType
Private m_lValues                   As Long
Private m_aPlaces()                 As Long
'--- bags
Private m_aMethods(0 To 4)          As LongPtr
Private m_aBags(0 To LNG_MAX_DEPTH) As UcsPropertyBagType
Private m_lDepth                    As Long
'--- site
Private m_aSite(0 To 8)             As LongPtr
Private m_lpSite                    As LongPtr

'--- Group is the path of the object that the value belongs to, Value the class for a group
Private Type UcsDesignerPropertyType
    Group               As String
    Name                As String
    Kind                As UcsDesignerValueEnum
    Value               As Variant
End Type

'--- an object for COM, its address is that of Methods
Private Type UcsPropertyBagType
    Methods             As LongPtr
    Group               As String
End Type

'=========================================================================
' Functions
'=========================================================================

Public Sub ClearDesignerValues()
    m_lValues = 0
    ReDim m_aValues(1 To 64) As UcsDesignerPropertyType
    ReDim m_aPlaces(0 To GetNameCount() + 1024) As Long
End Sub

'--- the first value with a name counts
Public Sub AddDesignerValue(sGroup As String, sName As String, ByVal eKind As UcsDesignerValueEnum, vValue As Variant)
    Dim lName           As Long

    lName = InternName(sGroup & "." & sName)
    If lName > UBound(m_aPlaces) Then
        ReDim Preserve m_aPlaces(0 To 2 * lName) As Long
    End If
    If m_aPlaces(lName) = 0 Then
        m_lValues = m_lValues + 1
        If m_lValues > UBound(m_aValues) Then
            ReDim Preserve m_aValues(1 To 2 * m_lValues) As UcsDesignerPropertyType
        End If
        m_aPlaces(lName) = m_lValues
        m_aValues(m_lValues).Group = sGroup
        m_aValues(m_lValues).Name = sName
        m_aValues(m_lValues).Kind = eKind
        m_aValues(m_lValues).Value = vValue
    End If
End Sub

'--- False when the designer is not registered or cannot read the values
Public Function ReadDesigner(sClass As String, uDesigner As UcsDesignerType) As Boolean
    Dim oObject         As IUnknown
    Dim pObject         As IOleObject
    Dim lpSite          As LongPtr
    Dim pSite           As IOleClientSite
    Dim lpNull          As LongPtr
    Dim pPersist        As IPersistPropertyBag
    Dim oRuntime        As IUnknown

    Set uDesigner.Members = New Collection
    Set uDesigner.Libraries = New Collection
    Set oObject = pvCreateObject(sClass)
    If oObject Is Nothing Then
        Exit Function
    ElseIf Not TypeOf oObject Is IPersistPropertyBag Then
        Exit Function
    End If
    m_lDepth = 0
    pvInitBags
    If TypeOf oObject Is IOleObject Then
        '--- some designers need it to look for the services of VB6
        Set pObject = oObject
        lpSite = VarPtr(m_lpSite)
        Call CopyMemory(pSite, lpSite, LenB(lpSite))
        pObject.SetClientSite pSite
        Call CopyMemory(pSite, lpNull, LenB(lpNull))
    End If
    Set pPersist = oObject
    If pvLoadObject(pPersist, vbNullString) < 0 Then
        Exit Function
    End If
    If TypeOf oObject Is IActiveDesigner Then
        If Not pvReadRuntime(oObject, uDesigner) Then
            Exit Function
        End If
    ElseIf Not pvReadOwnState(oObject, sClass, uDesigner) Then
        Exit Function
    End If
    Set oRuntime = oObject
    If Not uDesigner.IsOwnClass Then
        Set oRuntime = pvCreateObject(uDesigner.ClassId)
        If oRuntime Is Nothing Then
            Exit Function
        End If
    End If
    pvReadNames oObject, sClass, uDesigner
    pvReadType oObject, oRuntime, uDesigner
    ReadDesigner = True
End Function

Private Function pvReadRuntime(ByVal pDesigner As IActiveDesigner, uDesigner As UcsDesignerType) As Boolean
    Dim uClass          As UUID
    Dim lStatus         As Long
    Dim uPersist        As UUID
    Dim uMedium         As UUID
    Dim oStream         As IUnknown

    If pDesigner.GetRuntimeClassID(VarPtr(uClass)) <> S_OK Then
        Exit Function
    End If
    uDesigner.ClassId = pvGetIdText(uClass)
    Call pDesigner.GetRuntimeMiscStatusFlags(VarPtr(lStatus))
    uDesigner.IsVisible = ((lStatus And OLEMISC_INVISIBLEATRUNTIME) = 0)
    Call CLSIDFromString(StrPtr(STR_IID_IPERSISTSTREAMINIT), uPersist)
    Call CLSIDFromString(StrPtr(STR_IID_ISTREAM), uMedium)
    Call CreateStreamOnHGlobal(0, 1, oStream)
    If pDesigner.SaveRuntimeState(uPersist, uMedium, oStream) >= 0 Then
        pvReadRuntime = pvReadStream(oStream, uDesigner.State)
    End If
End Function

'--- a class that is the same in the designer and in the program loads what it has written itself
Private Function pvReadOwnState(oObject As IUnknown, sClass As String, uDesigner As UcsDesignerType) As Boolean
    Dim pObject         As IOleObject
    Dim lStatus         As Long
    Dim pPersist        As IPersistStreamInit
    Dim oStream         As IUnknown

    uDesigner.ClassId = sClass
    uDesigner.IsOwnClass = True
    If TypeOf oObject Is IOleObject Then
        Set pObject = oObject
        Call pObject.GetMiscStatus(DVASPECT_CONTENT, lStatus)
        uDesigner.IsVisible = ((lStatus And OLEMISC_INVISIBLEATRUNTIME) = 0)
    End If
    If TypeOf oObject Is IPersistStreamInit Then
        Set pPersist = oObject
        Call CreateStreamOnHGlobal(0, 1, oStream)
        If pPersist.Save(oStream, 0) >= 0 Then
            pvReadOwnState = pvReadStream(oStream, uDesigner.State)
        End If
    End If
End Function

'--- one element of 0 when nothing was written. The memory of a stream can be larger than what was written, which does not
'--- matter for reading it
Private Function pvReadStream(oStream As IUnknown, baData() As Byte) As Boolean
    Dim hMemory         As LongPtr
    Dim lSize           As Long

    If GetHGlobalFromStream(oStream, hMemory) = S_OK Then
        lSize = GlobalSize(hMemory)
        pvReadStream = True
        ReDim baData(0 To 0) As Byte
        If lSize > 0 Then
            ReDim baData(0 To lSize - 1) As Byte
            Call CopyMemory(baData(0), ByVal GlobalLock(hMemory), lSize)
            Call GlobalUnlock(hMemory)
        End If
    End If
End Function

'--- a class with a license gives its key here, because the designer is installed
Private Function pvCreateObject(sClass As String) As IUnknown
    Dim uClass          As UUID
    Dim uFactory        As UUID
    Dim uUnknown        As UUID
    Dim pFactory        As IClassFactory2
    Dim sKey            As String
    Dim lpObject        As LongPtr

    Call CLSIDFromString(StrPtr(sClass), uClass)
    Call CLSIDFromString(StrPtr(STR_IID_ICLASSFACTORY2), uFactory)
    Call CLSIDFromString(StrPtr(STR_IID_IUNKNOWN), uUnknown)
    If CoGetClassObject(uClass, CLSCTX_SERVER, 0, uFactory, pFactory) = S_OK Then
        If pFactory.RequestLicKey(0, sKey) = S_OK Then
            Call pFactory.CreateInstanceLic(0, 0, uUnknown, sKey, VarPtr(lpObject))
        End If
    End If
    If lpObject = 0 Then
        Call CoCreateInstance(uClass, 0, CLSCTX_SERVER, uUnknown, lpObject)
    End If
    If lpObject <> 0 Then
        Call CopyMemory(pvCreateObject, lpObject, LenB(lpObject))
    End If
End Function

Private Function pvGetIdText(uId As UUID) As String
    pvGetIdText = String$(LNG_GUID_TEXT, 0)
    pvGetIdText = Left$(pvGetIdText, StringFromGUID2(uId, StrPtr(pvGetIdText), LNG_GUID_TEXT) - 1)
End Function

'--- the middle of Library.Name.1, and the name of the class in its type library
Private Sub pvReadNames(oObject As IUnknown, sClass As String, uDesigner As UcsDesignerType)
    Dim uClass          As UUID
    Dim lpText          As LongPtr
    Dim sText           As String
    Dim pInfo           As ITypeInfo

    Set uDesigner.Names = New Collection
    Call CLSIDFromString(StrPtr(sClass), uClass)
    If ProgIDFromCLSID(uClass, lpText) = S_OK Then
        sText = String$(lstrlen(lpText), 0)
        Call CopyMemory(ByVal StrPtr(sText), ByVal lpText, LenB(sText))
        Call CoTaskMemFree(lpText)
        If InStr(sText, ".") <> 0 Then
            uDesigner.Names.Add Split(sText, ".")(1)
        End If
    End If
    Set pInfo = pvGetClassInfo(oObject)
    If Not pInfo Is Nothing Then
        pInfo.GetDocumentation MEMBERID_NIL, sText, 0, 0, 0
        uDesigner.Names.Add sText
    End If
    If uDesigner.Names.Count = 0 Then
        uDesigner.Names.Add "Object"
    End If
End Sub

'--- types

'--- the class that the object describes, or that of the designer when the object has its interface
Private Sub pvReadType(oDesigner As IUnknown, oRuntime As IUnknown, uDesigner As UcsDesignerType)
    Dim pInfo           As ITypeInfo
    Dim pDynamic        As IProvideDynamicClassInfo
    Dim lpInfo          As LongPtr
    Dim lCookie         As LongPtr
    Dim cKnown          As Collection

    Set pInfo = pvGetClassInfo(oRuntime)
    If pInfo Is Nothing Then
        Set pInfo = pvGetClassInfo(oDesigner)
        If Not pInfo Is Nothing Then
            If Not pvHasInterface(oRuntime, pvGetInterface(pInfo, IMPLTYPEFLAG_DEFAULT)) Then
                If Not pvIsPlainDispatch(pvGetInterface(pInfo, IMPLTYPEFLAG_DEFAULT)) Then
                    Set pInfo = Nothing
                ElseIf Not pvHasEvents(oRuntime, pvGetInterface(pInfo, IMPLTYPEFLAG_SOURCE)) Then
                    Set pInfo = Nothing
                End If
            End If
        End If
    End If
    If Not pInfo Is Nothing Then
        uDesigner.TypeText = pvGetTypeName(pInfo, uDesigner.Libraries)
        uDesigner.HasEvents = Not pvGetInterface(pInfo, IMPLTYPEFLAG_SOURCE) Is Nothing
    End If
    If TypeOf oDesigner Is IProvideDynamicClassInfo Then
        '--- those that every object of this kind has are known from its type, if there is one
        Set cKnown = New Collection
        Set pInfo = pvGetClassInfo(oDesigner)
        If Not pInfo Is Nothing Then
            pvReadMembers pvGetInterface(pInfo, IMPLTYPEFLAG_DEFAULT), vbNullString, cKnown, uDesigner.Libraries
        End If
        If LenB(uDesigner.TypeText) = 0 Then
            Set uDesigner.Members = cKnown
        End If
        Set pDynamic = oDesigner
        If pDynamic.GetDynamicClassInfo(VarPtr(lpInfo), VarPtr(lCookie)) >= 0 And lpInfo <> 0 Then
            Set pInfo = Nothing
            Call CopyMemory(pInfo, lpInfo, LenB(lpInfo))
            pvReadMembers pvGetInterface(pInfo, IMPLTYPEFLAG_DEFAULT), pvJoinNames(cKnown), uDesigner.Members, uDesigner.Libraries
        End If
    End If
End Sub

Private Function pvGetClassInfo(oObject As IUnknown) As ITypeInfo
    Dim pProvide        As IProvideClassInfo
    Dim lpInfo          As LongPtr

    If TypeOf oObject Is IProvideClassInfo Then
        Set pProvide = oObject
        If pProvide.GetClassInfo(VarPtr(lpInfo)) = S_OK And lpInfo <> 0 Then
            Call CopyMemory(pvGetClassInfo, lpInfo, LenB(lpInfo))
        End If
    End If
End Function

'--- the default interface of a class or the one of its events. Some designers give the interface itself
Private Function pvGetInterface(ByVal pInfo As ITypeInfo, ByVal lFlags As Long) As ITypeInfo
    Dim uAttr           As TYPEATTR
    Dim lIdx            As Long
    Dim lReference      As Long

    pvGetAttributes pInfo, uAttr
    If uAttr.typekind <> TKIND_COCLASS Then
        If lFlags = IMPLTYPEFLAG_DEFAULT Then
            Set pvGetInterface = pInfo
        End If
        Exit Function
    End If
    For lIdx = 0 To uAttr.cImplTypes - 1
        If pInfo.GetImplTypeFlags(lIdx) = lFlags Then
            If pInfo.GetRefTypeOfImplType(lIdx, lReference) = S_OK Then
                Call pInfo.GetRefTypeInfo(lReference, pvGetInterface)
                Exit Function
            End If
        End If
    Next
End Function

Private Sub pvGetAttributes(ByVal pInfo As ITypeInfo, uAttr As TYPEATTR)
    Dim lpAttr          As LongPtr

    lpAttr = pInfo.GetTypeAttr()
    Call CopyMemory(uAttr, ByVal lpAttr, LenB(uAttr))
    pInfo.ReleaseTypeAttr lpAttr
End Sub

Private Function pvHasInterface(oObject As IUnknown, ByVal pInfo As ITypeInfo) As Boolean
    Dim uAttr           As TYPEATTR
    Dim uId             As UUID
    Dim lpObject        As LongPtr
    Dim oOther          As IUnknown

    If Not pInfo Is Nothing Then
        pvGetAttributes pInfo, uAttr
        Call CopyMemory(uId, uAttr, LenB(uId))
        lpObject = QueryObject(ObjPtr(oObject), pvGetIdText(uId))
        If lpObject <> 0 Then
            Call CopyMemory(oOther, lpObject, LenB(lpObject))
            pvHasInterface = True
        End If
    End If
End Function

'--- True when all members of the interface are called with IDispatch, which every object of a designer has
Private Function pvIsPlainDispatch(ByVal pInfo As ITypeInfo) As Boolean
    Dim uAttr           As TYPEATTR

    If Not pInfo Is Nothing Then
        pvGetAttributes pInfo, uAttr
        pvIsPlainDispatch = (uAttr.cbSizeVft <= LNG_DISPATCH_SIZE)
    End If
End Function

'--- True when the object can give the events of this interface
Private Function pvHasEvents(oObject As IUnknown, ByVal pInfo As ITypeInfo) As Boolean
    Dim uAttr           As TYPEATTR
    Dim uId             As UUID
    Dim pContainer      As IConnectionPointContainer
    Dim lpPoint         As LongPtr
    Dim oPoint          As IUnknown

    If Not pInfo Is Nothing And TypeOf oObject Is IConnectionPointContainer Then
        pvGetAttributes pInfo, uAttr
        Call CopyMemory(uId, uAttr, LenB(uId))
        Set pContainer = oObject
        If pContainer.FindConnectionPoint(uId, VarPtr(lpPoint)) = S_OK And lpPoint <> 0 Then
            Call CopyMemory(oPoint, lpPoint, LenB(lpPoint))
            pvHasEvents = True
        End If
    End If
End Function

'--- with its library, which the program has to import
Private Function pvGetTypeName(ByVal pInfo As ITypeInfo, cLibraries As Collection) As String
    Dim pLibrary        As ITypeLib
    Dim lIndex          As Long
    Dim lpAttr          As LongPtr
    Dim uAttr           As TLIBATTR
    Dim uId             As UUID
    Dim sLibrary        As String
    Dim sId             As String
    Dim vElem           As Variant

    pInfo.GetDocumentation MEMBERID_NIL, pvGetTypeName, 0, 0, 0
    If pInfo.GetContainingTypeLib(pLibrary, lIndex) <> S_OK Then
        pvGetTypeName = vbNullString
        Exit Function
    End If
    pLibrary.GetDocumentation MEMBERID_NIL, sLibrary, 0, 0, 0
    lpAttr = pLibrary.GetLibAttr()
    Call CopyMemory(uAttr, ByVal lpAttr, LenB(uAttr))
    pLibrary.ReleaseTLibAttr lpAttr
    Call CopyMemory(uId, uAttr, LenB(uId))
    sId = pvGetIdText(uId)
    pvGetTypeName = sLibrary & "." & pvGetTypeName
    For Each vElem In cLibraries
        If vElem(0) = sId Then
            Exit Function
        End If
    Next
    cLibraries.Add Array(sId, Hex$(uAttr.wMajorVerNum) & "." & Hex$(uAttr.wMinorVerNum), sLibrary)
End Function

Private Function pvJoinNames(cMembers As Collection) As String
    Dim vElem           As Variant

    pvJoinNames = " "
    For Each vElem In cMembers
        pvJoinNames = pvJoinNames & LCase$(vElem(0)) & " "
    Next
End Function

'--- Skip has the names that every object of this kind has
Private Sub pvReadMembers(ByVal pInfo As ITypeInfo, sSkip As String, cMembers As Collection, cLibraries As Collection)
    Dim uAttr           As TYPEATTR
    Dim lIdx            As Long
    Dim lpDesc          As LongPtr
    Dim uFunction       As FUNCDESC
    Dim uVariable       As VARDESC
    Dim sName           As String
    Dim aNames(0 To 63) As String

    If pInfo Is Nothing Then
        Exit Sub
    End If
    pvGetAttributes pInfo, uAttr
    For lIdx = 0 To uAttr.cVars - 1
        If pInfo.GetVarDesc(lIdx, lpDesc) = S_OK Then
            Call CopyMemory(uVariable, ByVal lpDesc, LenB(uVariable))
            pInfo.GetDocumentation uVariable.memid, sName, 0, 0, 0
            If InStr(sSkip, " " & LCase$(sName) & " ") = 0 Then
                cMembers.Add Array(sName, pvGetValueType(pInfo, uVariable.elemdescVar.tdesc, cLibraries), INVOKE_PROPERTYGET, vbNullString)
            End If
            pInfo.ReleaseVarDesc lpDesc
        End If
    Next
    For lIdx = 0 To uAttr.cFuncs - 1
        If pInfo.GetFuncDesc(lIdx, lpDesc) = S_OK Then
            Call CopyMemory(uFunction, ByVal lpDesc, LenB(uFunction))
            If (uFunction.invkind = INVOKE_FUNC Or uFunction.invkind = INVOKE_PROPERTYGET) And (uFunction.memid And LNG_FIRST_HIDDEN) <> LNG_FIRST_HIDDEN Then
                pInfo.GetNames uFunction.memid, aNames(0), UBound(aNames) + 1
                If InStr(sSkip, " " & LCase$(aNames(0)) & " ") = 0 Then
                    cMembers.Add Array(aNames(0), pvGetValueType(pInfo, uFunction.elemdescFunc.tdesc, cLibraries), uFunction.invkind, pvGetParameters(uFunction, aNames))
                End If
            End If
            pInfo.ReleaseFuncDesc lpDesc
        End If
    Next
End Sub

'--- the names, all of them are Variants, and the ones after the required ones can be left out
Private Function pvGetParameters(uFunction As FUNCDESC, aNames() As String) As String
    Dim lIdx            As Long

    For lIdx = 1 To uFunction.cParams
        pvGetParameters = pvGetParameters & "|" & IIf(lIdx > uFunction.cParams - uFunction.cParamsOpt, "?", vbNullString) & IIf(aNames(lIdx) Like "[A-Za-z]*", aNames(lIdx), "Parameter" & lIdx)
    Next
    pvGetParameters = Mid$(pvGetParameters, 2)
End Function

'--- the class of an object, Variant for another value, empty when there is none
Private Function pvGetValueType(ByVal pInfo As ITypeInfo, uDesc As TYPEDESC, cLibraries As Collection) As String
    Dim uInner          As TYPEDESC
    Dim lReference      As Long
    Dim pOther          As ITypeInfo
    Dim uAttr           As TYPEATTR

    pvGetValueType = "Variant"
    Select Case uDesc.vt
    Case VT_PTR
        Call CopyMemory(uInner, ByVal uDesc.lptdesc, LenB(uInner))
        pvGetValueType = pvGetValueType(pInfo, uInner, cLibraries)
    Case VT_USERDEFINED
        Call CopyMemory(lReference, uDesc.lptdesc, LenB(lReference))
        If pInfo.GetRefTypeInfo(lReference, pOther) = S_OK Then
            pvGetAttributes pOther, uAttr
            Select Case uAttr.typekind
            Case TKIND_COCLASS, TKIND_DISPATCH, TKIND_INTERFACE
                pvGetValueType = pvGetTypeName(pOther, cLibraries)
                If LenB(pvGetValueType) = 0 Or InStr(pvGetValueType, "._") <> 0 Then
                    '--- a hidden interface has no name that a program can use
                    pvGetValueType = "Object"
                End If
            End Select
        End If
    Case vbObject, vbDataObject
        pvGetValueType = "Object"
    Case VT_VOID, VT_HRESULT
        pvGetValueType = vbNullString
    End Select
End Function

'--- IPropertyBag, whose methods return a number that a class of VB6 cannot return. An object inside of another one has a bag
'--- with its own group

Private Sub pvInitBags()
    Dim lIdx            As Long

    If m_aMethods(0) = 0 Then
        m_aMethods(0) = pvGetAddress(AddressOf pvBagQueryInterface)
        m_aMethods(1) = pvGetAddress(AddressOf pvBagAddRef)
        m_aMethods(2) = pvGetAddress(AddressOf pvBagRelease)
        m_aMethods(3) = pvGetAddress(AddressOf pvBagRead)
        m_aMethods(4) = pvGetAddress(AddressOf pvBagWrite)
    End If
    For lIdx = 0 To LNG_MAX_DEPTH
        m_aBags(lIdx).Methods = VarPtr(m_aMethods(0))
    Next
    If m_lpSite = 0 Then
        m_aSite(0) = pvGetAddress(AddressOf pvSiteQueryInterface)
        m_aSite(1) = m_aMethods(1)
        m_aSite(2) = m_aMethods(2)
        m_aSite(3) = pvGetAddress(AddressOf pvSiteRefuse)
        m_aSite(4) = pvGetAddress(AddressOf pvSiteGetMoniker)
        m_aSite(5) = pvGetAddress(AddressOf pvSiteGetObject)
        m_aSite(6) = m_aSite(3)
        m_aSite(7) = pvGetAddress(AddressOf pvSiteShowWindow)
        m_aSite(8) = m_aSite(3)
        m_lpSite = VarPtr(m_aSite(0))
    End If
End Sub

'--- IOleClientSite, the place of the designer. It has nothing to offer

Private Function pvSiteQueryInterface(ByVal lpThis As LongPtr, uId As UUID, lpObject As LongPtr) As Long
    lpObject = 0
    pvSiteQueryInterface = E_NOINTERFACE
    If pvGetIdText(uId) = STR_IID_IUNKNOWN Or pvGetIdText(uId) = STR_IID_IOLECLIENTSITE Then
        lpObject = lpThis
        pvSiteQueryInterface = S_OK
    End If
End Function

Private Function pvSiteRefuse(ByVal lpThis As LongPtr) As Long
    pvSiteRefuse = E_NOTIMPL
End Function

Private Function pvSiteGetMoniker(ByVal lpThis As LongPtr, ByVal lAssign As Long, ByVal lWhich As Long, lpMoniker As LongPtr) As Long
    lpMoniker = 0
    pvSiteGetMoniker = E_NOTIMPL
End Function

Private Function pvSiteGetObject(ByVal lpThis As LongPtr, lpObject As LongPtr) As Long
    lpObject = 0
    pvSiteGetObject = E_NOINTERFACE
End Function

Private Function pvSiteShowWindow(ByVal lpThis As LongPtr, ByVal lShow As Long) As Long
End Function

Private Function pvGetAddress(ByVal lpFunction As LongPtr) As LongPtr
    pvGetAddress = lpFunction
End Function

Private Function pvLoadObject(ByVal pPersist As IPersistPropertyBag, sGroup As String) As Long
    Dim lpBag           As LongPtr
    Dim pBag            As IPropertyBag
    Dim lpNull          As LongPtr

    If m_lDepth > LNG_MAX_DEPTH Then
        pvLoadObject = E_INVALIDARG
        Exit Function
    End If
    m_aBags(m_lDepth).Group = sGroup
    lpBag = VarPtr(m_aBags(m_lDepth))
    m_lDepth = m_lDepth + 1
    Call CopyMemory(pBag, lpBag, LenB(lpBag))
    pvLoadObject = pPersist.Load(pBag, 0)
    Call CopyMemory(pBag, lpNull, LenB(lpNull))
    m_lDepth = m_lDepth - 1
End Function

Private Function pvBagQueryInterface(ByVal lpThis As LongPtr, uId As UUID, lpObject As LongPtr) As Long
    lpObject = 0
    pvBagQueryInterface = E_NOINTERFACE
    If pvGetIdText(uId) = STR_IID_IUNKNOWN Or pvGetIdText(uId) = STR_IID_IPROPERTYBAG Then
        lpObject = lpThis
        pvBagQueryInterface = S_OK
    End If
End Function

Private Function pvBagAddRef(ByVal lpThis As LongPtr) As Long
    pvBagAddRef = 1
End Function

Private Function pvBagRelease(ByVal lpThis As LongPtr) As Long
    pvBagRelease = 1
End Function

'--- the type of the variable says what the designer wants
Private Function pvBagRead(ByVal lpThis As LongPtr, ByVal lpName As LongPtr, ByVal lpValue As LongPtr, ByVal lpLog As LongPtr) As Long
    Dim sName           As String
    Dim nType           As Integer
    Dim lName           As Long
    Dim lPlace          As Long

    sName = String$(lstrlen(lpName), 0)
    Call CopyMemory(ByVal StrPtr(sName), ByVal lpName, LenB(sName))
    sName = m_aBags((lpThis - VarPtr(m_aBags(0))) \ LenB(m_aBags(0))).Group & "." & sName
    lName = InternName(sName)
    If lName <= UBound(m_aPlaces) Then
        lPlace = m_aPlaces(lName)
    End If
    If lPlace = 0 Then
        pvBagRead = E_INVALIDARG
        Exit Function
    End If
    Call CopyMemory(nType, ByVal lpValue, LenB(nType))
    Select Case m_aValues(lPlace).Kind
    Case ucsDsvGroup
        pvBagRead = pvReadGroup(sName, CStr(m_aValues(lPlace).Value), lpValue, nType)
    Case ucsDsvData
        pvBagRead = pvReadData(m_aValues(lPlace).Value, lpValue, nType)
    Case Else
        If nType = vbEmpty Or nType = VarType(m_aValues(lPlace).Value) Then
            pvBagRead = VariantCopy(lpValue, m_aValues(lPlace).Value)
        Else
            pvBagRead = VariantChangeType(lpValue, m_aValues(lPlace).Value, 0, nType)
        End If
    End Select
End Function

Private Function pvBagWrite(ByVal lpThis As LongPtr, ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long
    pvBagWrite = E_NOTIMPL
End Function

'--- an object that the designer has given, without a reference for this module
Private Function pvGetGiven(ByVal lpValue As LongPtr, ByVal nType As Integer) As LongPtr
    If nType = vbObject Or nType = vbDataObject Then
        Call CopyMemory(pvGetGiven, ByVal lpValue + LNG_VALUE_OFFSET, LenB(pvGetGiven))
    ElseIf nType = (vbObject Or VT_BYREF) Or nType = (vbDataObject Or VT_BYREF) Then
        Call CopyMemory(pvGetGiven, ByVal lpValue + LNG_VALUE_OFFSET, LenB(pvGetGiven))
        Call CopyMemory(pvGetGiven, ByVal pvGetGiven, LenB(pvGetGiven))
    End If
End Function

'--- the values of a group belong to an object, a new one when the group has a class. Without a class it is only more values
Private Function pvReadGroup(sGroup As String, sClass As String, ByVal lpValue As LongPtr, ByVal nType As Integer) As Long
    Dim lpObject        As LongPtr
    Dim oObject         As IUnknown
    Dim lpNull          As LongPtr

    lpObject = pvGetGiven(lpValue, nType)
    If lpObject <> 0 Then
        Call CopyMemory(oObject, lpObject, LenB(lpObject))
        pvReadGroup = E_NOINTERFACE
        If TypeOf oObject Is IPersistPropertyBag Then
            pvReadGroup = pvLoadObject(oObject, sGroup)
        End If
        Call CopyMemory(oObject, lpNull, LenB(lpNull))
        Exit Function
    End If
    pvReadGroup = E_INVALIDARG
    If LenB(sClass) <> 0 Then
        Set oObject = pvCreateObject(sClass)
        If Not oObject Is Nothing Then
            If TypeOf oObject Is IPersistPropertyBag Then
                pvReadGroup = pvLoadObject(oObject, sGroup)
                If pvReadGroup >= 0 Then
                    pvReadGroup = pvPutObject(oObject, lpValue, nType)
                End If
            End If
        End If
    ElseIf m_lDepth <= LNG_MAX_DEPTH Then
        '--- it is read before the next one is asked for
        m_aBags(LNG_MAX_DEPTH).Group = sGroup
        lpObject = VarPtr(m_aBags(LNG_MAX_DEPTH))
        Call CopyMemory(oObject, lpObject, LenB(lpObject))
        pvReadGroup = pvPutObject(oObject, lpValue, nType)
        Call CopyMemory(oObject, lpNull, LenB(lpNull))
    End If
End Function

Private Function pvPutObject(oObject As IUnknown, ByVal lpValue As LongPtr, ByVal nType As Integer) As Long
    Dim vResult         As Variant

    Set vResult = oObject
    pvPutObject = VariantChangeType(lpValue, vResult, 0, IIf(nType = vbObject, vbObject, vbDataObject))
End Function

Private Function pvReadData(vData As Variant, ByVal lpValue As LongPtr, ByVal nType As Integer) As Long
    Dim baData()        As Byte
    Dim uClass          As UUID
    Dim lpObject        As LongPtr
    Dim oObject         As IUnknown
    Dim lpNull          As LongPtr

    baData = vData
    pvReadData = E_INVALIDARG
    If UBound(baData) < LNG_RECORD_HEADER Then
        Exit Function
    End If
    Call CopyMemory(uClass, baData(4), LenB(uClass))
    lpObject = pvGetGiven(lpValue, nType)
    If pvGetIdText(uClass) = STR_CLSID_ARRAY Then
        pvReadData = pvReadArray(baData, lpValue)
    ElseIf lpObject <> 0 Then
        Call CopyMemory(oObject, lpObject, LenB(lpObject))
        pvReadData = pvLoadStream(oObject, baData)
        Call CopyMemory(oObject, lpNull, LenB(lpNull))
    Else
        Set oObject = pvCreateObject(pvGetIdText(uClass))
        If Not oObject Is Nothing Then
            pvReadData = pvLoadStream(oObject, baData)
            If pvReadData >= 0 Then
                pvReadData = pvPutObject(oObject, lpValue, nType)
            End If
        End If
    End If
End Function

'--- the type of the elements, the number of dimensions, then the size and the first index of each. Only bytes
Private Function pvReadArray(baData() As Byte, ByVal lpValue As LongPtr) As Long
    Dim nType           As Integer
    Dim lSize           As Long
    Dim baValue()       As Byte
    Dim vValue          As Variant

    Call CopyMemory(nType, baData(LNG_RECORD_HEADER), LenB(nType))
    Call CopyMemory(lSize, baData(LNG_RECORD_HEADER + 4), LenB(lSize))
    pvReadArray = E_INVALIDARG
    If nType = VT_UI1 And lSize > 0 And LNG_RECORD_HEADER + LNG_ARRAY_HEADER + lSize <= UBound(baData) + 1 Then
        ReDim baValue(0 To lSize - 1) As Byte
        Call CopyMemory(baValue(0), baData(LNG_RECORD_HEADER + LNG_ARRAY_HEADER), lSize)
        vValue = baValue
        pvReadArray = VariantCopy(lpValue, vValue)
    End If
End Function

Private Function pvLoadStream(oObject As IUnknown, baData() As Byte) As Long
    Dim lSize           As Long
    Dim hMemory         As LongPtr
    Dim oStream         As IUnknown
    Dim pStream         As IPersistStream
    Dim pInit           As IPersistStreamInit

    lSize = UBound(baData) + 1 - LNG_RECORD_HEADER
    hMemory = GlobalAlloc(GMEM_MOVEABLE, lSize)
    Call CopyMemory(ByVal GlobalLock(hMemory), baData(LNG_RECORD_HEADER), lSize)
    Call GlobalUnlock(hMemory)
    '--- the stream frees the memory
    Call CreateStreamOnHGlobal(hMemory, 1, oStream)
    pvLoadStream = E_NOINTERFACE
    If TypeOf oObject Is IPersistStream Then
        Set pStream = oObject
        pvLoadStream = pStream.Load(oStream)
    ElseIf TypeOf oObject Is IPersistStreamInit Then
        Set pInit = oObject
        pvLoadStream = pInit.Load(oStream)
    End If
End Function
