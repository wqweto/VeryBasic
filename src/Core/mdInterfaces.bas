Attribute VB_Name = "mdInterfaces"
'=========================================================================
'
' VeryBasic
'
' Interfaces of type libraries that the classes of the program implement.
' An object gets a view for each of them: the address of its methods, the
' object, the next view, the type of the interface. It lives as long as the
' object, whose references it counts, so its address stays the same
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- HRESULT
Private Const S_OK                          As Long = 0
Private Const E_NOTIMPL                     As Long = &H80004001
Private Const E_NOINTERFACE                 As Long = &H80004002
Private Const E_FAIL                        As Long = &H80004005
Private Const DISP_E_UNKNOWNNAME            As Long = &H80020006
'--- places in the table of ICreateErrorInfo
Private Const IDX_SET_SOURCE                As Long = 4
Private Const IDX_SET_DESCRIPTION           As Long = 5
Private Const IDX_SET_HELP_FILE             As Long = 6
Private Const IDX_SET_HELP_CONTEXT          As Long = 7
'--- places in the table of ISupportErrorInfo
Private Const IDX_SUPPORTS_ERROR_INFO       As Long = 3

Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, ByVal pclsid As LongPtr) As Long
Private Declare Function CreateErrorInfo Lib "oleaut32" (lpError As LongPtr) As Long
Private Declare Function SetErrorInfo Lib "oleaut32" (ByVal dwReserved As Long, ByVal lpError As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const LNG_MAX_METHODS            As Long = 1024
Public Const LNG_MAX_SLOTS              As Long = 4096
Private Const LNG_VIEW_SIZE             As Long = 32
Private Const STR_IID_IERRORINFO        As String = "{1CF2B120-547D-101B-8E65-08002B2BD119}"
Private Const STR_IID_ISUPPORTERRORINFO As String = "{DF0B3D60-548F-101B-8E65-08002B2BD119}"
Private Const STR_IID_CONTAINER         As String = "{0000011B-0000-0000-C000-000000000046}"

'--- tables of methods
Private m_aDirect(0 To IDX_RELEASE + LNG_MAX_METHODS) As LongPtr
Private m_lpDirect                  As LongPtr
Private m_aDispatch(0 To IDX_INVOKE + LNG_MAX_METHODS) As LongPtr
Private m_lpDispatch                As LongPtr
Private m_lEntries                  As Long
Private m_aSupport(0 To IDX_SUPPORTS_ERROR_INFO) As LongPtr
Private m_lpSupport                 As LongPtr
'--- views
Private m_aLinks()                  As UcsLinkType
Private m_lLinks                    As Long

Private Enum UcsViewPartEnum
#If Win64 Then
    ucsVwpObject = 2
    ucsVwpNext = 4
    ucsVwpType = 6
#Else
    ucsVwpObject = 1
    ucsVwpNext = 2
    ucsVwpType = 3
#End If
End Enum

'--- the methods of a class for those of an interface, by their numbers from 1. Valid while Serial is g_lTypesSerial
Private Type UcsLinkType
    ClassType           As UcsDataTypeEnum
    InterfaceType       As UcsDataTypeEnum
    Serial              As Long
    Methods()           As Long
End Type

'=========================================================================
' Functions
'=========================================================================

Public Sub InitInterfaces()
    If m_lpDirect = 0 Then
        m_aDirect(IDX_QUERY_INTERFACE) = pvGetAddress(AddressOf pvQueryInterface)
        m_aDirect(IDX_ADD_REF) = pvGetAddress(AddressOf pvAddRef)
        m_aDirect(IDX_RELEASE) = pvGetAddress(AddressOf pvRelease)
        m_aDispatch(IDX_QUERY_INTERFACE) = m_aDirect(IDX_QUERY_INTERFACE)
        m_aDispatch(IDX_ADD_REF) = m_aDirect(IDX_ADD_REF)
        m_aDispatch(IDX_RELEASE) = m_aDirect(IDX_RELEASE)
        m_aDispatch(IDX_GET_TYPE_INFO_COUNT) = pvGetAddress(AddressOf pvGetTypeInfoCount)
        m_aDispatch(IDX_GET_TYPE_INFO) = pvGetAddress(AddressOf pvGetTypeInfo)
        m_aDispatch(IDX_GET_IDS_OF_NAMES) = pvGetAddress(AddressOf pvGetIDsOfNames)
        m_aDispatch(IDX_INVOKE) = pvGetAddress(AddressOf pvInvoke)
        m_aSupport(IDX_QUERY_INTERFACE) = pvGetAddress(AddressOf pvQuerySupport)
        m_aSupport(IDX_ADD_REF) = pvGetAddress(AddressOf pvKeepSupport)
        m_aSupport(IDX_RELEASE) = m_aSupport(IDX_ADD_REF)
        m_aSupport(IDX_SUPPORTS_ERROR_INFO) = pvGetAddress(AddressOf pvSupportsErrorInfo)
        m_lpDirect = VarPtr(m_aDirect(0))
        m_lpDispatch = VarPtr(m_aDispatch(0))
        m_lpSupport = VarPtr(m_aSupport(0))
    End If
    m_lEntries = 0
    m_lLinks = 0
    ReDim m_aLinks(1 To 4) As UcsLinkType
End Sub

Public Function IsView(ByVal lpObject As LongPtr) As Boolean
    If lpObject <> 0 Then
        IsView = (g_uMem.Pointers(lpObject \ 4) = m_lpDispatch Or g_uMem.Pointers(lpObject \ 4) = m_lpDirect)
        If Not IsView Then
            IsView = IsViewTable(g_uMem.Pointers(lpObject \ 4))
        End If
    End If
End Function

'--- the object of the program behind a view, anything else stays as it is
Public Function GetViewObject(ByVal lpObject As LongPtr) As LongPtr
    GetViewObject = lpObject
    If IsView(lpObject) Then
        GetViewObject = g_uMem.Pointers(lpObject \ 4 + ucsVwpObject)
    End If
End Function

'--- the interface of a view, ucsTypNone for anything else
Public Function GetViewType(ByVal lpView As LongPtr) As UcsDataTypeEnum
    GetViewType = ucsTypNone
    If IsView(lpView) Then
        GetViewType = g_uMem.Longs(lpView \ 4 + ucsVwpType)
    End If
End Function

'--- the object and the interface of a view, for which the program can have put another table
Public Sub ReadView(lpObject As LongPtr, eType As UcsDataTypeEnum)
    eType = g_uMem.Longs(lpObject \ 4 + ucsVwpType)
    lpObject = g_uMem.Pointers(lpObject \ 4 + ucsVwpObject)
End Sub

'--- the types of a class and of an interface from the same place in a type library have the same id
Public Function FindClassInterface(ByVal eClass As UcsDataTypeEnum, ByVal eType As UcsDataTypeEnum) As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim eFound          As UcsDataTypeEnum

    FindClassInterface = ucsTypNone
    For lIdx = 1 To g_aTypes(eClass).InterfaceCount
        eFound = g_aTypes(eClass).Interfaces(lIdx)
        If eFound <> eType And g_aTypes(eFound).Kind = ucsKndExternal Then
            If g_aTypes(eFound).InterfaceId = g_aTypes(eType).InterfaceId Then
                eFound = eType
            End If
        End If
        If eFound = eType Then
            FindClassInterface = g_aTypes(eClass).Interfaces(lIdx)
            Exit For
        End If
    Next
End Function

'--- the view of an object for an interface that its class implements, without a new reference. 0 if there is none
Public Function FindView(ByVal lpObject As LongPtr, ByVal eType As UcsDataTypeEnum) As LongPtr
    Dim lFirst          As LongPtr

    eType = FindClassInterface(GetObjectType(lpObject), eType)
    If eType = ucsTypNone Then
        Exit Function
    ElseIf g_aTypes(eType).FirstMethod = 0 Then
        Exit Function
    End If
    lFirst = GetViewsPlace(lpObject)
    FindView = g_uMem.Pointers(lFirst)
    Do While FindView <> 0
        If g_uMem.Longs(FindView \ 4 + ucsVwpType) = eType Then
            Exit Function
        End If
        FindView = g_uMem.Pointers(FindView \ 4 + ucsVwpNext)
    Loop
    pvAddEntries g_aTypes(eType).MethodCount
    FindView = AllocMemory(LNG_VIEW_SIZE)
    g_uMem.Pointers(FindView \ 4) = IIf(g_aTypes(eType).FirstMethod > IDX_INVOKE, m_lpDispatch, m_lpDirect)
    g_uMem.Pointers(FindView \ 4 + ucsVwpObject) = lpObject
    g_uMem.Pointers(FindView \ 4 + ucsVwpNext) = g_uMem.Pointers(lFirst)
    g_uMem.Longs(FindView \ 4 + ucsVwpType) = eType
    g_uMem.Pointers(lFirst) = FindView
End Function

'--- what the address of an object is for a variable of a class that it implements, without a new reference. In VB6 such a
'--- variable has a table with the methods of that class
Public Function GetClassView(ByVal lpObject As LongPtr, ByVal eClass As UcsDataTypeEnum) As LongPtr
    Dim lFirst          As LongPtr

    GetClassView = lpObject
    If Not IsOwnObject(lpObject) Or GetViewTable(eClass) = 0 Then
        Exit Function
    ElseIf GetObjectType(lpObject) = eClass Or FindClassInterface(GetObjectType(lpObject), eClass) = ucsTypNone Then
        Exit Function
    End If
    lFirst = GetViewsPlace(lpObject)
    GetClassView = g_uMem.Pointers(lFirst)
    Do While GetClassView <> 0
        If g_uMem.Longs(GetClassView \ 4 + ucsVwpType) = eClass Then
            Exit Function
        End If
        GetClassView = g_uMem.Pointers(GetClassView \ 4 + ucsVwpNext)
    Loop
    GetClassView = AllocMemory(LNG_VIEW_SIZE)
    g_uMem.Pointers(GetClassView \ 4) = GetViewTable(eClass)
    g_uMem.Pointers(GetClassView \ 4 + ucsVwpObject) = lpObject
    g_uMem.Pointers(GetClassView \ 4 + ucsVwpNext) = g_uMem.Pointers(lFirst)
    g_uMem.Longs(GetClassView \ 4 + ucsVwpType) = eClass
    g_uMem.Pointers(lFirst) = GetClassView
End Function

'--- those that the tables of all views start with
Public Function GetViewMethod(ByVal lIndex As Long) As LongPtr
    GetViewMethod = m_aDispatch(lIndex)
End Function

'--- the same for outside code, lpIid is the address of a GUID
Public Function FindViewById(ByVal lpObject As LongPtr, ByVal lpIid As LongPtr) As LongPtr
    Dim eClass          As UcsDataTypeEnum
    Dim lIdx            As Long

    eClass = GetObjectType(lpObject)
    For lIdx = 1 To g_aTypes(eClass).InterfaceCount
        If g_aTypes(g_aTypes(eClass).Interfaces(lIdx)).FirstMethod <> 0 Then
            If pvIsSameId(g_aTypes(g_aTypes(eClass).Interfaces(lIdx)).InterfaceId, lpIid) Then
                FindViewById = FindView(lpObject, g_aTypes(eClass).Interfaces(lIdx))
                Exit For
            End If
        End If
    Next
End Function

Public Sub ReleaseViews(ByVal lpObject As LongPtr)
    Dim lFirst          As LongPtr
    Dim lpView          As LongPtr

    lFirst = GetViewsPlace(lpObject)
    Do While g_uMem.Pointers(lFirst) <> 0
        lpView = g_uMem.Pointers(lFirst)
        g_uMem.Pointers(lFirst) = g_uMem.Pointers(lpView \ 4 + ucsVwpNext)
        g_uMem.Pointers(lpView \ 4) = 0
        FreeMemory lpView
    Loop
End Sub

Private Sub pvAddEntries(ByVal lCount As Long)
    Dim lpEntry         As LongPtr

    Do While m_lEntries < lCount
        lpEntry = AddMethodEntry(m_lEntries)
        m_lEntries = m_lEntries + 1
        m_aDirect(IDX_RELEASE + m_lEntries) = lpEntry
        m_aDispatch(IDX_INVOKE + m_lEntries) = lpEntry
    Loop
End Sub

'--- the method of the class for one of the interface, 0 if there is none
Public Function GetLinkedMethod(ByVal eClass As UcsDataTypeEnum, ByVal eInterface As UcsDataTypeEnum, ByVal lMethod As Long) As Long
    Dim lIdx            As Long

    For lIdx = 1 To m_lLinks
        If m_aLinks(lIdx).ClassType = eClass And m_aLinks(lIdx).InterfaceType = eInterface Then
            Exit For
        End If
    Next
    If lIdx > m_lLinks Then
        m_lLinks = lIdx
        If m_lLinks > UBound(m_aLinks) Then
            ReDim Preserve m_aLinks(1 To 2 * m_lLinks) As UcsLinkType
        End If
        m_aLinks(lIdx).ClassType = eClass
        m_aLinks(lIdx).InterfaceType = eInterface
        m_aLinks(lIdx).Serial = g_lTypesSerial - 1
    End If
    If m_aLinks(lIdx).Serial <> g_lTypesSerial Then
        pvFillLink m_aLinks(lIdx)
    End If
    If lMethod > 0 And lMethod <= UBound(m_aLinks(lIdx).Methods) Then
        GetLinkedMethod = m_aLinks(lIdx).Methods(lMethod)
    End If
End Function

Private Sub pvFillLink(uLink As UcsLinkType)
    Dim sPrefix         As String
    Dim lIdx            As Long
    Dim lJdx            As Long

    uLink.Serial = g_lTypesSerial
    ReDim uLink.Methods(0 To g_aTypes(uLink.InterfaceType).MethodCount) As Long
    sPrefix = GetMemberPrefix(g_aTypes(uLink.InterfaceType).Name)
    For lIdx = 1 To g_aTypes(uLink.InterfaceType).MethodCount
        With g_aTypes(uLink.ClassType)
            For lJdx = 1 To .MethodCount
                If .Methods(lJdx).Kind = g_aTypes(uLink.InterfaceType).Methods(lIdx).Kind Then
                    If StrComp(.Methods(lJdx).Name, sPrefix & g_aTypes(uLink.InterfaceType).Methods(lIdx).Name, vbTextCompare) = 0 Then
                        uLink.Methods(lIdx) = lJdx
                        Exit For
                    End If
                End If
            Next
        End With
    Next
End Sub

'--- the method of an interface with this name, or the default one. Kinds has one or more bits of UcsMemberEnum
Public Function FindInterfaceMethod(ByVal eInterface As UcsDataTypeEnum, sName As String, ByVal lKinds As Long) As Long
    Dim lIdx            As Long

    With g_aTypes(eInterface)
        For lIdx = 1 To .MethodCount
            If (.Methods(lIdx).Kind And lKinds) <> 0 Then
                If LenB(sName) = 0 And .Methods(lIdx).Target = 0 Or LenB(sName) <> 0 And StrComp(.Methods(lIdx).Name, sName, vbTextCompare) = 0 Then
                    FindInterfaceMethod = lIdx
                    Exit For
                End If
            End If
        Next
    End With
End Function

'--- the name of the member with this number in the type library
Public Function GetInterfaceMemberName(ByVal eInterface As UcsDataTypeEnum, ByVal lId As Long, sName As String) As Boolean
    Dim lIdx            As Long

    With g_aTypes(eInterface)
        For lIdx = 1 To .MethodCount
            If .Methods(lIdx).Target = lId And LenB(.Methods(lIdx).Name) <> 0 Then
                sName = .Methods(lIdx).Name
                GetInterfaceMemberName = True
                Exit For
            End If
        Next
    End With
End Function

'--- the place of a parameter from 0, -1 if there is none
Public Function FindInterfaceParameter(ByVal eInterface As UcsDataTypeEnum, ByVal lMethod As Long, sName As String) As Long
    Dim vElem           As Variant

    For Each vElem In Split(g_aTypes(eInterface).Methods(lMethod).ParamNames, ",")
        If StrComp(vElem, sName, vbTextCompare) = 0 Then
            Exit Function
        End If
        FindInterfaceParameter = FindInterfaceParameter + 1
    Next
    FindInterfaceParameter = -1
End Function

'--- leaves the description for programs that ask for it. The result is an HRESULT
Public Function LeaveErrorInfo(ByVal eError As UcsErrorEnum) As Long
    Dim lpError         As LongPtr
    Dim lpInfo          As LongPtr

    LeaveErrorInfo = eError
    If eError > 0 And eError <= LNG_MAX_ERROR Then
        LeaveErrorInfo = LNG_FACILITY_VB Or eError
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

'--- ISupportErrorInfo is the same for all objects, 0 when lpIid is the id of something else
Public Function GetErrorSupport(ByVal lpIid As LongPtr) As LongPtr
    If pvIsSameId(STR_IID_ISUPPORTERRORINFO, lpIid) Then
        GetErrorSupport = VarPtr(m_lpSupport)
    End If
End Function

Private Function pvIsSameId(sId As String, ByVal lpId As LongPtr) As Boolean
    Dim aId(0 To 3)     As Long
    Dim aOther(0 To 3)  As Long

    If CLSIDFromString(StrPtr(sId), VarPtr(aId(0))) = S_OK Then
        Call CopyMemory(VarPtr(aOther(0)), lpId, 16)
        pvIsSameId = (aId(0) = aOther(0) And aId(1) = aOther(1) And aId(2) = aOther(2) And aId(3) = aOther(3))
    End If
End Function

Private Function pvGetAddress(ByVal lpFunction As LongPtr) As LongPtr
    pvGetAddress = lpFunction
End Function

'--- methods for COM. A program can put another table in a view, so they do not check what lpThis is

'--- the object answers for all interfaces but this one, so that IUnknown is the same for all views
Private Function pvQueryInterface(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, lpObject As LongPtr) As Long
    lpObject = 0
    pvQueryInterface = E_NOINTERFACE
    If Not g_bMapped Then
        Exit Function
    End If
    lpObject = GetErrorSupport(lpIid)
    If lpObject <> 0 Then
        pvQueryInterface = S_OK
    ElseIf pvIsSameId(g_aTypes(g_uMem.Longs(lpThis \ 4 + ucsVwpType)).InterfaceId, lpIid) Then
        AddReference lpThis
        lpObject = lpThis
        pvQueryInterface = S_OK
    ElseIf g_aTypes(g_uMem.Longs(lpThis \ 4 + ucsVwpType)).InterfaceId = STR_IID_CONTAINER And GetLibraryObject(g_uMem.Pointers(lpThis \ 4 + ucsVwpObject)) <> 0 Then
        '--- the form, which is a class of the program without this interface
        pvQueryInterface = CallInterface(GetLibraryObject(g_uMem.Pointers(lpThis \ 4 + ucsVwpObject)), IDX_QUERY_INTERFACE, lpIid, VarPtr(lpObject))
    Else
        pvQueryInterface = CallInterface(GetOuterObject(g_uMem.Pointers(lpThis \ 4 + ucsVwpObject)), IDX_QUERY_INTERFACE, lpIid, VarPtr(lpObject))
    End If
End Function

Private Function pvAddRef(ByVal lpThis As LongPtr) As Long
    If g_bMapped Then
        pvAddRef = CallInterface(g_uMem.Pointers(lpThis \ 4 + ucsVwpObject), IDX_ADD_REF)
    End If
End Function

Private Function pvRelease(ByVal lpThis As LongPtr) As Long
    If g_bMapped Then
        pvRelease = CallInterface(g_uMem.Pointers(lpThis \ 4 + ucsVwpObject), IDX_RELEASE)
    End If
End Function

Private Function pvGetTypeInfoCount(ByVal lpThis As LongPtr, lCount As Long) As Long
    lCount = 0
End Function

Private Function pvGetTypeInfo(ByVal lpThis As LongPtr, ByVal lIndex As Long, ByVal lLocale As Long, ByVal lpInfo As LongPtr) As Long
    pvGetTypeInfo = E_NOTIMPL
    If g_bMapped And lpInfo <> 0 Then
        g_uMem.Pointers(lpInfo \ 4) = 0
    End If
End Function

'--- the first name is the member, the rest are its parameters. The numbers are those of the type library
Private Function pvGetIDsOfNames(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, ByVal lpNames As LongPtr, ByVal lCount As Long, ByVal lLocale As Long, ByVal lpIds As LongPtr) As Long
    Dim lMethod         As Long
    Dim lIdx            As Long
    Dim lId             As Long

    pvGetIDsOfNames = E_FAIL
    If Not g_bMapped Or lCount < 1 Then
        Exit Function
    End If
    pvGetIDsOfNames = DISP_E_UNKNOWNNAME
    For lIdx = 0 To lCount - 1
        g_uMem.Longs(lpIds \ 4 + lIdx) = -1
    Next
    lMethod = FindInterfaceMethod(g_uMem.Longs(lpThis \ 4 + ucsVwpType), GetTextAt(g_uMem.Pointers(lpNames \ 4)), ucsMbrMethod Or ucsMbrGet Or ucsMbrLet Or ucsMbrSet)
    If lMethod = 0 Then
        Exit Function
    End If
    g_uMem.Longs(lpIds \ 4) = g_aTypes(g_uMem.Longs(lpThis \ 4 + ucsVwpType)).Methods(lMethod).Target
    For lIdx = 1 To lCount - 1
        lId = FindInterfaceParameter(g_uMem.Longs(lpThis \ 4 + ucsVwpType), lMethod, GetTextAt(g_uMem.Pointers(lpNames \ 4 + lIdx * (LenB(lpNames) \ 4))))
        If lId < 0 Then
            Exit Function
        End If
        g_uMem.Longs(lpIds \ 4 + lIdx) = lId
    Next
    pvGetIDsOfNames = S_OK
End Function

Private Function pvInvoke(ByVal lpThis As LongPtr, ByVal lMember As Long, ByVal lpIid As LongPtr, ByVal lLocale As Long, ByVal lFlags As Long, ByVal lpParams As LongPtr, ByVal lpResult As LongPtr, ByVal lpInfo As LongPtr, ByVal lpArgument As LongPtr) As Long
    pvInvoke = E_FAIL
    If g_bMapped Then
        pvInvoke = CallMember(lpThis, lMember, lFlags, lpParams, lpResult, lpInfo, lpArgument)
    End If
End Function

Private Function pvQuerySupport(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, lpObject As LongPtr) As Long
    lpObject = GetErrorSupport(lpIid)
    pvQuerySupport = IIf(lpObject <> 0, S_OK, E_NOINTERFACE)
End Function

Private Function pvKeepSupport(ByVal lpThis As LongPtr) As Long
    pvKeepSupport = 1
End Function

Private Function pvSupportsErrorInfo(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr) As Long
    pvSupportsErrorInfo = S_OK
End Function
