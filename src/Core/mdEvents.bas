Attribute VB_Name = "mdEvents"
'=========================================================================
'
' VeryBasic
'
' Connections between the objects in WithEvents variables and the
' procedures that handle their events. An object from outside gets a small
' COM object for its connection point, see UcsSinkType for its memory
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

Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, ByVal pclsid As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

'--- interfaces
Private Const STR_IID_CONTAINER         As String = "{B196B284-BAB4-101A-B69C-00AA00341D07}"
'--- places of methods
Private Const LNG_FIND_CONNECTION_POINT As Long = 4
Private Const LNG_ADVISE                As Long = 5
Private Const LNG_UNADVISE              As Long = 6
'--- places in a sink
#If Win64 Then
Private Const LNG_SINK_REFERENCES       As Long = 2
Private Const LNG_SINK_TYPE             As Long = 3
Private Const LNG_SINK_OWNER            As Long = 4
Private Const LNG_SINK_ELEMENT          As Long = 6
Private Const LNG_SINK_INDEX            As Long = 7
Private Const LNG_SINK_SIZE             As Long = 32
#Else
Private Const LNG_SINK_REFERENCES       As Long = 1
Private Const LNG_SINK_TYPE             As Long = 2
Private Const LNG_SINK_OWNER            As Long = 3
Private Const LNG_SINK_ELEMENT          As Long = 4
Private Const LNG_SINK_INDEX            As Long = 5
Private Const LNG_SINK_SIZE             As Long = 24
#End If
Private Const LNG_SLOT                  As Long = LNG_SLOT_SIZE \ 4

Private m_aConnections()            As UcsConnectionType
Private m_lConnections              As Long
Private m_lSerial                   As Long
Private m_aMethods(0 To IDX_INVOKE) As LongPtr
Private m_lpMethods                 As LongPtr

'--- Owner is the object with the variable or 0. Index is for an element of an array, which Variable has. Sink, Point
'--- and Cookie are for objects from outside
Private Type UcsConnectionType
    Serial              As Long
    Source              As LongPtr
    DataType            As UcsDataTypeEnum
    Owner               As LongPtr
    Variable            As LongPtr
    IsElement           As Boolean
    Index               As Long
    Sink                As LongPtr
    Point               As LongPtr
    Cookie              As Long
End Type

'=========================================================================
' Functions
'=========================================================================

Public Sub InitEvents()
    If m_lpMethods = 0 Then
        m_aMethods(IDX_QUERY_INTERFACE) = pvGetAddress(AddressOf pvQueryInterface)
        m_aMethods(IDX_ADD_REF) = pvGetAddress(AddressOf pvAddRef)
        m_aMethods(IDX_RELEASE) = pvGetAddress(AddressOf pvRelease)
        m_aMethods(IDX_GET_TYPE_INFO_COUNT) = pvGetAddress(AddressOf pvGetTypeInfoCount)
        m_aMethods(IDX_GET_TYPE_INFO) = pvGetAddress(AddressOf pvGetTypeInfo)
        m_aMethods(IDX_GET_IDS_OF_NAMES) = pvGetAddress(AddressOf pvGetIDsOfNames)
        m_aMethods(IDX_INVOKE) = pvGetAddress(AddressOf pvInvoke)
        m_lpMethods = VarPtr(m_aMethods(0))
    End If
    ReDim m_aConnections(1 To 16) As UcsConnectionType
    m_lConnections = 0
    m_lSerial = 0
End Sub

'--- on the stack are the object, the owner of the variable and the address of the variable
Public Function StoreSink(ByVal eType As UcsDataTypeEnum, lTop As LongPtr) As UcsErrorEnum
    Dim lpVariable      As LongPtr
    Dim lpObject        As LongPtr

    lpVariable = g_uMem.Pointers(lTop)
    lpObject = g_uMem.Pointers(lTop - 2 * LNG_SLOT)
    ReleaseMemory eType, lpVariable
    If lpObject <> 0 Then
        StoreSink = ConnectSink(eType, g_uMem.Pointers(lTop - LNG_SLOT), lpVariable, lpObject)
    End If
    If StoreSink = ucsErrNone Then
        g_uMem.Pointers(lpVariable \ 4) = lpObject
        lTop = lTop - 3 * LNG_SLOT
    End If
End Function

'--- the same with an index on top. The array can move later, so an element is known by the variable and its index
Public Function StoreSinkElement(ByVal eType As UcsDataTypeEnum, lTop As LongPtr) As UcsErrorEnum
    Dim lpVariable      As LongPtr
    Dim lpObject        As LongPtr
    Dim lpElement       As LongPtr
    Dim lpOld           As LongPtr

    lpVariable = g_uMem.Pointers(lTop - LNG_SLOT)
    lpObject = g_uMem.Pointers(lTop - 3 * LNG_SLOT)
    StoreSinkElement = GetElementAddress(g_uMem.Pointers(lpVariable \ 4), lTop, 1, lpElement)
    If StoreSinkElement <> ucsErrNone Then
        Exit Function
    End If
    DisconnectElements lpVariable, g_uMem.Longs(lTop), g_uMem.Longs(lTop)
    If lpObject <> 0 Then
        ConnectSink eType, g_uMem.Pointers(lTop - 2 * LNG_SLOT), lpVariable, lpObject, IsElement:=True, Index:=g_uMem.Longs(lTop)
    End If
    lpOld = g_uMem.Pointers(lpElement \ 4)
    g_uMem.Pointers(lpElement \ 4) = lpObject
    lTop = lTop - 4 * LNG_SLOT
    ReleaseReference lpOld
End Function

Public Function ConnectSink(ByVal eType As UcsDataTypeEnum, ByVal lpOwner As LongPtr, ByVal lpVariable As LongPtr, ByVal lpObject As LongPtr, Optional ByVal IsElement As Boolean, Optional ByVal Index As Long) As UcsErrorEnum
    Dim uConnection     As UcsConnectionType

    uConnection.Source = lpObject
    uConnection.DataType = eType
    uConnection.Owner = lpOwner
    uConnection.Variable = lpVariable
    uConnection.IsElement = IsElement
    uConnection.Index = Index
    If LenB(g_aTypes(eType).InterfaceId) <> 0 Then
        If Not pvAdvise(uConnection) Then
            ConnectSink = ucsErrNoEventSource
            Exit Function
        End If
    End If
    m_lSerial = m_lSerial + 1
    uConnection.Serial = m_lSerial
    m_lConnections = m_lConnections + 1
    If m_lConnections > UBound(m_aConnections) Then
        ReDim Preserve m_aConnections(1 To 2 * m_lConnections) As UcsConnectionType
    End If
    m_aConnections(m_lConnections) = uConnection
    If LenB(g_aTypes(eType).InterfaceId) = 0 And g_aTypes(eType).BaseField <> 0 Then
        '--- the events of an object from a type library that the class adds to its own
        If GetLibraryObject(lpObject) <> 0 Then
            ConnectSink = ConnectSink(g_aTypes(eType).BaseField, lpOwner, lpVariable, GetLibraryObject(lpObject), IsElement:=IsElement, Index:=Index)
        End If
    End If
End Function

'--- after an edit a variable with another type has the value of the old one
Public Sub RestoreSink(ByVal eType As UcsDataTypeEnum, ByVal lpOwner As LongPtr, ByVal lpVariable As LongPtr)
    Dim lpArray         As LongPtr
    Dim lFirst          As Long
    Dim lIdx            As Long
    Dim lpObject        As LongPtr

    If GetTypeKind(g_aTypes, eType) = ucsKndSink Then
        If g_uMem.Pointers(lpVariable \ 4) <> 0 Then
            ConnectSink eType, lpOwner, lpVariable, g_uMem.Pointers(lpVariable \ 4)
        End If
    ElseIf IsSinkArray(eType) Then
        lpArray = g_uMem.Pointers(lpVariable \ 4)
        If GetArrayBound(lpArray, 1, False, lFirst) = ucsErrNone Then
            For lIdx = 0 To CountArrayElements(lpArray) - 1
                lpObject = g_uMem.Pointers(GetItemAddress(lpArray, lIdx) \ 4)
                If lpObject <> 0 Then
                    ConnectSink g_aTypes(eType).ElementType, lpOwner, lpVariable, lpObject, IsElement:=True, Index:=lFirst + lIdx
                End If
            Next
        End If
    End If
End Sub

Public Function IsSinkArray(ByVal eType As UcsDataTypeEnum) As Boolean
    If GetTypeKind(g_aTypes, eType) = ucsKndArray Then
        IsSinkArray = (GetTypeKind(g_aTypes, g_aTypes(eType).ElementType) = ucsKndSink)
    End If
End Function

Public Sub DisconnectSink(ByVal lpVariable As LongPtr)
    Dim lIdx            As Long

    For lIdx = m_lConnections To 1 Step -1
        If m_aConnections(lIdx).Variable = lpVariable Then
            pvDisconnect lIdx
        End If
    Next
End Sub

'--- without a last one all elements from the first one on
Public Sub DisconnectElements(ByVal lpVariable As LongPtr, ByVal lFirst As Long, Optional ByVal Last As Long = &H7FFFFFFF)
    Dim lIdx            As Long

    For lIdx = m_lConnections To 1 Step -1
        If m_aConnections(lIdx).Variable = lpVariable And m_aConnections(lIdx).IsElement And m_aConnections(lIdx).Index >= lFirst And m_aConnections(lIdx).Index <= Last Then
            pvDisconnect lIdx
        End If
    Next
End Sub

Private Sub pvDisconnect(ByVal lIdx As Long)
    Dim uConnection     As UcsConnectionType

    uConnection = m_aConnections(lIdx)
    m_lConnections = m_lConnections - 1
    For lIdx = lIdx To m_lConnections
        m_aConnections(lIdx) = m_aConnections(lIdx + 1)
    Next
    If uConnection.Point <> 0 Then
        g_uMem.Longs(uConnection.Sink \ 4 + LNG_SINK_TYPE) = 0
        CallInterface uConnection.Point, LNG_UNADVISE, uConnection.Cookie
        CallInterface uConnection.Point, IDX_RELEASE
        pvRelease uConnection.Sink
    End If
End Sub

Public Function GetLastSerial() As Long
    GetLastSerial = m_lSerial
End Function

'--- the next connection of an object after lSerial that has a procedure for the event
Public Function FindEventHandler(ByVal lpSource As LongPtr, ByVal lEvent As Long, ByVal lLimit As Long, lSerial As Long, lProcedure As Long, lpOwner As LongPtr, bElement As Boolean, lIndex As Long) As Boolean
    Dim lIdx            As Long
    Dim lMethod         As Long

    For lIdx = 1 To m_lConnections
        If m_aConnections(lIdx).Serial > lLimit Then
            Exit For
        ElseIf m_aConnections(lIdx).Serial > lSerial And (m_aConnections(lIdx).Source = lpSource Or pvHasBase(m_aConnections(lIdx).DataType)) Then
            lMethod = pvFindMethod(m_aConnections(lIdx).DataType, lEvent)
            If lMethod <> 0 And m_aConnections(lIdx).Source <> lpSource Then
                If Not pvIsBaseOf(m_aConnections(lIdx).Source, lpSource) Then
                    lMethod = 0
                End If
            End If
            If lMethod <> 0 Then
                lSerial = m_aConnections(lIdx).Serial
                lProcedure = g_aTypes(m_aConnections(lIdx).DataType).Methods(lMethod).Procedure
                lpOwner = m_aConnections(lIdx).Owner
                bElement = m_aConnections(lIdx).IsElement
                lIndex = m_aConnections(lIdx).Index
                FindEventHandler = True
                Exit Function
            End If
        End If
    Next
End Function

Private Function pvHasBase(ByVal eType As UcsDataTypeEnum) As Boolean
    If g_aTypes(eType).ElementType >= LNG_TYPE_FIRST Then
        pvHasBase = (g_aTypes(g_aTypes(eType).ElementType).BaseField <> 0)
    End If
End Function

'--- the events of the object that VB_Base names are also those of the one that has it
Private Function pvIsBaseOf(ByVal lpObject As LongPtr, ByVal lpBase As LongPtr) As Boolean
    Do While lpObject <> 0 And Not pvIsBaseOf
        lpObject = GetBaseObject(lpObject)
        pvIsBaseOf = (lpObject = lpBase)
    Loop
End Function

Private Function pvFindMethod(ByVal eType As UcsDataTypeEnum, ByVal lEvent As Long) As Long
    Dim lIdx            As Long

    With g_aTypes(eType)
        For lIdx = 1 To .MethodCount
            If .Methods(lIdx).Target = lEvent Then
                pvFindMethod = lIdx
                Exit For
            End If
        Next
    End With
End Function

'--- objects from outside

'--- a sink starts with the address of its methods. Its type is 0 after it is disconnected, LNG_SINK_ELEMENT is 1
'--- for an element of an array
Private Function pvAdvise(uConnection As UcsConnectionType) As Boolean
    Dim lpContainer     As LongPtr
    Dim aEvents(0 To 3) As Long

    lpContainer = QueryObject(uConnection.Source, STR_IID_CONTAINER)
    If lpContainer = 0 Then
        Exit Function
    End If
    If CLSIDFromString(StrPtr(g_aTypes(uConnection.DataType).InterfaceId), VarPtr(aEvents(0))) = S_OK Then
        If CallInterface(lpContainer, LNG_FIND_CONNECTION_POINT, VarPtr(aEvents(0)), VarPtr(uConnection.Point)) <> S_OK Then
            uConnection.Point = 0
        End If
    End If
    CallInterface lpContainer, IDX_RELEASE
    If uConnection.Point <> 0 Then
        uConnection.Sink = AllocMemory(LNG_SINK_SIZE)
        g_uMem.Pointers(uConnection.Sink \ 4) = m_lpMethods
        g_uMem.Longs(uConnection.Sink \ 4 + LNG_SINK_REFERENCES) = 1
        g_uMem.Longs(uConnection.Sink \ 4 + LNG_SINK_TYPE) = uConnection.DataType
        g_uMem.Pointers(uConnection.Sink \ 4 + LNG_SINK_OWNER) = uConnection.Owner
        g_uMem.Longs(uConnection.Sink \ 4 + LNG_SINK_ELEMENT) = Abs(uConnection.IsElement)
        g_uMem.Longs(uConnection.Sink \ 4 + LNG_SINK_INDEX) = uConnection.Index
        pvAdvise = (CallInterface(uConnection.Point, LNG_ADVISE, uConnection.Sink, VarPtr(uConnection.Cookie)) = S_OK)
        If Not pvAdvise Then
            CallInterface uConnection.Point, IDX_RELEASE
            pvRelease uConnection.Sink
        End If
    End If
End Function

Private Function pvGetAddress(ByVal lpFunction As LongPtr) As LongPtr
    pvGetAddress = lpFunction
End Function

Private Function pvQueryInterface(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, lpObject As LongPtr) As Long
    Dim eType           As UcsDataTypeEnum
    Dim aEvents(0 To 3) As Long
    Dim lIdx            As Long

    lpObject = 0
    pvQueryInterface = E_NOINTERFACE
    If Not g_bMapped Then
        Exit Function
    End If
    eType = g_uMem.Longs(lpThis \ 4 + LNG_SINK_TYPE)
    If eType <> 0 Then
        Call CLSIDFromString(StrPtr(g_aTypes(eType).InterfaceId), VarPtr(aEvents(0)))
        For lIdx = 0 To 3
            If g_uMem.Longs(lpIid \ 4 + lIdx) <> aEvents(lIdx) Then
                Exit For
            End If
        Next
    End If
    If lIdx = 4 Or IsDispatchId(lpIid) Then
        pvAddRef lpThis
        lpObject = lpThis
        pvQueryInterface = S_OK
    End If
End Function

Private Function pvAddRef(ByVal lpThis As LongPtr) As Long
    If g_bMapped Then
        pvAddRef = g_uMem.Longs(lpThis \ 4 + LNG_SINK_REFERENCES) + 1
        g_uMem.Longs(lpThis \ 4 + LNG_SINK_REFERENCES) = pvAddRef
    End If
End Function

Private Function pvRelease(ByVal lpThis As LongPtr) As Long
    If g_bMapped Then
        pvRelease = g_uMem.Longs(lpThis \ 4 + LNG_SINK_REFERENCES) - 1
        g_uMem.Longs(lpThis \ 4 + LNG_SINK_REFERENCES) = pvRelease
        If pvRelease = 0 Then
            FreeMemory lpThis
        End If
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

Private Function pvGetIDsOfNames(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, ByVal lpNames As LongPtr, ByVal lCount As Long, ByVal lLocale As Long, ByVal lpIds As LongPtr) As Long
    pvGetIDsOfNames = E_NOTIMPL
End Function

Private Function pvInvoke(ByVal lpThis As LongPtr, ByVal lMember As Long, ByVal lpIid As LongPtr, ByVal lLocale As Long, ByVal lFlags As Long, ByVal lpParams As LongPtr, ByVal lpResult As LongPtr, ByVal lpInfo As LongPtr, ByVal lpArgument As LongPtr) As Long
    Dim eType           As UcsDataTypeEnum
    Dim lMethod         As Long

    If Not g_bMapped Then
        pvInvoke = E_FAIL
        Exit Function
    End If
    eType = g_uMem.Longs(lpThis \ 4 + LNG_SINK_TYPE)
    If eType <> 0 Then
        lMethod = pvFindMethod(eType, lMember)
    End If
    If lMethod = 0 Then
        '--- S_OK as in VB6, for ADO an error means that the program does not agree
        pvInvoke = 0
    ElseIf HandleEvent(g_aTypes(eType).Methods(lMethod).Procedure, g_uMem.Pointers(lpThis \ 4 + LNG_SINK_OWNER), lpParams, HasIndex:=(g_uMem.Longs(lpThis \ 4 + LNG_SINK_ELEMENT) <> 0), Index:=g_uMem.Longs(lpThis \ 4 + LNG_SINK_INDEX)) <> ucsErrNone Then
        pvInvoke = E_FAIL
    End If
End Function
