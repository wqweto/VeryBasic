Attribute VB_Name = "mdLateCalls"
'=========================================================================
'
' VeryBasic
'
' Members that are found by name while the program runs, and the elements
' of arrays in a Variant
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsCollectionEnum
    ucsColNone
    ucsColItem
    ucsColAdd
    ucsColCount
    ucsColRemove
End Enum

'--- ArgCount includes the value of an assignment. Without Name it is the default member or an array element.
'--- The first one, with number 0, is for calls that come from outside. Interface is the class with the member, if the
'--- object has its own version of it. The Found fields are for the next call, valid while g_lTypesSerial is the same
Public Type UcsLateCallType
    Kind                As UcsMemberEnum
    ArgCount            As Long
    Name                As String
    Interface           As String
    Named()             As String
    NamedCount          As Long
    Collection          As UcsCollectionEnum
    FoundSerial         As Long
    FoundType           As UcsDataTypeEnum
    FoundKinds          As Long
    FoundField          As Long
    FoundMethod         As Long
End Type

'=========================================================================
' API
'=========================================================================

Private Const CC_STDCALL                    As Long = 4
Private Const VT_I4                         As Integer = 3
'--- places in the tables of interfaces
Public Const IDX_QUERY_INTERFACE            As Long = 0
Public Const IDX_ADD_REF                    As Long = 1
Public Const IDX_RELEASE                    As Long = 2
Public Const IDX_GET_TYPE_INFO_COUNT        As Long = 3
Private Const IDX_NEXT                      As Long = 3
Public Const IDX_GET_TYPE_INFO              As Long = 4
Public Const IDX_GET_IDS_OF_NAMES           As Long = 5
Public Const IDX_INVOKE                     As Long = 6
'--- for IDispatch
Public Const DISPID_NEWENUM                 As Long = -4
Private Const DISPID_PROPERTYPUT            As Long = -3
Private Const DISPID_VALUE                  As Long = 0
'--- HRESULT
Private Const DISP_E_MEMBERNOTFOUND         As Long = &H80020003
Private Const DISP_E_TYPEMISMATCH           As Long = &H80020005
Private Const DISP_E_UNKNOWNNAME            As Long = &H80020006
Private Const DISP_E_NONAMEDARGS            As Long = &H80020007
Private Const DISP_E_EXCEPTION              As Long = &H80020009
Private Const DISP_E_OVERFLOW               As Long = &H8002000A
Private Const DISP_E_BADINDEX               As Long = &H8002000B
Private Const DISP_E_BADPARAMCOUNT          As Long = &H8002000E
Private Const DISP_E_PARAMNOTOPTIONAL       As Long = &H8002000F

Private Declare Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As LongPtr, ByVal oVft As Long, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, ByVal prgvt As LongPtr, ByVal prgpvarg As LongPtr, pvargResult As Variant) As Long
Private Declare Function GetUserDefaultLCID Lib "kernel32" () As Long

Private Type DISPPARAMS
    rgvarg              As LongPtr
    rgdispidNamedArgs   As LongPtr
    cArgs               As Long
    cNamedArgs          As Long
End Type

Private Type EXCEPINFO
    wCode               As Integer
    wReserved           As Integer
    bstrSource          As String
    bstrDescription     As String
    bstrHelpFile        As String
    dwHelpContext       As Long
    pvReserved          As LongPtr
    pfnDeferredFillIn   As LongPtr
    scode               As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_SLOT                  As Long = LNG_SLOT_SIZE \ 4
Public Const STR_NEWENUM               As String = "_NewEnum"

Public g_aLateCalls()               As UcsLateCallType

Private m_lLateCalls                As Long
Private m_lpCollection              As LongPtr
Private m_aNextTypes(0 To 2)        As Integer
Private m_aNextValues(0 To 11)      As Long
Private m_aNextPointers(0 To 2)     As Long

'=========================================================================
' Functions
'=========================================================================

Public Sub InitLateCalls()
    Dim cEmpty          As Collection
    Dim lIdx            As Long

    ReDim g_aLateCalls(0 To 16) As UcsLateCallType
    m_lLateCalls = 0
    Set cEmpty = New Collection
    m_lpCollection = g_uMem.Longs(ObjPtr(cEmpty) \ 4)
    For lIdx = 0 To UBound(m_aNextTypes)
        m_aNextTypes(lIdx) = VT_I4
        m_aNextPointers(lIdx) = VarPtr(m_aNextValues(LNG_SLOT * lIdx))
    Next
End Sub

'--- the text is made by the compiler: kind, number of arguments, name, names of the last arguments
Public Function AddLateCall(sText As String) As Long
    Dim aParts()        As String
    Dim lIdx            As Long

    aParts = Split(sText, ",")
    m_lLateCalls = m_lLateCalls + 1
    If m_lLateCalls > UBound(g_aLateCalls) Then
        ReDim Preserve g_aLateCalls(0 To 2 * m_lLateCalls) As UcsLateCallType
    End If
    With g_aLateCalls(m_lLateCalls)
        .Kind = CLng(aParts(0))
        .ArgCount = CLng(aParts(1))
        .Name = Mid$(aParts(2), InStr(aParts(2), ".") + 1)
        .Interface = Left$(aParts(2), Len(aParts(2)) - Len(.Name))
        .NamedCount = UBound(aParts) - 2
        .Collection = GetCollectionMember(sText, .ArgCount)
        ReDim .Named(0 To .NamedCount) As String
        For lIdx = 0 To .NamedCount - 1
            .Named(lIdx) = aParts(3 + lIdx)
        Next
    End With
    AddLateCall = m_lLateCalls
End Function

'--- the member of a Collection that the text for AddLateCall can mean, and the number of arguments
Public Function GetCollectionMember(sText As String, lCount As Long) As UcsCollectionEnum
    Dim aParts()        As String

    aParts = Split(sText, ",")
    lCount = CLng(aParts(1))
    If UBound(aParts) <> 2 Or CLng(aParts(0)) <> ucsMbrMethod Then
        Exit Function
    End If
    Select Case LCase$(Mid$(aParts(2), InStr(aParts(2), ".") + 1))
    Case vbNullString, "item"
        If lCount = 1 Then
            GetCollectionMember = ucsColItem
        End If
    Case "add"
        If lCount >= 1 And lCount <= 4 Then
            GetCollectionMember = ucsColAdd
        End If
    Case "count"
        If lCount = 0 Then
            GetCollectionMember = ucsColCount
        End If
    Case "remove"
        If lCount = 1 Then
            GetCollectionMember = ucsColRemove
        End If
    End Select
End Function

'--- the methods of a Collection, by which it is recognized
Public Function GetCollectionTable() As LongPtr
    GetCollectionTable = m_lpCollection
End Function

'--- the most used object from outside. A call that does not look for names is several times faster
Private Function pvCallCollection(cItems As Collection, ByVal eMember As UcsCollectionEnum, ByVal lCount As Long, ByVal lFirst As Long) As UcsErrorEnum
    Const VT_BYREF      As Long = &H4000
    Dim vResult         As Variant
    Dim lIdx            As Long
    Dim lTarget         As Long

    On Error GoTo EH
    '--- an argument that is left out or refers to a variable has to come itself, not in a Variant that refers to it
    For lIdx = lFirst + LNG_SLOT To lFirst + lCount * LNG_SLOT Step LNG_SLOT
        lTarget = GetVariantTarget(lIdx * 4) \ 4
        If IsMissingVariant(lTarget) Then
            PushSpecialVariant 2, lIdx
        ElseIf lTarget <> lIdx Then
            If (g_uMem.Ints(lTarget * 2) And VT_BYREF) <> 0 Then
                MoveVariant lIdx, lTarget
            End If
        End If
    Next
    With g_uMem
        lIdx = lFirst \ 4 + 1
        Select Case eMember
        Case ucsColItem
            pvTakeVariant vResult, cItems.Item(.Variants(lIdx))
        Case ucsColCount
            vResult = cItems.Count
        Case ucsColRemove
            cItems.Remove .Variants(lIdx)
        Case Else
            Select Case lCount
            Case 1
                cItems.Add .Variants(lIdx)
            Case 2
                cItems.Add .Variants(lIdx), .Variants(lIdx + 1)
            Case 3
                cItems.Add .Variants(lIdx), .Variants(lIdx + 1), .Variants(lIdx + 2)
            Case Else
                cItems.Add .Variants(lIdx), .Variants(lIdx + 1), .Variants(lIdx + 2), .Variants(lIdx + 3)
            End Select
        End Select
    End With
    ReleaseVariant lFirst
    pvTakeVariant g_uMem.Variants(lFirst \ 4), vResult
    Exit Function
EH:
    pvCallCollection = Err.Number
End Function

'--- moves the value, an object is not asked for its default member
Private Sub pvTakeVariant(vTarget As Variant, vValue As Variant)
    MoveVariant VarPtr(vTarget) \ 4, VarPtr(vValue) \ 4
    g_uMem.Longs(VarPtr(vValue) \ 4) = 0
End Sub

'--- the object is in the slot lFirst, the arguments behind it. The result replaces the object
Public Function InvokeObject(ByVal lCall As Long, ByVal lFirst As Long) As UcsErrorEnum
    Dim oObject         As Object
    Dim lIdx            As Long
    Dim vResult         As Variant
    Dim aArgs()         As Variant
    Dim aNames()        As Long
    Dim aIds()          As Long
    Dim hResult         As Long

    Set oObject = GetObjectAt(GetVariantObject(lFirst))
    If g_aLateCalls(lCall).Collection <> 0 And g_uMem.Longs(ObjPtr(oObject) \ 4) = m_lpCollection Then
        InvokeObject = pvCallCollection(oObject, g_aLateCalls(lCall).Collection, g_aLateCalls(lCall).ArgCount, lFirst)
        Exit Function
    End If
    With g_aLateCalls(lCall)
        ReDim aNames(0 To .NamedCount) As Long
        ReDim aIds(0 To .NamedCount) As Long
        aNames(0) = StrPtr(.Name)
        For lIdx = 1 To .NamedCount
            aNames(lIdx) = StrPtr(.Named(lIdx - 1))
        Next
        aIds(0) = DISPID_VALUE
        If .Name = STR_NEWENUM Then
            aIds(0) = DISPID_NEWENUM
        ElseIf LenB(.Name) <> 0 Then
            hResult = pvGetMemberIds(oObject, aNames, .NamedCount + 1, aIds)
        End If
        If hResult = 0 Then
            '--- the last argument comes first
            ReDim aArgs(0 To .ArgCount) As Variant
            For lIdx = 0 To .ArgCount - 1
                MoveVariant VarPtr(aArgs(lIdx)) \ 4, lFirst + (.ArgCount - lIdx) * LNG_SLOT
                g_uMem.Longs(lFirst + (.ArgCount - lIdx) * LNG_SLOT) = 0
            Next
            InvokeObject = pvInvoke(oObject, .Kind, aArgs, .ArgCount, aIds, .NamedCount, vResult)
        Else
            InvokeObject = GetAutomationError(hResult)
        End If
    End With
    If InvokeObject = ucsErrNone Then
        ReleaseVariant lFirst
        MoveVariant lFirst, VarPtr(vResult) \ 4
        g_uMem.Longs(VarPtr(vResult) \ 4) = 0
    End If
End Function

'--- an object is replaced by the value of its default member
Public Function TakeDefaultValue(ByVal lTop As Long) As UcsErrorEnum
    Dim oObject         As Object
    Dim aArgs(0 To 0)   As Variant
    Dim aIds(0 To 0)    As Long
    Dim vResult         As Variant

    Set oObject = GetObjectAt(FindOwner(GetVariantObject(lTop), vbNullString, ucsMbrMethod Or ucsMbrGet))
    If oObject Is Nothing Then
        TakeDefaultValue = ucsErrObjectNotSet
    Else
        TakeDefaultValue = pvInvoke(oObject, ucsMbrMethod, aArgs, 0, aIds, 0, vResult)
        If TakeDefaultValue = ucsErrNone Then
            ReleaseVariant lTop
            LoadVariant lTop, VarPtr(vResult)
        End If
    End If
End Function

'--- CallByName. The arguments are Variants in an array
Public Function InvokeByName(ByVal lpObject As LongPtr, sName As String, ByVal eKind As UcsMemberEnum, ByVal lpArray As LongPtr, vResult As Variant) As UcsErrorEnum
    Dim oObject         As Object
    Dim aNames(0 To 0)  As Long
    Dim aIds(0 To 0)    As Long
    Dim hResult         As Long
    Dim lCount          As Long
    Dim aArgs()         As Variant
    Dim lIdx            As Long

    If lpObject = 0 Then
        InvokeByName = ucsErrObjectNotSet
        Exit Function
    End If
    Set oObject = GetObjectAt(FindOwner(lpObject, sName, ucsMbrMethod Or ucsMbrGet Or ucsMbrLet Or ucsMbrSet))
    aNames(0) = StrPtr(sName)
    hResult = pvGetMemberIds(oObject, aNames, 1, aIds)
    If hResult <> 0 Then
        InvokeByName = GetAutomationError(hResult)
        Exit Function
    End If
    lCount = CountArrayElements(lpArray)
    ReDim aArgs(0 To lCount) As Variant
    For lIdx = 0 To lCount - 1
        LoadVariant VarPtr(aArgs(lCount - 1 - lIdx)) \ 4, GetItemAddress(lpArray, lIdx)
    Next
    InvokeByName = pvInvoke(oObject, eKind, aArgs, lCount, aIds, 0, vResult)
End Function

'--- calls a method by its place in the table of the interface. The arguments are integers or addresses
Public Function CallInterface(ByVal lpObject As LongPtr, ByVal lIndex As Long, ParamArray Args() As Variant) As Long
    Dim aValues()       As Variant
    Dim aTypes()        As Integer
    Dim aPointers()     As Long
    Dim lIdx            As Long
    Dim vResult         As Variant

    ReDim aValues(0 To UBound(Args) + 1) As Variant
    ReDim aTypes(0 To UBound(Args) + 1) As Integer
    ReDim aPointers(0 To UBound(Args) + 1) As Long
    For lIdx = 0 To UBound(Args)
        aValues(lIdx) = CLng(Args(lIdx))
        aTypes(lIdx) = VT_I4
        aPointers(lIdx) = VarPtr(aValues(lIdx))
    Next
    CallInterface = DispCallFunc(lpObject, lIndex * 4, CC_STDCALL, VT_I4, UBound(Args) + 1, VarPtr(aTypes(0)), VarPtr(aPointers(0)), vResult)
    If CallInterface = 0 Then
        CallInterface = vResult
    End If
End Function

Private Function pvGetMemberIds(oObject As Object, aNames() As Long, ByVal lCount As Long, aIds() As Long) As Long
    Dim aIid(0 To 3)    As Long

    pvGetMemberIds = CallInterface(ObjPtr(oObject), IDX_GET_IDS_OF_NAMES, VarPtr(aIid(0)), VarPtr(aNames(0)), lCount, GetUserDefaultLCID(), VarPtr(aIds(0)))
End Function

Private Function pvInvoke(oObject As Object, ByVal eKind As UcsMemberEnum, aArgs() As Variant, ByVal lCount As Long, aIds() As Long, ByVal lNamed As Long, vResult As Variant) As UcsErrorEnum
    Dim uParams         As DISPPARAMS
    Dim lPut            As Long
    Dim aIid(0 To 3)    As Long
    Dim uInfo           As EXCEPINFO
    Dim hResult         As Long
    Dim aNamed()        As Long
    Dim lIdx            As Long
    Dim lArgument       As Long

    ReDim aNamed(0 To lNamed) As Long
    For lIdx = 1 To lNamed
        aNamed(lNamed - lIdx) = aIds(lIdx)
    Next
    uParams.rgvarg = VarPtr(aArgs(0))
    uParams.cArgs = lCount
    uParams.cNamedArgs = lNamed
    uParams.rgdispidNamedArgs = VarPtr(aNamed(0))
    If eKind = ucsMbrLet Or eKind = ucsMbrSet Then
        lPut = DISPID_PROPERTYPUT
        uParams.cNamedArgs = 1
        uParams.rgdispidNamedArgs = VarPtr(lPut)
    ElseIf eKind = ucsMbrMethod Then
        eKind = ucsMbrMethod Or ucsMbrGet
    End If
    hResult = CallInterface(ObjPtr(oObject), IDX_INVOKE, aIds(0), VarPtr(aIid(0)), GetUserDefaultLCID(), eKind, VarPtr(uParams), VarPtr(vResult), VarPtr(uInfo), VarPtr(lArgument))
    If hResult = DISP_E_EXCEPTION Then
        g_uErr.IsRaised = False
        SetError pvGetExceptionNumber(uInfo), g_uErr.Line
        If LenB(uInfo.bstrDescription) <> 0 Then
            g_uErr.Description = uInfo.bstrDescription
        End If
        g_uErr.Source = uInfo.bstrSource
        g_uErr.HelpFile = uInfo.bstrHelpFile
        g_uErr.HelpContext = uInfo.dwHelpContext
        g_uErr.IsRaised = True
        pvInvoke = g_uErr.Number
    ElseIf hResult <> 0 Then
        pvInvoke = GetAutomationError(hResult)
    End If
End Function

Private Function pvGetExceptionNumber(uInfo As EXCEPINFO) As Long
    pvGetExceptionNumber = uInfo.wCode And &HFFFF&
    If pvGetExceptionNumber = 0 Then
        pvGetExceptionNumber = GetAutomationError(uInfo.scode)
    End If
End Function

Public Function GetAutomationError(ByVal hResult As Long) As Long
    Select Case hResult
    Case DISP_E_MEMBERNOTFOUND, DISP_E_UNKNOWNNAME
        GetAutomationError = ucsErrNoMember
    Case DISP_E_TYPEMISMATCH
        GetAutomationError = ucsErrTypeMismatch
    Case DISP_E_NONAMEDARGS
        GetAutomationError = ucsErrNoNamedArguments
    Case DISP_E_OVERFLOW
        GetAutomationError = ucsErrOverflow
    Case DISP_E_BADINDEX
        GetAutomationError = ucsErrSubscript
    Case DISP_E_BADPARAMCOUNT
        GetAutomationError = ucsErrWrongArguments
    Case DISP_E_PARAMNOTOPTIONAL
        GetAutomationError = ucsErrNotOptional
    Case Else
        GetAutomationError = hResult
        If (hResult And LNG_FACILITY_MASK) = LNG_FACILITY_VB Then
            GetAutomationError = hResult And &HFFFF&
        End If
    End Select
End Function

'--- For Each. The slot holds an array by reference and the index of the next element, or an enumerator

Public Function StartEach(ByVal lSlot As Long, ByVal lTop As Long) As UcsErrorEnum
    Dim lpVariable      As LongPtr
    Dim lpObject        As LongPtr

    ReleaseVariant lSlot
    ReleaseVariant lSlot + 2 * LNG_SLOT
    If GetVariantArray(GetVariantTarget(lTop * 4) \ 4, lpVariable) Then
        If g_uMem.Longs(lpVariable \ 4) = 0 Then
            StartEach = ucsErrLoopNotStarted
        ElseIf lpVariable = (lTop + LNG_VARIANT_DATA) * 4 Then
            '--- the array belongs to the loop
            MoveVariant lSlot, lTop
            g_uMem.Longs(lSlot + LNG_VARIANT_HIGH) = 0
        Else
            SetVariantArrayRef lSlot, lpVariable
        End If
        Exit Function
    End If
    lpObject = GetVariantObject(lTop)
    If IsVariantObject(lTop) Then
        If lpObject = 0 Then
            StartEach = ucsErrObjectNotSet
        Else
            StartEach = pvGetEnumerator(lpObject, lSlot)
        End If
        If StartEach = ucsErrNone Then
            '--- an enumerator does not always keep its collection
            LoadVariant lSlot + 2 * LNG_SLOT, GetVariantTarget(lTop * 4)
            ReleaseVariant lTop
        End If
    Else
        StartEach = ucsErrTypeMismatch
    End If
End Function

'--- CallInterface for IEnumVARIANT.Next, which is called more often than anything else
Private Function pvFetchItem(ByVal lpEnum As LongPtr, ByVal lpItem As LongPtr) As Boolean
    Dim lFetched        As Long
    Dim vResult         As Variant

    m_aNextValues(LNG_VARIANT_DATA) = 1
    m_aNextValues(LNG_SLOT + LNG_VARIANT_DATA) = lpItem
    m_aNextValues(2 * LNG_SLOT + LNG_VARIANT_DATA) = VarPtr(lFetched)
    If DispCallFunc(lpEnum, IDX_NEXT * 4, CC_STDCALL, VT_I4, 3, VarPtr(m_aNextTypes(0)), VarPtr(m_aNextPointers(0)), vResult) = 0 Then
        pvFetchItem = (vResult = 0)
    End If
End Function

Private Function pvGetEnumerator(ByVal lpObject As LongPtr, ByVal lSlot As Long) As UcsErrorEnum
    Dim oObject         As Object
    Dim lpEnum          As LongPtr
    Dim aIid(0 To 3)    As Long
    Dim aArgs()         As Variant
    Dim aIds(0 To 0)    As Long
    Dim vResult         As Variant

    aIid(0) = &H20404
    aIid(2) = &HC0&
    aIid(3) = &H46000000
    Set oObject = GetObjectAt(lpObject)
    '--- the object can be the enumerator itself
    If CallInterface(ObjPtr(oObject), IDX_QUERY_INTERFACE, VarPtr(aIid(0)), VarPtr(lpEnum)) <> 0 Then
        ReDim aArgs(0 To 0) As Variant
        aIds(0) = DISPID_NEWENUM
        pvGetEnumerator = pvInvoke(oObject, ucsMbrMethod, aArgs, 0, aIds, 0, vResult)
        If pvGetEnumerator <> ucsErrNone Then
            Exit Function
        End If
        lpObject = GetVariantObject(VarPtr(vResult) \ 4)
        If lpObject = 0 Then
            pvGetEnumerator = ucsErrNoMember
            Exit Function
        End If
        If CallInterface(lpObject, IDX_QUERY_INTERFACE, VarPtr(aIid(0)), VarPtr(lpEnum)) <> 0 Then
            pvGetEnumerator = ucsErrNoMember
            Exit Function
        End If
    End If
    SetVariantUnknown lSlot, lpEnum
End Function

'--- the item goes to the slot after the one of the loop
Public Function TakeNextItem(ByVal lSlot As Long, bFound As Boolean) As UcsErrorEnum
    Dim lpVariable      As LongPtr
    Dim lpArray         As LongPtr
    Dim eElement        As UcsDataTypeEnum

    ReleaseVariant lSlot + LNG_SLOT
    If GetVariantArray(lSlot, lpVariable) Then
        lpArray = g_uMem.Longs(lpVariable \ 4)
        bFound = (g_uMem.Longs(lSlot + LNG_VARIANT_HIGH) < CountArrayElements(lpArray))
        If bFound Then
            eElement = GetElementType(lpArray)
            LoadValue eElement, GetItemAddress(lpArray, g_uMem.Longs(lSlot + LNG_VARIANT_HIGH)), lSlot + LNG_SLOT
            If eElement <> ucsTypVar Then
                ConvertToVariant eElement, lSlot + LNG_SLOT
            End If
            g_uMem.Longs(lSlot + LNG_VARIANT_HIGH) = g_uMem.Longs(lSlot + LNG_VARIANT_HIGH) + 1
        End If
    ElseIf GetVariantObject(lSlot) <> 0 Then
        bFound = pvFetchItem(GetVariantObject(lSlot), (lSlot + LNG_SLOT) * 4)
    Else
        TakeNextItem = ucsErrLoopNotStarted
    End If
End Function
