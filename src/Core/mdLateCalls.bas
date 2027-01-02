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
    FoundView           As UcsDataTypeEnum
    FoundKinds          As Long
    FoundField          As Long
    FoundMethod         As Long
End Type

'=========================================================================
' API
'=========================================================================

Private Const CC_STDCALL                    As Long = 4
Private Const VT_I4                         As Integer = 3
'--- an argument, which is a number or an address
#If Win64 Then
Private Const VT_ARGUMENT                   As Integer = 20
#Else
Private Const VT_ARGUMENT                   As Integer = VT_I4
#End If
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
Private Const E_NOTIMPL                     As Long = &H80004001
Private Const E_ABORT                       As Long = &H80004004
Private Const E_NOINTERFACE                 As Long = &H80004002
Private Const DISP_E_MEMBERNOTFOUND         As Long = &H80020003
Private Const DISP_E_TYPEMISMATCH           As Long = &H80020005
Private Const DISP_E_UNKNOWNNAME            As Long = &H80020006
Private Const DISP_E_NONAMEDARGS            As Long = &H80020007
Private Const DISP_E_EXCEPTION              As Long = &H80020009
Private Const DISP_E_OVERFLOW               As Long = &H8002000A
Private Const DISP_E_BADINDEX               As Long = &H8002000B
Private Const DISP_E_BADPARAMCOUNT          As Long = &H8002000E
Private Const DISP_E_DIVBYZERO              As Long = &H80020012
Private Const DISP_E_PARAMNOTOPTIONAL       As Long = &H8002000F
Private Const TYPE_E_TYPEMISMATCH           As Long = &H80028CA0
Private Const STG_E_FILENOTFOUND            As Long = &H80030002
Private Const STG_E_PATHNOTFOUND            As Long = &H80030003
Private Const STG_E_ACCESSDENIED            As Long = &H80030005
Private Const STG_E_SHAREVIOLATION          As Long = &H80030020
Private Const STG_E_FILEALREADYEXISTS       As Long = &H80030050
Private Const STG_E_MEDIUMFULL              As Long = &H80030070
Private Const CO_E_CLASSSTRING              As Long = &H800401F3
Private Const E_ACCESSDENIED                As Long = &H80070005
Private Const E_OUTOFMEMORY                 As Long = &H8007000E
Private Const E_INVALIDARG                  As Long = &H80070057
Private Const HRESULT_SERVER_UNAVAILABLE    As Long = &H800706BA
Private Const CO_E_SERVER_EXEC_FAILURE      As Long = &H80080005
'--- places in the tables of ISupportErrorInfo and IErrorInfo
Private Const IDX_SUPPORTS_ERROR_INFO       As Long = 3
Private Const IDX_GET_SOURCE                As Long = 4
Private Const IDX_GET_DESCRIPTION           As Long = 5
Private Const IDX_GET_HELP_FILE             As Long = 6
Private Const IDX_GET_HELP_CONTEXT          As Long = 7

Private Declare Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, ByVal prgvt As LongPtr, ByVal prgpvarg As LongPtr, pvargResult As Variant) As Long
Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpszCLSID As LongPtr, ByVal lpclsid As LongPtr) As Long
Private Declare Function GetErrorInfo Lib "oleaut32" (ByVal dwReserved As Long, lpError As LongPtr) As Long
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
Private Const STR_IID_ISUPPORTERRORINFO As String = "{DF0B3D60-548F-101B-8E65-08002B2BD119}"
Private Const STR_FAULT                 As String = "Access violation in an object of another program"
Private Const STR_METHOD_FAILED         As String = "Method '%1' of object '%2' failed"

Public g_aLateCalls()               As UcsLateCallType
Private m_lLateCalls                As Long
Private m_lpCollection              As LongPtr
Private m_aNextTypes(0 To 2)        As Integer
Private m_aNextValues(0 To 2)       As Variant
Private m_aNextPointers(0 To 2)     As LongPtr

'=========================================================================
' Functions
'=========================================================================

Public Sub InitLateCalls()
    Dim cEmpty          As Collection
    Dim lIdx            As Long

    ReDim g_aLateCalls(0 To 16) As UcsLateCallType
    m_lLateCalls = 0
    Set cEmpty = New Collection
    m_lpCollection = g_uMem.Pointers(ObjPtr(cEmpty) \ 4)
    For lIdx = 0 To UBound(m_aNextTypes)
        m_aNextTypes(lIdx) = VT_ARGUMENT
        m_aNextPointers(lIdx) = VarPtr(m_aNextValues(lIdx))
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
    If UBound(aParts) <> 2 Or (CLng(aParts(0)) And (ucsMbrMethod Or ucsMbrGet)) = 0 Then
        Exit Function
    End If
    Select Case LCase$(Mid$(aParts(2), InStr(aParts(2), ".") + 1))
    Case vbNullString, "item"
        If lCount = 1 Then
            GetCollectionMember = ucsColItem
        End If
    Case "add"
        If lCount >= 1 And lCount <= 4 And CLng(aParts(0)) = ucsMbrMethod Then
            GetCollectionMember = ucsColAdd
        End If
    Case "count"
        If lCount = 0 Then
            GetCollectionMember = ucsColCount
        End If
    Case "remove"
        If lCount = 1 And CLng(aParts(0)) = ucsMbrMethod Then
            GetCollectionMember = ucsColRemove
        End If
    End Select
End Function

'--- the most used object from outside. A call that does not look for names is several times faster
Private Function pvCallCollection(cItems As Collection, ByVal eMember As UcsCollectionEnum, ByVal lCount As Long, ByVal lFirst As LongPtr) As UcsErrorEnum
    Const VT_BYREF      As Long = &H4000
    Dim vResult         As Variant
    Dim lIdx            As LongPtr
    Dim lTarget         As LongPtr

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
        lIdx = lFirst \ LNG_SLOT + 1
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
    pvTakeVariant g_uMem.Variants(lFirst \ LNG_SLOT), vResult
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
Public Function InvokeObject(ByVal lCall As Long, ByVal lFirst As LongPtr) As UcsErrorEnum
    Dim oObject         As Object
    Dim lIdx            As Long
    Dim vResult         As Variant
    Dim aArgs()         As Variant
    Dim aNames()        As LongPtr
    Dim aIds()          As Long
    Dim hResult         As Long

    Set oObject = pvGetDispatch(lFirst)
    If oObject Is Nothing Then
        InvokeObject = ucsErrObjectRequired
        Exit Function
    End If
    If g_aLateCalls(lCall).Collection <> 0 And g_uMem.Pointers(ObjPtr(oObject) \ 4) = m_lpCollection Then
        InvokeObject = pvCallCollection(oObject, g_aLateCalls(lCall).Collection, g_aLateCalls(lCall).ArgCount, lFirst)
        Exit Function
    End If
    With g_aLateCalls(lCall)
        ReDim aNames(0 To .NamedCount) As LongPtr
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

Private Function pvHasDispatch(ByVal lpObject As LongPtr) As Boolean
    lpObject = QueryDispatch(lpObject)
    pvHasDispatch = (lpObject <> 0)
    ReleaseReference lpObject
End Function

'--- the object of a Variant, Nothing if it is without IDispatch
Private Function pvGetDispatch(ByVal lTop As LongPtr) As Object
    Dim lpFound         As LongPtr

    If IsVariantUnknown(lTop) Then
        lpFound = QueryMembers(GetVariantObject(lTop))
        Set pvGetDispatch = GetObjectAt(lpFound)
        ReleaseReference lpFound
    Else
        Set pvGetDispatch = GetObjectAt(GetVariantObject(lTop))
    End If
End Function

'--- an object is replaced by the value of its default member. One without IDispatch stays
Public Function TakeDefaultValue(ByVal lTop As LongPtr) As UcsErrorEnum
    Dim oObject         As Object
    Dim aArgs(0 To 0)   As Variant
    Dim aIds(0 To 0)    As Long
    Dim vResult         As Variant

    Set oObject = pvGetDispatch(lTop)
    If GetVariantObject(lTop) = 0 Then
        TakeDefaultValue = ucsErrObjectNotSet
    ElseIf Not oObject Is Nothing Then
        Set oObject = GetObjectAt(FindOwner(ObjPtr(oObject), vbNullString, ucsMbrMethod Or ucsMbrGet))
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
    Dim aNames(0 To 0)  As LongPtr
    Dim aIds(0 To 0)    As Long
    Dim hResult         As Long
    Dim lCount          As Long
    Dim aArgs()         As Variant
    Dim lIdx            As Long

    If lpObject = 0 Then
        InvokeByName = ucsErrObjectNotSet
        Exit Function
    ElseIf Not IsOwnObject(lpObject) Then
        If Not pvHasDispatch(lpObject) Then
            InvokeByName = ucsErrNoInterface
            Exit Function
        End If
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
    Dim aPointers()     As LongPtr
    Dim lIdx            As Long
    Dim lpValue         As LongPtr
    Dim vResult         As Variant

    ReDim aValues(0 To UBound(Args) + 1) As Variant
    ReDim aTypes(0 To UBound(Args) + 1) As Integer
    ReDim aPointers(0 To UBound(Args) + 1) As LongPtr
    For lIdx = 0 To UBound(Args)
        lpValue = Args(lIdx)
        aValues(lIdx) = lpValue
        aTypes(lIdx) = VT_ARGUMENT
        aPointers(lIdx) = VarPtr(aValues(lIdx))
    Next
    CallInterface = DispCallFunc(lpObject, lIndex * LenB(lpObject), CC_STDCALL, VT_I4, UBound(Args) + 1, VarPtr(aTypes(0)), VarPtr(aPointers(0)), vResult)
    If CallInterface = 0 Then
        CallInterface = vResult
    End If
End Function

'--- a function with one argument
Private Function pvCallAddress(ByVal lpFunction As LongPtr, ByVal lpArgument As LongPtr) As Long
    Dim vArgument       As Variant
    Dim nType           As Integer
    Dim lpValue         As LongPtr
    Dim vResult         As Variant

    vArgument = lpArgument
    nType = VT_ARGUMENT
    lpValue = VarPtr(vArgument)
    pvCallAddress = DispCallFunc(0, lpFunction, CC_STDCALL, VT_I4, 1, VarPtr(nType), VarPtr(lpValue), vResult)
End Function

'--- an object from outside knows the name, or it has a default member
Public Function HasExternalMember(ByVal lpObject As LongPtr, sName As String) As Boolean
    Dim lpDispatch      As LongPtr
    Dim aNames(0 To 0)  As LongPtr
    Dim aIds(0 To 0)    As Long

    HasExternalMember = (LenB(sName) = 0 Or sName = STR_NEWENUM)
    If Not HasExternalMember Then
        lpDispatch = QueryMembers(lpObject)
        If lpDispatch <> 0 Then
            aNames(0) = StrPtr(sName)
            HasExternalMember = (pvGetMemberIds(GetObjectAt(lpDispatch), aNames, 1, aIds) = 0)
            ReleaseReference lpDispatch
        End If
    End If
End Function

Private Function pvGetMemberIds(oObject As Object, aNames() As LongPtr, ByVal lCount As Long, aIds() As Long) As Long
    Dim aIid(0 To 3)    As Long

    pvGetMemberIds = CallInterface(ObjPtr(oObject), IDX_GET_IDS_OF_NAMES, VarPtr(aIid(0)), VarPtr(aNames(0)), lCount, GetUserDefaultLCID(), VarPtr(aIds(0)))
End Function

'--- IDispatch.Invoke itself, see mdGuard
Public Function InvokeDispatch(ByVal lpObject As LongPtr, ByVal lMember As Long, ByVal lKinds As Long, ByVal lpParams As LongPtr, ByVal lpResult As LongPtr, ByVal lpInfo As LongPtr) As Long
    Dim aIid(0 To 3)    As Long
    Dim lArgument       As Long

    InvokeDispatch = CallInterface(lpObject, IDX_INVOKE, lMember, VarPtr(aIid(0)), GetUserDefaultLCID(), lKinds, lpParams, lpResult, lpInfo, VarPtr(lArgument))
End Function

Private Function pvInvoke(oObject As Object, ByVal eKind As UcsMemberEnum, aArgs() As Variant, ByVal lCount As Long, aIds() As Long, ByVal lNamed As Long, vResult As Variant) As UcsErrorEnum
    Dim uParams         As DISPPARAMS
    Dim lPut            As Long
    Dim uInfo           As EXCEPINFO
    Dim hResult         As Long
    Dim aNamed()        As Long
    Dim lIdx            As Long

#If VeryBasic Then
    '--- not all objects expect an empty text without an address, and here InvokeGuarded does not help yet
    For lIdx = 0 To lCount - 1
        If g_uMem.Longs(VarPtr(aArgs(lIdx)) \ 4) = vbString Then
            If g_uMem.Pointers(VarPtr(aArgs(lIdx)) \ 4 + LNG_VARIANT_DATA) = 0 Then
                aArgs(lIdx) = ""
            End If
        End If
    Next
#End If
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
    hResult = InvokeOutside(ObjPtr(oObject), aIds(0), eKind, VarPtr(uParams), VarPtr(vResult), VarPtr(uInfo))
    If hResult = DISP_E_EXCEPTION Then
        If uInfo.pfnDeferredFillIn <> 0 Then
            '--- the object makes its texts only when somebody needs them
            pvCallAddress uInfo.pfnDeferredFillIn, VarPtr(uInfo)
        End If
        g_uErr.IsRaised = False
        SetError pvGetExceptionNumber(uInfo), g_uErr.Line
        If StrPtr(uInfo.bstrDescription) <> 0 Or uInfo.pfnDeferredFillIn <> 0 Then
            '--- also an empty one
            g_uErr.Description = uInfo.bstrDescription
        End If
        g_uErr.Source = uInfo.bstrSource
        g_uErr.HelpFile = uInfo.bstrHelpFile
        g_uErr.HelpContext = uInfo.dwHelpContext
        g_uErr.IsRaised = True
        pvInvoke = g_uErr.Number
    ElseIf HasFault() Then
        g_uErr.IsRaised = False
        SetError hResult, g_uErr.Line
        g_uErr.Description = STR_FAULT
        g_uErr.IsRaised = True
        pvInvoke = hResult
    ElseIf hResult <> 0 Then
        pvInvoke = GetAutomationError(hResult)
    End If
End Function

Private Function pvGetExceptionNumber(uInfo As EXCEPINFO) As Long
    pvGetExceptionNumber = uInfo.wCode And &HFFFF&
    If pvGetExceptionNumber = 0 Then
        '--- as in VB6 only the numbers of Visual Basic become short
        pvGetExceptionNumber = uInfo.scode
        If (pvGetExceptionNumber And LNG_FACILITY_MASK) = LNG_FACILITY_VB Then
            pvGetExceptionNumber = pvGetExceptionNumber And &HFFFF&
        End If
    End If
End Function

'--- a method that is not called through IDispatch has failed. The object can have left a text for it, sName has the
'--- library, the interface and the method
Public Function TakeErrorInfo(ByVal lpObject As LongPtr, sInterfaceId As String, sName As String, ByVal hResult As Long) As UcsErrorEnum
    Dim lpSupport       As LongPtr
    Dim aIid(0 To 3)    As Long
    Dim lpInfo          As LongPtr
    Dim aParts()        As String
    Dim sText           As String
    Dim lContext        As Long

    TakeErrorInfo = GetAutomationError(hResult)
    lpSupport = QueryObject(lpObject, STR_IID_ISUPPORTERRORINFO)
    If lpSupport <> 0 Then
        Call CLSIDFromString(StrPtr(sInterfaceId), VarPtr(aIid(0)))
        If CallInterface(lpSupport, IDX_SUPPORTS_ERROR_INFO, VarPtr(aIid(0))) = 0 Then
            Call GetErrorInfo(0, lpInfo)
        End If
        ReleaseReference lpSupport
    End If
    g_uErr.IsRaised = False
    SetError TakeErrorInfo, g_uErr.Line
    g_uErr.IsRaised = True
    If TakeErrorInfo < 0 Or TakeErrorInfo >= ucsErrAssertion Then
        aParts = Split(Split(sName, " ")(0), ".")
        g_uErr.Description = Replace(Replace(STR_METHOD_FAILED, "%1", aParts(UBound(aParts))), "%2", aParts(UBound(aParts) - 1))
    End If
    If lpInfo = 0 Then
        Exit Function
    End If
    CallInterface lpInfo, IDX_GET_DESCRIPTION, VarPtr(sText)
    If LenB(sText) <> 0 Then
        g_uErr.Description = sText
    End If
    sText = vbNullString
    CallInterface lpInfo, IDX_GET_SOURCE, VarPtr(sText)
    g_uErr.Source = sText
    sText = vbNullString
    CallInterface lpInfo, IDX_GET_HELP_FILE, VarPtr(sText)
    g_uErr.HelpFile = sText
    CallInterface lpInfo, IDX_GET_HELP_CONTEXT, VarPtr(lContext)
    g_uErr.HelpContext = lContext
    ReleaseReference lpInfo
End Function

'--- the same numbers as in VB6. An HRESULT that is not here stays as it is
Public Function GetAutomationError(ByVal hResult As Long) As Long
    Select Case hResult
    Case E_NOTIMPL
        GetAutomationError = ucsErrNoAction
    Case E_NOINTERFACE
        GetAutomationError = ucsErrNoInterface
    Case E_ABORT
        GetAutomationError = ucsErrAborted
    Case DISP_E_DIVBYZERO
        GetAutomationError = ucsErrDivisionByZero
    Case STG_E_FILENOTFOUND
        GetAutomationError = ucsErrNoClassFile
    Case STG_E_PATHNOTFOUND
        GetAutomationError = ucsErrPathNotFound
    Case STG_E_ACCESSDENIED, E_ACCESSDENIED
        GetAutomationError = ucsErrPermissionDenied
    Case STG_E_SHAREVIOLATION
        GetAutomationError = ucsErrPathAccess
    Case STG_E_FILEALREADYEXISTS
        GetAutomationError = ucsErrFileExists
    Case STG_E_MEDIUMFULL
        GetAutomationError = ucsErrDiskFull
    Case CO_E_CLASSSTRING, CO_E_SERVER_EXEC_FAILURE
        GetAutomationError = ucsErrCannotCreate
    Case E_OUTOFMEMORY
        GetAutomationError = ucsErrOutOfMemory
    Case E_INVALIDARG
        GetAutomationError = ucsErrInvalidCall
    Case HRESULT_SERVER_UNAVAILABLE
        GetAutomationError = ucsErrNoServer
    Case DISP_E_MEMBERNOTFOUND, DISP_E_UNKNOWNNAME
        GetAutomationError = ucsErrNoMember
    Case DISP_E_TYPEMISMATCH, TYPE_E_TYPEMISMATCH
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

Public Function StartEach(ByVal lSlot As LongPtr, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lpVariable      As LongPtr
    Dim lpObject        As LongPtr

    ReleaseVariant lSlot
    ReleaseVariant lSlot + 2 * LNG_SLOT
    ReleaseArray g_uMem.Pointers(lSlot + 3 * LNG_SLOT)
    g_uMem.Pointers(lSlot + 3 * LNG_SLOT) = 0
    If GetVariantArray(GetVariantTarget(lTop * 4) \ 4, lpVariable) Then
        If g_uMem.Pointers(lpVariable \ 4) = 0 Then
            StartEach = ucsErrLoopNotStarted
        ElseIf lpVariable = (lTop + LNG_VARIANT_DATA) * 4 Then
            '--- the array belongs to the loop
            MoveVariant lSlot, lTop
            g_uMem.Longs(lSlot + LNG_VARIANT_HIGH) = 0
        Else
            SetVariantArrayRef lSlot, lpVariable
            g_uMem.Pointers(lSlot + 3 * LNG_SLOT) = LockArray(lpVariable)
        End If
        Exit Function
    End If
    lpObject = GetVariantObject(lTop)
    If IsVariantObject(lTop) Then
        If lpObject = 0 Then
            StartEach = ucsErrObjectRequired
        Else
            StartEach = pvGetEnumerator(lTop, lSlot)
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

    m_aNextValues(0) = 1
    m_aNextValues(1) = lpItem
    m_aNextValues(2) = VarPtr(lFetched)
    If DispCallFunc(lpEnum, IDX_NEXT * LenB(lpEnum), CC_STDCALL, VT_I4, 3, VarPtr(m_aNextTypes(0)), VarPtr(m_aNextPointers(0)), vResult) = 0 Then
        pvFetchItem = (vResult = 0)
    End If
End Function

Private Function pvGetEnumerator(ByVal lTop As LongPtr, ByVal lSlot As LongPtr) As UcsErrorEnum
    Dim aIid(0 To 3)    As Long
    Dim lpEnum          As LongPtr
    Dim oObject         As Object
    Dim lpObject        As LongPtr
    Dim aArgs()         As Variant
    Dim aIds(0 To 0)    As Long
    Dim vResult         As Variant
    Dim lpBase          As LongPtr

    aIid(0) = &H20404
    aIid(2) = &HC0&
    aIid(3) = &H46000000
    '--- the object can be the enumerator itself
    If CallInterface(GetVariantObject(lTop), IDX_QUERY_INTERFACE, VarPtr(aIid(0)), VarPtr(lpEnum)) <> 0 Then
        Set oObject = pvGetDispatch(lTop)
        If oObject Is Nothing Then
            pvGetEnumerator = ucsErrNoMember
            Exit Function
        End If
        ReDim aArgs(0 To 0) As Variant
        aIds(0) = DISPID_NEWENUM
        pvGetEnumerator = pvInvoke(oObject, ucsMbrMethod, aArgs, 0, aIds, 0, vResult)
        lpBase = GetBaseObject(GetVariantObject(lTop))
        Do While pvGetEnumerator = ucsErrNoMember And lpBase <> 0
            '--- the controls of a form
            AddReference lpBase
            Set oObject = Nothing
            g_uMem.Pointers(VarPtr(oObject) \ 4) = lpBase
            pvGetEnumerator = pvInvoke(oObject, ucsMbrMethod, aArgs, 0, aIds, 0, vResult)
            lpBase = GetBaseObject(lpBase)
        Loop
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
Public Function TakeNextItem(ByVal lSlot As LongPtr, bFound As Boolean) As UcsErrorEnum
    Dim lpVariable      As LongPtr
    Dim lpArray         As LongPtr
    Dim eElement        As UcsDataTypeEnum

    ReleaseVariant lSlot + LNG_SLOT
    If GetVariantArray(lSlot, lpVariable) Then
        lpArray = g_uMem.Pointers(lSlot + 3 * LNG_SLOT)
        If lpArray <> 0 Then
            '--- the address of a lock is odd
            lpArray = lpArray - 1
        Else
            lpArray = g_uMem.Pointers(lpVariable \ 4)
        End If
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
