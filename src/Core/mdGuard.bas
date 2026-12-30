Attribute VB_Name = "mdGuard"
'=========================================================================
'
' VeryBasic
'
' Calls of objects from other programs that survive an access violation in
' them. VB6 catches it around each late-bound call and makes an error of it,
' as native code does, so the call is made inside of such a call. For x64
' native code cannot do that yet
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- HRESULT
Private Const E_NOTIMPL                     As Long = &H80004001
Private Const RPC_E_DISCONNECTED            As Long = &H80010108

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_bFault                    As Boolean
#If Win64 = 0 Then
'--- guard object
Private m_aTable(0 To IDX_INVOKE)   As LongPtr
Private m_aGuard(0 To 0)            As LongPtr
'--- current call
Private m_uCall                     As UcsGuardedCall
Private m_hResult                   As Long

Private Type UcsGuardedCall
    Object              As LongPtr
    Member              As Long
    Kinds               As Long
    Params              As LongPtr
    Result              As LongPtr
    Info                As LongPtr
End Type
#End If

'=========================================================================
' Functions
'=========================================================================

#If Win64 Then
Public Function InvokeGuarded(ByVal lpObject As LongPtr, ByVal lMember As Long, ByVal lKinds As Long, ByVal lpParams As LongPtr, ByVal lpResult As LongPtr, ByVal lpInfo As LongPtr) As Long
    InvokeGuarded = InvokeDispatch(lpObject, lMember, lKinds, lpParams, lpResult, lpInfo)
End Function
#Else
'--- what IDispatch.Invoke of the object returns, or the number that VB6 gives after an access violation. The guard is a
'--- static object with IDispatch and one method, Run
Public Function InvokeGuarded(ByVal lpObject As LongPtr, ByVal lMember As Long, ByVal lKinds As Long, ByVal lpParams As LongPtr, ByVal lpResult As LongPtr, ByVal lpInfo As LongPtr) As Long
    Dim oGuard          As Object

    If m_aGuard(0) = 0 Then
        pvInitGuard
    End If
    Set oGuard = GetObjectAt(VarPtr(m_aGuard(0)))
    m_uCall.Object = lpObject
    m_uCall.Member = lMember
    m_uCall.Kinds = lKinds
    m_uCall.Params = lpParams
    m_uCall.Result = lpResult
    m_uCall.Info = lpInfo
    On Error GoTo EH
    oGuard.Run
    m_bFault = False
    InvokeGuarded = m_hResult
    Exit Function
EH:
    m_bFault = True
    InvokeGuarded = RPC_E_DISCONNECTED
End Function

Private Sub pvInitGuard()
    m_aTable(IDX_QUERY_INTERFACE) = pvGetAddress(AddressOf pvQueryInterface)
    m_aTable(IDX_ADD_REF) = pvGetAddress(AddressOf pvCountReference)
    m_aTable(IDX_RELEASE) = pvGetAddress(AddressOf pvCountReference)
    m_aTable(IDX_GET_TYPE_INFO_COUNT) = pvGetAddress(AddressOf pvGetTypeInfoCount)
    m_aTable(IDX_GET_TYPE_INFO) = pvGetAddress(AddressOf pvGetTypeInfo)
    m_aTable(IDX_GET_IDS_OF_NAMES) = pvGetAddress(AddressOf pvGetIDsOfNames)
    m_aTable(IDX_INVOKE) = pvGetAddress(AddressOf pvInvoke)
    m_aGuard(0) = VarPtr(m_aTable(0))
End Sub

Private Function pvGetAddress(ByVal lpFunction As LongPtr) As LongPtr
    pvGetAddress = lpFunction
End Function

Private Function pvQueryInterface(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, lpObject As LongPtr) As Long
    lpObject = lpThis
End Function

'--- it is never released
Private Function pvCountReference(ByVal lpThis As LongPtr) As Long
    pvCountReference = 1
End Function

Private Function pvGetTypeInfoCount(ByVal lpThis As LongPtr, lCount As Long) As Long
    lCount = 0
End Function

Private Function pvGetTypeInfo(ByVal lpThis As LongPtr, ByVal lIndex As Long, ByVal lLocale As Long, ByVal lpInfo As LongPtr) As Long
    pvGetTypeInfo = E_NOTIMPL
End Function

Private Function pvGetIDsOfNames(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, ByVal lpNames As LongPtr, ByVal lCount As Long, ByVal lLocale As Long, lId As Long) As Long
    lId = 1
End Function

'--- a copy, because the object can call the program, which calls others. The result is the one of the call that has just ended
Private Function pvInvoke(ByVal lpThis As LongPtr, ByVal lMember As Long, ByVal lpIid As LongPtr, ByVal lLocale As Long, ByVal nFlags As Integer, ByVal lpParams As LongPtr, ByVal lpResult As LongPtr, ByVal lpInfo As LongPtr, ByVal lpArgument As LongPtr) As Long
    Dim uCall           As UcsGuardedCall
    Dim hResult         As Long

    uCall = m_uCall
    hResult = InvokeDispatch(uCall.Object, uCall.Member, uCall.Kinds, uCall.Params, uCall.Result, uCall.Info)
    m_hResult = hResult
End Function
#End If

'--- True if the last call has ended with an access violation
Public Function HasFault() As Boolean
    HasFault = m_bFault
End Function
