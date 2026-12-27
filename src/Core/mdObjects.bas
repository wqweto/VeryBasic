Attribute VB_Name = "mdObjects"
'=========================================================================
'
' VeryBasic
'
' Objects of the classes of the program. In memory they are the address of
' the methods for COM, references, type, state and then the fields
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
Private Const DISP_E_MEMBERNOTFOUND         As Long = &H80020003
Private Const DISP_E_UNKNOWNNAME            As Long = &H80020006

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const LNG_OBJECT_HEADER          As Long = 16

Private m_aMethods(0 To 6)          As Long
Private m_lpMethods                 As LongPtr
'--- objects without references, that wait for the end of the instruction
Public g_lPending                   As Long

Private m_aPending()                As Long
Private m_lSorted                   As Long

'=========================================================================
' Functions
'=========================================================================

Public Sub InitObjects()
    If m_lpMethods = 0 Then
        m_aMethods(0) = pvGetAddress(AddressOf pvQueryInterface)
        m_aMethods(1) = pvGetAddress(AddressOf pvAddRef)
        m_aMethods(2) = pvGetAddress(AddressOf pvRelease)
        m_aMethods(3) = pvGetAddress(AddressOf pvGetTypeInfoCount)
        m_aMethods(4) = pvGetAddress(AddressOf pvGetTypeInfo)
        m_aMethods(5) = pvGetAddress(AddressOf pvGetIDsOfNames)
        m_aMethods(6) = pvGetAddress(AddressOf pvInvoke)
        m_lpMethods = VarPtr(m_aMethods(0))
    End If
    ReDim m_aPending(1 To 16) As Long
    g_lPending = 0
    m_lSorted = 0
End Sub

'--- with one reference
Public Function CreateInstance(ByVal eType As UcsDataTypeEnum) As LongPtr
    Dim lIdx            As Long

    CreateInstance = AllocMemory(LNG_OBJECT_HEADER + g_aTypes(eType).Size)
    g_uMem.Longs(CreateInstance \ 4) = m_lpMethods
    g_uMem.Longs(CreateInstance \ 4 + 1) = 1
    g_uMem.Longs(CreateInstance \ 4 + 2) = eType
    For lIdx = 1 To g_aTypes(eType).FieldCount
        With g_aTypes(eType).Fields(lIdx)
            PrepareMemory .DataType, CreateInstance + LNG_OBJECT_HEADER + .Offset
        End With
    Next
End Function

Public Sub DestroyInstance(ByVal lpObject As LongPtr)
    Dim eType           As UcsDataTypeEnum
    Dim lIdx            As Long

    eType = GetObjectType(lpObject)
    For lIdx = 1 To g_aTypes(eType).FieldCount
        With g_aTypes(eType).Fields(lIdx)
            ReleaseMemory .DataType, lpObject + LNG_OBJECT_HEADER + .Offset
        End With
    Next
    g_uMem.Longs(lpObject \ 4) = 0
    FreeMemory lpObject
End Sub

Public Function IsOwnObject(ByVal lpObject As LongPtr) As Boolean
    If lpObject <> 0 Then
        IsOwnObject = (g_uMem.Longs(lpObject \ 4) = m_lpMethods)
    End If
End Function

Public Function GetObjectType(ByVal lpObject As LongPtr) As UcsDataTypeEnum
    GetObjectType = g_uMem.Longs(lpObject \ 4 + 2)
End Function

Public Sub AddReference(ByVal lpObject As LongPtr)
    Dim oObject         As Object

    If lpObject = 0 Then
        Exit Sub
    ElseIf g_uMem.Longs(lpObject \ 4) = m_lpMethods Then
        g_uMem.Longs(lpObject \ 4 + 1) = g_uMem.Longs(lpObject \ 4 + 1) + 1
    Else
        '--- the copy that is not released stands for the new reference
        Set oObject = pvGetObject(lpObject)
        Call CopyMemory(VarPtr(oObject), VarPtr(0&), 4)
    End If
End Sub

Public Sub ReleaseReference(ByVal lpObject As LongPtr)
    Dim oObject         As Object

    If lpObject = 0 Then
        Exit Sub
    ElseIf g_uMem.Longs(lpObject \ 4) = m_lpMethods Then
        g_uMem.Longs(lpObject \ 4 + 1) = g_uMem.Longs(lpObject \ 4 + 1) - 1
        If g_uMem.Longs(lpObject \ 4 + 1) = 0 Then
            pvAddPending lpObject
        End If
    Else
        Call CopyMemory(VarPtr(oObject), VarPtr(lpObject), 4)
        Set oObject = Nothing
    End If
End Sub

Private Function pvGetObject(ByVal lpObject As LongPtr) As Object
    Dim oObject         As Object

    Call CopyMemory(VarPtr(oObject), VarPtr(lpObject), 4)
    Set pvGetObject = oObject
    Call CopyMemory(VarPtr(oObject), VarPtr(0&), 4)
End Function

Public Function GetObjectAt(ByVal lpObject As LongPtr) As Object
    If lpObject <> 0 Then
        Set GetObjectAt = pvGetObject(lpObject)
    End If
End Function

Private Sub pvAddPending(ByVal lpObject As LongPtr)
    If g_lPending = UBound(m_aPending) Then
        ReDim Preserve m_aPending(1 To 2 * g_lPending) As Long
    End If
    g_lPending = g_lPending + 1
    m_aPending(g_lPending) = lpObject
End Sub

'--- the order is that of release, and an object comes before those it released itself
Public Function TakePendingObject() As LongPtr
    Dim lLow            As Long
    Dim lHigh           As Long
    Dim lpSwap          As LongPtr

    lLow = m_lSorted + 1
    lHigh = g_lPending
    Do While lLow < lHigh
        lpSwap = m_aPending(lLow)
        m_aPending(lLow) = m_aPending(lHigh)
        m_aPending(lHigh) = lpSwap
        lLow = lLow + 1
        lHigh = lHigh - 1
    Loop
    If g_lPending > 0 Then
        TakePendingObject = m_aPending(g_lPending)
        g_lPending = g_lPending - 1
    End If
    m_lSorted = g_lPending
End Function

'--- calls Class_Terminate only once, the state is 1 from then on
Public Function StartTerminate(ByVal lpObject As LongPtr) As Boolean
    If g_uMem.Longs(lpObject \ 4 + 3) = 0 Then
        g_uMem.Longs(lpObject \ 4 + 3) = 1
        StartTerminate = True
    End If
End Function

'--- index of a method or a property, 0 if there is none
Public Function FindMethod(ByVal eType As UcsDataTypeEnum, sName As String, ByVal lKinds As Long) As Long
    Dim lIdx            As Long

    With g_aTypes(eType)
        For lIdx = 1 To .MethodCount
            If (.Methods(lIdx).Kind And lKinds) <> 0 And .Methods(lIdx).IsPublic Then
                If LenB(sName) = 0 Then
                    If .Methods(lIdx).IsDefault Then
                        FindMethod = lIdx
                        Exit Function
                    End If
                ElseIf StrComp(.Methods(lIdx).Name, sName, vbTextCompare) = 0 Then
                    FindMethod = lIdx
                    Exit Function
                End If
            End If
        Next
    End With
End Function

Public Function FindField(ByVal eType As UcsDataTypeEnum, sName As String) As Long
    Dim lIdx            As Long

    With g_aTypes(eType)
        For lIdx = 1 To .FieldCount
            If .Fields(lIdx).IsPublic Then
                If StrComp(.Fields(lIdx).Name, sName, vbTextCompare) = 0 Then
                    FindField = lIdx
                    Exit Function
                End If
            End If
        Next
    End With
End Function

'--- methods for COM

Private Function pvGetAddress(ByVal lpFunction As LongPtr) As LongPtr
    pvGetAddress = lpFunction
End Function

Private Function pvQueryInterface(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, lpObject As LongPtr) As Long
    lpObject = 0
    pvQueryInterface = E_NOINTERFACE
    '--- IUnknown and IDispatch differ only in the first part
    If g_uMem.Longs(lpIid \ 4) = 0 Or g_uMem.Longs(lpIid \ 4) = &H20400 Then
        If g_uMem.Longs(lpIid \ 4 + 1) = 0 And g_uMem.Longs(lpIid \ 4 + 2) = &HC0& And g_uMem.Longs(lpIid \ 4 + 3) = &H46000000 Then
            AddReference lpThis
            lpObject = lpThis
            pvQueryInterface = S_OK
        End If
    End If
End Function

Private Function pvAddRef(ByVal lpThis As LongPtr) As Long
    AddReference lpThis
    pvAddRef = g_uMem.Longs(lpThis \ 4 + 1)
End Function

Private Function pvRelease(ByVal lpThis As LongPtr) As Long
    pvRelease = g_uMem.Longs(lpThis \ 4 + 1) - 1
    ReleaseReference lpThis
End Function

Private Function pvGetTypeInfoCount(ByVal lpThis As LongPtr, lCount As Long) As Long
    lCount = 0
End Function

Private Function pvGetTypeInfo(ByVal lpThis As LongPtr, ByVal lIndex As Long, ByVal lLocale As Long, ByVal lpInfo As LongPtr) As Long
    pvGetTypeInfo = E_NOTIMPL
End Function

Private Function pvGetIDsOfNames(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, ByVal lpNames As LongPtr, ByVal lCount As Long, ByVal lLocale As Long, ByVal lpIds As LongPtr) As Long
    pvGetIDsOfNames = DISP_E_UNKNOWNNAME
End Function

Private Function pvInvoke(ByVal lpThis As LongPtr, ByVal lMember As Long, ByVal lpIid As LongPtr, ByVal lLocale As Long, ByVal lFlags As Long, ByVal lpParams As LongPtr, ByVal lpResult As LongPtr, ByVal lpInfo As LongPtr, ByVal lpArgument As LongPtr) As Long
    pvInvoke = DISP_E_MEMBERNOTFOUND
End Function
