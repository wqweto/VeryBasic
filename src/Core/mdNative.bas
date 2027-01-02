Attribute VB_Name = "mdNative"
'=========================================================================
'
' VeryBasic
'
' Calls to functions in a DLL, and addresses that code outside the program
' can call
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- calling conventions
Private Const CC_CDECL                      As Long = 1
Private Const CC_STDCALL                    As Long = 4
'--- types of a Variant
Private Const VT_EMPTY                      As Long = 0
Private Const VT_I2                         As Long = 2
Private Const VT_I4                         As Long = 3
Private Const VT_R4                         As Long = 4
Private Const VT_R8                         As Long = 5
Private Const VT_CY                         As Long = 6
Private Const VT_DATE                       As Long = 7
Private Const VT_BSTR                       As Long = 8
Private Const VT_DISPATCH                   As Long = 9
Private Const VT_BOOL                       As Long = 11
Private Const VT_VARIANT                    As Long = 12
Private Const VT_UI1                        As Long = 17
Private Const VT_I8                         As Long = 20
'--- an argument, which is a number or an address, and one that is a real number
#If Win64 Then
Private Const VT_ARGUMENT                   As Long = 20
Private Const VT_REAL                       As Long = VT_R8
Private Const VT_WIDE                       As Long = 20
Private Const STR_SIMPLE_KINDS              As String = "OBILNTU"
#Else
Private Const VT_ARGUMENT                   As Long = VT_I4
Private Const VT_REAL                       As Long = VT_CY
Private Const VT_WIDE                       As Long = VT_CY
Private Const STR_SIMPLE_KINDS              As String = "OBILTU"
#End If
'--- HRESULT
Private Const DISP_E_BADCALLEE              As Long = &H80020010
'--- windows
Private Const GWL_WNDPROC                   As Long = -4
'--- memory
Private Const PAGE_READWRITE                As Long = 4
Private Const PAGE_EXECUTE_READ             As Long = &H20
Private Const MEM_COMMIT                    As Long = &H1000
Private Const MEM_RESERVE                   As Long = &H2000
Private Const MEM_RELEASE                   As Long = &H8000&

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, ByVal prgvt As LongPtr, ByVal prgpvarg As LongPtr, ByVal pvargResult As LongPtr) As Long
Private Declare Function EnumThreadWindows Lib "user32" (ByVal dwThreadId As Long, ByVal lpfn As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)
Private Declare Function FlushInstructionCache Lib "kernel32" (ByVal hProcess As LongPtr, ByVal lpBaseAddress As LongPtr, ByVal dwSize As LongPtr) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpProcName As LongPtr) As LongPtr
#If Win64 Then
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongPtrW" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
#Else
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongW" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
#End If
Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryW" (ByVal lpLibFileName As LongPtr) As LongPtr
#If Win64 And STUB = 0 Then
Private Declare Function RtlAddFunctionTable Lib "kernel32" (ByVal lpTable As LongPtr, ByVal lCount As Long, ByVal lpBase As LongPtr) As Long
Private Declare Function RtlDeleteFunctionTable Lib "kernel32" (ByVal lpTable As LongPtr) As Long
#End If
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal flAllocationType As Long, ByVal flProtect As Long) As LongPtr
Private Declare Function VirtualFree Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal dwFreeType As Long) As Long
Private Declare Function VirtualProtect Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal flNewProtect As Long, lpflOldProtect As Long) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_SLOT                  As Long = LNG_SLOT_SIZE \ 4
#If Win64 Then
Private Const LNG_PLACE                 As Long = 2
Private Const LNG_VALUE_DATA            As Long = 1
#Else
Private Const LNG_PLACE                 As Long = 1
Private Const LNG_VALUE_DATA            As Long = 2
#End If
Private Const LNG_VALUE_SIZE            As Long = 4
Private Const LNG_PAGE_SIZE             As Long = 4096
Private Const LNG_PAGE_ENTRIES          As Long = 128
#If Win64 Then
Private Const LNG_RESERVED_PAGES        As Long = 65536
Private Const LNG_UNWIND_TABLE          As Long = 3072
#End If
'--- bindings
Private Const LNG_SIMPLE_ARGUMENTS      As Long = 16
Public Const LNG_FIRST_BINDING          As Long = &H40000000
Private Const LNG_WAITING_BINDINGS      As Long = 1024
Public Const LNG_ENTRY_SIZE             As Long = 16
#If Win64 Then
Private Const LNG_ENTRY_START           As Long = 0
#Else
Private Const LNG_ENTRY_START           As Long = 6
#End If
'--- common code
Public Const LNG_COMMON_SIZE64          As Long = 116
Public Const STR_COMMON_UNWIND64        As String = "0118010018A20000"
Private Const STR_PAD                   As String = "00000000"
'--- threads
Private Const LNG_THREAD_ARGUMENTS      As Long = 6
Private Const STR_CREATE_THREAD         As String = "CreateThread"
'--- header of callbacks
Public Const LNG_NATIVE_THREAD          As Long = 0
Public Const LNG_NATIVE_ENTRY           As Long = 1
Public Const LNG_NATIVE_REFUSED         As Long = 2
Public Const LNG_NATIVE_CODE            As Long = 3
Public Const LNG_NATIVE_FUNCTIONS       As Long = 4
Public Const LNG_NATIVE_CALLBACKS       As Long = 5
Public Const LNG_NATIVE_STARTED         As Long = 6
Public Const LNG_NATIVE_HANDLERS        As Long = 7
Public Const LNG_NATIVE_BINDINGS        As Long = 11
Public Const LNG_NATIVE_HEADER          As Long = 12

'--- functions
Private m_aNatives()                As UcsNativeType
Private m_lNatives                  As Long
Private m_aSimpleKinds(0 To LNG_SIMPLE_ARGUMENTS) As Integer
Private m_lpSimpleKinds             As LongPtr
'--- callbacks
Public g_eCallbackError             As UcsErrorEnum
Private m_aCallbacks()              As Long
Private m_lCallbacks                As Long
Private m_aBindings()               As UcsBindingType
Private m_lBindings                 As Long
'--- waiting calls
Private m_lFirstWaiting             As Long
Private m_lLastWaiting              As Long
Private m_lWaiting                  As Long
#If STUB = 0 Then
Private m_aMethodEntries(0 To LNG_MAX_SLOTS + LNG_DEFAULT_METHODS - 1) As Long
Private m_aHasEntry(0 To LNG_MAX_SLOTS + LNG_DEFAULT_METHODS - 1) As Boolean
#End If
Private m_cBoundObjects             As Collection
Private m_cPages                    As Collection
Private m_lpEntry                   As LongPtr
Private m_lNative                   As LongPtr

'--- Kinds has a letter for each parameter and the last one for the result, see GetNativeKind
Private Type UcsNativeType
    Library             As String
    Name                As String
    IsAnsi              As Boolean
    IsCDecl             As Boolean
    IsSimple            As Boolean
    Kinds               As String
    ResultKind          As Integer
    Count               As Long
    Address             As LongPtr
    IsMethod            As Boolean
    Offset              As Long
    HasStatus           As Boolean
    HasResult           As Boolean
    IsResultFirst       As Boolean
    IsThread            As Boolean
End Type

Private Type UcsBindingType
    Object              As LongPtr
    Procedure           As Long
    Entry               As Long
    NextBinding         As Long
End Type

'=========================================================================
' Functions
'=========================================================================

'--- Entry is the function that all callbacks reach: procedure, address of the arguments, address of the result
Public Sub InitNative(ByVal lpEntry As LongPtr)
    Dim lIdx            As Long

    For lIdx = 0 To UBound(m_aSimpleKinds)
        m_aSimpleKinds(lIdx) = VT_ARGUMENT
    Next
    m_lpSimpleKinds = VarPtr(m_aSimpleKinds(0))
    m_lNatives = 0
    ReDim m_aNatives(1 To 16) As UcsNativeType
    m_lCallbacks = 0
    ReDim m_aCallbacks(0 To LNG_PAGE_ENTRIES - 1) As Long
#If STUB = 0 Then
    Erase m_aHasEntry
#End If
    m_lBindings = 0
    m_lFirstWaiting = 0
    m_lLastWaiting = 0
    m_lWaiting = 0
    ReDim m_aBindings(1 To LNG_PAGE_ENTRIES) As UcsBindingType
    Set m_cBoundObjects = New Collection
    Set m_cPages = New Collection
    m_lpEntry = lpEntry
    g_eCallbackError = ucsErrNone
#If STUB Then
    m_lNative = FindFileSection(STR_NATIVE_SECTION) \ 4
    If m_lNative <> 0 Then
        pvInitHeader
    End If
#End If
End Sub

Public Sub TerminateNative()
    Dim vElem           As Variant

    '--- a window that the program has left would call the memory that is released here
    StopCallbacks
    Call EnumThreadWindows(GetCurrentThreadId(), AddressOf pvCloseWindow, 0)
    For Each vElem In m_cPages
#If Win64 And STUB = 0 Then
        '--- all pages are parts of the first one
        Call RtlDeleteFunctionTable(vElem + LNG_PAGE_SIZE + LNG_UNWIND_TABLE)
    Next
    If m_cPages.Count > 0 Then
        Call VirtualFree(m_cPages.Item(1), 0, MEM_RELEASE)
    End If
#Else
        Call VirtualFree(vElem, 0, MEM_RELEASE)
    Next
#End If
    Set m_cPages = Nothing
    Set m_cBoundObjects = Nothing
    m_lNative = 0
    Erase m_aNatives
    Erase m_aCallbacks
    Erase m_aBindings
End Sub

'--- for EnumThreadWindows. With lParam all windows and not only those of the program
Private Function pvCloseWindow(ByVal hWnd As LongPtr, ByVal lParam As LongPtr) As Long
    Dim lpProcedure     As LongPtr
    Dim vElem           As Variant

    pvCloseWindow = 1
    If lParam <> 0 Then
        Call DestroyWindow(hWnd)
        Exit Function
    End If
    lpProcedure = GetWindowLong(hWnd, GWL_WNDPROC)
    For Each vElem In m_cPages
        If lpProcedure >= vElem And lpProcedure < vElem + 2 * LNG_PAGE_SIZE Then
            Call DestroyWindow(hWnd)
            Exit For
        End If
    Next
End Function

'--- the letter in the description of a call, by the type of the parameter
Public Function GetNativeKind(ByVal eSlot As UcsDataTypeEnum) As String
    GetNativeKind = Mid$("OBILNSRCDTJVE", IIf(eSlot = ucsTypArr, GetPointerType(), eSlot) + 1, 1)
End Function

'--- the text is made by the compiler: options, kinds, name, library. The options are letters: A for ANSI strings, C for
'--- cdecl, M for a method of an object, whose place in the table of its interface is instead of the library. H is for
'--- one that returns an HRESULT, and R when the last argument is the address of the result
Public Function AddNativeCall(sText As String) As Long
    Dim aParts()        As String

    aParts = Split(sText, "|")
    m_lNatives = m_lNatives + 1
    If m_lNatives > UBound(m_aNatives) Then
        ReDim Preserve m_aNatives(1 To 2 * m_lNatives) As UcsNativeType
    End If
    With m_aNatives(m_lNatives)
        .IsAnsi = (InStr(aParts(0), "A") <> 0)
        .IsCDecl = (InStr(aParts(0), "C") <> 0)
        .Kinds = aParts(1)
        .Count = Len(.Kinds) - 1
        .ResultKind = pvGetResultKind(Right$(.Kinds, 1))
        .IsSimple = (.Count <= LNG_SIMPLE_ARGUMENTS And Not .IsAnsi And Not .Kinds Like "*[!" & STR_SIMPLE_KINDS & "-]*" And Not .Kinds Like "*T")
        .Name = aParts(2)
        .Library = aParts(3)
        .Address = 0
        .IsMethod = (InStr(aParts(0), "M") <> 0)
        .Offset = 0
        If .IsMethod Then
            .Offset = CLng(.Library)
        End If
        .HasStatus = (InStr(aParts(0), "H") <> 0)
        .IsResultFirst = (InStr(aParts(0), "F") <> 0)
        .HasResult = (.IsResultFirst Or InStr(aParts(0), "R") <> 0)
        .IsThread = (.Name = STR_CREATE_THREAD And .Count = LNG_THREAD_ARGUMENTS)
        If .HasStatus Then
            .ResultKind = VT_I4
        End If
        If .HasResult Then
            .IsSimple = (.HasStatus And .Count < LNG_SIMPLE_ARGUMENTS And Not Left$(.Kinds, .Count) Like "*[!" & STR_SIMPLE_KINDS & "]*")
            If Not .HasStatus Then
                .ResultKind = VT_EMPTY
            End If
        End If
    End With
    AddNativeCall = m_lNatives
End Function

'--- the parameters are in slots from lBase on, the types of UDTs in aTypes. The result goes to the slot lResult
Public Function CallNative(ByVal lCall As Long, ByVal lBase As LongPtr, aTypes() As Long, ByVal lResult As LongPtr) As UcsErrorEnum
    Dim uCall           As UcsNativeType
    Dim lCount          As Long
    Dim aValues()       As LongPtr
    Dim aKinds()        As Integer
    Dim aPointers()     As LongPtr
    Dim aTexts()        As String
    Dim lIdx            As Long
    Dim lSlot           As LongPtr
    Dim aItems()        As Variant
    Dim lpPlace         As LongPtr
    Dim nKind           As Integer
    Dim hResult         As Long

    If m_aNatives(lCall).IsMethod Then
        If g_uMem.Pointers(lBase) = 0 Then
            CallNative = ucsErrObjectNotSet
            Exit Function
        End If
    ElseIf m_aNatives(lCall).Address = 0 Then
        CallNative = pvFindFunction(m_aNatives(lCall))
        If CallNative <> ucsErrNone Then
            Exit Function
        End If
    End If
    If m_aNatives(lCall).IsThread Then
        If pvIsCallback(g_uMem.Pointers(lBase + 2 * LNG_SLOT)) Then
            '--- a program that waits for what the thread does would never get to the error of a refused call
            CallNative = ucsErrOtherThread
            Exit Function
        End If
    End If
    If m_aNatives(lCall).IsSimple Then
        CallNative = pvCallSimple(lCall, lBase, aTypes(0), lResult)
        Exit Function
    End If
    '--- a copy, because a callback can add to the list
    uCall = m_aNatives(lCall)
    If uCall.IsMethod Then
        uCall.Address = pvFindMethod(g_uMem.Pointers(lBase), uCall.Offset)
    End If
    lCount = uCall.Count
    ReDim aValues(0 To (lCount + 2) * LNG_VALUE_SIZE) As LongPtr
    ReDim aKinds(0 To lCount + 1) As Integer
    ReDim aTexts(0 To lCount) As String
    For lIdx = 0 To lCount - 1
        lSlot = lBase + lIdx * LNG_SLOT
        aValues(lIdx * LNG_VALUE_SIZE + LNG_VALUE_DATA) = g_uMem.Pointers(lSlot)
        aKinds(lIdx) = VT_ARGUMENT
        Select Case Mid$(uCall.Kinds, lIdx + 1, 1)
        Case "O"
            aValues(lIdx * LNG_VALUE_SIZE + LNG_VALUE_DATA) = g_uMem.Ints(lSlot * 2)
        Case "I"
            aValues(lIdx * LNG_VALUE_SIZE + LNG_VALUE_DATA) = g_uMem.Ints(lSlot * 2)
        Case "B"
            aValues(lIdx * LNG_VALUE_SIZE + LNG_VALUE_DATA) = g_uMem.Bytes(lSlot * 4)
        Case "L"
            aValues(lIdx * LNG_VALUE_SIZE + LNG_VALUE_DATA) = g_uMem.Longs(lSlot)
        Case "S"
            aKinds(lIdx) = VT_R4
#If Win64 = 0 Then
        Case "N"
            aKinds(lIdx) = VT_WIDE
            aValues(lIdx * LNG_VALUE_SIZE + LNG_VALUE_DATA + 1) = g_uMem.Longs(lSlot + 1)
#End If
        Case "R", "C", "D"
            aKinds(lIdx) = IIf(Mid$(uCall.Kinds, lIdx + 1, 1) = "C", VT_CY, VT_REAL)
            aValues(lIdx * LNG_VALUE_SIZE + LNG_VALUE_DATA + 1) = g_uMem.Longs(lSlot + 1)
        Case "V"
            '--- four values, the same as a Variant on the stack
            aKinds(lIdx) = VT_VARIANT
        Case "T"
            aValues(lIdx * LNG_VALUE_SIZE + LNG_VALUE_DATA) = g_uMem.Pointers(g_uMem.Pointers(lSlot) \ 4)
            If uCall.IsAnsi And aValues(lIdx * LNG_VALUE_SIZE + LNG_VALUE_DATA) <> 0 Then
                aTexts(lIdx) = StrConv(g_uMem.Strings(g_uMem.Pointers(lSlot) \ 4), vbFromUnicode)
                aValues(lIdx * LNG_VALUE_SIZE + LNG_VALUE_DATA) = StrPtr(aTexts(lIdx))
            End If
        Case "U"
            If uCall.IsAnsi Then
                If g_uMem.Pointers(g_uMem.Pointers(lSlot) \ 4) <> 0 Then
                    aTexts(lIdx) = StrConv(g_uMem.Strings(g_uMem.Pointers(lSlot) \ 4), vbFromUnicode)
                End If
                aValues(lIdx * LNG_VALUE_SIZE + LNG_VALUE_DATA) = VarPtr(aTexts(lIdx))
            End If
        Case "E"
            aTexts(lIdx) = String$(GetAnsiSize(aTypes(lIdx)) \ 2 + 1, 0)
            CopyAnsiRecord aTypes(lIdx), g_uMem.Pointers(lSlot), StrPtr(aTexts(lIdx)), True
            aValues(lIdx * LNG_VALUE_SIZE + LNG_VALUE_DATA) = StrPtr(aTexts(lIdx))
        Case "P"
            pvAddVarArgs g_uMem.Pointers(g_uMem.Pointers(lSlot) \ 4), uCall.IsAnsi, aValues, aKinds, lCount, aItems
            Exit For
        End Select
    Next
    If uCall.HasResult Then
        aValues(lCount * LNG_VALUE_SIZE + LNG_VALUE_DATA) = pvGetResultPlace(uCall.Kinds, lResult)
        aKinds(lCount) = VT_ARGUMENT
        lCount = lCount + 1
    End If
    ReDim aPointers(0 To lCount) As LongPtr
    For lIdx = 0 To lCount - 1
        aPointers(lIdx) = VarPtr(aValues(lIdx * LNG_VALUE_SIZE))
        If aKinds(lIdx) = VT_VARIANT Then
            aPointers(lIdx) = (lBase + lIdx * LNG_SLOT) * 4
        End If
    Next
    If uCall.IsResultFirst Then
        '--- as C++ does it with a UDT, only the object is before it
        For lIdx = lCount - 1 To 1 + Abs(uCall.IsMethod) Step -1
            lpPlace = aPointers(lIdx)
            aPointers(lIdx) = aPointers(lIdx - 1)
            aPointers(lIdx - 1) = lpPlace
            nKind = aKinds(lIdx)
            aKinds(lIdx) = aKinds(lIdx - 1)
            aKinds(lIdx - 1) = nKind
        Next
    End If
    hResult = DispCallFunc(0, uCall.Address, IIf(uCall.IsCDecl, CC_CDECL, CC_STDCALL), uCall.ResultKind, lCount, VarPtr(aKinds(0)), VarPtr(aPointers(0)), VarPtr(aValues(lCount * LNG_VALUE_SIZE)))
    If Not uCall.IsMethod Then
        g_uErr.LastDllError = Err.LastDllError
    End If
    If hResult = DISP_E_BADCALLEE Then
        CallNative = ucsErrBadConvention
        Exit Function
    ElseIf hResult <> 0 Then
        CallNative = GetAutomationError(hResult)
        Exit Function
    ElseIf uCall.HasStatus Then
        CallNative = pvTakeStatus(uCall.Kinds, uCall.Name, uCall.HasResult, IIf(uCall.IsMethod, g_uMem.Pointers(lBase), 0), aTypes(0), pvGetStatus(aValues(lCount * LNG_VALUE_SIZE + LNG_VALUE_DATA)), lResult)
        Exit Function
    End If
    If uCall.IsAnsi Then
        For lIdx = 0 To Len(uCall.Kinds) - 2
            lSlot = lBase + lIdx * LNG_SLOT
            Select Case Mid$(uCall.Kinds, lIdx + 1, 1)
            Case "T", "U"
                If StrPtr(aTexts(lIdx)) <> 0 Or Mid$(uCall.Kinds, lIdx + 1, 1) = "U" Then
                    g_uMem.Strings(g_uMem.Pointers(lSlot) \ 4) = StrConv(aTexts(lIdx), vbUnicode)
                End If
            Case "E"
                CopyAnsiRecord aTypes(lIdx), StrPtr(aTexts(lIdx)), g_uMem.Pointers(lSlot), False
            End Select
        Next
    End If
    If uCall.HasResult Then
        CallNative = pvTakeStatus(uCall.Kinds, uCall.Name, True, 0, 0, 0, lResult)
        If CallNative <> ucsErrNone Then
            Exit Function
        End If
    ElseIf Right$(uCall.Kinds, 1) <> "-" Then
        pvTakeResult Right$(uCall.Kinds, 1), uCall.IsAnsi, aValues, lCount * LNG_VALUE_SIZE, lResult
    End If
    CallNative = TakeCallbackError()
End Function

'--- the same for whole numbers, addresses and Unicode texts, which are most of the calls
Private Function pvCallSimple(ByVal lCall As Long, ByVal lBase As LongPtr, ByVal eObject As UcsDataTypeEnum, ByVal lResult As LongPtr) As UcsErrorEnum
    Dim lIdx            As Long
    Dim lSlot           As LongPtr
    Dim lPlace          As Long
    Dim lConvention     As Long
    Dim nResult         As Integer
    Dim aValues(0 To LNG_SIMPLE_ARGUMENTS * LNG_VALUE_SIZE) As LongPtr
    Dim aPointers(0 To LNG_SIMPLE_ARGUMENTS) As LongPtr
    Dim lpFunction      As LongPtr
    Dim bMethod         As Boolean
    Dim lpObject        As LongPtr
    Dim sKinds          As String
    Dim bStatus         As Boolean
    Dim bResult         As Boolean
    Dim sName           As String
    Dim aResult(0 To 3) As LongPtr
    Dim hResult         As Long

    With m_aNatives(lCall)
        lSlot = lBase
        For lIdx = 0 To .Count - 1
            Select Case Mid$(.Kinds, lIdx + 1, 1)
            Case "O", "I"
                aValues(lPlace + LNG_VALUE_DATA) = g_uMem.Ints(lSlot * 2)
            Case "B"
                aValues(lPlace + LNG_VALUE_DATA) = g_uMem.Bytes(lSlot * 4)
            Case "T"
                aValues(lPlace + LNG_VALUE_DATA) = g_uMem.Pointers(g_uMem.Pointers(lSlot) \ 4)
            Case "L"
                aValues(lPlace + LNG_VALUE_DATA) = g_uMem.Longs(lSlot)
            Case Else
                aValues(lPlace + LNG_VALUE_DATA) = g_uMem.Pointers(lSlot)
            End Select
            aPointers(lIdx) = VarPtr(aValues(lPlace))
            lPlace = lPlace + LNG_VALUE_SIZE
            lSlot = lSlot + LNG_SLOT
        Next
        nResult = .ResultKind
        lConvention = CC_STDCALL
        If .IsCDecl Then
            lConvention = CC_CDECL
        End If
        lpFunction = .Address
        lIdx = .Count
        bMethod = .IsMethod
        If bMethod Then
            lpFunction = pvFindMethod(g_uMem.Pointers(lBase), .Offset)
            lpObject = g_uMem.Pointers(lBase)
        End If
        bStatus = .HasStatus
        If bStatus Then
            sKinds = .Kinds
            bResult = .HasResult
            sName = .Name
        End If
        If bResult Then
            aValues(lPlace + LNG_VALUE_DATA) = pvGetResultPlace(sKinds, lResult)
            aPointers(lIdx) = VarPtr(aValues(lPlace))
            lIdx = lIdx + 1
        End If
    End With
    '--- outside of the With, because a callback can add to the list
    hResult = DispCallFunc(0, lpFunction, lConvention, nResult, lIdx, m_lpSimpleKinds, VarPtr(aPointers(0)), VarPtr(aResult(0)))
    If Not bMethod Then
        g_uErr.LastDllError = Err.LastDllError
    End If
    If hResult = DISP_E_BADCALLEE Then
        pvCallSimple = ucsErrBadConvention
    ElseIf hResult <> 0 Then
        pvCallSimple = GetAutomationError(hResult)
    ElseIf bStatus Then
        pvCallSimple = pvTakeStatus(sKinds, sName, bResult, lpObject, eObject, pvGetStatus(aResult(LNG_VALUE_DATA)), lResult)
    Else
        If nResult <> VT_EMPTY Then
            g_uMem.Pointers(lResult) = aResult(LNG_VALUE_DATA)
#If Win64 = 0 Then
            g_uMem.Longs(lResult + 1) = aResult(LNG_VALUE_DATA + 1)
#End If
        End If
        pvCallSimple = TakeCallbackError()
    End If
End Function

'--- the part of a result that has the size of a Long
Private Function pvGetStatus(lpValue As LongPtr) As Long
    pvGetStatus = g_uMem.Longs(VarPtr(lpValue) \ 4)
End Function

'--- the function at a place in the table of the interface
Private Function pvFindMethod(ByVal lpObject As LongPtr, ByVal lOffset As Long) As LongPtr
    pvFindMethod = g_uMem.Pointers((g_uMem.Pointers(lpObject \ 4) + lOffset) \ 4)
End Function

'--- the address that a method gets for its result. The slot of a UDT has the address of its memory
Private Function pvGetResultPlace(sKinds As String, ByVal lResult As LongPtr) As LongPtr
    pvGetResultPlace = lResult * 4
    If Right$(sKinds, 1) = "E" Then
        pvGetResultPlace = g_uMem.Pointers(lResult)
    End If
End Function

'--- after a method or a function that returns an HRESULT. A small result fills only a part of the slot
Private Function pvTakeStatus(sKinds As String, sName As String, ByVal bResult As Boolean, ByVal lpObject As LongPtr, ByVal eObject As UcsDataTypeEnum, ByVal hResult As Long, ByVal lResult As LongPtr) As UcsErrorEnum
    If bResult Then
        Select Case Right$(sKinds, 1)
        Case "O", "I"
            g_uMem.Longs(lResult) = g_uMem.Ints(lResult * 2)
        Case "B"
            g_uMem.Longs(lResult) = g_uMem.Bytes(lResult * 4)
        End Select
    End If
    pvTakeStatus = TakeCallbackError()
    If pvTakeStatus = ucsErrNone And hResult < 0 Then
        If bResult And Right$(sKinds, 1) <> "E" Then
            '--- there is nothing to release
            g_uMem.Pointers(lResult) = 0
        End If
        pvTakeStatus = GetAutomationError(hResult)
        If lpObject <> 0 Then
            pvTakeStatus = TakeErrorInfo(lpObject, g_aTypes(eObject).InterfaceId, sName, hResult)
        End If
    End If
End Function

'--- what went wrong in callbacks during the call
Public Function TakeCallbackError() As Long
    If g_eCallbackError <> ucsErrNone Then
        TakeCallbackError = g_eCallbackError
        g_eCallbackError = ucsErrNone
    ElseIf m_lNative <> 0 Then
        If g_uMem.Longs(m_lNative + LNG_NATIVE_REFUSED * LNG_PLACE) <> 0 Then
            g_uMem.Longs(m_lNative + LNG_NATIVE_REFUSED * LNG_PLACE) = 0
            TakeCallbackError = ucsErrOtherThread
        End If
    End If
End Function

Private Function pvGetResultKind(sKind As String) As Integer
    Select Case sKind
    Case "1" To "8"
        '--- a small UDT comes in the registers
        pvGetResultKind = VT_CY
    Case "-"
        pvGetResultKind = VT_EMPTY
    Case "O"
        pvGetResultKind = VT_BOOL
    Case "B"
        pvGetResultKind = VT_UI1
    Case "I"
        pvGetResultKind = VT_I2
    Case "S"
        pvGetResultKind = VT_R4
    Case "R"
        pvGetResultKind = VT_R8
    Case "C"
        pvGetResultKind = VT_CY
    Case "D"
        pvGetResultKind = VT_DATE
    Case "T"
        pvGetResultKind = VT_BSTR
    Case "J"
        pvGetResultKind = VT_DISPATCH
    Case "V"
        pvGetResultKind = VT_VARIANT
    Case "N"
        pvGetResultKind = VT_WIDE
    Case Else
        pvGetResultKind = VT_I4
    End Select
End Function

Private Sub pvTakeResult(sKind As String, ByVal bAnsi As Boolean, aValues() As LongPtr, ByVal lFrom As Long, ByVal lResult As LongPtr)
    If sKind Like "#" Then
        Call CopyMemory(g_uMem.Pointers(lResult), VarPtr(aValues(lFrom + LNG_VALUE_DATA)), CLng(sKind))
        Exit Sub
    ElseIf sKind = "V" Then
        ReleaseVariant lResult
        Call CopyMemory(lResult * 4, VarPtr(aValues(lFrom)), LNG_VARIANT_SIZE)
        Exit Sub
    ElseIf sKind = "T" Then
        ReleaseValue ucsTypStr, lResult
    ElseIf sKind = "J" Then
        ReleaseValue ucsTypObj, lResult
    End If
    g_uMem.Pointers(lResult) = aValues(lFrom + LNG_VALUE_DATA)
#If Win64 = 0 Then
    g_uMem.Longs(lResult + 1) = aValues(lFrom + LNG_VALUE_DATA + 1)
#End If
    If sKind = "T" And bAnsi And aValues(lFrom + LNG_VALUE_DATA) <> 0 Then
        g_uMem.Strings(lResult) = StrConv(g_uMem.Strings(lResult), vbUnicode)
    End If
End Sub

'--- the values of a ParamArray as C expects them. Items keeps the strings until the end of the call
Private Sub pvAddVarArgs(ByVal lpArray As LongPtr, ByVal bAnsi As Boolean, aValues() As LongPtr, aKinds() As Integer, lCount As Long, aItems() As Variant)
    Dim lItems          As Long
    Dim lIdx            As Long
    Dim lPlace          As Long
    Dim dblValue        As Double

    lItems = CountArrayElements(lpArray)
    ReDim aItems(0 To lItems) As Variant
    ReDim Preserve aValues(0 To (lCount + lItems) * LNG_VALUE_SIZE) As LongPtr
    ReDim Preserve aKinds(0 To lCount + lItems) As Integer
    lCount = lCount - 1
    For lIdx = 0 To lItems - 1
        LoadVariant VarPtr(aItems(lIdx)) \ 4, GetItemAddress(lpArray, lIdx)
        lPlace = lCount * LNG_VALUE_SIZE + LNG_VALUE_DATA
        aKinds(lCount) = VT_ARGUMENT
        Select Case VarType(aItems(lIdx))
        Case vbString
            If bAnsi Then
                aItems(lIdx) = StrConv(aItems(lIdx), vbFromUnicode)
            End If
            aValues(lPlace) = g_uMem.Pointers(VarPtr(aItems(lIdx)) \ 4 + LNG_VARIANT_DATA)
        Case vbSingle, vbDouble
            dblValue = aItems(lIdx)
            aKinds(lCount) = VT_REAL
            Call CopyMemory(VarPtr(aValues(lPlace)), VarPtr(dblValue), 8)
        Case vbCurrency, vbDate
            aKinds(lCount) = IIf(VarType(aItems(lIdx)) = vbDate, VT_REAL, VT_CY)
            Call CopyMemory(VarPtr(aValues(lPlace)), VarPtr(aItems(lIdx)) + LNG_VARIANT_DATA * 4, 8)
        Case VT_I8
            aKinds(lCount) = VT_WIDE
            Call CopyMemory(VarPtr(aValues(lPlace)), VarPtr(aItems(lIdx)) + LNG_VARIANT_DATA * 4, 8)
        Case vbObject, vbDataObject
            aValues(lPlace) = g_uMem.Pointers(VarPtr(aItems(lIdx)) \ 4 + LNG_VARIANT_DATA)
        Case vbByte, vbInteger, vbBoolean, vbLong
            aValues(lPlace) = aItems(lIdx)
        End Select
        lCount = lCount + 1
    Next
End Sub

'--- finding the function

Public Function FindLibraryFunction(sLibrary As String, sName As String) As LongPtr
    Dim hModule         As LongPtr

    hModule = pvLoadLibrary(sLibrary)
    If hModule <> 0 Then
        FindLibraryFunction = pvGetFunction(hModule, sName)
    End If
End Function

'--- a function that the linker has put in the file has a number for a name
Private Function pvFindFunction(uCall As UcsNativeType) As UcsErrorEnum
    Dim hModule         As LongPtr

#If STUB Then
    If uCall.Library = STR_LINKED_LIBRARY Then
        uCall.Address = g_uMem.Pointers(m_lNative + (LNG_NATIVE_HEADER + CLng(uCall.Name)) * LNG_PLACE)
        Exit Function
    End If
#End If
#If Win64 Then
    If uCall.Name = "VarPtr" And LCase$(uCall.Library) Like "msvbvm60*" Then
        '--- the usual way to get the address of an array variable, there is no such DLL for x64
        uCall.Address = AddressOf pvReturnAddress
        Exit Function
    End If
#End If
    If InStr(uCall.Library, "\") = 0 And LenB(g_sProgramFile) <> 0 Then
        '--- first beside the program
        hModule = pvLoadLibrary(CombinePath(g_sProgramFile, uCall.Library))
    End If
    If hModule = 0 Then
        hModule = pvLoadLibrary(uCall.Library)
    End If
    If hModule = 0 Then
        SetError ucsErrFileNotFound, g_uErr.Line
        g_uErr.Description = g_uErr.Description & ": " & uCall.Library
        g_uErr.IsRaised = True
        pvFindFunction = ucsErrFileNotFound
        Exit Function
    End If
    If Left$(uCall.Name, 1) = "#" Then
        uCall.Address = GetProcAddress(hModule, Val(Mid$(uCall.Name, 2)))
    Else
        uCall.Address = pvGetFunction(hModule, uCall.Name)
        If uCall.Name = "ExitProcess" And uCall.Address <> 0 And LCase$(uCall.Library) Like "kernel32*" Then
            uCall.Address = pvGetAddress(AddressOf pvExitProcess)
        End If
    End If
    If uCall.Address = 0 Then
        SetError ucsErrNoEntryPoint, g_uErr.Line
        g_uErr.Description = Replace(Replace(g_uErr.Description, "%1", uCall.Name), "%2", uCall.Library) & pvFindSimilar(hModule, uCall)
        g_uErr.IsRaised = True
        pvFindFunction = ucsErrNoEntryPoint
    End If
End Function

Private Function pvGetAddress(ByVal lpAddress As LongPtr) As LongPtr
    pvGetAddress = lpAddress
End Function

'--- the runtime of VB6 still sends messages to windows when it is unloaded, and by then other libraries can be gone
Private Sub pvExitProcess(ByVal lExitCode As Long)
    StopCallbacks
    Call EnumThreadWindows(GetCurrentThreadId(), AddressOf pvCloseWindow, 1)
    Call ExitProcess(lExitCode)
End Sub

#If Win64 Then
Private Function pvReturnAddress(ByVal lpValue As LongPtr) As LongPtr
    pvReturnAddress = lpValue
End Function

#End If
Private Function pvLoadLibrary(sFile As String) As LongPtr
    pvLoadLibrary = LoadLibrary(StrPtr(sFile))
End Function

Private Function pvGetFunction(ByVal hModule As LongPtr, sName As String) As LongPtr
    Dim baName()        As Byte

    baName = StrConv(sName & vbNullChar, vbFromUnicode)
    pvGetFunction = GetProcAddress(hModule, VarPtr(baName(0)))
End Function

'--- the name that was probably meant
Private Function pvFindSimilar(ByVal hModule As LongPtr, uCall As UcsNativeType) As String
    Const LNG_MAX_ARGUMENT_BYTES As Long = 64
    Dim sName           As String
    Dim lSize           As Long

    sName = uCall.Name & IIf(uCall.IsAnsi, "A", "W")
    If pvGetFunction(hModule, sName) = 0 Then
        sName = "_" & uCall.Name
        For lSize = 0 To LNG_MAX_ARGUMENT_BYTES Step 4
            If pvGetFunction(hModule, sName) <> 0 Then
                Exit For
            End If
            sName = "_" & uCall.Name & "@" & lSize
        Next
        If lSize > LNG_MAX_ARGUMENT_BYTES Then
            Exit Function
        End If
    End If
    pvFindSimilar = ", but there is " & sName
End Function

'--- UDTs for functions with ANSI strings

'--- a fixed-length string has one byte for each character
Private Function pvGetAnsiFieldSize(ByVal eType As UcsDataTypeEnum) As Long
    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndFixedString
        pvGetAnsiFieldSize = g_aTypes(eType).Length
    Case ucsKndRecord
        pvGetAnsiFieldSize = GetAnsiSize(eType)
    Case ucsKndArray
        pvGetAnsiFieldSize = GetPointerSize()
        If g_aTypes(eType).DimCount > 0 Then
            pvGetAnsiFieldSize = CountElements(g_aTypes, eType) * pvGetAnsiFieldSize(g_aTypes(eType).ElementType)
        End If
    Case Else
        pvGetAnsiFieldSize = GetTypeSize(g_aTypes, eType)
    End Select
End Function

Private Function pvGetAnsiAlign(ByVal eType As UcsDataTypeEnum) As Long
    Dim lIdx            As Long
    Dim lAlign          As Long

    pvGetAnsiAlign = 1
    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndFixedString
        '--- characters are not aligned
    Case ucsKndRecord
        For lIdx = 1 To g_aTypes(eType).FieldCount
            lAlign = pvGetAnsiAlign(g_aTypes(eType).Fields(lIdx).DataType)
            If lAlign > pvGetAnsiAlign Then
                pvGetAnsiAlign = lAlign
            End If
        Next
    Case ucsKndArray
        pvGetAnsiAlign = GetPointerSize()
        If g_aTypes(eType).DimCount > 0 Then
            pvGetAnsiAlign = pvGetAnsiAlign(g_aTypes(eType).ElementType)
        End If
    Case Else
        pvGetAnsiAlign = GetTypeSize(g_aTypes, eType)
        If pvGetAnsiAlign > GetPointerSize() Then
            pvGetAnsiAlign = GetPointerSize()
        End If
    End Select
End Function

Public Function GetAnsiSize(ByVal eType As UcsDataTypeEnum) As Long
    Dim lIdx            As Long

    For lIdx = 1 To g_aTypes(eType).FieldCount
        GetAnsiSize = pvAlign(GetAnsiSize, pvGetAnsiAlign(g_aTypes(eType).Fields(lIdx).DataType)) + pvGetAnsiFieldSize(g_aTypes(eType).Fields(lIdx).DataType)
    Next
    GetAnsiSize = pvAlign(GetAnsiSize, pvGetAnsiAlign(eType))
End Function

Private Function pvAlign(ByVal lOffset As Long, ByVal lAlign As Long) As Long
    pvAlign = ((lOffset + lAlign - 1) \ lAlign) * lAlign
End Function

'--- between a UDT and its form with ANSI strings, which owns copies of them
Public Sub CopyAnsiRecord(ByVal eType As UcsDataTypeEnum, ByVal lpFrom As LongPtr, ByVal lpTo As LongPtr, ByVal bToAnsi As Boolean)
    Dim lIdx            As Long
    Dim lOffset         As Long
    Dim eField          As UcsDataTypeEnum

    For lIdx = 1 To g_aTypes(eType).FieldCount
        eField = g_aTypes(eType).Fields(lIdx).DataType
        lOffset = pvAlign(lOffset, pvGetAnsiAlign(eField))
        If bToAnsi Then
            pvCopyAnsiField eField, lpFrom + g_aTypes(eType).Fields(lIdx).Offset, lpTo + lOffset, bToAnsi
        Else
            pvCopyAnsiField eField, lpFrom + lOffset, lpTo + g_aTypes(eType).Fields(lIdx).Offset, bToAnsi
        End If
        lOffset = lOffset + pvGetAnsiFieldSize(eField)
    Next
End Sub

Private Sub pvCopyAnsiField(ByVal eType As UcsDataTypeEnum, ByVal lpFrom As LongPtr, ByVal lpTo As LongPtr, ByVal bToAnsi As Boolean)
    Dim eElement        As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim sText           As String
    Dim lpText          As LongPtr
    Dim baText()        As Byte

    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndRecord
        CopyAnsiRecord eType, lpFrom, lpTo, bToAnsi
    Case ucsKndFixedString
        If bToAnsi Then
            baText = StrConv(GetFixedString(eType, lpFrom), vbFromUnicode)
            '--- a character can need two bytes, the ones that do not fit are lost
            Call CopyMemory(lpTo, VarPtr(baText(0)), g_aTypes(eType).Length)
        Else
            ReDim baText(0 To g_aTypes(eType).Length - 1) As Byte
            Call CopyMemory(VarPtr(baText(0)), lpFrom, g_aTypes(eType).Length)
            SetFixedString eType, lpTo, StrConv(baText, vbUnicode)
        End If
    Case ucsKndArray
        If g_aTypes(eType).DimCount = 0 Then
            Call CopyMemory(lpTo, lpFrom, LenB(lpText))
            Exit Sub
        End If
        eElement = g_aTypes(eType).ElementType
        For lIdx = 0 To CountElements(g_aTypes, eType) - 1
            If bToAnsi Then
                pvCopyAnsiField eElement, lpFrom + lIdx * GetTypeSize(g_aTypes, eElement), lpTo + lIdx * pvGetAnsiFieldSize(eElement), bToAnsi
            Else
                pvCopyAnsiField eElement, lpFrom + lIdx * pvGetAnsiFieldSize(eElement), lpTo + lIdx * GetTypeSize(g_aTypes, eElement), bToAnsi
            End If
        Next
    Case Else
        If eType <> ucsTypStr Then
            Call CopyMemory(lpTo, lpFrom, GetTypeSize(g_aTypes, eType))
            Exit Sub
        End If
        Call CopyMemory(VarPtr(lpText), lpFrom, LenB(lpText))
        If bToAnsi Then
            If lpText <> 0 Then
                sText = StrConv(g_uMem.Strings(lpFrom \ 4), vbFromUnicode)
            End If
        Else
            '--- takes the copy back
            Call CopyMemory(VarPtr(sText), VarPtr(lpText), LenB(lpText))
            If lpText <> 0 Then
                sText = StrConv(sText, vbUnicode)
            End If
            g_uMem.Strings(lpTo \ 4) = vbNullString
        End If
        lpText = StrPtr(sText)
        Call CopyMemory(lpTo, VarPtr(lpText), LenB(lpText))
        lpText = 0
        Call CopyMemory(VarPtr(sText), VarPtr(lpText), LenB(lpText))
    End Select
End Sub

'--- callbacks

'--- the address for outside code, the same one for each call with this procedure. ArgSize is what the callee
'--- removes from the stack
Public Function GetCallbackAddress(ByVal lProcedure As Long, ByVal lArgSize As Long, ByVal bReal As Boolean) As LongPtr
    Dim lIdx            As Long

    For lIdx = 0 To m_lCallbacks - 1
        If m_aCallbacks(lIdx) = lProcedure Then
            Exit For
        End If
    Next
    If lIdx = m_lCallbacks Then
        lIdx = pvAddEntry(lProcedure)
        pvFillEntry lIdx, lProcedure, lArgSize, bReal
    End If
    GetCallbackAddress = pvGetEntryCode(lIdx)
End Function

Private Function pvIsCallback(ByVal lpFunction As LongPtr) As Boolean
    Dim lIdx            As Long

    For lIdx = 0 To m_lCallbacks - 1
        If pvGetEntryCode(lIdx) = lpFunction Then
            pvIsCallback = True
            Exit Function
        End If
    Next
End Function

Private Function pvAddEntry(ByVal lNumber As Long) As Long
#If STUB = 0 Then
    If m_lCallbacks Mod LNG_PAGE_ENTRIES = 0 Then
        pvAddPage
    End If
#End If
    If m_lCallbacks > UBound(m_aCallbacks) Then
        ReDim Preserve m_aCallbacks(0 To 2 * m_lCallbacks) As Long
    End If
    m_aCallbacks(m_lCallbacks) = lNumber
    pvAddEntry = m_lCallbacks
    m_lCallbacks = m_lCallbacks + 1
End Function

Private Sub pvFillEntry(ByVal lEntry As Long, ByVal lNumber As Long, ByVal lArgSize As Long, ByVal bReal As Boolean)
    Dim lpData          As LongPtr

    lpData = pvGetEntryData(lEntry)
    g_uMem.Longs(lpData \ 4) = lNumber
    g_uMem.Longs(lpData \ 4 + 1) = lArgSize
    g_uMem.Longs(lpData \ 4 + 2) = Abs(bReal)
End Sub

'--- the same address each time for the same object and method, 0 when a built file has no more of them. The bindings of
'--- an object are a list, the number in the data of an entry leads to its binding
Public Function GetMethodAddress(ByVal lpObject As LongPtr, ByVal lProcedure As Long, ByVal lArgSize As Long, ByVal bReal As Boolean) As LongPtr
    Dim lFirst          As Long
    Dim lIdx            As Long

    If IsBoundObject(lpObject) Then
        lFirst = m_cBoundObjects.Item("#" & lpObject)
    End If
    lIdx = lFirst
    Do While lIdx <> 0
        If m_aBindings(lIdx).Procedure = lProcedure Then
            GetMethodAddress = pvGetEntryCode(m_aBindings(lIdx).Entry)
            Exit Function
        End If
        lIdx = m_aBindings(lIdx).NextBinding
    Loop
    lIdx = pvTakeBinding()
    If lIdx = 0 Then
        Exit Function
    End If
    m_aBindings(lIdx).Object = lpObject
    m_aBindings(lIdx).Procedure = lProcedure
    If lFirst <> 0 Then
        m_aBindings(lIdx).NextBinding = m_aBindings(lFirst).NextBinding
        m_aBindings(lFirst).NextBinding = lIdx
    Else
        m_aBindings(lIdx).NextBinding = 0
        m_cBoundObjects.Add lIdx, "#" & lpObject
        MarkBoundObject lpObject
    End If
    pvFillEntry m_aBindings(lIdx).Entry, LNG_FIRST_BINDING + lIdx, lArgSize, bReal
    GetMethodAddress = pvGetEntryCode(m_aBindings(lIdx).Entry)
End Function

'--- outside code can still call the address of an object that has ended, so it is used again as late as possible
Private Function pvTakeBinding() As Long
    Dim bAdd            As Boolean

#If STUB Then
    bAdd = (m_lBindings < g_uMem.Longs(m_lNative + LNG_NATIVE_BINDINGS * LNG_PLACE))
#Else
    bAdd = True
#End If
    If bAdd And m_lWaiting <= LNG_WAITING_BINDINGS Then
        m_lBindings = m_lBindings + 1
        If m_lBindings > UBound(m_aBindings) Then
            ReDim Preserve m_aBindings(1 To 2 * m_lBindings) As UcsBindingType
        End If
#If STUB Then
        m_aBindings(m_lBindings).Entry = g_uMem.Longs(m_lNative + LNG_NATIVE_CALLBACKS * LNG_PLACE) + m_lBindings - 1
#Else
        m_aBindings(m_lBindings).Entry = pvAddEntry(LNG_FIRST_BINDING + m_lBindings)
#End If
        pvTakeBinding = m_lBindings
    ElseIf m_lWaiting > 0 Then
        pvTakeBinding = m_lFirstWaiting
        m_lFirstWaiting = m_aBindings(m_lFirstWaiting).NextBinding
        m_lWaiting = m_lWaiting - 1
    End If
End Function

'--- the object has ended, calls of its addresses return 0 from now on
Public Sub ReleaseMethodAddresses(ByVal lpObject As LongPtr)
    Dim lIdx            As Long
    Dim lNext           As Long

    lNext = m_cBoundObjects.Item("#" & lpObject)
    m_cBoundObjects.Remove "#" & lpObject
    Do While lNext <> 0
        lIdx = lNext
        lNext = m_aBindings(lIdx).NextBinding
        m_aBindings(lIdx).Object = 0
        m_aBindings(lIdx).NextBinding = 0
        If m_lWaiting = 0 Then
            m_lFirstWaiting = lIdx
        Else
            m_aBindings(m_lLastWaiting).NextBinding = lIdx
        End If
        m_lLastWaiting = lIdx
        m_lWaiting = m_lWaiting + 1
    Loop
End Sub

'--- the procedure of an address that was called. lpObject is 0 when it has ended
Public Function GetBoundMethod(ByVal lNumber As Long, lpObject As LongPtr) As Long
    lpObject = m_aBindings(lNumber - LNG_FIRST_BINDING).Object
    GetBoundMethod = m_aBindings(lNumber - LNG_FIRST_BINDING).Procedure
End Function

'--- the methods in the tables of objects are callbacks with negative numbers. In a built file they come after those of
'--- the program
Public Function AddMethodEntry(ByVal lSlot As Long) As LongPtr
#If STUB = 0 Then
    If Not m_aHasEntry(lSlot) Then
        m_aMethodEntries(lSlot) = pvAddEntry(-1 - lSlot)
        m_aHasEntry(lSlot) = True
    End If
#End If
    pvFillEntry pvGetMethodEntry(lSlot), -1 - lSlot, 0, False
    AddMethodEntry = pvGetEntryCode(pvGetMethodEntry(lSlot))
End Function

'--- the same for the table of a class, see GetEntryCode
Public Function AddTableEntry(ByVal lSlot As Long, ByVal bField As Boolean) As LongPtr
    AddTableEntry = AddMethodEntry(lSlot) - LNG_ENTRY_START - Not bField
End Function

'--- all classes and interfaces use the same entries, so this is set before each return
Public Sub SetMethodSize(ByVal lSlot As Long, ByVal lArgSize As Long, ByVal bReal As Boolean)
    pvFillEntry pvGetMethodEntry(lSlot), -1 - lSlot, lArgSize, bReal
End Sub

'--- all callbacks need the thread, the entry and the count of refused calls from other threads. The rest is only for linked
'--- code. Whether it has started and the handlers, which are four functions that Windows calls, are only for a DLL
Private Sub pvInitHeader()
    g_uMem.Longs(m_lNative + LNG_NATIVE_THREAD * LNG_PLACE) = GetCurrentThreadId()
    g_uMem.Pointers(m_lNative + LNG_NATIVE_ENTRY * LNG_PLACE) = m_lpEntry
    g_uMem.Longs(m_lNative + LNG_NATIVE_REFUSED * LNG_PLACE) = 0
End Sub

#If STUB Then
'--- the linker has made as many of them as the program can need
Private Function pvGetEntryCode(ByVal lIndex As Long) As LongPtr
    pvGetEntryCode = g_uMem.Pointers(m_lNative + LNG_NATIVE_CODE * LNG_PLACE) + lIndex * LNG_ENTRY_SIZE + LNG_ENTRY_START
End Function

Private Function pvGetEntryData(ByVal lIndex As Long) As LongPtr
    pvGetEntryData = (m_lNative + (LNG_NATIVE_HEADER + g_uMem.Longs(m_lNative + LNG_NATIVE_FUNCTIONS * LNG_PLACE)) * LNG_PLACE) * 4 + lIndex * LNG_ENTRY_SIZE
End Function

Private Function pvGetMethodEntry(ByVal lSlot As Long) As Long
    pvGetMethodEntry = g_uMem.Longs(m_lNative + LNG_NATIVE_CALLBACKS * LNG_PLACE) + g_uMem.Longs(m_lNative + LNG_NATIVE_BINDINGS * LNG_PLACE) + lSlot
End Function

#If STUB_DLL Then
'--- the functions of the DLL, in the order that the linker knows
Public Sub SetLibraryHandlers(ParamArray Handlers() As Variant)
    Dim lIdx            As Long

    For lIdx = 0 To UBound(Handlers)
        g_uMem.Pointers(m_lNative + (LNG_NATIVE_HANDLERS + lIdx) * LNG_PLACE) = Handlers(lIdx)
    Next
End Sub
#End If
#Else
Private Function pvGetMethodEntry(ByVal lSlot As Long) As Long
    pvGetMethodEntry = m_aMethodEntries(lSlot)
End Function

Private Function pvGetEntryCode(ByVal lIndex As Long) As LongPtr
    pvGetEntryCode = m_cPages.Item(lIndex \ LNG_PAGE_ENTRIES + 1) + (lIndex Mod LNG_PAGE_ENTRIES) * LNG_ENTRY_SIZE + LNG_ENTRY_START
End Function

Private Function pvGetEntryData(ByVal lIndex As Long) As LongPtr
    pvGetEntryData = pvGetEntryCode(lIndex) - LNG_ENTRY_START + LNG_PAGE_SIZE + LNG_NATIVE_HEADER * LNG_PLACE * 4
End Function

'--- the code is written once and never changes, so the page is executable but not writable from then on
Private Sub pvAddPage()
    Dim lpPage          As LongPtr
    Dim lIdx            As Long
#If Win64 Then
    Dim lpTable         As LongPtr
#End If
    Dim lProtect        As Long

#If Win64 Then
    '--- the code reaches the header of the first page only when all pages are near each other
    If m_cPages.Count = 0 Then
        lpPage = VirtualAlloc(0, LNG_RESERVED_PAGES * LNG_PAGE_SIZE, MEM_RESERVE, PAGE_READWRITE)
    Else
        lpPage = m_cPages.Item(1) + m_cPages.Count * 2 * LNG_PAGE_SIZE
    End If
    lpPage = VirtualAlloc(lpPage, 2 * LNG_PAGE_SIZE, MEM_COMMIT, PAGE_READWRITE)
#Else
    lpPage = VirtualAlloc(0, 2 * LNG_PAGE_SIZE, MEM_COMMIT Or MEM_RESERVE, PAGE_READWRITE)
#End If
    m_cPages.Add lpPage
    If m_lNative = 0 Then
        '--- all pages use the header of the first one
        m_lNative = (lpPage + LNG_PAGE_SIZE) \ 4
        pvInitHeader
    End If
#If Win64 Then
    For lIdx = 0 To LNG_PAGE_ENTRIES - 1
        pvWriteCode lpPage + lIdx * LNG_ENTRY_SIZE, GetEntryCode64(LNG_PAGE_SIZE + LNG_NATIVE_HEADER * LNG_PLACE * 4, (LNG_PAGE_ENTRIES - lIdx) * LNG_ENTRY_SIZE)
    Next
    pvWriteCode lpPage + LNG_PAGE_ENTRIES * LNG_ENTRY_SIZE, GetCommonCode64(CLng(m_lNative * 4 - lpPage) - LNG_PAGE_ENTRIES * LNG_ENTRY_SIZE)
    '--- what Windows needs to find the caller: start, end and description of the common code
    lpTable = lpPage + LNG_PAGE_SIZE + LNG_UNWIND_TABLE
    g_uMem.Longs(lpTable \ 4) = LNG_PAGE_ENTRIES * LNG_ENTRY_SIZE
    g_uMem.Longs(lpTable \ 4 + 1) = LNG_PAGE_ENTRIES * LNG_ENTRY_SIZE + LNG_COMMON_SIZE64
    g_uMem.Longs(lpTable \ 4 + 2) = LNG_PAGE_SIZE + LNG_UNWIND_TABLE + 12
    pvWriteCode lpTable + 12, STR_COMMON_UNWIND64
    Call RtlAddFunctionTable(lpTable, 1, lpPage)
#Else
    For lIdx = 0 To LNG_PAGE_ENTRIES - 1
        pvWriteCode lpPage + lIdx * LNG_ENTRY_SIZE, GetEntryCode(lpPage + LNG_PAGE_SIZE + (LNG_NATIVE_HEADER + lIdx * 4) * 4, (LNG_PAGE_ENTRIES - lIdx) * LNG_ENTRY_SIZE)
    Next
    pvWriteCode lpPage + LNG_PAGE_ENTRIES * LNG_ENTRY_SIZE, GetCommonCode(m_lNative * 4)
#End If
    Call VirtualProtect(lpPage, LNG_PAGE_SIZE, PAGE_EXECUTE_READ, lProtect)
    Call FlushInstructionCache(GetCurrentProcess(), lpPage, LNG_PAGE_SIZE)
End Sub

'--- code as hexadecimal text. An address stands after the first 7 bytes. In the table of a class a variable starts at the first
'--- byte and a method at the second one, which are 81 and E9 as in VB6. Programs with machine code look for them
Public Function GetEntryCode(ByVal lpData As LongPtr, ByVal lDistance As Long) As String
    '--- sub ecx, 0 or from its second byte jmp to the next instruction / mov eax, address of the data / jmp common
    GetEntryCode = "81E900000000B8" & pvFormatLong(lpData) & "E9" & pvFormatLong(lDistance - 16)
End Function

'--- the addresses in the header stand after the bytes 14, 35 and 60
Public Function GetCommonCode(ByVal lpHeader As LongPtr) As String
    Dim sCode           As String

    '--- push ebp / mov ebp, esp / push ebx / mov ebx, eax / mov eax, fs:[24h] / cmp eax, [thread] / jne refused
    sCode = "55 8BEC 53 8BD8 64A124000000 3B05" & pvFormatLong(lpHeader + LNG_NATIVE_THREAD * 4) & "7525"
    '--- push 0 / push 0 / mov eax, esp / push eax / lea eax, [ebp+8] / push eax / push [ebx] / call [entry]
    sCode = sCode & "6A00 6A00 8BC4 50 8D4508 50 FF33 FF15" & pvFormatLong(lpHeader + LNG_NATIVE_ENTRY * 4)
    '--- cmp dword [ebx+8], 0 / jne real / pop eax / pop edx / jmp done / real: fld qword [esp] / add esp, 8 / jmp done
    sCode = sCode & "837B0800 7504 58 5A EB1B DD0424 83C408 EB13"
    '--- refused: lock inc [counter] / xor eax, eax / xor edx, edx / cmp dword [ebx+8], 0 / je done / fldz
    sCode = sCode & "F0FF05" & pvFormatLong(lpHeader + LNG_NATIVE_REFUSED * 4) & "33C0 33D2 837B0800 7402 D9EE"
    '--- done: mov ecx, [ebx+4] / push [ebp+4] / pop [ebp+ecx+4] / lea ecx, [ebp+ecx+4] / mov ebx, [ebp-4] / mov ebp, [ebp] / mov esp, ecx / ret
    sCode = sCode & "8B4B04 FF7504 8F440D04 8D4C0D04 8B5DFC 8B6D00 8BE1 C3"
    GetCommonCode = Replace(sCode, " ", vbNullString)
End Function

'--- the same for x64, where the distances are from the entry to its data and to the common code
Public Function GetEntryCode64(ByVal lData As Long, ByVal lDistance As Long) As String
    '--- lea rax, [data] / jmp common
    GetEntryCode64 = "488D05" & pvFormatLong(lData - 7) & "E9" & pvFormatLong(lDistance - 12) & "CCCCCCCC"
End Function

'--- the distances to the header stand after the bytes 43, 87 and 110. mdVm.HandleCallback gets the place where the
'--- caller has its arguments, with the real ones 56 bytes before it
Public Function GetCommonCode64(ByVal lHeader As Long) As String
    Dim sCode           As String

    '--- mov [rsp+8], rcx / mov [rsp+10h], rdx / mov [rsp+18h], r8 / mov [rsp+20h], r9 / sub rsp, 58h
    sCode = "48894C2408 4889542410 4C89442418 4C894C2420 4883EC58"
    '--- mov qword [rsp+20h], 0 / mov ecx, gs:[48h] / cmp ecx, [thread] / jne refused
    sCode = sCode & "48C744242000000000 658B0C2548000000 3B0D" & pvFormatLong(lHeader + LNG_NATIVE_THREAD * 8 - 47) & "753A"
    '--- movsd [rsp+28h], xmm0 / movsd [rsp+30h], xmm1 / movsd [rsp+38h], xmm2 / movsd [rsp+40h], xmm3
    sCode = sCode & "F20F11442428 F20F114C2430 F20F11542438 F20F115C2440"
    '--- mov ecx, [rax] / lea rdx, [rsp+60h] / lea r8, [rsp+20h] / call [entry]
    sCode = sCode & "8B08 488D542460 4C8D442420 FF15" & pvFormatLong(lHeader + LNG_NATIVE_ENTRY * 8 - 91)
    '--- done: mov rax, [rsp+20h] / movsd xmm0, [rsp+20h] / add rsp, 58h / ret
    sCode = sCode & "488B442420 F20F10442420 4883C458 C3"
    '--- refused: lock inc [counter] / jmp done
    sCode = sCode & "F0FF05" & pvFormatLong(lHeader + LNG_NATIVE_REFUSED * 8 - 114) & "EBE7"
    GetCommonCode64 = Replace(sCode, " ", vbNullString)
End Function

'--- four bytes, the lowest one first
Private Function pvFormatLong(ByVal lValue As Long) As String
    Dim sText           As String

    sText = Right$(STR_PAD & Hex$(lValue), 8)
    pvFormatLong = Mid$(sText, 7, 2) & Mid$(sText, 5, 2) & Mid$(sText, 3, 2) & Mid$(sText, 1, 2)
End Function

Private Sub pvWriteCode(ByVal lpAddress As LongPtr, sCode As String)
    Dim lIdx            As Long

    For lIdx = 0 To Len(sCode) \ 2 - 1
        g_uMem.Bytes(lpAddress + lIdx) = CByte("&H" & Mid$(sCode, 2 * lIdx + 1, 2))
    Next
End Sub
#End If
