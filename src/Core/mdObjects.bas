Attribute VB_Name = "mdObjects"
'=========================================================================
'
' VeryBasic
'
' Objects of the classes of the program. In memory they are the address of
' the methods for COM, references, type, state, first view and then the
' fields. The state is the address of the first extension, plus 1 after
' Class_Terminate. The views are explained in mdInterfaces.
' An extension has the address of the next one and the fields of one level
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
Private Const CLASS_E_CLASSNOTAVAILABLE     As Long = &H80040111
Private Const DISP_E_MEMBERNOTFOUND         As Long = &H80020003
Private Const DISP_E_PARAMNOTFOUND          As Long = &H80020004
Private Const DISP_E_TYPEMISMATCH           As Long = &H80020005
Private Const DISP_E_UNKNOWNNAME            As Long = &H80020006
Private Const DISP_E_NONAMEDARGS            As Long = &H80020007
Private Const DISP_E_EXCEPTION              As Long = &H80020009
Private Const DISP_E_OVERFLOW               As Long = &H8002000A
Private Const DISP_E_BADPARAMCOUNT          As Long = &H8002000E
Private Const DISP_E_PARAMNOTOPTIONAL       As Long = &H8002000F
'--- for CoCreateInstance
Private Const CLSCTX_SERVER                 As Long = 5
'--- for HeapWalk
Private Const PROCESS_HEAP_ENTRY_BUSY       As Long = &H4
Private Const HEAP_ZERO_MEMORY              As Long = &H8
'--- for VirtualAlloc
Private Const PAGE_READWRITE                As Long = &H4
Private Const MEM_COMMIT                    As Long = &H1000
Private Const MEM_RESERVE                   As Long = &H2000

Private Declare Function CoCreateInstance Lib "ole32" (ByVal rclsid As LongPtr, ByVal pUnkOuter As LongPtr, ByVal dwClsContext As Long, ByVal riid As LongPtr, lpObject As LongPtr) As Long
Private Declare Function StringFromGUID2 Lib "ole32" (ByVal rguid As LongPtr, ByVal lpsz As LongPtr, ByVal cchMax As Long) As Long
Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, ByVal pclsid As LongPtr) As Long
Private Declare Function HeapAlloc Lib "kernel32" (ByVal hHeap As LongPtr, ByVal dwFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal flAllocationType As Long, ByVal flProtect As Long) As LongPtr
Private Declare Function HeapCreate Lib "kernel32" (ByVal flOptions As Long, ByVal dwInitialSize As LongPtr, ByVal dwMaximumSize As LongPtr) As LongPtr
Private Declare Function HeapFree Lib "kernel32" (ByVal hHeap As LongPtr, ByVal dwFlags As Long, ByVal lpMem As LongPtr) As Long
Private Declare Function HeapWalk Lib "kernel32" (ByVal hHeap As LongPtr, lpEntry As PROCESS_HEAP_ENTRY) As Long
Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenW" (ByVal lpString As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)

Private Type PROCESS_HEAP_ENTRY
    lpData              As LongPtr
    cbData              As Long
    cbOverhead          As Byte
    iRegionIndex        As Byte
    wFlags              As Integer
    dwCommittedSize     As Long
    dwUnCommittedSize   As Long
    lpFirstBlock        As LongPtr
    lpLastBlock         As LongPtr
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

#If Win64 Then
Public Const LNG_OBJECT_HEADER          As Long = 32
#Else
Public Const LNG_OBJECT_HEADER          As Long = 24
#End If
'--- objects
Private Const LNG_EXTENSION_HEADER      As Long = 8
Private Const LNG_EXTENSION_MASK        As Long = &HFFFFFFF8
Private Const LNG_TERMINATED            As Long = 1
Private Const LNG_BOUND                 As Long = 2
Private Const LNG_PENDING               As Long = 4
'--- numbers of names
Private Const DISPID_UNKNOWN            As Long = -1
Private Const LNG_LEVEL_ID              As Long = &H1000000
Private Const LNG_EXTERNAL_ID           As Long = &H40000000
Private Const LNG_GROW_IDS              As Long = 32
'--- place of a wrong argument
Public Const LNG_PLACE_UNKNOWN          As Long = -1
Public Const LNG_PLACE_NONE             As Long = -2
'--- interfaces
Public Const LNG_DEFAULT_METHODS        As Long = 226
Private Const STR_IID_IUNKNOWN          As String = "{00000000-0000-0000-C000-000000000046}"
Private Const STR_IID_IDISPATCH         As String = "{00020400-0000-0000-C000-000000000046}"
'--- VB6 forms
Private Const LNG_TABLE_SPACE           As Long = &H200000
Private Const LNG_TABLE_END             As Long = 2
#If STUB = 0 Then
Private Const LNG_TABLE_SPARE           As Long = 32
#Else
Private Const LNG_TABLE_SPARE           As Long = 0
#End If
Private Const STR_IID_ANY_CLASS         As String = "{5A1E8B0C-7D43-4F2A-9B66-0C3E91D7A204}"
Private Const STR_WHOLE_FIELD           As String = "_Whole"
'--- members for late calls
Private Const STR_USER_CONTROL          As String = "UserControl"
Private Const STR_FORM                  As String = "Form"
Private Const STR_EXTENDER_MEMBERS      As String = " Name Index Object Parent Container Left Top Width Height Visible Tag ToolTipText TabIndex TabStop CausesValidation HelpContextID WhatsThisHelpID ShowWhatsThis DragIcon DragMode Drag Move SetFocus ZOrder Align Cancel Default DataBindings DataChanged DataField DataFormat DataMember DataSource "
Private Const STR_ONLY_SOME             As String = " Align Cancel Default "
Private Const STR_NOT_IN_FORMS          As String = " Index Object Parent Container ToolTipText TabIndex TabStop CausesValidation WhatsThisHelpID ShowWhatsThis DragIcon DragMode Drag Align Cancel Default "
'--- interfaces of forms
Private Const STR_IID_FORM              As String = "{33AD4F39-6699-11CF-B70C-00AA0060D393}"
Private Const STR_FORM_SIZES            As String = " 168=4 169=56 170=4 171=20 172=36 173=4 174=4 175=72 176=36 177=4 178=28 179=128 180=16 181=20 182=72 183=44 184=44 185=12 186=12 187=4 188=4 189=4 "
Private Const STR_CONTROL_SIZES         As String = " 174=12 175=12 206=4 208=4 213=72 214=36 215=4 216=28 217=128 218=16 219=20 220=72 221=44 222=44 223=12 224=12 226=4 227=4 228=20 229=12 230=12 231=44 232=20 "

'--- methods
Private m_aMethods()                As LongPtr
Private m_lpMethods                 As LongPtr
Private m_hHeap                     As LongPtr
'--- tables of classes
Private m_lpTables                  As LongPtr
Private m_aTables()                 As LongPtr
Private m_aTableSizes()             As Long
Private m_lTables                   As Long
'--- objects to release
Public g_lPending                   As Long
Public g_lPendingFloor              As Long
Public g_bIsEnding                  As Boolean
Private m_aPending()                As LongPtr
Private m_lSorted                   As Long
Private m_aDead()                   As LongPtr
Private m_lDead                     As Long
Private m_lEnding                   As Long
'--- interfaces
Private m_sInterface                As String
Private m_aInterface(0 To 3)        As Long
Private m_aExternalIds()            As Long
Private m_lExternalIds              As Long
Private m_bHasDefaults              As Boolean

Private Enum UcsObjectPartEnum
#If Win64 Then
    ucsObpReferences = 2
    ucsObpType = 3
    ucsObpExtension = 4
    ucsObpViews = 6
#Else
    ucsObpReferences = 1
    ucsObpType = 2
    ucsObpExtension = 3
    ucsObpViews = 4
#End If
End Enum

Private Enum UcsExceptionPartEnum
#If Win64 Then
    ucsExiSource = 2
    ucsExiDescription = 4
    ucsExiHelpFile = 6
    ucsExiHelpContext = 8
    ucsExiResult = 14
#Else
    ucsExiSource = 1
    ucsExiDescription = 2
    ucsExiHelpFile = 3
    ucsExiHelpContext = 4
    ucsExiResult = 7
#End If
End Enum

'=========================================================================
' Functions
'=========================================================================

Public Sub InitObjects()
    If m_lpMethods = 0 Then
        ReDim m_aMethods(0 To IDX_INVOKE + LNG_DEFAULT_METHODS) As LongPtr
        m_aMethods(IDX_QUERY_INTERFACE) = pvGetAddress(AddressOf pvQueryInterface)
        m_aMethods(IDX_ADD_REF) = pvGetAddress(AddressOf pvAddRef)
        m_aMethods(IDX_RELEASE) = pvGetAddress(AddressOf pvRelease)
        m_aMethods(IDX_GET_TYPE_INFO_COUNT) = pvGetAddress(AddressOf pvGetTypeInfoCount)
        m_aMethods(IDX_GET_TYPE_INFO) = pvGetAddress(AddressOf pvGetTypeInfo)
        m_aMethods(IDX_GET_IDS_OF_NAMES) = pvGetAddress(AddressOf pvGetIDsOfNames)
        m_aMethods(IDX_INVOKE) = pvGetAddress(AddressOf pvInvoke)
        m_lpMethods = VarPtr(m_aMethods(0))
        m_hHeap = HeapCreate(0, 0, 0)
    End If
    ReDim m_aPending(1 To 16) As LongPtr
    ReDim m_aDead(1 To 16) As LongPtr
    m_lDead = 0
    m_lEnding = 0
    g_lPending = 0
    g_lPendingFloor = 0
    m_lSorted = 0
    m_lTables = 0
    ReDim m_aTables(LNG_TYPE_FIRST To LNG_TYPE_FIRST) As LongPtr
    ReDim m_aTableSizes(LNG_TYPE_FIRST To LNG_TYPE_FIRST) As Long
End Sub

'--- controls that VB6 has compiled call the methods of a form or of a user control by their places in its table. There is
'--- a method for each of them that returns an error, for programs that use such controls
Public Sub AddDefaultMethods()
    Dim lIdx            As Long

    For lIdx = LNG_TYPE_FIRST To UBound(g_aTypes)
        If g_aTypes(lIdx).ObjectField <> 0 Then
            Exit For
        End If
    Next
    m_bHasDefaults = (lIdx <= UBound(g_aTypes))
    If m_bHasDefaults Then
        For lIdx = 0 To LNG_DEFAULT_METHODS - 1
            m_aMethods(IDX_INVOKE + 1 + lIdx) = AddMethodEntry(lIdx)
        Next
    End If
End Sub

'--- what such a method removes from the stack on x86. Most have the object and one argument, for the others the size is after
'--- the place in the table
Public Function GetDefaultMethodSize(ByVal lpObject As LongPtr, ByVal lSlot As Long) As Long
    Dim sSizes          As String
    Dim lPos            As Long

    sSizes = IIf(HasClassId(lpObject, STR_IID_FORM), STR_FORM_SIZES, STR_CONTROL_SIZES)
    lPos = InStr(sSizes, " " & (IDX_INVOKE + 1 + lSlot) & "=")
    GetDefaultMethodSize = 8
    If lPos <> 0 Then
        GetDefaultMethodSize = Val(Mid$(sSizes, InStr(lPos, sSizes, "=") + 1))
    End If
End Function

'--- the class of an object or of one that it takes members from stands for this interface
Public Function HasClassId(ByVal lpObject As LongPtr, sId As String) As Boolean
    Do While lpObject <> 0 And Not HasClassId
        HasClassId = (g_aTypes(GetObjectType(lpObject)).ClassId = sId)
        lpObject = GetBaseObject(lpObject)
    Loop
End Function

#If STUB_DLL Then
'--- the methods of all shared classes come after those of IDispatch, before there are any objects
Public Sub AddObjectMethods(aAddresses() As LongPtr, ByVal lCount As Long)
    Dim lIdx            As Long

    If IDX_INVOKE + lCount > UBound(m_aMethods) Then
        ReDim Preserve m_aMethods(0 To IDX_INVOKE + lCount) As LongPtr
    End If
    For lIdx = 0 To lCount - 1
        m_aMethods(IDX_INVOKE + 1 + lIdx) = aAddresses(lIdx)
    Next
    m_lpMethods = VarPtr(m_aMethods(0))
End Sub

#End If
'--- with one reference
Public Function CreateInstance(ByVal eType As UcsDataTypeEnum) As LongPtr
    Dim lIdx            As Long

    CreateInstance = HeapAlloc(m_hHeap, HEAP_ZERO_MEMORY, LNG_OBJECT_HEADER + g_aTypes(eType).Size)
    g_uMem.Pointers(CreateInstance \ 4) = m_lpMethods
    If m_lpTables <> 0 Then
        If m_aTables(eType) <> 0 Then
            g_uMem.Pointers(CreateInstance \ 4) = m_aTables(eType)
        End If
    End If
    g_uMem.Longs(CreateInstance \ 4 + ucsObpReferences) = 1
    g_uMem.Longs(CreateInstance \ 4 + ucsObpType) = eType
    For lIdx = 1 To g_aTypes(eType).FieldCount
        With g_aTypes(eType).Fields(lIdx)
            If .Level = 0 Then
                PrepareMemory .DataType, CreateInstance + LNG_OBJECT_HEADER + .Offset
            End If
        End With
    Next
    ExtendInstance CreateInstance, False
End Function

'--- adds the fields that the class got while the program runs. bConvert for the values of fields that were retyped
Public Sub ExtendInstance(ByVal lpObject As LongPtr, ByVal bConvert As Boolean)
    Dim eType           As UcsDataTypeEnum
    Dim lLevels         As Long
    Dim lIdx            As Long
    Dim lSize           As Long
    Dim lLast           As LongPtr
    Dim lLevel          As Long
    Dim lpExtension     As LongPtr

    eType = GetObjectType(lpObject)
    For lIdx = 1 To g_aTypes(eType).FieldCount
        If g_aTypes(eType).Fields(lIdx).Level > lLevels Then
            lLevels = g_aTypes(eType).Fields(lIdx).Level
        End If
    Next
    lLast = lpObject \ 4 + ucsObpExtension
    For lLevel = 1 To lLevels
        lpExtension = g_uMem.Pointers(lLast) And LNG_EXTENSION_MASK
        If lpExtension = 0 Then
            lSize = LNG_EXTENSION_HEADER
            For lIdx = 1 To g_aTypes(eType).FieldCount
                With g_aTypes(eType).Fields(lIdx)
                    If .Level = lLevel And LNG_EXTENSION_HEADER + .Offset + GetTypeSize(g_aTypes, .DataType) > lSize Then
                        lSize = LNG_EXTENSION_HEADER + .Offset + GetTypeSize(g_aTypes, .DataType)
                    End If
                End With
            Next
            lpExtension = AllocMemory(lSize)
            g_uMem.Pointers(lLast) = g_uMem.Pointers(lLast) Or lpExtension
            pvPrepareLevel lpObject, lLevel, bConvert
        End If
        lLast = lpExtension \ 4
    Next
End Sub

Private Sub pvPrepareLevel(ByVal lpObject As LongPtr, ByVal lLevel As Long, ByVal bConvert As Boolean)
    Dim eType           As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim lpField         As LongPtr
    Dim eSource         As UcsDataTypeEnum

    eType = GetObjectType(lpObject)
    For lIdx = 1 To g_aTypes(eType).FieldCount
        With g_aTypes(eType).Fields(lIdx)
            If .Level = lLevel Then
                lpField = GetFieldAddress(lpObject, eType, lIdx)
                PrepareMemory .DataType, lpField
#If STUB = 0 Then
                If bConvert And .Source <> 0 Then
                    eSource = g_aTypes(eType).Fields(.Source).DataType
                    ConvertVariable eSource, GetFieldAddress(lpObject, eType, .Source), .DataType, lpField
                    ReleaseMemory eSource, GetFieldAddress(lpObject, eType, .Source)
                    RestoreSink .DataType, lpObject, lpField
                End If
#End If
            End If
        End With
    Next
End Sub

'--- all objects of the program get the new fields of their classes
Public Sub ExtendInstances()
    Dim uEntry          As PROCESS_HEAP_ENTRY
    Dim cObjects        As Collection
    Dim vElem           As Variant

    Set cObjects = New Collection
    Do While HeapWalk(m_hHeap, uEntry) <> 0
        If (uEntry.wFlags And PROCESS_HEAP_ENTRY_BUSY) <> 0 And uEntry.cbData >= LNG_OBJECT_HEADER Then
            If IsOwnObject(uEntry.lpData) Then
                cObjects.Add uEntry.lpData
            End If
        End If
    Loop
    For Each vElem In cObjects
        ExtendInstance vElem, True
    Next
End Sub

Public Function GetFieldAddress(ByVal lpObject As LongPtr, ByVal eType As UcsDataTypeEnum, ByVal lField As Long) As LongPtr
    Dim lIdx            As Long

    With g_aTypes(eType).Fields(lField)
        If .Level = 0 Then
            GetFieldAddress = lpObject + LNG_OBJECT_HEADER + .Offset
        Else
            GetFieldAddress = g_uMem.Pointers(lpObject \ 4 + ucsObpExtension) And LNG_EXTENSION_MASK
            For lIdx = 2 To .Level
                GetFieldAddress = g_uMem.Pointers(GetFieldAddress \ 4)
            Next
            GetFieldAddress = GetFieldAddress + LNG_EXTENSION_HEADER + .Offset
        End If
    End With
End Function

'--- the objects in its fields can still use the address of this one in Class_Terminate, so its memory stays until they have ended
Public Sub DestroyInstance(ByVal lpObject As LongPtr)
    Dim eType           As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim lPending        As Long

    lPending = g_lPending
    If IsBoundObject(lpObject) Then
        ReleaseMethodAddresses lpObject
    End If
    ReleaseViews lpObject
    eType = GetObjectType(lpObject)
    For lIdx = 1 To g_aTypes(eType).FieldCount
        ReleaseMemory g_aTypes(eType).Fields(lIdx).DataType, GetFieldAddress(lpObject, eType, lIdx)
    Next
    If (g_uMem.Pointers(lpObject \ 4 + ucsObpExtension) And LNG_TERMINATED) <> 0 Then
        m_lEnding = m_lEnding - 1
    End If
    If g_lPending > lPending Then
        If m_lDead = UBound(m_aDead) Then
            ReDim Preserve m_aDead(1 To 2 * m_lDead) As LongPtr
        End If
        m_lDead = m_lDead + 1
        m_aDead(m_lDead) = lpObject
    Else
        pvFreeInstance lpObject
    End If
End Sub

'--- Force is for the end of the program, when a Class_Terminate can have stopped in the middle
Public Sub FreeDeadInstances(Optional ByVal Force As Boolean)
    Dim lIdx            As Long

    If m_lDead > 0 And g_lPending = 0 And (m_lEnding <= 0 Or Force) Then
        For lIdx = 1 To m_lDead
            pvFreeInstance m_aDead(lIdx)
        Next
        m_lDead = 0
        m_lEnding = 0
    End If
End Sub

Private Sub pvFreeInstance(ByVal lpObject As LongPtr)
    Dim lpExtension     As LongPtr
    Dim lpNext          As LongPtr

    lpExtension = g_uMem.Pointers(lpObject \ 4 + ucsObpExtension) And LNG_EXTENSION_MASK
    Do While lpExtension <> 0
        lpNext = g_uMem.Pointers(lpExtension \ 4)
        FreeMemory lpExtension
        lpExtension = lpNext
    Loop
    g_uMem.Pointers(lpObject \ 4) = 0
    Call HeapFree(m_hHeap, 0, lpObject)
End Sub

Public Function IsOwnObject(ByVal lpObject As LongPtr) As Boolean
    If lpObject <> 0 Then
        IsOwnObject = (g_uMem.Pointers(lpObject \ 4) = m_lpMethods)
        If Not IsOwnObject And m_lpTables <> 0 Then
            IsOwnObject = pvIsInTables(g_uMem.Pointers(lpObject \ 4))
        End If
    End If
End Function

'--- the first half has the tables of classes, the second one those of views for classes that others implement
Private Function pvIsInTables(ByVal lpTable As LongPtr) As Boolean
    If lpTable >= m_lpTables Then
        pvIsInTables = (lpTable < m_lpTables + LNG_TABLE_SPACE)
    End If
End Function

Public Function IsViewTable(ByVal lpTable As LongPtr) As Boolean
    If m_lpTables <> 0 Then
        IsViewTable = pvIsInTables(lpTable - LNG_TABLE_SPACE)
    End If
End Function

'--- for the classes of a program with machine code, also after an edit. The tables have the places of VB6
Public Sub PrepareTables()
    Dim eType           As UcsDataTypeEnum

    If UBound(g_aTypes) > UBound(m_aTables) Then
        ReDim Preserve m_aTables(LNG_TYPE_FIRST To UBound(g_aTypes)) As LongPtr
        ReDim Preserve m_aTableSizes(LNG_TYPE_FIRST To UBound(g_aTypes)) As Long
    End If
    For eType = LNG_TYPE_FIRST To UBound(g_aTypes)
        pvPrepareTable eType
    Next
End Sub

'--- the table has some free places for new methods, so that it stays where it is for the objects that exist
Private Sub pvPrepareTable(ByVal eType As UcsDataTypeEnum)
    Dim lIdx            As Long
    Dim lpTable         As LongPtr
    Dim lSlot           As Long

    If g_aTypes(eType).SlotCount = 0 Then
        Exit Sub
    ElseIf m_lpTables = 0 Then
        m_lpTables = VirtualAlloc(0, 2 * LNG_TABLE_SPACE, MEM_COMMIT Or MEM_RESERVE, PAGE_READWRITE)
    End If
    With g_aTypes(eType)
        lIdx = IDX_INVOKE + 1 + .SlotBase + .SlotCount + LNG_TABLE_END
        lpTable = m_aTables(eType)
        If lIdx > m_aTableSizes(eType) Then
            lIdx = lIdx + LNG_TABLE_SPARE
            If m_lpTables = 0 Or (m_lTables + lIdx) * 4 > LNG_TABLE_SPACE Then
                Exit Sub
            End If
            lpTable = m_lpTables + m_lTables * 4
            m_lTables = m_lTables + lIdx
            m_aTableSizes(eType) = lIdx
        End If
        For lIdx = 0 To m_aTableSizes(eType) - 1
            lSlot = lIdx - IDX_INVOKE - 1 - .SlotBase
            g_uMem.Pointers(lpTable \ 4 + lIdx) = 0
            If lIdx <= IDX_INVOKE Or (m_bHasDefaults And lSlot < 0 And lIdx <= IDX_INVOKE + LNG_DEFAULT_METHODS) Then
                g_uMem.Pointers(lpTable \ 4 + lIdx) = m_aMethods(lIdx)
            ElseIf lSlot >= 0 And lSlot < .SlotCount Then
                If .Slots(lSlot) <> 0 Then
                    g_uMem.Pointers(lpTable \ 4 + lIdx) = AddTableEntry(LNG_DEFAULT_METHODS + lSlot, .Slots(lSlot) < 0)
                End If
            End If
            g_uMem.Pointers((lpTable + LNG_TABLE_SPACE) \ 4 + lIdx) = IIf(lIdx <= IDX_INVOKE, GetViewMethod(lIdx), g_uMem.Pointers(lpTable \ 4 + lIdx))
        Next
    End With
    m_aTables(eType) = lpTable
End Sub

'--- the table for the views of a class that others implement, 0 if there is none
Public Function GetViewTable(ByVal eType As UcsDataTypeEnum) As LongPtr
    If m_lpTables <> 0 Then
        If m_aTables(eType) <> 0 Then
            GetViewTable = m_aTables(eType) + LNG_TABLE_SPACE
        End If
    End If
End Function

'--- False while it waits for its end
Public Function HasReferences(ByVal lpObject As LongPtr) As Boolean
    HasReferences = (g_uMem.Longs(lpObject \ 4 + ucsObpReferences) > 0)
End Function

'--- True if AddressOf has given addresses of its methods, see mdNative.GetMethodAddress
Public Function IsBoundObject(ByVal lpObject As LongPtr) As Boolean
    IsBoundObject = (g_uMem.Pointers(lpObject \ 4 + ucsObpExtension) And LNG_BOUND) <> 0
End Function

Public Sub MarkBoundObject(ByVal lpObject As LongPtr)
    g_uMem.Pointers(lpObject \ 4 + ucsObpExtension) = g_uMem.Pointers(lpObject \ 4 + ucsObpExtension) Or LNG_BOUND
End Sub

Public Function GetObjectType(ByVal lpObject As LongPtr) As UcsDataTypeEnum
    GetObjectType = g_uMem.Longs(lpObject \ 4 + ucsObpType)
End Function

'--- where the address of the first view is, divided by 4
Public Function GetViewsPlace(ByVal lpObject As LongPtr) As LongPtr
    GetViewsPlace = lpObject \ 4 + ucsObpViews
End Function

Public Function IsInstance(ByVal lpObject As LongPtr, ByVal eType As UcsDataTypeEnum) As Boolean
    Dim lpFound         As LongPtr

    If g_aTypes(eType).Kind = ucsKndSink Then
        eType = g_aTypes(eType).ElementType
    End If
    lpObject = GetViewObject(lpObject)
    If IsOwnObject(lpObject) Then
        IsInstance = (GetObjectType(lpObject) = eType)
        If g_aTypes(eType).Kind = ucsKndExternal Then
            IsInstance = (g_aTypes(eType).InterfaceId = STR_IID_IUNKNOWN Or g_aTypes(eType).InterfaceId = STR_IID_IDISPATCH)
        End If
        If Not IsInstance Then
            IsInstance = (FindClassInterface(GetObjectType(lpObject), eType) <> ucsTypNone)
        End If
    ElseIf LenB(g_aTypes(eType).InterfaceId) <> 0 Then
        lpFound = QueryObject(lpObject, g_aTypes(eType).InterfaceId)
        ReleaseReference lpFound
        IsInstance = (lpFound <> 0)
    ElseIf g_aTypes(eType).Kind = ucsKndExternal Then
        IsInstance = (StrComp(GetExternalName(lpObject), g_aTypes(eType).Name, vbTextCompare) = 0)
    End If
End Function

'--- TypeOf, a form of the program is also a Form
Public Function IsKindOf(ByVal lpObject As LongPtr, ByVal eType As UcsDataTypeEnum) As Boolean
    Dim lpFirst         As LongPtr
    Dim lpOther         As LongPtr

    lpObject = GetWholeObject(lpObject)
    lpFirst = lpObject
    lpOther = GetLibraryObject(lpObject)
    IsKindOf = (eType = ucsTypObj)
    Do While lpObject <> 0 And Not IsKindOf
        IsKindOf = IsInstance(lpObject, eType)
        lpObject = GetBaseObject(lpObject)
    Loop
    If lpOther <> 0 And Not IsKindOf Then
        IsKindOf = IsInstance(lpOther, eType)
    ElseIf Not IsKindOf And lpFirst <> 0 And Not IsOwnObject(lpFirst) Then
        lpOther = pvQueryWhole(lpFirst)
        If lpOther <> 0 Then
            IsKindOf = IsKindOf(lpOther, eType)
            ReleaseReference lpOther
        End If
    End If
End Function

'--- the object of the program that the one from a library is a part of, with a reference of its own, or 0
Private Function pvQueryWhole(ByVal lpObject As LongPtr) As LongPtr
    pvQueryWhole = QueryDispatch(lpObject)
    If pvQueryWhole <> 0 And Not IsOwnObject(pvQueryWhole) Then
        ReleaseReference pvQueryWhole
        pvQueryWhole = 0
    End If
End Function

Public Function GetWholeObject(ByVal lpObject As LongPtr) As LongPtr
    GetWholeObject = GetViewObject(lpObject)
    If GetWholeObject <> lpObject Then
        GetWholeObject = GetOuterObject(GetWholeObject)
    End If
End Function

'--- an interface of the object that is the base of a user control or a form stands for all of it, as in COM
Public Function GetOuterObject(ByVal lpObject As LongPtr) As LongPtr
    Dim lField          As Long

    GetOuterObject = lpObject
    lField = FindField(GetObjectType(lpObject), STR_WHOLE_FIELD)
    If lField <> 0 Then
        GetOuterObject = g_uMem.Pointers(GetFieldAddress(lpObject, GetObjectType(lpObject), lField) \ 4)
        If GetOuterObject = 0 Then
            GetOuterObject = lpObject
        End If
    End If
End Function

'--- the object in the field that Attribute VB_Base names, 0 if there is none
Public Function GetBaseObject(ByVal lpObject As LongPtr) As LongPtr
    Dim eType           As UcsDataTypeEnum

    If IsOwnObject(lpObject) Then
        eType = GetObjectType(lpObject)
        If g_aTypes(eType).BaseField <> 0 Then
            GetBaseObject = g_uMem.Pointers(GetFieldAddress(lpObject, eType, g_aTypes(eType).BaseField) \ 4)
        End If
    End If
End Function

'--- the one from a type library that the class adds to its own members, 0 if there is none
Public Function GetLibraryObject(ByVal lpObject As LongPtr) As LongPtr
    Dim eType           As UcsDataTypeEnum

    If IsOwnObject(lpObject) Then
        eType = GetObjectType(lpObject)
        If g_aTypes(eType).ObjectField <> 0 Then
            GetLibraryObject = g_uMem.Pointers(GetFieldAddress(lpObject, eType, g_aTypes(eType).ObjectField) \ 4)
        End If
    End If
End Function

'--- the object that has the member, this one or one that VB_Base names. The members of one from a type library come after
'--- those of the object itself and of its base. What VB6 does not show outside of a form or a control is not found
Public Function FindOwner(ByVal lpObject As LongPtr, sName As String, ByVal lKinds As Long) As LongPtr
    Dim lpFound         As LongPtr
    Dim lpOther         As LongPtr
    Dim lLevel          As Long
    Dim eType           As UcsDataTypeEnum
    Dim bFound          As Boolean

    FindOwner = lpObject
    If IsOwnObject(lpObject) Then
        lpFound = lpObject
        lpOther = GetLibraryObject(lpObject)
    End If
    Do While lpFound <> 0
        lLevel = lLevel + 1
        If lLevel = 3 And lpOther <> 0 Then
            If HasExternalMember(lpOther, sName) Then
                FindOwner = lpOther
                Exit Do
            End If
        End If
        eType = GetObjectType(lpFound)
        If lLevel > 1 Then
            If pvIsHiddenMember(eType, sName) Then
                Exit Do
            End If
        End If
        bFound = False
        If LenB(sName) <> 0 Then
            bFound = (FindField(eType, sName) <> 0)
        End If
        If Not bFound Then
            bFound = (FindMethod(eType, sName, lKinds) <> 0)
        End If
        If bFound And lLevel = 1 Then
            '--- what the extender has is not asked from the control
            bFound = Not pvIsFromExtender(lpFound, sName)
        End If
        If bFound Then
            FindOwner = lpFound
            Exit Do
        End If
        lpFound = GetBaseObject(lpFound)
    Loop
    If lpFound = 0 And lLevel < 3 And lpOther <> 0 Then
        If HasExternalMember(lpOther, sName) Then
            FindOwner = lpOther
        End If
    End If
End Function

'--- of a user control others see what its class has and the members of its extender, everything else is error 438
Private Function pvIsHiddenMember(ByVal eBase As UcsDataTypeEnum, sName As String) As Boolean
    Select Case g_aTypes(eBase).Name
    Case STR_USER_CONTROL
        pvIsHiddenMember = (InStr(1, STR_EXTENDER_MEMBERS, " " & sName & " ", vbTextCompare) = 0)
    Case STR_FORM
        pvIsHiddenMember = (InStr(1, STR_NOT_IN_FORMS, " " & sName & " ", vbTextCompare) <> 0)
    End Select
End Function

Private Function pvIsFromExtender(ByVal lpObject As LongPtr, sName As String) As Boolean
    Dim lpBase          As LongPtr
    Dim eBase           As UcsDataTypeEnum

    lpBase = GetBaseObject(lpObject)
    If lpBase <> 0 Then
        eBase = GetObjectType(lpBase)
        If g_aTypes(eBase).Name = STR_USER_CONTROL And InStr(1, STR_ONLY_SOME, " " & sName & " ", vbTextCompare) = 0 Then
            pvIsFromExtender = Not pvIsHiddenMember(eBase, sName)
        End If
    End If
End Function

'--- an object of the program on the stack becomes one of the class, which can be the one that VB_Base names, or its
'--- view for an interface
Public Function CastInstance(ByVal eType As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lpFound         As LongPtr
    Dim lpView          As LongPtr

    lpFound = GetWholeObject(g_uMem.Pointers(lTop))
    If lpFound <> 0 And Not IsOwnObject(lpFound) Then
        lpFound = pvQueryWhole(lpFound)
        If lpFound <> 0 Then
            ReleaseReference g_uMem.Pointers(lTop)
            g_uMem.Pointers(lTop) = lpFound
        End If
        lpFound = g_uMem.Pointers(lTop)
    End If
    Do While lpFound <> 0
        If IsInstance(lpFound, eType) Then
            Exit Do
        End If
        lpFound = GetBaseObject(lpFound)
    Loop
    If lpFound <> GetWholeObject(g_uMem.Pointers(lTop)) And GetTypeKind(g_aTypes, eType) = ucsKndExternal And LenB(g_aTypes(eType).InterfaceId) <> 0 Then
        '--- the object of a library knows it better than the base
        lpView = GetLibraryObject(GetWholeObject(g_uMem.Pointers(lTop)))
        If lpView <> 0 Then
            lpView = QueryObject(lpView, g_aTypes(eType).InterfaceId)
        End If
        If lpView <> 0 Then
            ReleaseReference g_uMem.Pointers(lTop)
            g_uMem.Pointers(lTop) = lpView
            Exit Function
        End If
    End If
    If lpFound = 0 And GetTypeKind(g_aTypes, eType) = ucsKndExternal Then
        lpFound = GetLibraryObject(GetWholeObject(g_uMem.Pointers(lTop)))
        If lpFound <> 0 And LenB(g_aTypes(eType).InterfaceId) <> 0 Then
            AddReference lpFound
            ReleaseReference g_uMem.Pointers(lTop)
            g_uMem.Pointers(lTop) = lpFound
            CastInstance = CastExternal(eType, lTop)
            Exit Function
        End If
        lpFound = 0
    ElseIf IsOwnObject(lpFound) And GetTypeKind(g_aTypes, eType) = ucsKndExternal Then
        lpView = FindView(lpFound, eType)
        If lpView <> 0 Then
            lpFound = lpView
        End If
    End If
    If lpFound = 0 And GetTypeKind(g_aTypes, eType) = ucsKndClass Then
        '--- machine code of the program can make an object that has the table of any class
        If g_aTypes(eType).SlotCount > 0 And Not IsOwnObject(GetViewObject(g_uMem.Pointers(lTop))) Then
            lpFound = QueryObject(g_uMem.Pointers(lTop), STR_IID_ANY_CLASS)
            If lpFound <> 0 Then
                ReleaseReference g_uMem.Pointers(lTop)
                g_uMem.Pointers(lTop) = lpFound
                Exit Function
            End If
        End If
    End If
    If lpFound = 0 Then
        CastInstance = ucsErrTypeMismatch
    ElseIf lpFound <> g_uMem.Pointers(lTop) Then
        AddReference lpFound
        ReleaseReference g_uMem.Pointers(lTop)
        g_uMem.Pointers(lTop) = lpFound
    End If
End Function

'--- another interface of an external object, with a reference of its own. 0 if there is none
Public Function QueryObject(ByVal lpObject As LongPtr, sInterfaceId As String) As LongPtr
    Dim lpFound         As LongPtr

    pvPrepareInterface sInterfaceId
    If CallInterface(lpObject, IDX_QUERY_INTERFACE, VarPtr(m_aInterface(0)), VarPtr(lpFound)) = S_OK Then
        QueryObject = lpFound
    End If
End Function

'--- the interface of the type is on the stack after it
Public Function CastExternal(ByVal eType As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lpFound         As LongPtr

    lpFound = QueryObject(g_uMem.Pointers(lTop), g_aTypes(eType).InterfaceId)
    If lpFound = 0 Then
        lpFound = pvQueryOwnPart(g_uMem.Pointers(lTop), eType)
    End If
    If lpFound = 0 Then
        CastExternal = ucsErrTypeMismatch
    Else
        ReleaseReference g_uMem.Pointers(lTop)
        g_uMem.Pointers(lTop) = lpFound
    End If
End Function

'--- IDispatch of the object of an ActiveX designer that has only the events of its class, for the field of the object that it
'--- is a part of. 0 for any other object
Private Function pvQueryOwnPart(ByVal lpObject As LongPtr, ByVal eType As UcsDataTypeEnum) As LongPtr
    Dim lpDispatch      As LongPtr
    Dim lpWhole         As LongPtr
    Dim eOther          As UcsDataTypeEnum

    '--- its first interface is the only one that knows nothing of the whole object
    lpDispatch = QueryDispatch(lpObject)
    If lpDispatch = 0 Then
        Exit Function
    End If
    lpWhole = pvQueryWhole(lpDispatch)
    If lpWhole <> 0 Then
        With g_aTypes(GetObjectType(lpWhole))
            If .ObjectField <> 0 Then
                eOther = .Fields(.ObjectField).DataType
                If pvGetPlainType(eOther) = pvGetPlainType(eType) Then
                    pvQueryOwnPart = lpDispatch
                End If
            End If
        End With
        ReleaseReference lpWhole
    End If
    If pvQueryOwnPart = 0 Then
        ReleaseReference lpDispatch
    End If
End Function

'--- without the events that a variable has
Private Function pvGetPlainType(ByVal eType As UcsDataTypeEnum) As UcsDataTypeEnum
    pvGetPlainType = eType
    If GetTypeKind(g_aTypes, eType) = ucsKndSink Then
        pvGetPlainType = g_aTypes(eType).ElementType
    End If
End Function

'--- IDispatch of an external object with a reference of its own, 0 if it does not have that
Public Function QueryDispatch(ByVal lpObject As LongPtr) As LongPtr
    QueryDispatch = QueryObject(lpObject, STR_IID_IDISPATCH)
End Function

'--- IDispatch with the members of the object. One that is a part of an object of the program gives that of the whole object,
'--- which asks the part again
Public Function QueryMembers(ByVal lpObject As LongPtr) As LongPtr
    QueryMembers = QueryDispatch(lpObject)
    If QueryMembers <> lpObject Then
        If GetLibraryObject(GetViewObject(QueryMembers)) = lpObject Then
            ReleaseReference QueryMembers
            AddReference lpObject
            QueryMembers = lpObject
        End If
    End If
End Function

'--- the object on the stack has an interface without IDispatch and becomes an Object
Public Function CastDispatch(ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lpFound         As LongPtr

    lpFound = QueryDispatch(g_uMem.Pointers(lTop))
    If lpFound = 0 Then
        CastDispatch = ucsErrTypeMismatch
    Else
        ReleaseReference g_uMem.Pointers(lTop)
        g_uMem.Pointers(lTop) = lpFound
    End If
End Function

'--- the object on the stack for a variable of the type
Public Function CastObject(ByVal eType As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    If eType = ucsTypObj Then
        If Not IsOwnObject(g_uMem.Pointers(lTop)) Then
            CastObject = CastDispatch(lTop)
        End If
    ElseIf LenB(g_aTypes(eType).InterfaceId) <> 0 And Not IsOwnObject(g_uMem.Pointers(lTop)) Then
        CastObject = CastExternal(eType, lTop)
    Else
        CastObject = CastInstance(eType, lTop)
    End If
End Function

'--- what TypeName gives, which needs IDispatch
Public Function GetExternalName(ByVal lpObject As LongPtr) As String
    lpObject = GetViewObject(lpObject)
    If IsOwnObject(lpObject) Then
        GetExternalName = g_aTypes(GetObjectType(lpObject)).Name
        Exit Function
    End If
    lpObject = QueryDispatch(lpObject)
    GetExternalName = "Unknown"
    If IsOwnObject(lpObject) Then
        GetExternalName = g_aTypes(GetObjectType(lpObject)).Name
        ReleaseReference lpObject
    ElseIf lpObject <> 0 Then
        GetExternalName = TypeName(GetObjectAt(lpObject))
        ReleaseReference lpObject
    End If
End Function

'--- objects can have many interfaces, but IUnknown is the same for all of them
Public Function IsSameObject(ByVal lpFirst As LongPtr, ByVal lpSecond As LongPtr) As Boolean
    Dim lpLeft          As LongPtr
    Dim lpRight         As LongPtr

    lpFirst = GetViewObject(lpFirst)
    lpSecond = GetViewObject(lpSecond)
    If lpFirst = lpSecond Then
        IsSameObject = True
    ElseIf lpFirst <> 0 And lpSecond <> 0 And Not (IsOwnObject(lpFirst) And IsOwnObject(lpSecond)) Then
        lpLeft = QueryObject(lpFirst, STR_IID_IUNKNOWN)
        lpRight = QueryObject(lpSecond, STR_IID_IUNKNOWN)
        ReleaseReference lpLeft
        ReleaseReference lpRight
        lpFirst = lpLeft
        lpSecond = lpRight
        IsSameObject = (lpLeft = lpRight)
    End If
    If Not IsSameObject And lpFirst <> 0 And lpSecond <> 0 Then
        IsSameObject = pvIsBase(lpFirst, lpSecond) Or pvIsBase(lpSecond, lpFirst)
    End If
End Function

'--- a form and what Attribute VB_Base names in it are one object
Private Function pvIsBase(ByVal lpObject As LongPtr, ByVal lpBase As LongPtr) As Boolean
    Do While lpObject <> 0 And lpObject <> lpBase
        lpObject = GetBaseObject(lpObject)
    Loop
    pvIsBase = (lpObject <> 0)
End Function

'--- a new object of a class from a type library. The result is an HRESULT
Public Function CreateExternal(ByVal eType As UcsDataTypeEnum, lpObject As LongPtr) As Long
    Dim aClass(0 To 3)  As Long

    CreateExternal = CLASS_E_CLASSNOTAVAILABLE
    If CLSIDFromString(StrPtr(g_aTypes(eType).ClassId), VarPtr(aClass(0))) = S_OK Then
        pvPrepareInterface g_aTypes(eType).InterfaceId
        CreateExternal = CoCreateInstance(VarPtr(aClass(0)), 0, CLSCTX_SERVER, VarPtr(m_aInterface(0)), lpObject)
    End If
End Function

Private Sub pvPrepareInterface(sInterfaceId As String)
    If m_sInterface <> sInterfaceId Then
        m_sInterface = sInterfaceId
        Call CLSIDFromString(StrPtr(sInterfaceId), VarPtr(m_aInterface(0)))
    End If
End Sub

Public Sub AddReference(ByVal lpObject As LongPtr)
    Dim oObject         As Object
    Dim lpNull          As LongPtr

    If lpObject = 0 Then
        Exit Sub
    ElseIf IsOwnObject(lpObject) Then
        g_uMem.Longs(lpObject \ 4 + ucsObpReferences) = g_uMem.Longs(lpObject \ 4 + ucsObpReferences) + 1
    ElseIf IsView(lpObject) Then
        AddReference GetViewObject(lpObject)
    Else
        '--- the copy that is not released stands for the new reference
        Set oObject = pvGetObject(lpObject)
        Call CopyMemory(VarPtr(oObject), VarPtr(lpNull), LenB(lpNull))
    End If
End Sub

'--- a module variable can have an object whose Release the program has written without its parameter. DispCallFunc takes that too
Public Sub ReleaseReference(ByVal lpObject As LongPtr)
    Dim oObject         As Object

    If lpObject = 0 Then
        Exit Sub
    ElseIf IsOwnObject(lpObject) Then
        g_uMem.Longs(lpObject \ 4 + ucsObpReferences) = g_uMem.Longs(lpObject \ 4 + ucsObpReferences) - 1
        If g_uMem.Longs(lpObject \ 4 + ucsObpReferences) = 0 Then
            pvAddPending lpObject
        End If
    ElseIf IsView(lpObject) Then
        ReleaseReference GetViewObject(lpObject)
    ElseIf g_bIsEnding Then
        CallInterface lpObject, IDX_RELEASE
    Else
        Call CopyMemory(VarPtr(oObject), VarPtr(lpObject), LenB(lpObject))
        Set oObject = Nothing
    End If
End Sub

Private Function pvGetObject(ByVal lpObject As LongPtr) As Object
    Dim oObject         As Object
    Dim lpNull          As LongPtr

    Call CopyMemory(VarPtr(oObject), VarPtr(lpObject), LenB(lpObject))
    Set pvGetObject = oObject
    Call CopyMemory(VarPtr(oObject), VarPtr(lpNull), LenB(lpNull))
End Function

Public Function GetObjectAt(ByVal lpObject As LongPtr) As Object
    If lpObject <> 0 Then
        Set GetObjectAt = pvGetObject(lpObject)
    End If
End Function

'--- a program can take a new reference from an address that it has kept, while the object waits for its end or has reached it
Private Sub pvAddPending(ByVal lpObject As LongPtr)
    If (g_uMem.Pointers(lpObject \ 4 + ucsObpExtension) And LNG_PENDING) <> 0 Then
        Exit Sub
    End If
    g_uMem.Pointers(lpObject \ 4 + ucsObpExtension) = g_uMem.Pointers(lpObject \ 4 + ucsObpExtension) Or LNG_PENDING
    If g_lPending = UBound(m_aPending) Then
        ReDim Preserve m_aPending(1 To 2 * g_lPending) As LongPtr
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

'--- calls Class_Terminate only once
Public Function StartTerminate(ByVal lpObject As LongPtr) As Boolean
    If (g_uMem.Pointers(lpObject \ 4 + ucsObpExtension) And LNG_TERMINATED) = 0 Then
        '--- its last reference is the one of Class_Terminate
        g_uMem.Pointers(lpObject \ 4 + ucsObpExtension) = (g_uMem.Pointers(lpObject \ 4 + ucsObpExtension) And Not LNG_PENDING) Or LNG_TERMINATED
        m_lEnding = m_lEnding + 1
        StartTerminate = True
    End If
End Function

'--- the procedure of a class for a method of another one that it implements, 0 if there is none
Public Function FindVirtual(ByVal eType As UcsDataTypeEnum, ByVal lProcedure As Long) As Long
    Dim lIdx            As Long

    With g_aTypes(eType)
        For lIdx = 1 To .MethodCount
            If .Methods(lIdx).Target = lProcedure Or .Methods(lIdx).Procedure = lProcedure Then
                FindVirtual = .Methods(lIdx).Procedure
                Exit For
            End If
        Next
    End With
End Function

'--- a method that stands for the one of an implemented class. Without sInterface all of these are searched
Public Function FindImplementation(ByVal eType As UcsDataTypeEnum, sInterface As String, sName As String, ByVal lKinds As Long) As Long
    Dim lIdx            As Long
    Dim lJdx            As Long
    Dim sFull           As String

    With g_aTypes(eType)
        For lIdx = 1 To .InterfaceCount
            sFull = GetMemberPrefix(g_aTypes(.Interfaces(lIdx)).Name) & sName
            If LenB(sInterface) = 0 Or StrComp(g_aTypes(.Interfaces(lIdx)).Name & ".", sInterface, vbTextCompare) = 0 Then
                For lJdx = 1 To .MethodCount
                    If (.Methods(lJdx).Kind And lKinds) <> 0 Then
                        If StrComp(.Methods(lJdx).Name, sFull, vbTextCompare) = 0 Then
                            FindImplementation = lJdx
                            Exit Function
                        End If
                    End If
                Next
            End If
        Next
    End With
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

'--- an interface from a type library has a view of its own
Private Function pvQueryInterface(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, lpObject As LongPtr) As Long
    Dim lpOther         As LongPtr

    lpObject = 0
    pvQueryInterface = E_NOINTERFACE
    If Not g_bMapped Then
        Exit Function
    End If
    lpOther = GetErrorSupport(lpIid)
    If IsDispatchId(lpIid) Then
        AddReference lpThis
        lpObject = lpThis
        pvQueryInterface = S_OK
    ElseIf lpOther <> 0 Then
        '--- it does not count its references
        lpObject = lpOther
        pvQueryInterface = S_OK
#If STUB_DLL Then
    ElseIf FindSharedInterface(lpThis, lpIid, lpObject) Then
        pvQueryInterface = S_OK
#End If
    Else
        lpObject = FindViewById(lpThis, lpIid)
        If lpObject = 0 Then
            '--- the object of the class is a part of this one and asks it, the base has the object that answers
            lpOther = GetLibraryObject(GetBaseObject(lpThis))
            If lpOther = 0 Then
                lpOther = GetLibraryObject(lpThis)
            End If
            If lpOther <> 0 Then
                If CallInterface(lpOther, IDX_QUERY_INTERFACE, lpIid, VarPtr(lpObject)) = S_OK Then
                    pvQueryInterface = S_OK
                    Exit Function
                End If
            End If
            lpObject = 0
        End If
        lpOther = GetBaseObject(lpThis)
        Do While lpObject = 0 And lpOther <> 0
            lpObject = FindViewById(lpOther, lpIid)
            lpOther = GetBaseObject(lpOther)
        Loop
        If lpObject = 0 And m_bHasDefaults Then
            If HasClassId(lpThis, GetIdText(lpIid)) Then
                lpObject = lpThis
            End If
        End If
        If lpObject <> 0 Then
            AddReference lpObject
            pvQueryInterface = S_OK
        End If
    End If
End Function

'--- the address of the GUID of IUnknown or IDispatch, which differ only in the first part
Public Function GetIdText(ByVal lpIid As LongPtr) As String
    Const LNG_ID_TEXT   As Long = 38

    GetIdText = String$(LNG_ID_TEXT + 1, 0)
    Call StringFromGUID2(lpIid, StrPtr(GetIdText), Len(GetIdText))
    GetIdText = Left$(GetIdText, LNG_ID_TEXT)
End Function

Public Function IsDispatchId(ByVal lpIid As LongPtr) As Boolean
    If g_uMem.Longs(lpIid \ 4) = 0 Or g_uMem.Longs(lpIid \ 4) = &H20400 Then
        IsDispatchId = (g_uMem.Longs(lpIid \ 4 + 1) = 0 And g_uMem.Longs(lpIid \ 4 + 2) = &HC0& And g_uMem.Longs(lpIid \ 4 + 3) = &H46000000)
    End If
End Function

Private Function pvAddRef(ByVal lpThis As LongPtr) As Long
    If g_bMapped Then
        AddReference lpThis
        pvAddRef = g_uMem.Longs(lpThis \ 4 + ucsObpReferences)
    End If
End Function

Private Function pvRelease(ByVal lpThis As LongPtr) As Long
    If g_bMapped Then
        pvRelease = g_uMem.Longs(lpThis \ 4 + ucsObpReferences) - 1
        ReleaseReference lpThis
#If STUB_DLL Then
        FinishPending
#End If
    End If
End Function

Private Function pvGetTypeInfoCount(ByVal lpThis As LongPtr, lCount As Long) As Long
#If STUB_DLL Then
    lCount = 1
#Else
    lCount = 0
#End If
End Function

Private Function pvGetTypeInfo(ByVal lpThis As LongPtr, ByVal lIndex As Long, ByVal lLocale As Long, ByVal lpInfo As LongPtr) As Long
    pvGetTypeInfo = E_NOTIMPL
    If g_bMapped And lpInfo <> 0 Then
        g_uMem.Pointers(lpInfo \ 4) = 0
#If STUB_DLL Then
        pvGetTypeInfo = GetSharedTypeInfo(lpThis, lpInfo)
#End If
    End If
End Function

'--- the first name is the member, the rest are its parameters. A member of an object that VB_Base names has its number and
'--- the level of that object, one from a type library has a number from a list
Private Function pvGetIDsOfNames(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, ByVal lpNames As LongPtr, ByVal lCount As Long, ByVal lLocale As Long, ByVal lpIds As LongPtr) As Long
    Dim lpOwner         As LongPtr
    Dim lLevel          As Long
    Dim eType           As UcsDataTypeEnum
    Dim lId             As Long
    Dim lIdx            As Long

    pvGetIDsOfNames = E_FAIL
    If Not g_bMapped Or lCount < 1 Then
        Exit Function
    End If
    lpOwner = FindOwner(lpThis, GetTextAt(g_uMem.Pointers(lpNames \ 4)), ucsMbrMethod Or ucsMbrGet Or ucsMbrLet Or ucsMbrSet)
    If Not IsOwnObject(lpOwner) Then
        pvGetIDsOfNames = CallInterface(lpOwner, IDX_GET_IDS_OF_NAMES, lpIid, lpNames, lCount, lLocale, lpIds)
        If pvGetIDsOfNames = S_OK Then
            g_uMem.Longs(lpIds \ 4) = pvAddExternalId(g_uMem.Longs(lpIds \ 4))
        End If
        Exit Function
    End If
    Do While lpThis <> lpOwner
        lLevel = lLevel + 1
        lpThis = GetBaseObject(lpThis)
    Loop
    eType = GetObjectType(lpThis)
    pvGetIDsOfNames = DISP_E_UNKNOWNNAME
    For lIdx = 0 To lCount - 1
        g_uMem.Longs(lpIds \ 4 + lIdx) = DISPID_UNKNOWN
    Next
    lId = FindMethod(eType, GetTextAt(g_uMem.Pointers(lpNames \ 4)), ucsMbrMethod Or ucsMbrGet Or ucsMbrLet Or ucsMbrSet)
    If lId = 0 Then
        lId = FindField(eType, GetTextAt(g_uMem.Pointers(lpNames \ 4)))
        If lId = 0 Or lCount > 1 Then
            Exit Function
        End If
        lId = lId + LNG_FIELD_ID
    End If
    g_uMem.Longs(lpIds \ 4) = lId
    For lIdx = 1 To lCount - 1
        lId = FindProcedureParameter(g_aTypes(eType).Methods(g_uMem.Longs(lpIds \ 4)).Procedure, GetTextAt(g_uMem.Pointers(lpNames \ 4 + lIdx * (LenB(lpNames) \ 4))))
        If lId = 0 Then
            Exit Function
        End If
        g_uMem.Longs(lpIds \ 4 + lIdx) = lId
    Next
    g_uMem.Longs(lpIds \ 4) = g_uMem.Longs(lpIds \ 4) + lLevel * LNG_LEVEL_ID
    pvGetIDsOfNames = S_OK
End Function

'--- the numbers of others can be any
Private Function pvAddExternalId(ByVal lId As Long) As Long
    Dim lIdx            As Long

    For lIdx = 1 To m_lExternalIds
        If m_aExternalIds(lIdx) = lId Then
            Exit For
        End If
    Next
    If lIdx > m_lExternalIds Then
        m_lExternalIds = lIdx
        If lIdx Mod LNG_GROW_IDS = 1 Then
            ReDim Preserve m_aExternalIds(1 To lIdx + LNG_GROW_IDS - 1) As Long
        End If
        m_aExternalIds(lIdx) = lId
    End If
    pvAddExternalId = LNG_EXTERNAL_ID + lIdx
End Function

'--- a text of outside code that ends with a zero
Public Function GetTextAt(ByVal lpText As LongPtr) As String
    GetTextAt = String$(lstrlen(lpText), 0)
    Call CopyMemory(StrPtr(GetTextAt), lpText, LenB(GetTextAt))
End Function

'--- the name of a member by its number, empty for the default one
Public Function GetMemberName(ByVal eType As UcsDataTypeEnum, ByVal lId As Long, sName As String) As Boolean
    Dim lIdx            As Long

    With g_aTypes(eType)
        If lId = DISPID_NEWENUM Then
            For lIdx = 1 To .MethodCount
                If .Methods(lIdx).IsEnumerator Then
                    lId = lIdx
                    Exit For
                End If
            Next
            If lId = DISPID_NEWENUM And .BaseField <> 0 Then
                GetMemberName = GetMemberName(.Fields(.BaseField).DataType, lId, sName)
                Exit Function
            End If
        End If
        If lId < 0 Then
            For lIdx = 1 To .MethodCount
                If .Methods(lIdx).MemberId = lId Then
                    sName = .Methods(lIdx).Name
                    GetMemberName = True
                    Exit For
                End If
            Next
        ElseIf lId = 0 Then
            sName = vbNullString
            GetMemberName = True
        ElseIf lId > LNG_FIELD_ID And lId <= LNG_FIELD_ID + .FieldCount Then
            sName = .Fields(lId - LNG_FIELD_ID).Name
            GetMemberName = True
        ElseIf lId > 0 And lId <= .MethodCount Then
            sName = .Methods(lId).Name
            GetMemberName = True
        End If
    End With
End Function

Private Function pvInvoke(ByVal lpThis As LongPtr, ByVal lMember As Long, ByVal lpIid As LongPtr, ByVal lLocale As Long, ByVal lFlags As Long, ByVal lpParams As LongPtr, ByVal lpResult As LongPtr, ByVal lpInfo As LongPtr, ByVal lpArgument As LongPtr) As Long
    Dim lpOwner         As LongPtr

    pvInvoke = E_FAIL
    If Not g_bMapped Then
        Exit Function
    End If
    lpOwner = lpThis
    If lMember = 0 And GetLibraryObject(lpThis) <> 0 Then
        lpOwner = FindOwner(lpThis, vbNullString, ucsMbrMethod Or ucsMbrGet Or ucsMbrLet Or ucsMbrSet)
    ElseIf lMember > LNG_EXTERNAL_ID Then
        lpOwner = GetLibraryObject(lpThis)
        lMember = m_aExternalIds(lMember - LNG_EXTERNAL_ID)
    Else
        Do While lMember > LNG_LEVEL_ID
            lpOwner = GetBaseObject(lpOwner)
            lMember = lMember - LNG_LEVEL_ID
        Loop
    End If
    If lpOwner = 0 Then
        pvInvoke = DISP_E_MEMBERNOTFOUND
    ElseIf IsOwnObject(lpOwner) Then
        pvInvoke = CallMember(lpOwner, lMember, lFlags, lpParams, lpResult, lpInfo, lpArgument)
    Else
        pvInvoke = CallInterface(lpOwner, IDX_INVOKE, lMember, lpIid, lLocale, lFlags, lpParams, lpResult, lpInfo, lpArgument)
    End If
End Function

'--- what IDispatch.Invoke does for an object or a view. lpInfo is the address of EXCEPINFO or 0, and the number of a wrong
'--- argument goes to lpArgument
Public Function CallMember(ByVal lpObject As LongPtr, ByVal lMember As Long, ByVal lFlags As Long, ByVal lpParams As LongPtr, ByVal lpResult As LongPtr, ByVal lpInfo As LongPtr, ByVal lpArgument As LongPtr) As Long
    Dim uErr            As UcsErrorState
    Dim eError          As UcsErrorEnum
    Dim lPlace          As Long

    uErr = g_uErr
    If lpResult <> 0 Then
        g_uMem.Longs(lpResult \ 4) = 0
    End If
    eError = InvokeMember(lpObject, lMember, lFlags And &HFFFF&, lpParams, lpResult, lPlace)
    If eError = ucsErrNone Then
        Exit Function
    End If
    CallMember = DISP_E_EXCEPTION
    If lPlace <> LNG_PLACE_NONE Then
        CallMember = pvGetArgumentResult(eError)
    End If
    If CallMember = DISP_E_EXCEPTION Then
        If lpInfo <> 0 Then
            pvFillException lpInfo \ 4, eError
        End If
    ElseIf (CallMember = DISP_E_TYPEMISMATCH Or CallMember = DISP_E_OVERFLOW) And lPlace >= 0 And lpArgument <> 0 Then
        g_uMem.Longs(lpArgument \ 4) = lPlace
    End If
    '--- the caller tells the program about it
    g_uErr = uErr
End Function

'--- what is wrong with a call that has not reached the code of the member
Private Function pvGetArgumentResult(ByVal eError As UcsErrorEnum) As Long
    Select Case eError
    Case ucsErrNoMember
        pvGetArgumentResult = DISP_E_MEMBERNOTFOUND
    Case ucsErrTypeMismatch
        pvGetArgumentResult = DISP_E_TYPEMISMATCH
    Case ucsErrOverflow
        pvGetArgumentResult = DISP_E_OVERFLOW
    Case ucsErrWrongArguments
        pvGetArgumentResult = DISP_E_BADPARAMCOUNT
    Case ucsErrNotOptional
        pvGetArgumentResult = DISP_E_PARAMNOTOPTIONAL
    Case ucsErrNoNamedArguments
        pvGetArgumentResult = DISP_E_NONAMEDARGS
    Case ucsErrNoSuchNamed
        pvGetArgumentResult = DISP_E_PARAMNOTFOUND
    Case Else
        pvGetArgumentResult = DISP_E_EXCEPTION
    End Select
End Function

'--- lInfo is the address of EXCEPINFO divided by 4
Private Sub pvFillException(ByVal lInfo As LongPtr, ByVal eError As UcsErrorEnum)
    Dim lIdx            As Long

    For lIdx = 0 To ucsExiResult
        g_uMem.Longs(lInfo + lIdx) = 0
    Next
    g_uMem.Longs(lInfo + ucsExiResult) = eError
    If eError > 0 And eError <= LNG_MAX_ERROR Then
        g_uMem.Longs(lInfo + ucsExiResult) = LNG_FACILITY_VB Or eError
    End If
    g_uMem.Strings(lInfo + ucsExiSource) = g_uErr.Source
    g_uMem.Strings(lInfo + ucsExiDescription) = g_uErr.Description
    g_uMem.Strings(lInfo + ucsExiHelpFile) = g_uErr.HelpFile
    g_uMem.Longs(lInfo + ucsExiHelpContext) = g_uErr.HelpContext
End Sub