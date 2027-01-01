Attribute VB_Name = "mdMemory"
'=========================================================================
'
' VeryBasic
'
' Types of the program and the memory of variables that do not fit in a
' slot: UDTs, fixed-length strings and arrays
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Const HEAP_ZERO_MEMORY              As Long = 8

Private Declare Function GetProcessHeap Lib "kernel32" () As LongPtr
Private Declare Function HeapAlloc Lib "kernel32" (ByVal hHeap As LongPtr, ByVal dwFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare Function HeapFree Lib "kernel32" (ByVal hHeap As LongPtr, ByVal dwFlags As Long, ByVal lpMem As LongPtr) As Long
Private Declare Function VariantCopyInd Lib "oleaut32" (ByVal pvargDest As LongPtr, ByVal pvargSrc As LongPtr) As Long
Private Declare Function SysAllocStringByteLen Lib "oleaut32" (ByVal lpText As LongPtr, ByVal cbLength As Long) As LongPtr
Private Declare Sub SysFreeString Lib "oleaut32" (ByVal bstrText As LongPtr)
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)
Private Declare Sub FillMemory Lib "kernel32" Alias "RtlFillMemory" (ByVal lpDestination As LongPtr, ByVal cbLength As LongPtr, ByVal bytFill As Byte)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_MAX_OWNED             As Long = 256
Private Const LNG_SMALL_RECORD          As Long = 256

Public g_aTypes()                   As UcsTypeInfo
Public g_lTypesSerial               As Long
Private m_aOwned()                  As UcsOwnedType
Private m_lOwned                    As Long

'--- the strings, Variants, objects and arrays in a UDT, also inside its fields. Count is -1 when there are too many. The
'--- list is valid while Serial is g_lTypesSerial
Private Type UcsOwnedType
    Serial              As Long
    Count               As Long
    Offsets()           As Long
    Types()             As Long
End Type

'=========================================================================
' Functions
'=========================================================================

'--- types, from any table

Public Function GetTypeKind(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum) As UcsTypeKindEnum
    If eType >= LNG_TYPE_FIRST Then
        GetTypeKind = aTypes(eType).Kind
    End If
End Function

'--- the type of the instructions that work with values of a type
Public Function GetSlotType(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum) As UcsDataTypeEnum
    Select Case GetTypeKind(aTypes, eType)
    Case ucsKndNone
        GetSlotType = eType
    Case ucsKndClass, ucsKndExternal, ucsKndSink
        GetSlotType = ucsTypObj
    Case ucsKndArray
        GetSlotType = ucsTypArr
    Case Else
        GetSlotType = ucsTypRec
    End Select
End Function

'--- as it is written in the source
Public Function FormatTypeName(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum) As String
    Select Case GetTypeKind(aTypes, eType)
    Case ucsKndNone
        FormatTypeName = GetTypeText(eType)
    Case ucsKndArray
        FormatTypeName = FormatTypeName(aTypes, aTypes(eType).ElementType) & "()"
    Case ucsKndFixedString
        FormatTypeName = GetTypeText(ucsTypStr) & " * " & aTypes(eType).Length
    Case ucsKndSink
        FormatTypeName = FormatTypeName(aTypes, aTypes(eType).ElementType)
    Case Else
        FormatTypeName = aTypes(eType).Name
    End Select
End Function

'--- the size inside a UDT, where an array with a fixed size has its elements in place
Public Function GetTypeSize(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum) As Long
    Select Case eType
    Case ucsTypByte
        GetTypeSize = 1
    Case ucsTypBool, ucsTypInt
        GetTypeSize = 2
    Case ucsTypPtr, ucsTypDbl, ucsTypCur, ucsTypDate
        GetTypeSize = 8
    Case ucsTypLong, ucsTypSng
        GetTypeSize = 4
    Case ucsTypVar
        GetTypeSize = IIf(g_bX64, 24, 16)
    Case Is < LNG_TYPE_FIRST
        GetTypeSize = GetPointerSize()
    Case Else
        GetTypeSize = GetPointerSize()
        Select Case aTypes(eType).Kind
        Case ucsKndRecord, ucsKndFixedString
            GetTypeSize = aTypes(eType).Size
        Case ucsKndArray
            If aTypes(eType).DimCount > 0 Then
                GetTypeSize = CountElements(aTypes, eType) * GetTypeSize(aTypes, aTypes(eType).ElementType)
            End If
        End Select
    End Select
End Function

Private Function pvGetTypeAlign(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum) As Long
    Select Case GetTypeKind(aTypes, eType)
    Case ucsKndNone
        '--- nothing is aligned to more than the size of an address
        pvGetTypeAlign = GetTypeSize(aTypes, eType)
        If pvGetTypeAlign > GetPointerSize() Then
            pvGetTypeAlign = GetPointerSize()
        End If
    Case ucsKndRecord
        pvGetTypeAlign = aTypes(eType).Align
    Case ucsKndFixedString
        pvGetTypeAlign = 2
    Case ucsKndArray
        pvGetTypeAlign = GetPointerSize()
        If aTypes(eType).DimCount > 0 Then
            pvGetTypeAlign = pvGetTypeAlign(aTypes, aTypes(eType).ElementType)
        End If
    Case Else
        pvGetTypeAlign = GetPointerSize()
    End Select
End Function

'--- True for objects that are called through the table of an interface without IDispatch
Public Function IsDirectType(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum) As Boolean
    If GetTypeKind(aTypes, eType) = ucsKndExternal Then
        IsDirectType = aTypes(eType).IsDirect
    End If
End Function

'--- without the library or the class where it is declared
Public Function GetShortName(sName As String) As String
    GetShortName = Mid$(sName, InStrRev(sName, ".") + 1)
End Function

'--- what the names of the methods that implement a type start with. VB cannot write the underscore of a hidden interface
Public Function GetMemberPrefix(sName As String) As String
    GetMemberPrefix = GetShortName(sName) & "_"
    If Left$(GetMemberPrefix, 1) = "_" Then
        GetMemberPrefix = Mid$(GetMemberPrefix, 2)
    End If
End Function

Public Function CountElements(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum) As Long
    Dim lIdx            As Long

    CountElements = 1
    For lIdx = 0 To aTypes(eType).DimCount - 1
        CountElements = CountElements * (aTypes(eType).Bounds(2 * lIdx + 1) - aTypes(eType).Bounds(2 * lIdx) + 1)
    Next
End Function

'--- True if a value has something to release
Public Function IsOwnedType(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum) As Boolean
    Select Case GetTypeKind(aTypes, eType)
    Case ucsKndNone
        IsOwnedType = (eType = ucsTypStr Or eType = ucsTypVar Or eType = ucsTypObj)
    Case ucsKndRecord
        IsOwnedType = aTypes(eType).IsOwned
    Case ucsKndFixedString
        IsOwnedType = False
    Case ucsKndArray
        IsOwnedType = True
        If aTypes(eType).DimCount > 0 Then
            IsOwnedType = IsOwnedType(aTypes, aTypes(eType).ElementType)
        End If
    Case Else
        IsOwnedType = True
    End Select
End Function

'--- places the fields one after the other. Arrays with a fixed size are in place only in a UDT
Public Sub CalcLayout(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum)
    Dim lIdx            As Long
    Dim eField          As UcsDataTypeEnum
    Dim lAlign          As Long
    Dim lSize           As Long

    aTypes(eType).Size = 0
    aTypes(eType).Align = 1
    aTypes(eType).IsOwned = False
    For lIdx = 1 To aTypes(eType).FieldCount
        eField = aTypes(eType).Fields(lIdx).DataType
        lSize = GetTypeSize(aTypes, eField)
        lAlign = pvGetTypeAlign(aTypes, eField)
        If aTypes(eType).Kind = ucsKndClass And GetTypeKind(aTypes, eField) = ucsKndArray Then
            lSize = GetPointerSize()
            lAlign = GetPointerSize()
        End If
        If aTypes(eType).Pack <> 0 And lAlign > aTypes(eType).Pack Then
            lAlign = aTypes(eType).Pack
        End If
        With aTypes(eType)
            .Size = ((.Size + lAlign - 1) \ lAlign) * lAlign
            .Fields(lIdx).Offset = .Size
            .Size = .Size + lSize
            If lAlign > .Align Then
                .Align = lAlign
            End If
        End With
        If IsOwnedType(aTypes, eField) Then
            aTypes(eType).IsOwned = True
        End If
    Next
    With aTypes(eType)
        .Size = ((.Size + .Align - 1) \ .Align) * .Align
    End With
End Sub

'--- memory

'--- filled with zeros
Public Function AllocMemory(ByVal lSize As Long) As LongPtr
    AllocMemory = HeapAlloc(GetProcessHeap(), HEAP_ZERO_MEMORY, lSize)
End Function

Public Sub FreeMemory(ByVal lpMemory As LongPtr)
    If lpMemory <> 0 Then
        Call HeapFree(GetProcessHeap(), 0, lpMemory)
    End If
End Sub

'--- a new type or a new state of one, after an edit
Public Sub SetType(ByVal eType As UcsDataTypeEnum, uType As UcsTypeInfo)
    If eType > UBound(g_aTypes) Then
        ReDim Preserve g_aTypes(LNG_TYPE_FIRST To 2 * eType) As UcsTypeInfo
    End If
    g_aTypes(eType) = uType
    If uType.ObjectField <> 0 Then
        AddDefaultMethods
    End If
    g_lTypesSerial = g_lTypesSerial + 1
End Sub

'--- a slot holds only the address of a UDT, a fixed-length string and an array
'--- for a module variable
Public Function GetGlobalSlots(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum) As Long
    GetGlobalSlots = 1
    If GetSlotType(aTypes, eType) = ucsTypRec Then
        GetGlobalSlots = GetTypeSize(aTypes, eType) \ GetSlotSize() + 1
    End If
End Function

Public Function NeedsMemory(ByVal eType As UcsDataTypeEnum) As Boolean
    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndRecord, ucsKndFixedString
        NeedsMemory = True
    Case ucsKndArray
        NeedsMemory = (g_aTypes(eType).DimCount > 0)
    End Select
End Function

Public Function AllocValue(ByVal eType As UcsDataTypeEnum) As LongPtr
    Dim eError          As UcsErrorEnum

    If g_aTypes(eType).Kind = ucsKndArray Then
        eError = CreateArray(g_aTypes(eType).ElementType, g_aTypes(eType).Bounds, g_aTypes(eType).DimCount, AllocValue)
        If AllocValue <> 0 Then
            SetFixedSize AllocValue
        End If
    Else
        AllocValue = AllocMemory(g_aTypes(eType).Size)
    End If
End Function

'--- for a variable that is not in a slot
Public Sub PrepareMemory(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr)
    If GetTypeKind(g_aTypes, eType) = ucsKndArray Then
        If g_aTypes(eType).DimCount > 0 Then
            g_uMem.Pointers(lpValue \ 4) = AllocValue(eType)
        End If
    End If
End Sub

'--- releases what the variable at an address owns and clears it. InRecord for the fields of a UDT
Public Sub ReleaseMemory(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, Optional ByVal InRecord As Boolean)
    Dim lIdx            As Long
    Dim lSize           As Long

    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndNone
        If eType = ucsTypStr Or eType = ucsTypVar Or eType = ucsTypObj Then
            ReleaseValue eType, lpValue \ 4
        Else
            Call FillMemory(lpValue, GetTypeSize(g_aTypes, eType), 0)
        End If
    Case ucsKndClass, ucsKndExternal
        ReleaseValue eType, lpValue \ 4
    Case ucsKndSink
        DisconnectSink lpValue
        ReleaseValue eType, lpValue \ 4
    Case ucsKndArray
        If IsSinkArray(eType) Then
            DisconnectElements lpValue, LNG_MIN_LONG
        End If
        If g_aTypes(eType).DimCount = 0 Or Not InRecord Then
            ReleaseValue eType, lpValue \ 4
        ElseIf IsOwnedType(g_aTypes, g_aTypes(eType).ElementType) Then
            lSize = GetTypeSize(g_aTypes, g_aTypes(eType).ElementType)
            For lIdx = 0 To CountElements(g_aTypes, eType) - 1
                ReleaseMemory g_aTypes(eType).ElementType, lpValue + lIdx * lSize, InRecord:=True
            Next
        Else
            Call FillMemory(lpValue, GetTypeSize(g_aTypes, eType), 0)
        End If
    Case Else
        If Not g_aTypes(eType).IsOwned Then
            Call FillMemory(lpValue, g_aTypes(eType).Size, 0)
        ElseIf pvFindOwned(eType) Then
            pvReleaseOwned eType, lpValue
            Call FillMemory(lpValue, g_aTypes(eType).Size, 0)
        Else
            For lIdx = 1 To g_aTypes(eType).FieldCount
                With g_aTypes(eType).Fields(lIdx)
                    ReleaseMemory .DataType, lpValue + .Offset, InRecord:=True
                End With
            Next
        End If
    End Select
End Sub

'--- finds the parts of a UDT that own something. False if the fields have to be handled one by one
Private Function pvFindOwned(ByVal eType As UcsDataTypeEnum) As Boolean
    If eType > m_lOwned Then
        m_lOwned = UBound(g_aTypes)
        ReDim m_aOwned(LNG_TYPE_FIRST To m_lOwned) As UcsOwnedType
    End If
    If m_aOwned(eType).Serial <> g_lTypesSerial Then
        m_aOwned(eType).Serial = g_lTypesSerial
        m_aOwned(eType).Count = 0
        ReDim m_aOwned(eType).Offsets(1 To 8) As Long
        ReDim m_aOwned(eType).Types(1 To 8) As Long
        pvAddOwned eType, eType, 0
    End If
    pvFindOwned = (m_aOwned(eType).Count >= 0)
End Function

'--- a UDT with more parts than LNG_MAX_OWNED is copied field by field
Private Sub pvAddOwned(ByVal eList As UcsDataTypeEnum, ByVal eType As UcsDataTypeEnum, ByVal lOffset As Long)
    Dim eOwned          As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim lSize           As Long

    If m_aOwned(eList).Count < 0 Or Not IsOwnedType(g_aTypes, eType) Then
        Exit Sub
    End If
    eOwned = eType
    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndNone
        '--- a string, a Variant or an object
    Case ucsKndClass, ucsKndExternal
        eOwned = ucsTypObj
    Case ucsKndRecord
        For lIdx = 1 To g_aTypes(eType).FieldCount
            pvAddOwned eList, g_aTypes(eType).Fields(lIdx).DataType, lOffset + g_aTypes(eType).Fields(lIdx).Offset
        Next
        Exit Sub
    Case ucsKndArray
        If g_aTypes(eType).DimCount > 0 Then
            lSize = GetTypeSize(g_aTypes, g_aTypes(eType).ElementType)
            For lIdx = 0 To CountElements(g_aTypes, eType) - 1
                pvAddOwned eList, g_aTypes(eType).ElementType, lOffset + lIdx * lSize
                If m_aOwned(eList).Count < 0 Then
                    Exit For
                End If
            Next
            Exit Sub
        End If
    Case Else
        m_aOwned(eList).Count = -1
        Exit Sub
    End Select
    If m_aOwned(eList).Count = LNG_MAX_OWNED Then
        m_aOwned(eList).Count = -1
        Exit Sub
    End If
    m_aOwned(eList).Count = m_aOwned(eList).Count + 1
    If m_aOwned(eList).Count > UBound(m_aOwned(eList).Offsets) Then
        ReDim Preserve m_aOwned(eList).Offsets(1 To 2 * m_aOwned(eList).Count) As Long
        ReDim Preserve m_aOwned(eList).Types(1 To 2 * m_aOwned(eList).Count) As Long
    End If
    m_aOwned(eList).Offsets(m_aOwned(eList).Count) = lOffset
    m_aOwned(eList).Types(m_aOwned(eList).Count) = eOwned
End Sub

Private Sub pvReleaseOwned(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr)
    Dim lIdx            As Long
    Dim lPlace          As LongPtr

    For lIdx = 1 To m_aOwned(eType).Count
        lPlace = (lpValue + m_aOwned(eType).Offsets(lIdx)) \ 4
        If g_uMem.Pointers(lPlace) = 0 Then
            '--- nothing
        ElseIf m_aOwned(eType).Types(lIdx) = ucsTypStr Then
            Call SysFreeString(g_uMem.Pointers(lPlace))
            g_uMem.Pointers(lPlace) = 0
        Else
            ReleaseValue m_aOwned(eType).Types(lIdx), lPlace
        End If
    Next
End Sub

'--- copies values to memory that has none yet, such as the elements of a new array
Public Sub CopyElements(ByVal eType As UcsDataTypeEnum, ByVal lpFrom As LongPtr, ByVal lpTo As LongPtr, ByVal lCount As Long)
    Dim lSize           As Long
    Dim lIdx            As Long
    Dim lpTarget        As LongPtr
    Dim lOwned          As Long
    Dim lPlace          As LongPtr

    lSize = GetTypeSize(g_aTypes, eType)
    If GetTypeKind(g_aTypes, eType) = ucsKndRecord Then
        If pvFindOwned(eType) Then
            Call CopyMemory(lpTo, lpFrom, lSize * lCount)
            lpTarget = lpTo
            For lIdx = 1 To lCount
                For lOwned = 1 To m_aOwned(eType).Count
                    lPlace = (lpTarget + m_aOwned(eType).Offsets(lOwned)) \ 4
                    If g_uMem.Pointers(lPlace) <> 0 Then
                        Select Case m_aOwned(eType).Types(lOwned)
                        Case ucsTypStr
                            g_uMem.Pointers(lPlace) = SysAllocStringByteLen(g_uMem.Pointers(lPlace), g_uMem.Longs(g_uMem.Pointers(lPlace) \ 4 - 1))
                        Case ucsTypVar
                            g_uMem.Pointers(lPlace) = 0
                            Call VariantCopyInd(lPlace * 4, lpFrom + lPlace * 4 - lpTo)
                        Case ucsTypObj
                            AddReference g_uMem.Pointers(lPlace)
                        Case Else
                            g_uMem.Pointers(lPlace) = CopyArray(g_uMem.Pointers(lPlace))
                        End Select
                    End If
                Next
                lpTarget = lpTarget + lSize
            Next
            Exit Sub
        End If
    End If
    For lIdx = 0 To lCount - 1
        CopyItem eType, lpFrom + lIdx * lSize, lpTo + lIdx * lSize
    Next
End Sub

'--- the old value goes only after the copy, because the new one can be a part of it
Private Sub pvReplaceRecord(ByVal eType As UcsDataTypeEnum, ByVal lpFrom As LongPtr, ByVal lpTo As LongPtr)
    Dim aSmall(0 To LNG_SMALL_RECORD \ 4 - 1) As Long
    Dim lpCopy          As LongPtr

    lpCopy = VarPtr(aSmall(0))
    If g_aTypes(eType).Size > LNG_SMALL_RECORD Then
        lpCopy = AllocMemory(g_aTypes(eType).Size)
    End If
    CopyElements eType, lpFrom, lpCopy, 1
    pvReleaseOwned eType, lpTo
    Call CopyMemory(lpTo, lpCopy, g_aTypes(eType).Size)
    If g_aTypes(eType).Size > LNG_SMALL_RECORD Then
        FreeMemory lpCopy
    End If
End Sub

'--- copies a value inside a UDT or an array and releases the one that was there
Public Sub CopyItem(ByVal eType As UcsDataTypeEnum, ByVal lpFrom As LongPtr, ByVal lpTo As LongPtr)
    Dim lIdx            As Long
    Dim lSize           As Long
    Dim lpArray         As LongPtr

    If lpFrom = lpTo Then
        Exit Sub
    ElseIf Not IsOwnedType(g_aTypes, eType) Then
        Call CopyMemory(lpTo, lpFrom, GetTypeSize(g_aTypes, eType))
        Exit Sub
    End If
    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndNone
        If eType = ucsTypStr Then
            g_uMem.Strings(lpTo \ 4) = g_uMem.Strings(lpFrom \ 4)
        ElseIf eType = ucsTypVar Then
            '--- the elements of a ParamArray refer to variables
            Call VariantCopyInd(lpTo, lpFrom)
        Else
            pvCopyObject lpFrom \ 4, lpTo \ 4
        End If
    Case ucsKndClass, ucsKndExternal
        pvCopyObject lpFrom \ 4, lpTo \ 4
    Case ucsKndArray
        If g_aTypes(eType).DimCount = 0 Then
            lpArray = CopyArray(g_uMem.Pointers(lpFrom \ 4))
            ReleaseArray g_uMem.Pointers(lpTo \ 4)
            g_uMem.Pointers(lpTo \ 4) = lpArray
        Else
            lSize = GetTypeSize(g_aTypes, g_aTypes(eType).ElementType)
            For lIdx = 0 To CountElements(g_aTypes, eType) - 1
                CopyItem g_aTypes(eType).ElementType, lpFrom + lIdx * lSize, lpTo + lIdx * lSize
            Next
        End If
    Case Else
        If pvFindOwned(eType) Then
            pvReplaceRecord eType, lpFrom, lpTo
        Else
            For lIdx = 1 To g_aTypes(eType).FieldCount
                With g_aTypes(eType).Fields(lIdx)
                    CopyItem .DataType, lpFrom + .Offset, lpTo + .Offset
                End With
            Next
        End If
    End Select
End Sub

Private Sub pvCopyObject(ByVal lFrom As LongPtr, ByVal lTo As LongPtr)
    Dim lpOld           As LongPtr

    lpOld = g_uMem.Pointers(lTo)
    AddReference g_uMem.Pointers(lFrom)
    g_uMem.Pointers(lTo) = g_uMem.Pointers(lFrom)
    ReleaseReference lpOld
End Sub

Public Function GetFixedString(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr) As String
    GetFixedString = String$(g_aTypes(eType).Length, 0)
    Call CopyMemory(StrPtr(GetFixedString), lpValue, g_aTypes(eType).Size)
End Function

'--- fills the rest with spaces
Public Sub SetFixedString(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, sValue As String)
    Dim sText           As String

    sText = Left$(sValue, g_aTypes(eType).Length)
    sText = sText & Space$(g_aTypes(eType).Length - Len(sText))
    Call CopyMemory(lpValue, StrPtr(sText), g_aTypes(eType).Size)
End Sub
