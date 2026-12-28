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
Private Declare Function HeapAlloc Lib "kernel32" (ByVal hHeap As LongPtr, ByVal dwFlags As Long, ByVal dwBytes As Long) As LongPtr
Private Declare Function HeapFree Lib "kernel32" (ByVal hHeap As LongPtr, ByVal dwFlags As Long, ByVal lpMem As LongPtr) As Long
Private Declare Function VariantCopyInd Lib "oleaut32" (ByVal pvargDest As LongPtr, ByVal pvargSrc As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)
Private Declare Sub FillMemory Lib "kernel32" Alias "RtlFillMemory" (ByVal lpDestination As LongPtr, ByVal cbLength As Long, ByVal bytFill As Byte)

'=========================================================================
' Constants and member variables
'=========================================================================

'--- the types of the running program, from LNG_TYPE_FIRST on
Public g_aTypes()                   As UcsTypeInfo
Public g_lTypesSerial               As Long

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
    Case ucsTypDbl, ucsTypCur, ucsTypDate
        GetTypeSize = 8
    Case ucsTypVar
        GetTypeSize = 16
    Case Is < LNG_TYPE_FIRST
        GetTypeSize = 4
    Case Else
        GetTypeSize = 4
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
        '--- nothing is aligned to more than 4 bytes
        pvGetTypeAlign = GetTypeSize(aTypes, eType)
        If pvGetTypeAlign > 4 Then
            pvGetTypeAlign = 4
        End If
    Case ucsKndRecord
        pvGetTypeAlign = aTypes(eType).Align
    Case ucsKndFixedString
        pvGetTypeAlign = 2
    Case ucsKndArray
        pvGetTypeAlign = 4
        If aTypes(eType).DimCount > 0 Then
            pvGetTypeAlign = pvGetTypeAlign(aTypes, aTypes(eType).ElementType)
        End If
    Case Else
        pvGetTypeAlign = 4
    End Select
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
            lSize = 4
            lAlign = 4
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
    g_lTypesSerial = g_lTypesSerial + 1
End Sub

'--- a slot holds only the address of a UDT, a fixed-length string and an array
'--- for a module variable
Public Function GetGlobalSlots(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum) As Long
    GetGlobalSlots = 1
    If GetSlotType(aTypes, eType) = ucsTypRec Then
        GetGlobalSlots = GetTypeSize(aTypes, eType) \ LNG_SLOT_SIZE + 1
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
            g_uMem.Longs(lpValue \ 4) = AllocValue(eType)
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
            DisconnectElements lpValue, &H80000000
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
        If g_aTypes(eType).IsOwned Then
            For lIdx = 1 To g_aTypes(eType).FieldCount
                With g_aTypes(eType).Fields(lIdx)
                    ReleaseMemory .DataType, lpValue + .Offset, InRecord:=True
                End With
            Next
        Else
            Call FillMemory(lpValue, g_aTypes(eType).Size, 0)
        End If
    End Select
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
            lpArray = CopyArray(g_uMem.Longs(lpFrom \ 4))
            ReleaseArray g_uMem.Longs(lpTo \ 4)
            g_uMem.Longs(lpTo \ 4) = lpArray
        Else
            lSize = GetTypeSize(g_aTypes, g_aTypes(eType).ElementType)
            For lIdx = 0 To CountElements(g_aTypes, eType) - 1
                CopyItem g_aTypes(eType).ElementType, lpFrom + lIdx * lSize, lpTo + lIdx * lSize
            Next
        End If
    Case Else
        For lIdx = 1 To g_aTypes(eType).FieldCount
            With g_aTypes(eType).Fields(lIdx)
                CopyItem .DataType, lpFrom + .Offset, lpTo + .Offset
            End With
        Next
    End Select
End Sub

Private Sub pvCopyObject(ByVal lFrom As Long, ByVal lTo As Long)
    Dim lpOld           As LongPtr

    lpOld = g_uMem.Longs(lTo)
    AddReference g_uMem.Longs(lFrom)
    g_uMem.Longs(lTo) = g_uMem.Longs(lFrom)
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
