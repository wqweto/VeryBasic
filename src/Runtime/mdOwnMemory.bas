Attribute VB_Name = "mdOwnMemory"
'=========================================================================
'
' VeryBasic
'
' What files of the compiler that a native program has too expect from the
' VM: the memory, the types of the program and Variants, by their address.
' Only programs without a VM have this file
'
'=========================================================================
Option Explicit
DefObj A-Z

#If DIRECT Then

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsDataTypeEnum
    ucsTypNone = -1
    ucsTypStr = 9
    ucsTypObj = 10
    ucsTypVar = 11
End Enum

Public Enum UcsTypeKindEnum
    ucsKndNone = 0
    ucsKndRecord
    ucsKndClass
    ucsKndArray
    ucsKndFixedString
End Enum

Public Enum UcsBuiltinEnum
    ucsBltEOF = 1
    ucsBltFileAttr
    ucsBltLoc
    ucsBltLOF
    ucsBltSeek
End Enum

Public Enum UcsArrayPlaceEnum
#If Win64 Then
    ucsArpCount = 6
#Else
    ucsArpCount = 4
#End If
End Enum

Public Enum UcsCharacterEnum
    ucsChrTab = 9
    ucsChrLineFeed = 10
    ucsChrReturn = 13
    ucsChrSpace = 32
    ucsChrQuote = 34
    ucsChrHash = 35
    ucsChrComma = 44
    ucsChr0 = 48
    ucsChr9 = 57
    ucsChrUpperA = 65
End Enum

'=========================================================================
' API
'=========================================================================

Private Declare Function ChangeArray Lib "own" Alias "vb_new_array" (ByVal eElement As Long, aBounds As Long, ByVal lDims As Long, lpArray As LongPtr) As Long
Private Declare Function CountItems Lib "own" Alias "own_count" (ByVal lpArray As LongPtr) As Long
Private Declare Function GetArrayElement Lib "own" Alias "own_element" (ByVal lpArray As LongPtr) As Long
Private Declare Function GetSize Lib "own" Alias "own_size" (ByVal eType As Long) As Long
Private Declare Function GetTypePart Lib "own" Alias "vb_type_part" (ByVal eType As Long, ByVal lPart As Long, ByVal lIndex As Long) As Long
Public Declare Function GetInstanceHandle Lib "own" Alias "vb_instance" () As LongPtr
Private Declare Sub ReleaseObject Lib "own" Alias "own_release_reference" (ByVal lpObject As LongPtr)
Private Declare Sub ClearArray Lib "own" Alias "vb_clear_array" (ByVal eType As Long, ByVal lpVariable As LongPtr)
Private Declare Sub ClearValue Lib "own" Alias "own_release_var" (ByVal lpVariant As LongPtr)
Private Declare Sub CopyValue Lib "own" Alias "own_load_var" (ByVal lpTarget As LongPtr, ByVal lpSource As LongPtr)
Private Declare Function GetFullPathName Lib "kernel32" Alias "GetFullPathNameW" (ByVal lpFileName As LongPtr, ByVal nBufferLength As Long, ByVal lpBuffer As LongPtr, ByVal lpFilePart As LongPtr) As Long
Private Declare Function VarDateFromStr Lib "oleaut32" (ByVal strIn As LongPtr, ByVal lcid As Long, ByVal dwFlags As Long, pdateOut As Date) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)

'=========================================================================
' Constants and member variables
'=========================================================================

#If Win64 Then
Public Const LNG_VARIANT_SIZE           As Long = 24
#Else
Public Const LNG_VARIANT_SIZE           As Long = 16
#End If
Public Const LNG_VARIANT_DATA           As Long = 2
Public Const LNG_TYPE_FIRST             As Long = 64

Public g_uMem                       As UcsMemoryType
Public g_aTypes()                   As UcsTypeInfo
Private m_bHasTypes                 As Boolean

'--- the whole address space seen as arrays, an element is found at its address divided by its size
Public Type UcsMemoryType
    Bytes()             As Byte
    Ints()              As Integer
    Longs()             As Long
    Singles()           As Single
    Doubles()           As Double
    Currencies()        As Currency
    Dates()             As Date
    Strings()           As String
    Variants()          As Variant
    Pointers()          As LongPtr
End Type

Public Type UcsMessage
    Buffer()            As Byte
    Size                As Long
End Type

Public Type UcsFieldType
    DataType            As Long
    Offset              As Long
End Type

Public Type UcsTypeInfo
    Kind                As Long
    ElementType         As Long
    DimCount            As Long
    Length              As Long
    FieldCount          As Long
    Fields()            As UcsFieldType
End Type

'=========================================================================
' Functions
'=========================================================================

'--- the types as the compiler knows them, from the tables of the C code
Public Sub PrepareTypes()
    Dim lIdx            As Long
    Dim lField          As Long

    If m_bHasTypes Then
        Exit Sub
    End If
    m_bHasTypes = True
    ReDim g_aTypes(LNG_TYPE_FIRST To LNG_TYPE_FIRST + GetTypePart(0, 0, 0)) As UcsTypeInfo
    For lIdx = LNG_TYPE_FIRST To UBound(g_aTypes) - 1
        With g_aTypes(lIdx)
            Select Case GetTypePart(lIdx, 1, 0)
            Case 1
                .Kind = ucsKndRecord
                .FieldCount = GetTypePart(lIdx, 4, 0)
                ReDim .Fields(1 To .FieldCount) As UcsFieldType
                For lField = 1 To .FieldCount
                    .Fields(lField).DataType = GetTypePart(lIdx, 5, 2 * lField - 2)
                    .Fields(lField).Offset = GetTypePart(lIdx, 5, 2 * lField - 1)
                Next
            Case 2
                .Kind = ucsKndFixedString
                .Length = GetTypePart(lIdx, 2, 0) \ 2
            Case 3, 4
                .Kind = ucsKndArray
                .ElementType = GetTypePart(lIdx, 3, 0)
                .DimCount = GetTypePart(lIdx, 4, 0)
            Case Else
                .Kind = ucsKndClass
            End Select
        End With
    Next
End Sub

Public Function GetTypeKind(aTypes() As UcsTypeInfo, ByVal eType As Long) As Long
    If eType >= LNG_TYPE_FIRST Then
        GetTypeKind = aTypes(eType).Kind
    End If
End Function

Public Function GetTypeSize(aTypes() As UcsTypeInfo, ByVal eType As Long) As Long
    GetTypeSize = GetSize(eType)
End Function

Public Function CountElements(aTypes() As UcsTypeInfo, ByVal eType As Long) As Long
    CountElements = GetSize(eType) \ GetSize(aTypes(eType).ElementType)
End Function

Public Function GetFixedString(ByVal eType As Long, ByVal lpValue As LongPtr) As String
    GetFixedString = String$(g_aTypes(eType).Length, 0)
    Call CopyMemory(StrPtr(GetFixedString), lpValue, LenB(GetFixedString))
End Function

Public Sub SetFixedString(ByVal eType As Long, ByVal lpValue As LongPtr, sValue As String)
    Dim sText           As String

    sText = Left$(sValue & Space$(g_aTypes(eType).Length), g_aTypes(eType).Length)
    Call CopyMemory(lpValue, StrPtr(sText), LenB(sText))
End Sub

Public Function CountArrayElements(ByVal lpArray As LongPtr) As Long
    CountArrayElements = CountItems(lpArray)
End Function

Public Function GetElementType(ByVal lpArray As LongPtr) As Long
    GetElementType = GetArrayElement(lpArray)
End Function

Public Function GetItemAddress(ByVal lpArray As LongPtr, ByVal lIndex As Long) As LongPtr
#If Win64 Then
    GetItemAddress = g_uMem.Pointers(lpArray \ 4 + 4) + CLngPtr(lIndex) * g_uMem.Longs(lpArray \ 4 + 1)
#Else
    GetItemAddress = g_uMem.Pointers(lpArray \ 4 + 3) + lIndex * g_uMem.Longs(lpArray \ 4 + 1)
#End If
End Function

Public Function CreateArray(ByVal eElement As Long, aBounds() As Long, ByVal lDims As Long, lpArray As LongPtr) As Long
    CreateArray = ChangeArray(eElement, aBounds(0), lDims, lpArray)
End Function

Public Sub EraseArray(ByVal eType As Long, ByVal lpVariable As LongPtr)
    Call ClearArray(eType, lpVariable)
End Sub

'--- the places of Variants are their addresses divided by 4
Public Sub LoadVariant(ByVal lTop As LongPtr, ByVal lpValue As LongPtr)
    Call CopyValue(lTop * 4, lpValue)
End Sub

Public Sub ReleaseVariant(ByVal lTop As LongPtr)
    Call ClearValue(lTop * 4)
End Sub

Public Sub ReleaseValue(ByVal eType As Long, ByVal lTop As LongPtr)
    Call ReleaseObject(g_uMem.Pointers(lTop))
    g_uMem.Pointers(lTop) = 0
End Sub

Public Function ParseDate(sText As String, ByVal lLocale As Long, dResult As Date) As Long
    If VarDateFromStr(StrPtr(sText), lLocale, 0, dResult) <> 0 Then
        ParseDate = ucsErrTypeMismatch
    End If
End Function

Public Function GetFullPath(sFile As String) As String
    Dim lSize           As Long

    lSize = GetFullPathName(StrPtr(sFile), 0, 0, 0)
    GetFullPath = String$(lSize, 0)
    lSize = GetFullPathName(StrPtr(sFile), lSize, StrPtr(GetFullPath), 0)
    GetFullPath = Left$(GetFullPath, lSize)
End Function

'--- bytes that grow at the end

Public Sub ClearMessage(uMessage As UcsMessage)
    ReDim uMessage.Buffer(0 To 1023) As Byte
    uMessage.Size = 0
End Sub

Public Sub AddBytes(uMessage As UcsMessage, ByVal lpData As LongPtr, ByVal lSize As Long)
    If lSize > 0 Then
        If uMessage.Size + lSize > UBound(uMessage.Buffer) + 1 Then
            ReDim Preserve uMessage.Buffer(0 To 2 * (uMessage.Size + lSize) - 1) As Byte
        End If
        Call CopyMemory(VarPtr(uMessage.Buffer(uMessage.Size)), lpData, lSize)
        uMessage.Size = uMessage.Size + lSize
    End If
End Sub

Public Sub AddWord(uMessage As UcsMessage, ByVal lValue As Long)
    AddBytes uMessage, VarPtr(lValue), 2
End Sub

Public Sub AddLong(uMessage As UcsMessage, ByVal lValue As Long)
    AddBytes uMessage, VarPtr(lValue), 4
End Sub

'--- an error that a function has returned. It can have a text of its own
Public Sub CheckError(ByVal eNumber As Long)
    Dim sText           As String

    If eNumber = 0 Then
        Exit Sub
    End If
    If g_uErr.IsRaised Then
        sText = g_uErr.Description
        g_uErr.IsRaised = False
        On Error GoTo 0
        Err.Raise eNumber, , sText
    End If
    On Error GoTo 0
    Err.Raise eNumber
End Sub
#End If
