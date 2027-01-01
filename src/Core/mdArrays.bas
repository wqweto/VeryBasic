Attribute VB_Name = "mdArrays"
'=========================================================================
'
' VeryBasic
'
' Arrays. They are SAFEARRAYs as in VB6. The type of UDTs, which have no
' type for a Variant, is kept in front of the descriptor
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsArrayPartEnum
    ucsArpRecordType = -1
    ucsArpFeatures = 1
    ucsArpItemSize = 1
    ucsArpLocks = 2
#If Win64 Then
    ucsArpData = 4
    ucsArpCount = 6
    ucsArpLower = 7
#Else
    ucsArpData = 3
    ucsArpCount = 4
    ucsArpLower = 5
#End If
End Enum

'=========================================================================
' API
'=========================================================================

'--- for SafeArray features
Private Const FADF_AUTO                     As Long = &H1
Private Const FADF_FIXEDSIZE                As Long = &H10
Private Const FADF_HAVEIID                  As Long = &H40
Private Const FADF_BSTR                     As Long = &H100
Private Const FADF_DISPATCH                 As Long = &H400
Private Const FADF_VARIANT                  As Long = &H800
Private Const FADF_RELEASED                 As Long = &H1000

Private Declare Function SafeArrayAllocData Lib "oleaut32" (ByVal psa As LongPtr) As Long
Private Declare Function SafeArrayAllocDescriptor Lib "oleaut32" (ByVal cDims As Long, ppsaOut As LongPtr) As Long
Private Declare Function SafeArrayAllocDescriptorEx Lib "oleaut32" (ByVal vt As Integer, ByVal cDims As Long, ppsaOut As LongPtr) As Long
Private Declare Function SafeArrayCopy Lib "oleaut32" (ByVal psa As LongPtr, ppsaOut As LongPtr) As Long
Private Declare Function SafeArrayDestroy Lib "oleaut32" (ByVal psa As LongPtr) As Long
Private Declare Function SafeArrayDestroyDescriptor Lib "oleaut32" (ByVal psa As LongPtr) As Long
Private Declare Function SafeArrayGetVartype Lib "oleaut32" (ByVal psa As LongPtr, pvt As Integer) As Long
Private Declare Function SafeArrayRedim Lib "oleaut32" (ByVal psa As LongPtr, ByVal psaboundNew As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_SLOT                  As Long = LNG_SLOT_SIZE \ 4
Private Const LNG_MAX_BYTES             As Double = 2147483647
Private Const LNG_FLAG_VARIANT          As Long = &H100
Private Const LNG_FLAG_TYPED            As Long = &H200
Private Const LNG_MARK_PLACE            As Long = 4
Private Const LNG_VIEW_MARK             As Long = &H77656956

'=========================================================================
' Functions
'=========================================================================

'--- the bounds are pairs of the lower and the upper one, starting with the first dimension
Public Function CreateArray(ByVal eElement As UcsDataTypeEnum, aBounds() As Long, ByVal lDims As Long, lpArray As LongPtr, Optional ByVal CanBeEmpty As Boolean) As UcsErrorEnum
    Dim lIdx            As Long
    Dim dblSize         As Double
    Dim hResult         As Long

    lpArray = 0
    dblSize = GetTypeSize(g_aTypes, eElement)
    For lIdx = 0 To lDims - 1
        If aBounds(2 * lIdx + 1) < aBounds(2 * lIdx) And Not CanBeEmpty Then
            CreateArray = ucsErrSubscript
            Exit Function
        End If
        dblSize = dblSize * (CDbl(aBounds(2 * lIdx + 1)) - aBounds(2 * lIdx) + 1)
    Next
    If dblSize > LNG_MAX_BYTES Then
        CreateArray = ucsErrOutOfMemory
        Exit Function
    End If
    hResult = pvAllocDescriptor(eElement, aBounds, lDims, lpArray)
    If hResult = 0 Then
        hResult = SafeArrayAllocData(lpArray)
    End If
    If hResult <> 0 Then
        If lpArray <> 0 Then
            Call SafeArrayDestroyDescriptor(lpArray)
        End If
        lpArray = 0
        CreateArray = ucsErrOutOfMemory
    End If
End Function

Private Function pvAllocDescriptor(ByVal eElement As UcsDataTypeEnum, aBounds() As Long, ByVal lDims As Long, lpArray As LongPtr) As Long
    Dim eSlot           As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim lBound0         As LongPtr

    eSlot = GetSlotType(g_aTypes, eElement)
    If eSlot = ucsTypRec Then
        pvAllocDescriptor = SafeArrayAllocDescriptor(lDims, lpArray)
    Else
        pvAllocDescriptor = SafeArrayAllocDescriptorEx(GetVariantKind(eSlot), lDims, lpArray)
    End If
    If pvAllocDescriptor <> 0 Then
        Exit Function
    End If
    Select Case eSlot
    Case ucsTypRec
        g_uMem.Longs(lpArray \ 4 + ucsArpRecordType) = eElement
    Case ucsTypStr
        pvAddFeature lpArray, FADF_BSTR
    Case ucsTypObj
        pvAddFeature lpArray, FADF_DISPATCH
    Case ucsTypVar
        pvAddFeature lpArray, FADF_VARIANT
    End Select
    g_uMem.Longs(lpArray \ 4 + ucsArpItemSize) = GetTypeSize(g_aTypes, eElement)
    '--- the descriptor starts with the last dimension
    lBound0 = lpArray \ 4 + ucsArpCount
    For lIdx = 0 To lDims - 1
        g_uMem.Longs(lBound0 + 2 * (lDims - 1 - lIdx)) = aBounds(2 * lIdx + 1) - aBounds(2 * lIdx) + 1
        g_uMem.Longs(lBound0 + 2 * (lDims - 1 - lIdx) + 1) = aBounds(2 * lIdx)
    Next
End Function

Private Sub pvAddFeature(ByVal lpArray As LongPtr, ByVal lFeature As Long)
    g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) = g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) Or lFeature
End Sub

Public Sub SetFixedSize(ByVal lpArray As LongPtr)
    pvAddFeature lpArray, FADF_FIXEDSIZE
End Sub

'--- describes the elements of an array inside a UDT, without owning them
Public Function CreateArrayView(ByVal eType As UcsDataTypeEnum, ByVal lpData As LongPtr) As LongPtr
    If pvAllocDescriptor(g_aTypes(eType).ElementType, g_aTypes(eType).Bounds, g_aTypes(eType).DimCount, CreateArrayView) = 0 Then
        g_uMem.Pointers(CreateArrayView \ 4 + ucsArpData) = lpData
        pvAddFeature CreateArrayView, FADF_AUTO Or FADF_FIXEDSIZE
        If (g_uMem.Ints(CreateArrayView \ 2 + ucsArpFeatures) And FADF_HAVEIID) = 0 Then
            g_uMem.Longs(CreateArrayView \ 4 - LNG_MARK_PLACE) = LNG_VIEW_MARK
        End If
    End If
End Function

'--- the array that a variable has cannot change until the result goes to ReleaseArray. An odd address is a lock and
'--- not an array, 0 is for one with a fixed size
Public Function LockArray(ByVal lpVariable As LongPtr) As LongPtr
    Dim lpArray         As LongPtr

    lpArray = g_uMem.Pointers(lpVariable \ 4)
    If lpArray <> 0 Then
        If (g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) And FADF_FIXEDSIZE) = 0 Then
            g_uMem.Longs(lpArray \ 4 + ucsArpLocks) = g_uMem.Longs(lpArray \ 4 + ucsArpLocks) + 1
            LockArray = lpArray + 1
        End If
    End If
End Function

Private Sub pvUnlock(ByVal lpArray As LongPtr)
    g_uMem.Longs(lpArray \ 4 + ucsArpLocks) = g_uMem.Longs(lpArray \ 4 + ucsArpLocks) - 1
    If g_uMem.Longs(lpArray \ 4 + ucsArpLocks) = 0 And (g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) And FADF_RELEASED) <> 0 Then
        '--- its variable is gone
        g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) = g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) And Not FADF_RELEASED
        ReleaseArray lpArray
    End If
End Sub

Public Function IsArrayLocked(ByVal lpArray As LongPtr) As Boolean
    If lpArray <> 0 And (lpArray And 1) = 0 Then
        IsArrayLocked = (g_uMem.Longs(lpArray \ 4 + ucsArpLocks) <> 0)
    End If
End Function

Public Sub ReleaseArray(ByVal lpArray As LongPtr)
    If lpArray = 0 Then
        Exit Sub
    ElseIf (lpArray And 1) <> 0 Then
        pvUnlock lpArray - 1
        Exit Sub
    ElseIf IsArrayLocked(lpArray) Then
        g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) = g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) Or FADF_RELEASED
        Exit Sub
    End If
    If (g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) And FADF_AUTO) <> 0 Then
        '--- a descriptor that the program has made in a variable stays there
        If (g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) And FADF_HAVEIID) <> 0 Or g_uMem.Longs(lpArray \ 4 - LNG_MARK_PLACE) = LNG_VIEW_MARK Then
            Call SafeArrayDestroyDescriptor(lpArray)
        End If
        Exit Sub
    End If
    pvReleaseElements lpArray, 0
    g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) = g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) And Not FADF_FIXEDSIZE
    Call SafeArrayDestroy(lpArray)
End Sub

'--- only UDTs, the elements of other types are released by the system
Private Sub pvReleaseElements(ByVal lpArray As LongPtr, ByVal lFirst As Long)
    Dim eElement        As UcsDataTypeEnum
    Dim lIdx            As Long

    eElement = GetElementType(lpArray)
    If eElement >= LNG_TYPE_FIRST Then
        If IsOwnedType(g_aTypes, eElement) Then
            For lIdx = lFirst To CountArrayElements(lpArray) - 1
                ReleaseMemory eElement, GetItemAddress(lpArray, lIdx), InRecord:=True
            Next
        End If
    End If
End Sub

Public Function GetElementType(ByVal lpArray As LongPtr) As UcsDataTypeEnum
    Dim nKind           As Integer

    If SafeArrayGetVartype(lpArray, nKind) = 0 And nKind <> 0 Then
        GetElementType = GetVariantType(nKind)
    Else
        GetElementType = g_uMem.Longs(lpArray \ 4 + ucsArpRecordType)
    End If
End Function

'--- an array without elements has its type only in the Variant
Public Function GetVariantElement(ByVal lTop As LongPtr, ByVal lpArray As LongPtr) As UcsDataTypeEnum
    If lpArray = 0 Then
        GetVariantElement = GetVariantType(g_uMem.Ints(lTop * 2) And &HFFF)
    Else
        GetVariantElement = GetElementType(lpArray)
    End If
End Function

Public Function CountArrayElements(ByVal lpArray As LongPtr) As Long
    Dim lIdx            As Long

    If lpArray <> 0 Then
        CountArrayElements = 1
        For lIdx = 0 To g_uMem.Ints(lpArray \ 2) - 1
            CountArrayElements = CountArrayElements * g_uMem.Longs(lpArray \ 4 + ucsArpCount + 2 * lIdx)
        Next
    End If
End Function

Public Function GetItemAddress(ByVal lpArray As LongPtr, ByVal lIndex As Long) As LongPtr
    GetItemAddress = g_uMem.Pointers(lpArray \ 4 + ucsArpData) + lIndex * g_uMem.Longs(lpArray \ 4 + ucsArpItemSize)
End Function

Public Function CopyArray(ByVal lpArray As LongPtr) As LongPtr
    Dim aBounds()       As Long
    Dim eElement        As UcsDataTypeEnum

    If lpArray = 0 Then
        Exit Function
    End If
    eElement = GetElementType(lpArray)
    If eElement < LNG_TYPE_FIRST And eElement <> ucsTypVar Then
        If SafeArrayCopy(lpArray, CopyArray) = 0 Then
            g_uMem.Ints(CopyArray \ 2 + ucsArpFeatures) = g_uMem.Ints(CopyArray \ 2 + ucsArpFeatures) And Not (FADF_FIXEDSIZE Or FADF_AUTO)
        End If
        Exit Function
    End If
    GetArrayBounds lpArray, aBounds
    If CreateArray(eElement, aBounds, g_uMem.Ints(lpArray \ 2), CopyArray, CanBeEmpty:=True) = ucsErrNone Then
        CopyElements eElement, GetItemAddress(lpArray, 0), GetItemAddress(CopyArray, 0), CountArrayElements(lpArray)
    End If
End Function

Public Sub GetArrayBounds(ByVal lpArray As LongPtr, aBounds() As Long)
    Dim lDims           As Long
    Dim lIdx            As Long
    Dim lItem           As LongPtr

    lDims = g_uMem.Ints(lpArray \ 2)
    ReDim aBounds(0 To 2 * lDims - 1) As Long
    For lIdx = 0 To lDims - 1
        lItem = lpArray \ 4 + ucsArpCount + 2 * (lDims - 1 - lIdx)
        aBounds(2 * lIdx) = g_uMem.Longs(lItem + 1)
        aBounds(2 * lIdx + 1) = g_uMem.Longs(lItem + 1) + g_uMem.Longs(lItem) - 1
    Next
End Sub

'--- lDimension starts from 1
Public Function GetArrayBound(ByVal lpArray As LongPtr, ByVal lDimension As Long, ByVal bUpper As Boolean, lResult As Long) As UcsErrorEnum
    Dim lDims           As Long
    Dim lItem           As LongPtr

    GetArrayBound = ucsErrSubscript
    If lpArray <> 0 Then
        lDims = g_uMem.Ints(lpArray \ 2)
        If lDimension >= 1 And lDimension <= lDims Then
            lItem = lpArray \ 4 + ucsArpCount + 2 * (lDims - lDimension)
            lResult = g_uMem.Longs(lItem + 1)
            If bUpper Then
                lResult = lResult + g_uMem.Longs(lItem) - 1
            End If
            GetArrayBound = ucsErrNone
        End If
    End If
End Function

'--- the indexes are Longs in the slots from lFirst on
Public Function GetElementAddress(ByVal lpArray As LongPtr, ByVal lFirst As LongPtr, ByVal lDims As Long, lpElement As LongPtr) As UcsErrorEnum
    Dim lIdx            As Long
    Dim lItem           As LongPtr
    Dim lIndex          As Long
    Dim lOffset         As Long

    GetElementAddress = ucsErrSubscript
    If lpArray = 0 Then
        Exit Function
    ElseIf g_uMem.Ints(lpArray \ 2) <> lDims Then
        Exit Function
    End If
    For lIdx = 0 To lDims - 1
        lItem = lpArray \ 4 + ucsArpCount + 2 * lIdx
        lIndex = g_uMem.Longs(lFirst + (lDims - 1 - lIdx) * LNG_SLOT)
        If lIndex < g_uMem.Longs(lItem + 1) Then
            Exit Function
        ElseIf lIndex - g_uMem.Longs(lItem + 1) >= g_uMem.Longs(lItem) Then
            Exit Function
        End If
        lOffset = lOffset * g_uMem.Longs(lItem) + lIndex - g_uMem.Longs(lItem + 1)
    Next
    lpElement = GetItemAddress(lpArray, lOffset)
    GetElementAddress = ucsErrNone
End Function

'--- the same for the data of an array inside a UDT
Public Function GetFixedAddress(ByVal eType As UcsDataTypeEnum, ByVal lpData As LongPtr, ByVal lFirst As LongPtr, lpElement As LongPtr) As UcsErrorEnum
    Dim lIdx            As Long
    Dim lIndex          As Long
    Dim lOffset         As Long

    With g_aTypes(eType)
        For lIdx = .DimCount - 1 To 0 Step -1
            lIndex = g_uMem.Longs(lFirst + lIdx * LNG_SLOT)
            If lIndex < .Bounds(2 * lIdx) Or lIndex > .Bounds(2 * lIdx + 1) Then
                GetFixedAddress = ucsErrSubscript
                Exit Function
            End If
            lOffset = lOffset * (.Bounds(2 * lIdx + 1) - .Bounds(2 * lIdx) + 1) + lIndex - .Bounds(2 * lIdx)
        Next
        lpElement = lpData + lOffset * GetTypeSize(g_aTypes, .ElementType)
    End With
End Function

'--- on the stack are the address of the variable, the bounds and the number of dimensions, see opcodes.txt
Public Function RedimArray(ByVal eType As UcsDataTypeEnum, ByVal bPreserve As Boolean, lTop As LongPtr) As UcsErrorEnum
    Dim lDims           As Long
    Dim bVariant        As Boolean
    Dim bTyped          As Boolean
    Dim lFirst          As LongPtr
    Dim aBounds()       As Long
    Dim lIdx            As Long
    Dim lpVariable      As LongPtr
    Dim lpTarget        As LongPtr
    Dim eFound          As UcsDataTypeEnum
    Dim lpOld           As LongPtr
    Dim lpArray         As LongPtr
    Dim eElement        As UcsDataTypeEnum

    lDims = g_uMem.Longs(lTop) And (LNG_FLAG_VARIANT - 1)
    bVariant = ((g_uMem.Longs(lTop) And LNG_FLAG_VARIANT) <> 0)
    bTyped = ((g_uMem.Longs(lTop) And LNG_FLAG_TYPED) <> 0)
    lFirst = lTop - 2 * lDims * LNG_SLOT
    ReDim aBounds(0 To 2 * lDims - 1) As Long
    For lIdx = 0 To 2 * lDims - 1
        aBounds(lIdx) = g_uMem.Longs(lFirst + lIdx * LNG_SLOT)
    Next
    lpVariable = g_uMem.Pointers(lFirst - LNG_SLOT)
    eElement = g_aTypes(eType).ElementType
    If bVariant Then
        lpTarget = GetVariantTarget(lpVariable)
        If GetVariantArray(lpTarget \ 4, lpVariable) Then
            eFound = GetVariantElement(lpTarget \ 4, g_uMem.Pointers(lpVariable \ 4))
            If Not bTyped Then
                eElement = eFound
                bVariant = False
            ElseIf eElement = eFound Then
                bVariant = False
            ElseIf bPreserve Or lpVariable \ 4 <> lpTarget \ 4 + LNG_VARIANT_DATA Then
                RedimArray = ucsErrTypeMismatch
                Exit Function
            Else
                lpVariable = lpTarget
            End If
        ElseIf bPreserve Then
            RedimArray = ucsErrTypeMismatch
            Exit Function
        Else
            lpVariable = lpTarget
        End If
    End If
    If Not bVariant Then
        lpOld = g_uMem.Pointers(lpVariable \ 4)
    End If
    If lpOld <> 0 Then
        If (g_uMem.Ints(lpOld \ 2 + ucsArpFeatures) And FADF_FIXEDSIZE) <> 0 Or IsArrayLocked(lpOld) Then
            RedimArray = ucsErrArrayLocked
            Exit Function
        End If
    End If
    If bPreserve And lpOld <> 0 Then
        If IsSinkArray(eType) And lDims = 1 Then
            pvExtendDown lpOld, aBounds(0)
        End If
        RedimArray = pvResize(lpOld, aBounds, lDims, CanMove:=(g_uMem.Longs(lTop) And LNG_FLAG_VARIANT) <> 0)
        If RedimArray = ucsErrNone And IsSinkArray(eType) Then
            DisconnectElements lpVariable, aBounds(1) + 1
        End If
    Else
        RedimArray = CreateArray(eElement, aBounds, lDims, lpArray)
        If RedimArray = ucsErrNone Then
            If IsSinkArray(eType) Then
                DisconnectElements lpVariable, LNG_MIN_LONG
            End If
            If bVariant Then
                SetVariantArray lpVariable \ 4, lpArray
            Else
                ReleaseArray lpOld
                g_uMem.Pointers(lpVariable \ 4) = lpArray
            End If
        End If
    End If
    If RedimArray = ucsErrNone Then
        lTop = lFirst - 2 * LNG_SLOT
    End If
End Function

'--- Load can add an element before the first one of a control array
Private Sub pvExtendDown(ByVal lpArray As LongPtr, ByVal lFirst As Long)
    Dim lCount          As Long
    Dim lAdded          As Long
    Dim aNew(0 To 1)    As Long
    Dim lData           As LongPtr
    Dim lPlace          As Long
    Dim lIdx            As Long

    lCount = g_uMem.Longs(lpArray \ 4 + ucsArpCount)
    lAdded = g_uMem.Longs(lpArray \ 4 + ucsArpLower) - lFirst
    If lAdded <= 0 Then
        Exit Sub
    End If
    aNew(0) = lCount + lAdded
    aNew(1) = lFirst
    If SafeArrayRedim(lpArray, VarPtr(aNew(0))) = 0 Then
        lData = g_uMem.Pointers(lpArray \ 4 + ucsArpData) \ 4
        lPlace = LenB(lData) \ 4
        For lIdx = lCount - 1 To 0 Step -1
            g_uMem.Pointers(lData + (lIdx + lAdded) * lPlace) = g_uMem.Pointers(lData + lIdx * lPlace)
            g_uMem.Pointers(lData + lIdx * lPlace) = 0
        Next
    End If
End Sub

'--- only the last upper bound can change, in a Variant also the last lower one
Private Function pvResize(ByVal lpArray As LongPtr, aBounds() As Long, ByVal lDims As Long, Optional ByVal CanMove As Boolean) As UcsErrorEnum
    Dim aOld()          As Long
    Dim lIdx            As Long
    Dim aNew(0 To 1)    As Long
    Dim lCount          As Long

    pvResize = ucsErrSubscript
    If g_uMem.Ints(lpArray \ 2) <> lDims Then
        Exit Function
    End If
    GetArrayBounds lpArray, aOld
    For lIdx = 0 To 2 * lDims - IIf(CanMove, 3, 2)
        If aOld(lIdx) <> aBounds(lIdx) Then
            Exit Function
        End If
    Next
    aNew(0) = aBounds(2 * lDims - 1) - aBounds(2 * lDims - 2) + 1
    aNew(1) = aBounds(2 * lDims - 2)
    If aNew(0) <= 0 Then
        Exit Function
    End If
    If aNew(0) < g_uMem.Longs(lpArray \ 4 + ucsArpCount) Then
        lCount = (CountArrayElements(lpArray) \ g_uMem.Longs(lpArray \ 4 + ucsArpCount)) * aNew(0)
        pvReleaseElements lpArray, lCount
    End If
    pvResize = ucsErrNone
    If SafeArrayRedim(lpArray, VarPtr(aNew(0))) <> 0 Then
        pvResize = ucsErrOutOfMemory
    End If
End Function

'--- an array with a fixed size keeps its memory
Public Function EraseArray(ByVal eType As UcsDataTypeEnum, ByVal lpVariable As LongPtr) As UcsErrorEnum
    Dim lpArray         As LongPtr
    Dim eElement        As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim lpTarget        As LongPtr

    If eType = ucsTypVar Then
        lpTarget = GetVariantTarget(lpVariable)
        If GetVariantArray(lpTarget \ 4, lpVariable) Then
            If IsArrayLocked(g_uMem.Pointers(lpVariable \ 4)) Then
                EraseArray = ucsErrArrayLocked
            ElseIf lpVariable \ 4 <> lpTarget \ 4 + LNG_VARIANT_DATA Then
                '--- the array of a variable that was passed
                EraseArray = EraseArray(ucsTypNone, lpVariable)
            Else
                '--- as in VB6 the Variant keeps its type
                ReleaseArray g_uMem.Pointers(lpVariable \ 4)
                g_uMem.Pointers(lpVariable \ 4) = 0
            End If
        End If
        Exit Function
    End If
    If IsArrayLocked(g_uMem.Pointers(lpVariable \ 4)) Then
        EraseArray = ucsErrArrayLocked
        Exit Function
    End If
    If IsSinkArray(eType) Then
        DisconnectElements lpVariable, LNG_MIN_LONG
    End If
    lpArray = g_uMem.Pointers(lpVariable \ 4)
    If lpArray = 0 Then
        Exit Function
    ElseIf (g_uMem.Ints(lpArray \ 2 + ucsArpFeatures) And FADF_FIXEDSIZE) = 0 Then
        g_uMem.Pointers(lpVariable \ 4) = 0
        ReleaseArray lpArray
        Exit Function
    End If
    eElement = GetElementType(lpArray)
    For lIdx = 0 To CountArrayElements(lpArray) - 1
        ReleaseMemory eElement, GetItemAddress(lpArray, lIdx), InRecord:=True
    Next
End Function

'--- takes the Variants in the lCount slots that end at lTop
Public Function CreateVariantArray(ByVal lCount As Long, ByVal lTop As LongPtr) As LongPtr
    Dim aBounds(0 To 1) As Long
    Dim eError          As UcsErrorEnum
    Dim lIdx            As Long

    aBounds(1) = lCount - 1
    If lCount = 0 Then
        '--- VB6 has an array from 0 To -1 here
        If pvAllocDescriptor(ucsTypVar, aBounds, 1, CreateVariantArray) = 0 Then
            g_uMem.Longs(CreateVariantArray \ 4 + ucsArpCount) = 0
            Call SafeArrayAllocData(CreateVariantArray)
        End If
        Exit Function
    End If
    eError = CreateArray(ucsTypVar, aBounds, 1, CreateVariantArray)
    If eError = ucsErrNone Then
        For lIdx = 0 To lCount - 1
            MoveVariant GetItemAddress(CreateVariantArray, lIdx) \ 4, lTop - (lCount - 1 - lIdx) * LNG_SLOT
        Next
    End If
End Function

'--- the bytes of a String
Public Function CreateByteArray(ByVal lpData As LongPtr, ByVal lSize As Long) As LongPtr
    Dim aBounds(0 To 1) As Long

    aBounds(1) = lSize - 1
    If pvAllocDescriptor(ucsTypByte, aBounds, 1, CreateByteArray) = 0 Then
        Call SafeArrayAllocData(CreateByteArray)
        If lSize > 0 Then
            Call CopyMemory(GetItemAddress(CreateByteArray, 0), lpData, lSize)
        End If
    End If
End Function