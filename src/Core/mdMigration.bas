Attribute VB_Name = "mdMigration"
'=========================================================================
'
' VeryBasic
'
' Moves values to their new types after an edit of a running program. What
' referred to the old place is led to the new one
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_SLOT                  As Long = LNG_SLOT_SIZE \ 4

Private m_aForwards()               As UcsForwardType
Private m_lForwards                 As Long
Private m_lCopies                   As Long
Private m_lLost                     As Long

'--- where values have moved. IsKept is for variables whose old place is not used again, IsCopy for a reference
'--- to a variable that has not moved yet, which takes the value back when it does
Private Type UcsForwardType
    OldStart            As LongPtr
    OldSize             As Long
    OldType             As UcsDataTypeEnum
    NewStart            As LongPtr
    NewSize             As Long
    NewType             As UcsDataTypeEnum
    Count               As Long
    IsKept              As Boolean
    IsCopy              As Boolean
End Type

'=========================================================================
' Functions
'=========================================================================

Public Sub InitMigration()
    ReDim m_aForwards(1 To 16) As UcsForwardType
    m_lForwards = 0
    m_lCopies = 0
End Sub

Public Sub KeepForwards()
    Dim lIdx            As Long

    For lIdx = 1 To m_lForwards
        m_aForwards(lIdx).IsKept = Not m_aForwards(lIdx).IsCopy
    Next
End Sub

'--- forgets the places in a call that has moved, because its memory is used again
Public Sub DropForwards()
    Dim lIdx            As Long
    Dim lCount          As Long

    For lIdx = 1 To m_lForwards
        If m_aForwards(lIdx).IsKept Or m_aForwards(lIdx).IsCopy Then
            lCount = lCount + 1
            m_aForwards(lCount) = m_aForwards(lIdx)
        End If
    Next
    m_lForwards = lCount
End Sub

'--- the new address for a reference and the type of what is there, False if nothing has moved
Public Function ForwardAddress(lpValue As LongPtr, eType As UcsDataTypeEnum) As Boolean
    Dim lIdx            As Long
    Dim lItem           As Long
    Dim lOffset         As Long
    Dim eNewType        As UcsDataTypeEnum

    For lIdx = m_lForwards To 1 Step -1
        With m_aForwards(lIdx)
            If lpValue >= .OldStart And lpValue < .OldStart + .OldSize * .Count And (Not .IsCopy Or (lpValue = .OldStart And eType = .OldType)) Then
                lItem = CLng((lpValue - .OldStart) \ .OldSize)
                lOffset = pvMapOffset(.OldType, .NewType, CLng((lpValue - .OldStart) Mod .OldSize), eType, eNewType)
                If lOffset >= 0 Then
                    lpValue = .NewStart + lItem * .NewSize + lOffset
                    eType = eNewType
                Else
                    '--- the field is gone, but code that is still running can use it
                    lpValue = AllocMemory(GetTypeSize(g_aTypes, eType) + LNG_SLOT_SIZE)
                End If
                ForwardAddress = True
                Exit Function
            End If
        End With
    Next
End Function

'--- the place of a part of a value in the new type, -1 if it is no longer there
Private Function pvMapOffset(ByVal eOld As UcsDataTypeEnum, ByVal eNew As UcsDataTypeEnum, ByVal lOffset As Long, ByVal eTarget As UcsDataTypeEnum, eNewType As UcsDataTypeEnum) As Long
    Dim lOld            As Long
    Dim lNew            As Long
    Dim lInner          As Long

    pvMapOffset = -1
    If eOld = eNew Then
        pvMapOffset = lOffset
        eNewType = eTarget
    ElseIf eOld = eTarget And lOffset = 0 Then
        pvMapOffset = 0
        eNewType = eNew
    ElseIf GetTypeKind(g_aTypes, eOld) = ucsKndRecord And GetTypeKind(g_aTypes, eNew) = ucsKndRecord Then
        For lOld = g_aTypes(eOld).FieldCount To 1 Step -1
            If g_aTypes(eOld).Fields(lOld).Offset <= lOffset Then
                lNew = pvFindField(eNew, g_aTypes(eOld).Fields(lOld).Name)
                If lNew <> 0 Then
                    lInner = pvMapOffset(g_aTypes(eOld).Fields(lOld).DataType, g_aTypes(eNew).Fields(lNew).DataType, lOffset - g_aTypes(eOld).Fields(lOld).Offset, eTarget, eNewType)
                    If lInner >= 0 Then
                        pvMapOffset = g_aTypes(eNew).Fields(lNew).Offset + lInner
                    End If
                End If
                Exit For
            End If
        Next
    End If
End Function

'--- for a reference to a variable of the old type. Until the variable moves too, it refers to a copy
Public Function ForwardReference(ByVal lpOld As LongPtr, ByVal eOld As UcsDataTypeEnum, ByVal eNew As UcsDataTypeEnum) As LongPtr
    Dim eType           As UcsDataTypeEnum
    Dim lpNew           As LongPtr

    lpNew = lpOld
    eType = eOld
    If ForwardAddress(lpNew, eType) And eType = eNew Then
        ForwardReference = lpNew
        Exit Function
    End If
    If GetSlotType(g_aTypes, eNew) = ucsTypRec Then
        lpNew = AllocValue(eNew)
    Else
        lpNew = AllocMemory(LNG_SLOT_SIZE)
        PrepareMemory eNew, lpNew
    End If
    ConvertVariable eOld, lpOld, eNew, lpNew
    pvAddForward eOld, lpOld, eNew, lpNew, 1, IsCopy:=True
    ForwardReference = lpNew
End Function

Private Sub pvAddForward(ByVal eOld As UcsDataTypeEnum, ByVal lpOld As LongPtr, ByVal eNew As UcsDataTypeEnum, ByVal lpNew As LongPtr, ByVal lCount As Long, Optional ByVal IsCopy As Boolean)
    If m_lForwards = UBound(m_aForwards) Then
        ReDim Preserve m_aForwards(1 To 2 * m_lForwards) As UcsForwardType
    End If
    m_lForwards = m_lForwards + 1
    With m_aForwards(m_lForwards)
        .OldStart = lpOld
        .OldSize = pvGetItemSize(eOld)
        .OldType = eOld
        .NewStart = lpNew
        .NewSize = pvGetItemSize(eNew)
        .NewType = eNew
        .Count = lCount
        .IsKept = False
        .IsCopy = IsCopy
    End With
    If IsCopy Then
        m_lCopies = m_lCopies + 1
    End If
End Sub

'--- outside a UDT an array is only its address
Private Function pvGetItemSize(ByVal eType As UcsDataTypeEnum) As Long
    pvGetItemSize = GetPointerSize()
    If GetSlotType(g_aTypes, eType) <> ucsTypArr Then
        pvGetItemSize = GetTypeSize(g_aTypes, eType)
    End If
End Function

'--- a copy that was made for a reference has the latest value
Private Function pvTakeCopy(ByVal eOld As UcsDataTypeEnum, ByVal lpOld As LongPtr, ByVal eNew As UcsDataTypeEnum, ByVal lpNew As LongPtr) As Boolean
    Dim lIdx            As Long

    If m_lCopies = 0 Then
        Exit Function
    End If
    For lIdx = m_lForwards To 1 Step -1
        If m_aForwards(lIdx).IsCopy And m_aForwards(lIdx).OldStart = lpOld And m_aForwards(lIdx).OldType = eOld And m_aForwards(lIdx).NewType = eNew Then
            m_aForwards(lIdx).IsCopy = False
            m_lCopies = m_lCopies - 1
            ConvertVariable eNew, m_aForwards(lIdx).NewStart, eNew, lpNew
            ReleaseMemory eNew, m_aForwards(lIdx).NewStart
            m_aForwards(lIdx) = m_aForwards(m_lForwards)
            m_lForwards = m_lForwards - 1
            pvTakeCopy = True
            Exit Function
        End If
    Next
End Function

'--- copies a value as far as it fits in the new type. The new variable is prepared and empty. Original is the
'--- address by which others know the old one
Public Sub ConvertVariable(ByVal eOld As UcsDataTypeEnum, ByVal lpOld As LongPtr, ByVal eNew As UcsDataTypeEnum, ByVal lpNew As LongPtr, Optional ByVal InRecord As Boolean, Optional ByVal Original As LongPtr)
    Dim eOldKind        As UcsTypeKindEnum
    Dim eNewKind        As UcsTypeKindEnum
    Dim lIdx            As Long
    Dim lField          As Long

    If Original = 0 Then
        Original = lpOld
    End If
    If pvTakeCopy(eOld, Original, eNew, lpNew) Then
        Exit Sub
    End If
    eOldKind = GetTypeKind(g_aTypes, eOld)
    eNewKind = GetTypeKind(g_aTypes, eNew)
    If eOldKind = ucsKndArray And eNewKind = ucsKndArray Then
        pvConvertArray eOld, lpOld, eNew, lpNew, InRecord
    ElseIf eOldKind = ucsKndRecord And eNewKind = ucsKndRecord Then
        If eOld = eNew Then
            CopyItem eOld, lpOld, lpNew
        Else
            For lIdx = 1 To g_aTypes(eNew).FieldCount
                lField = pvFindField(eOld, g_aTypes(eNew).Fields(lIdx).Name)
                If lField <> 0 Then
                    ConvertVariable g_aTypes(eOld).Fields(lField).DataType, lpOld + g_aTypes(eOld).Fields(lField).Offset, g_aTypes(eNew).Fields(lIdx).DataType, lpNew + g_aTypes(eNew).Fields(lIdx).Offset, InRecord:=True
                End If
            Next
        End If
        If Not InRecord Then
            pvAddForward eOld, Original, eNew, lpNew, 1
        End If
    ElseIf eOldKind <> ucsKndRecord And eNewKind <> ucsKndRecord Then
        pvConvertSimple eOld, lpOld, eNew, lpNew, InRecord
    Else
        m_lLost = m_lLost + 1
    End If
End Sub

'--- how many values could not be converted since the last call
Public Function TakeLostCount() As Long
    TakeLostCount = m_lLost
    m_lLost = 0
End Function

Private Function pvFindField(ByVal eType As UcsDataTypeEnum, sName As String) As Long
    Dim lIdx            As Long

    For lIdx = 1 To g_aTypes(eType).FieldCount
        If StrComp(g_aTypes(eType).Fields(lIdx).Name, sName, vbTextCompare) = 0 Then
            pvFindField = lIdx
            Exit For
        End If
    Next
End Function

Private Sub pvConvertSimple(ByVal eOld As UcsDataTypeEnum, ByVal lpOld As LongPtr, ByVal eNew As UcsDataTypeEnum, ByVal lpNew As LongPtr, ByVal bInRecord As Boolean)
    Dim aSlots(0 To 2 * LNG_SLOT - 1) As Long
    Dim lTop            As LongPtr
    Dim lpArray         As LongPtr

    '--- values are converted at the start of a whole slot
    lTop = ((VarPtr(aSlots(0)) + LNG_SLOT_SIZE - 1) \ LNG_SLOT_SIZE) * LNG_SLOT
    If GetTypeKind(g_aTypes, eOld) = ucsKndFixedString Then
        g_uMem.Strings(lTop) = GetFixedString(eOld, lpOld)
        eOld = ucsTypStr
    ElseIf GetTypeKind(g_aTypes, eOld) = ucsKndArray And bInRecord And NeedsMemory(eOld) Then
        lpArray = CreateArrayView(eOld, lpOld)
        LoadValue eOld, VarPtr(lpArray), lTop
        ReleaseArray lpArray
    Else
        LoadValue eOld, lpOld, lTop
    End If
    If GetTypeKind(g_aTypes, eNew) = ucsKndFixedString Then
        pvConvertSlot eOld, ucsTypStr, lTop
        SetFixedString eNew, lpNew, g_uMem.Strings(lTop)
        g_uMem.Strings(lTop) = vbNullString
    ElseIf GetTypeKind(g_aTypes, eNew) = ucsKndArray Then
        ReleaseValue eOld, lTop
    Else
        pvConvertSlot eOld, eNew, lTop
        StoreValue eNew, lpNew, lTop
    End If
End Sub

'--- for values that fit in a slot. What cannot be converted becomes empty
Private Sub pvConvertSlot(ByVal eOld As UcsDataTypeEnum, ByVal eNew As UcsDataTypeEnum, ByVal lTop As LongPtr)
    Dim bHasValue       As Boolean
    Dim bFailed         As Boolean
    Dim lIdx            As Long

    bHasValue = (g_uMem.Longs(lTop) <> 0 Or g_uMem.Longs(lTop + 1) <> 0)
    If eOld = eNew Then
        Exit Sub
    ElseIf GetSlotType(g_aTypes, eOld) = ucsTypObj And GetSlotType(g_aTypes, eNew) = ucsTypObj Then
        If g_uMem.Pointers(lTop) <> 0 Then
            bFailed = (CastObject(eNew, lTop) <> ucsErrNone)
        End If
    ElseIf eNew = ucsTypVar Then
        ConvertToVariant eOld, lTop
    ElseIf (GetSlotType(g_aTypes, eOld) = ucsTypObj Or GetSlotType(g_aTypes, eNew) = ucsTypObj) And eOld <> ucsTypVar Then
        bFailed = True
    ElseIf GetSlotType(g_aTypes, eOld) = ucsTypArr Or eNew >= LNG_TYPE_FIRST Then
        bFailed = True
    ElseIf ConvertSlot(eOld, eNew, lTop) <> ucsErrNone Then
        bFailed = True
    End If
    If bFailed Then
        If bHasValue Then
            m_lLost = m_lLost + 1
        End If
        ReleaseValue eOld, lTop
        For lIdx = 0 To LNG_SLOT - 1
            g_uMem.Longs(lTop + lIdx) = 0
        Next
    End If
End Sub

'--- elements with the same indexes keep their values
Private Sub pvConvertArray(ByVal eOld As UcsDataTypeEnum, ByVal lpOld As LongPtr, ByVal eNew As UcsDataTypeEnum, ByVal lpNew As LongPtr, ByVal bInRecord As Boolean)
    Dim lpOldArray      As LongPtr
    Dim lpNewArray      As LongPtr
    Dim aOld()          As Long
    Dim aNew()          As Long
    Dim eOldElement     As UcsDataTypeEnum
    Dim eNewElement     As UcsDataTypeEnum
    Dim lDims           As Long
    Dim lIdx            As Long
    Dim lItem           As Long

    eOldElement = g_aTypes(eOld).ElementType
    eNewElement = g_aTypes(eNew).ElementType
    lpOldArray = pvGetArray(eOld, lpOld, bInRecord)
    lpNewArray = pvGetArray(eNew, lpNew, bInRecord)
    If lpOldArray <> 0 Then
        lDims = g_uMem.Ints(lpOldArray \ 2)
        GetArrayBounds lpOldArray, aOld
        If g_aTypes(eNew).DimCount = 0 Then
            If CreateArray(eNewElement, aOld, lDims, lpNewArray) = ucsErrNone Then
                g_uMem.Pointers(lpNew \ 4) = lpNewArray
            End If
        End If
    End If
    If lpOldArray <> 0 And lpNewArray <> 0 Then
        If g_uMem.Ints(lpNewArray \ 2) = lDims Then
            GetArrayBounds lpNewArray, aNew
            For lIdx = 0 To CountArrayElements(lpNewArray) - 1
                lItem = pvMapElement(aNew, aOld, lDims, lIdx)
                If lItem >= 0 Then
                    ConvertVariable eOldElement, GetItemAddress(lpOldArray, lItem), eNewElement, GetItemAddress(lpNewArray, lIdx), InRecord:=True
                End If
            Next
            If lDims = 1 And aOld(0) = aNew(0) Then
                pvAddForward eOldElement, GetItemAddress(lpOldArray, 0), eNewElement, GetItemAddress(lpNewArray, 0), CountArrayElements(lpNewArray)
                If CountArrayElements(lpOldArray) < m_aForwards(m_lForwards).Count Then
                    m_aForwards(m_lForwards).Count = CountArrayElements(lpOldArray)
                End If
            End If
        End If
    End If
    If bInRecord And NeedsMemory(eOld) Then
        ReleaseArray lpOldArray
    End If
    If bInRecord And NeedsMemory(eNew) Then
        ReleaseArray lpNewArray
    End If
End Sub

Private Function pvGetArray(ByVal eType As UcsDataTypeEnum, ByVal lpVariable As LongPtr, ByVal bInRecord As Boolean) As LongPtr
    If bInRecord And NeedsMemory(eType) Then
        pvGetArray = CreateArrayView(eType, lpVariable)
    Else
        pvGetArray = g_uMem.Pointers(lpVariable \ 4)
    End If
End Function

'--- the number of an element in the old array, -1 if it had none with these indexes
Private Function pvMapElement(aNew() As Long, aOld() As Long, ByVal lDims As Long, ByVal lItem As Long) As Long
    Dim lStep           As Long
    Dim lIdx            As Long
    Dim lIndex          As Long

    lStep = 1
    For lIdx = 0 To lDims - 1
        lIndex = aNew(2 * lIdx) + lItem Mod (aNew(2 * lIdx + 1) - aNew(2 * lIdx) + 1)
        lItem = lItem \ (aNew(2 * lIdx + 1) - aNew(2 * lIdx) + 1)
        If lIndex < aOld(2 * lIdx) Or lIndex > aOld(2 * lIdx + 1) Then
            pvMapElement = -1
            Exit Function
        End If
        pvMapElement = pvMapElement + (lIndex - aOld(2 * lIdx)) * lStep
        lStep = lStep * (aOld(2 * lIdx + 1) - aOld(2 * lIdx) + 1)
    Next
End Function

'--- the same for a slot of the stack, where UDTs and arrays are only an address. Original is where it was before
Public Sub ConvertOwnedSlot(ByVal eOld As UcsDataTypeEnum, ByVal eNew As UcsDataTypeEnum, ByVal lTop As LongPtr, Optional ByVal Original As LongPtr)
    Dim aSlots(0 To LNG_SLOT - 1) As Long
    Dim lOld            As LongPtr
    Dim lpOld           As LongPtr
    Dim lpNew           As LongPtr

    If eOld = eNew Then
        Exit Sub
    ElseIf eOld < LNG_TYPE_FIRST And eNew < LNG_TYPE_FIRST Then
        pvConvertSlot eOld, eNew, lTop
        Exit Sub
    End If
    '--- moves the old value aside and prepares the new one
    lOld = VarPtr(aSlots(0)) \ 4
    MoveVariant lOld, lTop
    g_uMem.Longs(lTop) = 0
    g_uMem.Longs(lTop + 1) = 0
    g_uMem.Pointers(lTop + LNG_VARIANT_DATA) = 0
    If NeedsMemory(eNew) Then
        g_uMem.Pointers(lTop) = AllocValue(eNew)
    End If
    lpOld = lOld * 4
    If GetSlotType(g_aTypes, eOld) = ucsTypRec Then
        lpOld = g_uMem.Pointers(lOld)
        Original = lpOld
    End If
    lpNew = lTop * 4
    If GetSlotType(g_aTypes, eNew) = ucsTypRec Then
        lpNew = g_uMem.Pointers(lTop)
    End If
    ConvertVariable eOld, lpOld, eNew, lpNew, Original:=Original
    ReleaseValue eOld, lOld
End Sub
