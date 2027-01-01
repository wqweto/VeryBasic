Attribute VB_Name = "mdInspect"
'=========================================================================
'
' VeryBasic
'
' What is inside a variable of the stopped program: the fields of UDTs and
' objects, the elements of arrays and collections
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

'--- IsInPlace is for an array inside a UDT, whose address is that of its data
Public Type UcsInspectItem
    Name                As String
    TypeName            As String
    Text                As String
    HasItems            As Boolean
    DataType            As UcsDataTypeEnum
    Address             As LongPtr
    IsInPlace           As Boolean
End Type

Public Type UcsInspectList
    Items()             As UcsInspectItem
    Count               As Long
    Total               As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_PAGE                  As Long = 100
Private Const LNG_FIRST_ADDRESS         As Long = 65536

Private m_aHeld()                   As Variant
Private m_lHeld                     As Long

'=========================================================================
' Functions
'=========================================================================

'--- before the program goes on
Public Sub ReleaseHeldItems()
    Erase m_aHeld
    m_lHeld = 0
End Sub

'--- takes a value and its type as an array in the Variant at lTop, and returns the address of the value and the type
Public Function HoldValue(ByVal lTop As LongPtr) As String
    m_lHeld = m_lHeld + 1
    ReDim Preserve m_aHeld(1 To m_lHeld) As Variant
    MoveVariant VarPtr(m_aHeld(m_lHeld)) \ 4, lTop
    g_uMem.Longs(lTop) = 0
    HoldValue = pvGetHeldAddress() & vbTab & m_aHeld(m_lHeld)(1)
End Function

'--- of the first element of the last array
Private Function pvGetHeldAddress() As LongPtr
    pvGetHeldAddress = g_uMem.Pointers(g_uMem.Pointers(VarPtr(m_aHeld(m_lHeld)) \ 4 + LNG_VARIANT_DATA) \ 4 + ucsArpData)
End Function

'--- lFirst is the number of the first item, counted from 0
Public Sub ListItems(uParent As UcsInspectItem, ByVal lFirst As Long, uList As UcsInspectList)
    Dim lpValue         As LongPtr
    Dim lpObject        As LongPtr

    uList.Count = 0
    uList.Total = 0
    ReDim uList.Items(1 To LNG_PAGE) As UcsInspectItem
    If Not HasValidMemory(uParent.DataType, uParent.Address, IsInPlace:=uParent.IsInPlace) Then
        Exit Sub
    End If
    pvEnterRecord uParent
    lpValue = pvFindContent(uParent, lpObject)
    If uParent.IsInPlace Then
        pvListFixedArray uParent, lFirst, uList
    ElseIf lpObject <> 0 Then
        pvListObject lpObject, lFirst, uList
    ElseIf GetTypeKind(g_aTypes, uParent.DataType) = ucsKndRecord Then
        pvListFields uParent.DataType, uParent.Address, 0, lFirst, uList
    ElseIf lpValue <> 0 Then
        pvListArray lpValue, lFirst, uList
    End If
End Sub

'--- fills in the text and whether there is something inside. Its name, type and address are known
Public Sub DescribeItem(uItem As UcsInspectItem)
    Dim lpValue         As LongPtr
    Dim lpObject        As LongPtr

    If LenB(uItem.TypeName) = 0 Then
        uItem.TypeName = FormatTypeName(g_aTypes, uItem.DataType)
    End If
    pvEnterRecord uItem
    If uItem.IsInPlace Then
        uItem.Text = FormatField(uItem.DataType, uItem.Address)
        uItem.HasItems = True
        Exit Sub
    End If
    uItem.Text = FormatMemory(uItem.DataType, uItem.Address)
    If Not HasValidMemory(uItem.DataType, uItem.Address) Then
        uItem.HasItems = False
        Exit Sub
    End If
    lpValue = pvFindContent(uItem, lpObject)
    If lpObject <> 0 Then
        uItem.HasItems = (pvCountItems(lpObject) > 0)
    ElseIf GetTypeKind(g_aTypes, uItem.DataType) = ucsKndRecord Then
        uItem.HasItems = True
    ElseIf lpValue <> 0 Then
        uItem.HasItems = (CountArrayElements(lpValue) > 0)
    End If
End Sub

'--- a UDT in a Variant is shown as a variable of its type
Private Sub pvEnterRecord(uItem As UcsInspectItem)
    Dim eType           As UcsDataTypeEnum
    Dim lpRecord        As LongPtr

    If uItem.DataType = ucsTypVar And Not uItem.IsInPlace Then
        If HasValidMemory(uItem.DataType, uItem.Address) Then
            If GetRecord(GetVariantTarget(uItem.Address) \ 4, eType, lpRecord) Then
                uItem.DataType = eType
                uItem.Address = lpRecord
            End If
        End If
    End If
End Sub

'--- a UDT can be at any address that the program has passed for it, and what is there can be of another type.
'--- Values inside a UDT and an array are checked on their own
Public Function HasValidMemory(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, Optional ByVal IsInPlace As Boolean) As Boolean
    Dim eSlot           As UcsDataTypeEnum
    Dim lSize           As Long
    Dim lpContent       As LongPtr

    If eType = ucsTypNone Then
        HasValidMemory = True
        Exit Function
    End If
    eSlot = GetSlotType(g_aTypes, eType)
    lSize = GetTypeSize(g_aTypes, eType)
    If IsInPlace Then
        HasValidMemory = pvIsReadable(lpValue, 1)
    ElseIf eSlot = ucsTypVar Then
        HasValidMemory = pvHasValidVariant(lpValue)
    ElseIf eSlot = ucsTypStr Or eSlot = ucsTypObj Or eSlot = ucsTypArr Then
        If ReadBytes(lpValue, VarPtr(lpContent), LenB(lpContent)) Then
            HasValidMemory = pvHasValidContent(eSlot, lpContent)
        End If
    Else
        HasValidMemory = pvIsReadable(lpValue, lSize)
    End If
End Function

Private Function pvIsReadable(ByVal lpValue As LongPtr, ByVal lSize As Long) As Boolean
    Dim bytFirst        As Byte

    If lpValue >= LNG_FIRST_ADDRESS And lSize > 0 Then
        If LenB(lpValue) > 4 Or lSize <= LNG_MAX_LONG - lpValue Then
            If ReadBytes(lpValue, VarPtr(bytFirst), 1) Then
                pvIsReadable = ReadBytes(lpValue + lSize - 1, VarPtr(bytFirst), 1)
            End If
        End If
    End If
End Function

'--- the string, object or array that a variable refers to
Private Function pvHasValidContent(ByVal eSlot As UcsDataTypeEnum, ByVal lpContent As LongPtr) As Boolean
    Const LNG_MAX_DIMS  As Long = 60
    Dim lSize           As Long
    Dim lpMethods       As LongPtr
    Dim aHead(0 To ucsArpData + 1) As Long
    Dim lpData          As LongPtr

    If lpContent = 0 Then
        pvHasValidContent = True
    ElseIf lpContent < LNG_FIRST_ADDRESS Then
        Exit Function
    ElseIf eSlot = ucsTypStr Then
        If ReadBytes(lpContent - LenB(lSize), VarPtr(lSize), LenB(lSize)) Then
            If lSize = 0 Then
                pvHasValidContent = True
            Else
                pvHasValidContent = pvIsReadable(lpContent, lSize)
            End If
        End If
    ElseIf eSlot = ucsTypObj Then
        If ReadBytes(lpContent, VarPtr(lpMethods), LenB(lpMethods)) Then
            If pvIsReadable(lpMethods, LenB(lpMethods)) Then
                If ReadBytes(lpMethods, VarPtr(lpMethods), LenB(lpMethods)) Then
                    pvHasValidContent = pvIsReadable(lpMethods, 1)
                End If
            End If
        End If
    ElseIf ReadBytes(lpContent, VarPtr(aHead(0)), (UBound(aHead) + 1) * LenB(aHead(0))) Then
        lSize = aHead(0) And &HFFFF&
        If lSize > 0 And lSize <= LNG_MAX_DIMS Then
            lpData = g_uMem.Pointers(VarPtr(aHead(0)) \ 4 + ucsArpData)
            pvHasValidContent = (lpData = 0 Or pvIsReadable(lpData, 1))
        End If
    End If
End Function

Private Function pvHasValidVariant(ByVal lpValue As LongPtr) As Boolean
    Const VT_BSTR                           As Long = 8
    Const VT_DISPATCH                       As Long = 9
    Const VT_VARIANT                        As Long = 12
    Const VT_UNKNOWN                        As Long = 13
    Const VT_UINT                           As Long = 23
    Const VT_RECORD                         As Long = 36
    Const VT_ARRAY                          As Long = &H2000
    Const VT_BYREF                          As Long = &H4000
    Dim aValue(0 To 3)  As Long
    Dim lSize           As Long
    Dim lKind           As Long
    Dim lpContent       As LongPtr

    lSize = (UBound(aValue) + 1) * LenB(aValue(0))
    If Not ReadBytes(lpValue, VarPtr(aValue(0)), lSize) Then
        Exit Function
    End If
    If (aValue(0) And &HFFFF&) = (VT_VARIANT Or VT_BYREF) Then
        If Not ReadBytes(g_uMem.Pointers(VarPtr(aValue(0)) \ 4 + LNG_VARIANT_DATA), VarPtr(aValue(0)), lSize) Then
            Exit Function
        End If
    End If
    lKind = aValue(0) And &HFFFF&
    lpContent = g_uMem.Pointers(VarPtr(aValue(0)) \ 4 + LNG_VARIANT_DATA)
    If (lKind And VT_BYREF) <> 0 Then
        If Not ReadBytes(lpContent, VarPtr(lpContent), LenB(lpContent)) Then
            Exit Function
        End If
        lKind = lKind And Not VT_BYREF
    End If
    Select Case lKind
    Case VT_BSTR
        pvHasValidVariant = pvHasValidContent(ucsTypStr, lpContent)
    Case VT_DISPATCH, VT_UNKNOWN
        pvHasValidVariant = pvHasValidContent(ucsTypObj, lpContent)
    Case VT_ARRAY To VT_ARRAY + VT_UINT
        pvHasValidVariant = pvHasValidContent(ucsTypArr, lpContent)
    Case VT_RECORD
        pvHasValidVariant = pvIsReadable(lpContent, 1)
    Case 0 To VT_UINT
        pvHasValidVariant = True
    End Select
End Function

'--- returns the array or lpObject, 0 for other values
Private Function pvFindContent(uItem As UcsInspectItem, lpObject As LongPtr) As LongPtr
    Dim lTop            As LongPtr
    Dim lpVariable      As LongPtr

    lpObject = 0
    If uItem.IsInPlace Then
        Exit Function
    End If
    If uItem.DataType = ucsTypVar Then
        lTop = GetVariantTarget(uItem.Address) \ 4
        If GetVariantArray(lTop, lpVariable) Then
            pvFindContent = g_uMem.Pointers(lpVariable \ 4)
        Else
            lpObject = GetVariantObject(lTop)
        End If
    ElseIf uItem.DataType <> ucsTypNone Then
        Select Case GetSlotType(g_aTypes, uItem.DataType)
        Case ucsTypObj
            lpObject = g_uMem.Pointers(uItem.Address \ 4)
        Case ucsTypArr
            pvFindContent = g_uMem.Pointers(uItem.Address \ 4)
        End Select
    End If
End Function

Private Function pvCountItems(ByVal lpObject As LongPtr) As Long
    Dim oObject         As Object

    lpObject = GetViewObject(lpObject)
    If IsOwnObject(lpObject) Then
        pvCountItems = g_aTypes(GetObjectType(lpObject)).FieldCount
    Else
        Set oObject = GetObjectAt(lpObject)
        If TypeOf oObject Is Collection Then
            pvCountItems = oObject.Count
        End If
    End If
End Function

Private Sub pvListObject(ByVal lpObject As LongPtr, ByVal lFirst As Long, uList As UcsInspectList)
    Dim cItems          As Collection
    Dim uItem           As UcsInspectItem
    Dim lIdx            As Long

    lpObject = GetViewObject(lpObject)
    If IsOwnObject(lpObject) Then
        pvListFields GetObjectType(lpObject), 0, lpObject, lFirst, uList
    ElseIf pvCountItems(lpObject) > 0 Then
        Set cItems = GetObjectAt(lpObject)
        uList.Total = cItems.Count
        For lIdx = lFirst + 1 To cItems.Count
            If uList.Count = LNG_PAGE Then
                Exit For
            End If
            uItem.Name = "(" & lIdx & ")"
            uItem.DataType = ucsTypVar
            uItem.Address = pvHoldItem(cItems, lIdx)
            pvAddItem uList, uItem
        Next
    End If
End Sub

'--- the address stays valid when more items are added, because each one has an array of its own
Private Function pvHoldItem(cItems As Collection, ByVal lIndex As Long) As LongPtr
    Dim aHolder(0 To 0) As Variant

    If IsObject(cItems.Item(lIndex)) Then
        Set aHolder(0) = cItems.Item(lIndex)
    Else
        aHolder(0) = cItems.Item(lIndex)
    End If
    m_lHeld = m_lHeld + 1
    ReDim Preserve m_aHeld(1 To m_lHeld) As Variant
    m_aHeld(m_lHeld) = aHolder
    pvHoldItem = pvGetHeldAddress()
End Function

'--- of the UDT at lpValue or of lpObject
Private Sub pvListFields(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, ByVal lpObject As LongPtr, ByVal lFirst As Long, uList As UcsInspectList)
    Dim lIdx            As Long
    Dim uItem           As UcsInspectItem

    uList.Total = 0
    For lIdx = 1 To g_aTypes(eType).FieldCount
        If LenB(g_aTypes(eType).Fields(lIdx).Name) <> 0 Then
            uList.Total = uList.Total + 1
            If uList.Total > lFirst And uList.Count < LNG_PAGE Then
                uItem.Name = g_aTypes(eType).Fields(lIdx).Name
                uItem.DataType = g_aTypes(eType).Fields(lIdx).DataType
                If lpObject <> 0 Then
                    uItem.Address = GetFieldAddress(lpObject, eType, lIdx)
                Else
                    uItem.Address = lpValue + g_aTypes(eType).Fields(lIdx).Offset
                    uItem.IsInPlace = pvIsFixedArray(uItem.DataType)
                End If
                pvAddItem uList, uItem
            End If
        End If
    Next
End Sub

Private Function pvIsFixedArray(ByVal eType As UcsDataTypeEnum) As Boolean
    If GetTypeKind(g_aTypes, eType) = ucsKndArray Then
        pvIsFixedArray = (g_aTypes(eType).DimCount > 0)
    End If
End Function

Private Sub pvListArray(ByVal lpArray As LongPtr, ByVal lFirst As Long, uList As UcsInspectList)
    Dim aBounds()       As Long
    Dim lIdx            As Long
    Dim uItem           As UcsInspectItem

    GetArrayBounds lpArray, aBounds
    uList.Total = CountArrayElements(lpArray)
    uItem.DataType = GetElementType(lpArray)
    For lIdx = lFirst To uList.Total - 1
        If uList.Count = LNG_PAGE Then
            Exit For
        End If
        uItem.Name = pvFormatIndex(aBounds, (UBound(aBounds) + 1) \ 2, lIdx)
        uItem.Address = GetItemAddress(lpArray, lIdx)
        pvAddItem uList, uItem
    Next
End Sub

Private Sub pvListFixedArray(uParent As UcsInspectItem, ByVal lFirst As Long, uList As UcsInspectList)
    Dim lIdx            As Long
    Dim uItem           As UcsInspectItem

    With g_aTypes(uParent.DataType)
        uList.Total = CountElements(g_aTypes, uParent.DataType)
        uItem.DataType = .ElementType
        For lIdx = lFirst To uList.Total - 1
            If uList.Count = LNG_PAGE Then
                Exit For
            End If
            uItem.Name = pvFormatIndex(.Bounds, .DimCount, lIdx)
            uItem.Address = uParent.Address + lIdx * GetTypeSize(g_aTypes, .ElementType)
            pvAddItem uList, uItem
        Next
    End With
End Sub

'--- the first index changes fastest
Private Function pvFormatIndex(aBounds() As Long, ByVal lDims As Long, ByVal lOffset As Long) As String
    Dim lIdx            As Long
    Dim lSize           As Long

    For lIdx = 0 To lDims - 1
        lSize = aBounds(2 * lIdx + 1) - aBounds(2 * lIdx) + 1
        pvFormatIndex = pvFormatIndex & IIf(lIdx > 0, ", ", vbNullString) & aBounds(2 * lIdx) + lOffset Mod lSize
        lOffset = lOffset \ lSize
    Next
    pvFormatIndex = "(" & pvFormatIndex & ")"
End Function

Private Sub pvAddItem(uList As UcsInspectList, uItem As UcsInspectItem)
    uItem.TypeName = vbNullString
    uItem.HasItems = False
    DescribeItem uItem
    uList.Count = uList.Count + 1
    uList.Items(uList.Count) = uItem
End Sub
