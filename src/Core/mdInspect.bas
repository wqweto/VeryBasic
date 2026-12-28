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

'--- copies of the items of collections. They are kept while the program is stopped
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

'--- lFirst is the number of the first item, counted from 0
Public Sub ListItems(uParent As UcsInspectItem, ByVal lFirst As Long, uList As UcsInspectList)
    Dim lpValue         As LongPtr
    Dim lpObject        As LongPtr

    uList.Count = 0
    uList.Total = 0
    ReDim uList.Items(1 To LNG_PAGE) As UcsInspectItem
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
    If uItem.IsInPlace Then
        uItem.Text = FormatField(uItem.DataType, uItem.Address)
        uItem.HasItems = True
        Exit Sub
    End If
    uItem.Text = FormatMemory(uItem.DataType, uItem.Address)
    lpValue = pvFindContent(uItem, lpObject)
    If lpObject <> 0 Then
        uItem.HasItems = (pvCountItems(lpObject) > 0)
    ElseIf GetTypeKind(g_aTypes, uItem.DataType) = ucsKndRecord Then
        uItem.HasItems = True
    ElseIf lpValue <> 0 Then
        uItem.HasItems = (CountArrayElements(lpValue) > 0)
    End If
End Sub

'--- returns the array or lpObject, 0 for other values
Private Function pvFindContent(uItem As UcsInspectItem, lpObject As LongPtr) As LongPtr
    Dim lTop            As Long
    Dim lpVariable      As LongPtr

    lpObject = 0
    If uItem.IsInPlace Then
        Exit Function
    End If
    If uItem.DataType = ucsTypVar Then
        lTop = GetVariantTarget(uItem.Address) \ 4
        If GetVariantArray(lTop, lpVariable) Then
            pvFindContent = g_uMem.Longs(lpVariable \ 4)
        Else
            lpObject = GetVariantObject(lTop)
        End If
    ElseIf uItem.DataType <> ucsTypNone Then
        Select Case GetSlotType(g_aTypes, uItem.DataType)
        Case ucsTypObj
            lpObject = g_uMem.Longs(uItem.Address \ 4)
        Case ucsTypArr
            pvFindContent = g_uMem.Longs(uItem.Address \ 4)
        End Select
    End If
End Function

Private Function pvCountItems(ByVal lpObject As LongPtr) As Long
    Dim oObject         As Object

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
    pvHoldItem = g_uMem.Longs(g_uMem.Longs(VarPtr(m_aHeld(m_lHeld)) \ 4 + LNG_VARIANT_DATA) \ 4 + ucsArpData)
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
