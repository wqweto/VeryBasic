Attribute VB_Name = "mdVariants"
'=========================================================================
'
' VeryBasic
'
' Values of type Variant. A slot has the layout of a Variant, and operators
' are calculated by VB6 itself, so the rules for mixed types are the same
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- for Variant types
Private Const VT_EMPTY                      As Long = 0
Private Const VT_NULL                       As Long = 1
Private Const VT_I2                         As Long = 2
Private Const VT_I4                         As Long = 3
Private Const VT_R4                         As Long = 4
Private Const VT_R8                         As Long = 5
Private Const VT_CY                         As Long = 6
Private Const VT_DATE                       As Long = 7
Private Const VT_BSTR                       As Long = 8
Private Const VT_DISPATCH                   As Long = 9
Private Const VT_ERROR                      As Long = 10
Private Const VT_BOOL                       As Long = 11
Private Const VT_VARIANT                    As Long = 12
Private Const VT_UNKNOWN                    As Long = 13
Private Const VT_DECIMAL                    As Long = 14
Private Const VT_I1                         As Long = 16
Private Const VT_UI1                        As Long = 17
Private Const VT_UI2                        As Long = 18
Private Const VT_UI4                        As Long = 19
Private Const VT_I8                         As Long = 20
Private Const VT_UI8                        As Long = 21
Private Const VT_INT                        As Long = 22
Private Const VT_UINT                       As Long = 23
Private Const VT_ARRAY                      As Long = &H2000
Private Const VT_BYREF                      As Long = &H4000
Private Const VT_HARDTYPE                   As Integer = &H8000
'--- for VarCmp
Private Const VARCMP_LT                     As Long = 0
Private Const VARCMP_EQ                     As Long = 1
Private Const VARCMP_GT                     As Long = 2
Private Const LOCALE_USER_DEFAULT           As Long = &H400
Private Const NORM_IGNORECASE               As Long = 1
'--- HRESULT
Private Const DISP_E_PARAMNOTFOUND          As Long = &H80020004
Private Const DISP_E_OVERFLOW               As Long = &H8002000A

Private Declare Function VarCmp Lib "oleaut32" (ByVal pvarLeft As LongPtr, ByVal pvarRight As LongPtr, ByVal lcid As Long, ByVal dwFlags As Long) As Long
Private Declare Function VariantChangeType Lib "oleaut32" (ByVal pvargDest As LongPtr, ByVal pvarSrc As LongPtr, ByVal wFlags As Integer, ByVal vt As Integer) As Long
Private Declare Function VariantClear Lib "oleaut32" (ByVal pvarg As LongPtr) As Long
Private Declare Function VariantCopy Lib "oleaut32" (ByVal pvargDest As LongPtr, ByVal pvargSrc As LongPtr) As Long
Private Declare Function VariantCopyInd Lib "oleaut32" (ByVal pvargDest As LongPtr, ByVal pvargSrc As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_SLOT                  As Long = LNG_SLOT_SIZE \ 4

'=========================================================================
' Functions
'=========================================================================

'--- positions are addresses divided by 4, as everywhere in the VM

Public Sub ReleaseVariant(ByVal lTop As LongPtr)
    If g_uMem.Ints(lTop * 2) >= VT_BSTR Then
        If pvIsLocked(lTop) Then
            '--- the lock releases it
            ReleaseArray g_uMem.Pointers(lTop + LNG_VARIANT_DATA)
        Else
            Call VariantClear(lTop * 4)
        End If
    End If
    g_uMem.Longs(lTop) = VT_EMPTY
End Sub

'--- the slot is free, whatever it holds is not released. A Variant that refers to a variable gives its value
Public Sub LoadVariant(ByVal lTop As LongPtr, ByVal lpValue As LongPtr)
    Dim lpSource        As LongPtr
    Dim lKind           As Long
    Dim bNullText       As Boolean

    lpSource = GetVariantTarget(lpValue)
    lKind = g_uMem.Ints(lpSource \ 2)
    If lKind = VT_BSTR Then
        bNullText = (g_uMem.Pointers(lpSource \ 4 + LNG_VARIANT_DATA) = 0)
    ElseIf lKind = (VT_BSTR Or VT_BYREF) Then
        bNullText = (g_uMem.Pointers(g_uMem.Pointers(lpSource \ 4 + LNG_VARIANT_DATA) \ 4) = 0)
    End If
    g_uMem.Longs(lTop) = VT_EMPTY
    If bNullText Then
        '--- Windows would make an empty text of vbNullString
        g_uMem.Longs(lTop) = VT_BSTR
        g_uMem.Longs(lTop + 1) = 0
        g_uMem.Pointers(lTop + LNG_VARIANT_DATA) = 0
        g_uMem.Pointers(lTop + LNG_VARIANT_HIGH) = 0
    ElseIf (lKind And VT_BYREF) <> 0 Then
        Call VariantCopyInd(lTop * 4, lpSource)
    Else
        Call VariantCopy(lTop * 4, lpSource)
    End If
End Sub

'--- it has an array that cannot change now
Private Function pvIsLocked(ByVal lTop As LongPtr) As Boolean
    If (g_uMem.Ints(lTop * 2) And (VT_ARRAY Or VT_BYREF)) = VT_ARRAY Then
        pvIsLocked = IsArrayLocked(g_uMem.Pointers(lTop + LNG_VARIANT_DATA))
    End If
End Function

'--- moves the value. An error is possible only when the variable behind the Variant has another type or a locked array
Public Function StoreVariant(ByVal lpValue As LongPtr, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lTarget         As LongPtr
    Dim lKind           As Long
    Dim eType           As UcsDataTypeEnum

    lTarget = lpValue \ 4
    lKind = g_uMem.Ints(lpValue \ 2)
    If (lKind And (VT_ARRAY Or VT_BYREF)) = (VT_ARRAY Or VT_BYREF) Then
        StoreVariant = pvStoreArray(lKind And Not VT_BYREF, g_uMem.Pointers(lTarget + LNG_VARIANT_DATA), lTop)
        Exit Function
    ElseIf (lKind And VT_BYREF) <> 0 And Not pvIsWholeKind(lKind And Not VT_BYREF) Then
        eType = GetVariantType(lKind And Not VT_BYREF)
        StoreVariant = ConvertFromVariant(eType, lTop)
        If StoreVariant = ucsErrNone Then
            StoreVariant = StoreValue(eType, g_uMem.Pointers(lTarget + LNG_VARIANT_DATA), lTop)
        End If
        Exit Function
    ElseIf pvIsLocked(lTarget) Then
        StoreVariant = ucsErrArrayLocked
        Exit Function
    End If
    ReleaseVariant lTarget
    MoveVariant lTarget, lTop
End Function

'--- the array of the variable behind a Variant takes only arrays of the same type. As in VB6 one with a fixed size loses its
'--- elements
Private Function pvStoreArray(ByVal lKind As Long, ByVal lpVariable As LongPtr, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lpArray         As LongPtr

    Select Case g_uMem.Ints(lTop * 2)
    Case lKind
    Case VT_DISPATCH, VT_UNKNOWN
        pvStoreArray = ucsErrTypeMismatch
        Exit Function
    Case Else
        pvStoreArray = ucsErrInvalidVariable
        Exit Function
    End Select
    lpArray = g_uMem.Pointers(lTop + LNG_VARIANT_DATA)
    pvStoreArray = EraseArray(ucsTypNone, lpVariable)
    If pvStoreArray = ucsErrNone Then
        g_uMem.Longs(lTop) = VT_EMPTY
        If g_uMem.Pointers(lpVariable \ 4) = 0 Then
            g_uMem.Pointers(lpVariable \ 4) = lpArray
        Else
            ReleaseArray lpArray
        End If
    End If
End Function

Public Sub MoveVariant(ByVal lTarget As LongPtr, ByVal lSource As LongPtr)
    g_uMem.Longs(lTarget) = g_uMem.Longs(lSource)
    g_uMem.Longs(lTarget + 1) = g_uMem.Longs(lSource + 1)
    g_uMem.Pointers(lTarget + LNG_VARIANT_DATA) = g_uMem.Pointers(lSource + LNG_VARIANT_DATA)
    g_uMem.Pointers(lTarget + LNG_VARIANT_HIGH) = g_uMem.Pointers(lSource + LNG_VARIANT_HIGH)
End Sub

'--- arrays and objects in a Variant

'--- follows a Variant that refers to another one
Public Function GetVariantTarget(ByVal lpValue As LongPtr) As LongPtr
    GetVariantTarget = lpValue
    If g_uMem.Ints(lpValue \ 2) = (VT_VARIANT Or VT_BYREF) Then
        GetVariantTarget = g_uMem.Pointers(lpValue \ 4 + LNG_VARIANT_DATA)
    End If
End Function

'--- lpVariable is the address of the variable with the array
Public Function GetVariantArray(ByVal lTop As LongPtr, lpVariable As LongPtr) As Boolean
    If (g_uMem.Ints(lTop * 2) And VT_ARRAY) <> 0 Then
        lpVariable = (lTop + LNG_VARIANT_DATA) * 4
        If (g_uMem.Ints(lTop * 2) And VT_BYREF) <> 0 Then
            lpVariable = g_uMem.Pointers(lTop + LNG_VARIANT_DATA)
        End If
        GetVariantArray = True
    End If
End Function

Public Sub SetVariantArray(ByVal lTop As LongPtr, ByVal lpArray As LongPtr)
    ReleaseVariant lTop
    g_uMem.Longs(lTop) = VT_ARRAY Or GetVariantKind(GetElementType(lpArray))
    g_uMem.Longs(lTop + 1) = 0
    g_uMem.Pointers(lTop + LNG_VARIANT_DATA) = lpArray
End Sub

Public Sub SetVariantArrayRef(ByVal lTop As LongPtr, ByVal lpVariable As LongPtr)
    ReleaseVariant lTop
    g_uMem.Longs(lTop) = VT_ARRAY Or VT_BYREF Or GetVariantKind(GetElementType(g_uMem.Pointers(lpVariable \ 4)))
    g_uMem.Longs(lTop + 1) = 0
    g_uMem.Pointers(lTop + LNG_VARIANT_DATA) = lpVariable
    g_uMem.Pointers(lTop + LNG_VARIANT_HIGH) = 0
End Sub

'--- the object on the stack stays with the interface that it has
Public Sub SetVariantDirect(ByVal lTop As LongPtr)
    g_uMem.Pointers(lTop + LNG_VARIANT_DATA) = g_uMem.Pointers(lTop)
    g_uMem.Pointers(lTop + LNG_VARIANT_HIGH) = 0
    g_uMem.Longs(lTop + 1) = 0
    g_uMem.Longs(lTop) = VT_UNKNOWN
End Sub

Public Sub SetVariantUnknown(ByVal lTop As LongPtr, ByVal lpObject As LongPtr)
    ReleaseVariant lTop
    g_uMem.Longs(lTop) = VT_UNKNOWN
    g_uMem.Longs(lTop + 1) = 0
    g_uMem.Pointers(lTop + LNG_VARIANT_DATA) = lpObject
End Sub

'--- True if the Variant refers to a variable of exactly this type
Public Function IsVariantRef(ByVal lTop As LongPtr, ByVal eType As UcsDataTypeEnum) As Boolean
    IsVariantRef = (g_uMem.Ints(lTop * 2) = (GetVariantKind(eType) Or VT_BYREF))
End Function

Public Function IsVariantObject(ByVal lTop As LongPtr) As Boolean
    Select Case g_uMem.Ints(GetVariantTarget(lTop * 4) \ 2) And Not VT_BYREF
    Case VT_DISPATCH, VT_UNKNOWN
        IsVariantObject = True
    End Select
End Function

'--- True for an object that can be without IDispatch
Public Function IsVariantUnknown(ByVal lTop As LongPtr) As Boolean
    IsVariantUnknown = ((g_uMem.Ints(GetVariantTarget(lTop * 4) \ 2) And Not VT_BYREF) = VT_UNKNOWN)
End Function

Public Function GetVariantObject(ByVal lTop As LongPtr) As LongPtr
    If IsVariantObject(lTop) Then
        lTop = GetVariantTarget(lTop * 4) \ 4
        GetVariantObject = g_uMem.Pointers(lTop + LNG_VARIANT_DATA)
        If (g_uMem.Ints(lTop * 2) And VT_BYREF) <> 0 Then
            GetVariantObject = g_uMem.Pointers(GetVariantObject \ 4)
        End If
    End If
End Function

'--- ucsTypVar for everything that has no type of its own
Public Function GetVariantType(ByVal lKind As Long) As UcsDataTypeEnum
    Select Case lKind
    Case VT_I2
        GetVariantType = ucsTypInt
    Case VT_I4
        GetVariantType = ucsTypLong
    Case VT_I8
        GetVariantType = ucsTypPtr
    Case VT_R4
        GetVariantType = ucsTypSng
    Case VT_R8
        GetVariantType = ucsTypDbl
    Case VT_CY
        GetVariantType = ucsTypCur
    Case VT_DATE
        GetVariantType = ucsTypDate
    Case VT_BSTR
        GetVariantType = ucsTypStr
    Case VT_BOOL
        GetVariantType = ucsTypBool
    Case VT_UI1
        GetVariantType = ucsTypByte
    Case VT_DISPATCH, VT_UNKNOWN
        GetVariantType = ucsTypObj
    Case Else
        GetVariantType = ucsTypVar
    End Select
End Function

Public Function GetVariantKind(ByVal eType As UcsDataTypeEnum) As Long
    Select Case eType
    Case ucsTypBool
        GetVariantKind = VT_BOOL
    Case ucsTypByte
        GetVariantKind = VT_UI1
    Case ucsTypInt
        GetVariantKind = VT_I2
    Case ucsTypLong
        GetVariantKind = VT_I4
    Case ucsTypPtr
        GetVariantKind = VT_I8
    Case ucsTypSng
        GetVariantKind = VT_R4
    Case ucsTypDbl
        GetVariantKind = VT_R8
    Case ucsTypCur
        GetVariantKind = VT_CY
    Case ucsTypDate
        GetVariantKind = VT_DATE
    Case ucsTypStr
        GetVariantKind = VT_BSTR
    Case ucsTypObj
        GetVariantKind = VT_DISPATCH
    Case Else
        GetVariantKind = VT_VARIANT
    End Select
End Function

Public Sub ConvertToVariant(ByVal eFrom As UcsDataTypeEnum, ByVal lTop As LongPtr)
    Dim eError          As UcsErrorEnum

    If IsDirectType(g_aTypes, eFrom) And g_uMem.Pointers(lTop) <> 0 Then
        If Not IsOwnObject(g_uMem.Pointers(lTop)) Then
            eError = CastDispatch(lTop)
        End If
    End If
    g_uMem.Pointers(lTop + LNG_VARIANT_DATA) = g_uMem.Pointers(lTop)
    g_uMem.Longs(lTop + LNG_VARIANT_DATA + 1) = g_uMem.Longs(lTop + 1)
    If eError <> ucsErrNone Then
        g_uMem.Longs(lTop) = VT_UNKNOWN
    ElseIf GetSlotType(g_aTypes, eFrom) = ucsTypArr Then
        g_uMem.Longs(lTop) = VT_ARRAY Or GetVariantKind(GetSlotType(g_aTypes, g_aTypes(eFrom).ElementType))
    Else
        g_uMem.Longs(lTop) = GetVariantKind(GetSlotType(g_aTypes, eFrom))
    End If
    g_uMem.Longs(lTop + 1) = 0
End Sub

'--- after an error the slot is Empty
Public Function ConvertFromVariant(ByVal eTo As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lKind           As Long
    Dim eType           As UcsDataTypeEnum
    Dim dblValue        As Double
    Dim sText           As String

    If eTo <> ucsTypVar Then
        pvTakeReferred lTop
    End If
    lKind = g_uMem.Ints(lTop * 2)
    eType = GetVariantType(lKind)
    If eTo = ucsTypVar Then
        Exit Function
    ElseIf eTo = ucsTypObj Or IsDirectType(g_aTypes, eTo) Then
        If eType <> ucsTypObj Then
            ReleaseVariant lTop
            ConvertFromVariant = ucsErrObjectRequired
        Else
            g_uMem.Pointers(lTop) = g_uMem.Pointers(lTop + LNG_VARIANT_DATA)
            If g_uMem.Pointers(lTop) <> 0 And (lKind = VT_UNKNOWN Or eTo <> ucsTypObj) Then
                If CastObject(eTo, lTop) <> ucsErrNone Then
                    ReleaseReference g_uMem.Pointers(lTop)
                    ConvertFromVariant = IIf(eTo = ucsTypObj, ucsErrObjectRequired, ucsErrTypeMismatch)
                End If
            End If
        End If
    ElseIf eTo = ucsTypArr Then
        If eType = ucsTypStr Then
            '--- the characters become bytes, other arrays are refused after this
            sText = g_uMem.Strings(lTop + LNG_VARIANT_DATA)
            ReleaseVariant lTop
            g_uMem.Pointers(lTop) = CreateByteArray(StrPtr(sText), LenB(sText))
        ElseIf (lKind And VT_ARRAY) = 0 Then
            ReleaseVariant lTop
            ConvertFromVariant = ucsErrTypeMismatch
        Else
            g_uMem.Pointers(lTop) = g_uMem.Pointers(lTop + LNG_VARIANT_DATA)
        End If
    ElseIf eType = ucsTypObj Then
        ConvertFromVariant = pvConvertObject(eTo, lTop)
    ElseIf eType <> ucsTypVar Then
        '--- other languages can leave anything in the rest of a small value
        Select Case eType
        Case ucsTypBool, ucsTypInt
            g_uMem.Longs(lTop) = g_uMem.Ints(lTop * 2 + 4)
        Case ucsTypByte
            g_uMem.Longs(lTop) = g_uMem.Bytes(lTop * 4 + 8)
        Case Else
            g_uMem.Pointers(lTop) = g_uMem.Pointers(lTop + LNG_VARIANT_DATA)
        End Select
        g_uMem.Longs(lTop + 1) = g_uMem.Longs(lTop + LNG_VARIANT_DATA + 1)
        ConvertFromVariant = ConvertSlot(eType, eTo, lTop)
    ElseIf lKind = VT_EMPTY Then
        g_uMem.Longs(lTop) = 0
        g_uMem.Longs(lTop + 1) = 0
    ElseIf lKind = (VT_ARRAY Or VT_UI1) And eTo = ucsTypStr Then
        g_uMem.Pointers(lTop) = g_uMem.Pointers(lTop + LNG_VARIANT_DATA)
        ConvertBytesToString lTop
    ElseIf lKind = VT_DECIMAL And eTo = ucsTypStr Then
        sText = g_uMem.Variants(lTop \ LNG_SLOT)
        g_uMem.Pointers(lTop) = 0
        g_uMem.Strings(lTop) = sText
    ElseIf lKind = VT_DECIMAL Then
        dblValue = g_uMem.Variants(lTop \ LNG_SLOT)
        g_uMem.Doubles(lTop \ 2) = dblValue
        ConvertFromVariant = ConvertSlot(ucsTypDbl, eTo, lTop)
    ElseIf pvIsWholeKind(lKind) Then
        ConvertFromVariant = pvConvertWhole(eTo, lTop)
    Else
        ReleaseVariant lTop
        ConvertFromVariant = IIf(lKind = VT_NULL, ucsErrInvalidNull, ucsErrTypeMismatch)
    End If
    If ConvertFromVariant <> ucsErrNone Then
        g_uMem.Longs(lTop) = VT_EMPTY
    End If
End Function

'--- whole numbers that only other languages make
Private Function pvIsWholeKind(ByVal lKind As Long) As Boolean
    Select Case lKind
    Case VT_I1, VT_UI2, VT_UI4, VT_UI8, VT_INT, VT_UINT
        pvIsWholeKind = True
    End Select
End Function

'--- as in VB6 the type of the same size takes all the bits, so that a system color in an OLE_COLOR is a negative Long
Private Function pvConvertWhole(ByVal eTo As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lKind           As Long
    Dim hResult         As Long

    lKind = g_uMem.Ints(lTop * 2)
    If eTo = ucsTypLong And (lKind = VT_UI4 Or lKind = VT_UINT) Then
        g_uMem.Longs(lTop) = VT_I4
    ElseIf eTo = ucsTypInt And lKind = VT_UI2 Then
        g_uMem.Longs(lTop) = VT_I2
    ElseIf eTo = ucsTypByte And lKind = VT_I1 Then
        g_uMem.Longs(lTop) = VT_UI1
    Else
        hResult = VariantChangeType(lTop * 4, lTop * 4, 0, GetVariantKind(eTo))
    End If
    If hResult = 0 Then
        pvConvertWhole = ConvertFromVariant(eTo, lTop)
    Else
        pvConvertWhole = IIf(hResult = DISP_E_OVERFLOW, ucsErrOverflow, ucsErrTypeMismatch)
    End If
End Function

'--- a Variant that refers to a variable gets its value
Private Sub pvTakeReferred(ByVal lTop As LongPtr)
    Dim vValue          As Variant

    If (g_uMem.Ints(lTop * 2) And VT_BYREF) <> 0 Then
        LoadVariant VarPtr(vValue) \ 4, lTop * 4
        MoveVariant lTop, VarPtr(vValue) \ 4
        g_uMem.Longs(VarPtr(vValue) \ 4) = VT_EMPTY
    End If
End Sub

'--- for the instructions, where eFrom can also be the type of a variable with an interface without IDispatch. The
'--- same type twice is for a Variant that has to hold an object with any interface, which it gives or stays as it is
Public Function ConvertOperand(ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    If eFrom = eTo Then
        pvTakeReferred lTop
        If Not IsVariantObject(lTop) Then
            ReleaseVariant lTop
            g_uMem.Longs(lTop) = VT_EMPTY
            ConvertOperand = IIf(eTo = ucsTypVar, ucsErrTypeMismatch, ucsErrObjectRequired)
        ElseIf eTo = ucsTypObj Then
            g_uMem.Pointers(lTop) = g_uMem.Pointers(lTop + LNG_VARIANT_DATA)
        End If
    ElseIf eTo = ucsTypObj And eFrom >= LNG_TYPE_FIRST Then
        ConvertOperand = ConvertFromVariant(eFrom, lTop)
    Else
        ConvertOperand = ConvertSlot(eFrom, eTo, lTop)
    End If
End Function

'--- a value made by CVErr. Only the conversion functions accept it, an assignment is error 13
Public Sub ConvertErrorVariant(ByVal lTop As LongPtr, ByVal bText As Boolean)
    Dim lNumber         As Long
    Dim sText           As String

    If g_uMem.Ints(lTop * 2) <> VT_ERROR Then
        Exit Sub
    End If
    lNumber = g_uMem.Longs(lTop + LNG_VARIANT_DATA)
    If lNumber = DISP_E_PARAMNOTFOUND Then
        lNumber = ucsErrNoSuchNamed
    ElseIf (lNumber And LNG_FACILITY_MASK) = LNG_FACILITY_VB Then
        lNumber = lNumber And &HFFFF&
    Else
        Exit Sub
    End If
    g_uMem.Longs(lTop) = VT_EMPTY
    If bText Then
        sText = "Error " & lNumber
        g_uMem.Variants(lTop \ LNG_SLOT) = sText
    Else
        g_uMem.Variants(lTop \ LNG_SLOT) = lNumber
    End If
End Sub

'--- VB6 takes the default member of the object
Private Function pvConvertObject(ByVal eTo As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim vValue          As Variant

    On Error GoTo EH
    If GetVariantObject(lTop) = 0 Then
        pvConvertObject = ucsErrObjectNotSet
        Exit Function
    End If
    vValue = g_uMem.Variants(lTop \ LNG_SLOT)
    ReleaseVariant lTop
    g_uMem.Variants(lTop \ LNG_SLOT) = vValue
    pvConvertObject = ConvertFromVariant(eTo, lTop)
    Exit Function
EH:
    pvConvertObject = Err.Number
End Function

'--- a condition: Null counts as False
Public Function TestVariant(ByVal lTop As LongPtr) As UcsErrorEnum
    If g_uMem.Ints(lTop * 2) = VT_NULL Then
        g_uMem.Longs(lTop) = 0
    Else
        TestVariant = ConvertFromVariant(ucsTypBool, lTop)
    End If
End Function

'--- 0 Empty, 1 Null, 2 an argument that is left out
Public Sub PushSpecialVariant(ByVal lValue As Long, ByVal lTop As LongPtr)
    g_uMem.Longs(lTop + 1) = 0
    g_uMem.Pointers(lTop + LNG_VARIANT_DATA) = 0
    g_uMem.Pointers(lTop + LNG_VARIANT_HIGH) = 0
    Select Case lValue
    Case 0
        g_uMem.Longs(lTop) = VT_EMPTY
    Case 1
        g_uMem.Longs(lTop) = VT_NULL
    Case Else
        g_uMem.Longs(lTop) = VT_ERROR
        g_uMem.Longs(lTop + LNG_VARIANT_DATA) = DISP_E_PARAMNOTFOUND
    End Select
End Sub

'--- the address in the slot becomes a Variant that refers to the variable there
Public Sub ReferVariant(ByVal eType As UcsDataTypeEnum, ByVal lTop As LongPtr)
    g_uMem.Pointers(lTop + LNG_VARIANT_DATA) = g_uMem.Pointers(lTop)
    g_uMem.Pointers(lTop + LNG_VARIANT_HIGH) = 0
    g_uMem.Longs(lTop + 1) = 0
    g_uMem.Longs(lTop) = GetReferenceKind(g_aTypes, eType)
End Sub

'--- the type of a Variant that refers to a variable
Public Function GetReferenceKind(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum) As Long
    If GetSlotType(aTypes, eType) = ucsTypArr Then
        GetReferenceKind = VT_ARRAY Or VT_BYREF Or GetVariantKind(GetSlotType(aTypes, aTypes(eType).ElementType))
    Else
        GetReferenceKind = GetVariantKind(GetSlotType(aTypes, eType)) Or VT_BYREF
    End If
End Function

Public Function IsReference(ByVal lTop As LongPtr) As Boolean
    IsReference = ((g_uMem.Ints(lTop * 2) And VT_BYREF) <> 0)
End Function

Public Function GetVariantTypeName(ByVal lTop As LongPtr) As String
    Dim lpObject        As LongPtr

    lpObject = GetViewObject(GetVariantObject(lTop))
    If IsOwnObject(lpObject) Then
        GetVariantTypeName = g_aTypes(GetObjectType(lpObject)).Name
    Else
        GetVariantTypeName = GetRecordTypeName(GetVariantTarget(lTop * 4) \ 4)
        If (g_uMem.Ints(GetVariantTarget(lTop * 4) \ 2) And Not (VT_BYREF Or VT_ARRAY)) = VT_I8 Then
            '--- VB6 does not know it
            GetVariantTypeName = IIf((g_uMem.Ints(GetVariantTarget(lTop * 4) \ 2) And VT_ARRAY) <> 0, "LongLong()", "LongLong")
        ElseIf LenB(GetVariantTypeName) = 0 Then
            GetVariantTypeName = TypeName(g_uMem.Variants(lTop \ LNG_SLOT))
        End If
    End If
End Function

Public Function IsMissingVariant(ByVal lTop As LongPtr) As Boolean
    IsMissingVariant = (g_uMem.Ints(lTop * 2) = VT_ERROR And g_uMem.Longs(lTop + LNG_VARIANT_DATA) = DISP_E_PARAMNOTFOUND)
End Function

'--- for the debugger, the slot becomes a String
Public Sub DescribeVariant(ByVal lTop As LongPtr)
    Dim lKind           As Long
    Dim sText           As String

    lKind = g_uMem.Ints(lTop * 2)
    Select Case lKind
    Case VT_EMPTY
        sText = "Empty"
    Case VT_NULL
        sText = "Null"
    Case VT_ERROR
        sText = "Error " & (g_uMem.Longs(lTop + LNG_VARIANT_DATA) And &HFFFF&)
        If g_uMem.Longs(lTop + LNG_VARIANT_DATA) = DISP_E_PARAMNOTFOUND Then
            sText = "Missing"
        End If
    Case VT_BSTR
        sText = """" & Replace(g_uMem.Strings(lTop + LNG_VARIANT_DATA), """", """""") & """"
    Case VT_ARRAY Or VT_UI1, VT_ARRAY Or VT_UI1 Or VT_BYREF
        '--- its bytes are not a text to show
        sText = "Byte()"
    Case Else
        If ConvertFromVariant(ucsTypStr, lTop) = ucsErrNone Then
            Exit Sub
        End If
        sText = GetVariantTypeName(lTop)
    End Select
    ReleaseVariant lTop
    g_uMem.Pointers(lTop) = 0
    g_uMem.Strings(lTop) = sText
End Sub

'--- after an error the operands stay on the stack
Public Function CalculateVariants(ByVal eFamily As UcsOpcodeEnum, lTop As LongPtr) As UcsErrorEnum
    Dim lLeft           As LongPtr
    Dim lRight          As LongPtr
    Dim bUnary          As Boolean
    Dim vResult         As Variant

    On Error GoTo EH
    lRight = lTop \ LNG_SLOT
    lLeft = lRight - 1
    With g_uMem
        Select Case eFamily
        Case ucsOpcAddVar And LNG_OPCODE_FAMILY
            vResult = .Variants(lLeft) + .Variants(lRight)
        Case ucsOpcSubVar And LNG_OPCODE_FAMILY
            vResult = .Variants(lLeft) - .Variants(lRight)
        Case ucsOpcMulVar And LNG_OPCODE_FAMILY
            vResult = .Variants(lLeft) * .Variants(lRight)
        Case ucsOpcDivVar And LNG_OPCODE_FAMILY
            vResult = .Variants(lLeft) / .Variants(lRight)
        Case ucsOpcIDivVar And LNG_OPCODE_FAMILY
            vResult = .Variants(lLeft) \ .Variants(lRight)
        Case ucsOpcModVar And LNG_OPCODE_FAMILY
            vResult = .Variants(lLeft) Mod .Variants(lRight)
        Case ucsOpcPowVar And LNG_OPCODE_FAMILY
            vResult = .Variants(lLeft) ^ .Variants(lRight)
        Case ucsOpcConcatVar
            vResult = .Variants(lLeft) & .Variants(lRight)
        Case ucsOpcEqVar And LNG_OPCODE_FAMILY
            vResult = (.Variants(lLeft) = .Variants(lRight))
        Case ucsOpcNeVar And LNG_OPCODE_FAMILY
            vResult = (.Variants(lLeft) <> .Variants(lRight))
        Case ucsOpcLtVar And LNG_OPCODE_FAMILY
            vResult = (.Variants(lLeft) < .Variants(lRight))
        Case ucsOpcLeVar And LNG_OPCODE_FAMILY
            vResult = (.Variants(lLeft) <= .Variants(lRight))
        Case ucsOpcGtVar And LNG_OPCODE_FAMILY
            vResult = (.Variants(lLeft) > .Variants(lRight))
        Case ucsOpcGeVar And LNG_OPCODE_FAMILY
            vResult = (.Variants(lLeft) >= .Variants(lRight))
        Case ucsOpcAndVar And LNG_OPCODE_FAMILY
            vResult = .Variants(lLeft) And .Variants(lRight)
        Case ucsOpcOrVar And LNG_OPCODE_FAMILY
            vResult = .Variants(lLeft) Or .Variants(lRight)
        Case ucsOpcXorVar And LNG_OPCODE_FAMILY
            vResult = .Variants(lLeft) Xor .Variants(lRight)
        Case ucsOpcEqvVar And LNG_OPCODE_FAMILY
            vResult = .Variants(lLeft) Eqv .Variants(lRight)
        Case ucsOpcImpVar And LNG_OPCODE_FAMILY
            vResult = .Variants(lLeft) Imp .Variants(lRight)
        Case ucsOpcNegVar And LNG_OPCODE_FAMILY
            bUnary = True
            vResult = -.Variants(lRight)
        Case ucsOpcNotVar And LNG_OPCODE_FAMILY
            bUnary = True
            vResult = Not .Variants(lRight)
        End Select
        ReleaseVariant lTop
        If Not bUnary Then
            lTop = lTop - LNG_SLOT
            ReleaseVariant lTop
        End If
        .Variants(lTop \ LNG_SLOT) = vResult
    End With
    Exit Function
EH:
    CalculateVariants = Err.Number
End Function

'--- a comparison where one of the values had a type, lMode is described in opcodes.txt. After an error the operands stay
Public Function CompareVariants(ByVal lMode As Long, lTop As LongPtr) As UcsErrorEnum
    Dim lLeft           As LongPtr
    Dim lOrder          As Long
    Dim vResult         As Variant

    On Error GoTo EH
    lLeft = lTop - LNG_SLOT
    pvTakeDefault lLeft
    pvTakeDefault lTop
    vResult = Null
    If g_uMem.Ints(lLeft * 2) <> VT_NULL And g_uMem.Ints(lTop * 2) <> VT_NULL Then
        CompareVariants = pvGetOrder(lMode, lLeft, lTop, lOrder)
        If CompareVariants <> ucsErrNone Then
            Exit Function
        End If
        Select Case ucsOprEq + (lMode And LNG_COMPARE_OPERATOR)
        Case ucsOprEq
            vResult = (lOrder = 0)
        Case ucsOprNe
            vResult = (lOrder <> 0)
        Case ucsOprLt
            vResult = (lOrder < 0)
        Case ucsOprLe
            vResult = (lOrder <= 0)
        Case ucsOprGt
            vResult = (lOrder > 0)
        Case Else
            vResult = (lOrder >= 0)
        End Select
    End If
    ReleaseVariant lTop
    lTop = lLeft
    ReleaseVariant lTop
    g_uMem.Variants(lTop \ LNG_SLOT) = vResult
    Exit Function
EH:
    CompareVariants = Err.Number
End Function

'--- a String makes a text of the other value, any other type tells Windows how to read a text
Private Function pvGetOrder(ByVal lMode As Long, ByVal lLeft As LongPtr, ByVal lRight As LongPtr, lOrder As Long) As UcsErrorEnum
    Dim lTyped          As LongPtr
    Dim bIsText         As Boolean
    Dim lKind           As Long
    Dim sLeft           As String
    Dim sRight          As String
    Dim lResult         As Long

    bIsText = (g_uMem.Ints(lLeft * 2) = VT_BSTR And g_uMem.Ints(lRight * 2) = VT_BSTR)
    If (lMode And (LNG_COMPARE_LEFT Or LNG_COMPARE_RIGHT)) <> 0 Then
        lTyped = IIf((lMode And LNG_COMPARE_LEFT) <> 0, lLeft, lRight)
        lKind = g_uMem.Ints(lTyped * 2)
        bIsText = bIsText Or (lKind = VT_BSTR)
    End If
    If bIsText Then
        sLeft = g_uMem.Variants(lLeft \ LNG_SLOT)
        sRight = g_uMem.Variants(lRight \ LNG_SLOT)
        lOrder = StrComp(sLeft, sRight, IIf((lMode And LNG_COMPARE_TEXT) <> 0, vbTextCompare, vbBinaryCompare))
        Exit Function
    End If
    If lTyped <> 0 Then
        g_uMem.Ints(lTyped * 2) = lKind Or VT_HARDTYPE
    End If
    lResult = VarCmp(lLeft * 4, lRight * 4, LOCALE_USER_DEFAULT, IIf((lMode And LNG_COMPARE_TEXT) <> 0, NORM_IGNORECASE, 0))
    If lTyped <> 0 Then
        g_uMem.Ints(lTyped * 2) = lKind
    End If
    If lResult >= VARCMP_LT And lResult <= VARCMP_GT Then
        lOrder = lResult - VARCMP_EQ
    Else
        pvGetOrder = IIf(lResult = DISP_E_OVERFLOW, ucsErrOverflow, ucsErrTypeMismatch)
    End If
End Function

'--- an object gives the value of its default member
Private Sub pvTakeDefault(ByVal lTop As LongPtr)
    Dim vValue          As Variant

    pvTakeReferred lTop
    If IsVariantObject(lTop) Then
        vValue = g_uMem.Variants(lTop \ LNG_SLOT)
        ReleaseVariant lTop
        g_uMem.Variants(lTop \ LNG_SLOT) = vValue
    End If
End Sub
