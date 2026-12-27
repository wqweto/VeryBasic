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
Private Const VT_ERROR                      As Long = 10
Private Const VT_BOOL                       As Long = 11
Private Const VT_VARIANT                    As Long = 12
Private Const VT_DECIMAL                    As Long = 14
Private Const VT_UI1                        As Long = 17
Private Const VT_BYREF                      As Long = &H4000
'--- HRESULT
Private Const DISP_E_PARAMNOTFOUND          As Long = &H80020004

Private Declare Function VariantClear Lib "oleaut32" (ByVal pvarg As LongPtr) As Long
Private Declare Function VariantCopy Lib "oleaut32" (ByVal pvargDest As LongPtr, ByVal pvargSrc As LongPtr) As Long
Private Declare Function VariantCopyInd Lib "oleaut32" (ByVal pvargDest As LongPtr, ByVal pvargSrc As LongPtr) As Long

'=========================================================================
' Functions
'=========================================================================

'--- positions are addresses divided by 4, as everywhere in the VM

Public Sub ReleaseVariant(ByVal lTop As Long)
    If g_uMem.Ints(lTop * 2) >= VT_BSTR Then
        Call VariantClear(lTop * 4)
    End If
    g_uMem.Longs(lTop) = VT_EMPTY
End Sub

'--- the slot is free, whatever it holds is not released. A Variant that refers to a variable gives its value
Public Sub LoadVariant(ByVal lTop As Long, ByVal lpValue As LongPtr)
    g_uMem.Longs(lTop) = VT_EMPTY
    If (g_uMem.Ints(lpValue \ 2) And VT_BYREF) <> 0 Then
        Call VariantCopyInd(lTop * 4, lpValue)
    Else
        Call VariantCopy(lTop * 4, lpValue)
    End If
End Sub

'--- moves the value. An error is possible only when the variable behind the Variant has another type
Public Function StoreVariant(ByVal lpValue As LongPtr, ByVal lTop As Long) As UcsErrorEnum
    Dim lTarget         As Long
    Dim lKind           As Long
    Dim eType           As UcsDataTypeEnum

    lTarget = lpValue \ 4
    lKind = g_uMem.Ints(lpValue \ 2)
    If (lKind And VT_BYREF) <> 0 Then
        eType = GetVariantType(lKind And Not VT_BYREF)
        StoreVariant = ConvertFromVariant(eType, lTop)
        If StoreVariant = ucsErrNone Then
            StoreVariant = StoreValue(eType, g_uMem.Longs(lTarget + 2), lTop)
        End If
        Exit Function
    End If
    ReleaseVariant lTarget
    MoveVariant lTarget, lTop
End Function

Public Sub MoveVariant(ByVal lTarget As Long, ByVal lSource As Long)
    g_uMem.Longs(lTarget) = g_uMem.Longs(lSource)
    g_uMem.Longs(lTarget + 1) = g_uMem.Longs(lSource + 1)
    g_uMem.Longs(lTarget + 2) = g_uMem.Longs(lSource + 2)
    g_uMem.Longs(lTarget + 3) = g_uMem.Longs(lSource + 3)
End Sub

'--- ucsTypVar for everything that has no type of its own
Public Function GetVariantType(ByVal lKind As Long) As UcsDataTypeEnum
    Select Case lKind
    Case VT_I2
        GetVariantType = ucsTypInt
    Case VT_I4
        GetVariantType = ucsTypLong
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
    Case Else
        GetVariantType = ucsTypVar
    End Select
End Function

Private Function pvGetVariantKind(ByVal eType As UcsDataTypeEnum) As Long
    Select Case eType
    Case ucsTypBool
        pvGetVariantKind = VT_BOOL
    Case ucsTypByte
        pvGetVariantKind = VT_UI1
    Case ucsTypInt
        pvGetVariantKind = VT_I2
    Case ucsTypLong
        pvGetVariantKind = VT_I4
    Case ucsTypSng
        pvGetVariantKind = VT_R4
    Case ucsTypDbl
        pvGetVariantKind = VT_R8
    Case ucsTypCur
        pvGetVariantKind = VT_CY
    Case ucsTypDate
        pvGetVariantKind = VT_DATE
    Case ucsTypStr
        pvGetVariantKind = VT_BSTR
    Case Else
        pvGetVariantKind = VT_VARIANT
    End Select
End Function

Public Sub ConvertToVariant(ByVal eFrom As UcsDataTypeEnum, ByVal lTop As Long)
    g_uMem.Longs(lTop + 2) = g_uMem.Longs(lTop)
    g_uMem.Longs(lTop + 3) = g_uMem.Longs(lTop + 1)
    g_uMem.Longs(lTop) = pvGetVariantKind(eFrom)
    g_uMem.Longs(lTop + 1) = 0
End Sub

'--- after an error the slot is Empty
Public Function ConvertFromVariant(ByVal eTo As UcsDataTypeEnum, ByVal lTop As Long) As UcsErrorEnum
    Dim lKind           As Long
    Dim eType           As UcsDataTypeEnum
    Dim dblValue        As Double
    Dim sText           As String

    lKind = g_uMem.Ints(lTop * 2)
    eType = GetVariantType(lKind)
    If eTo = ucsTypVar Then
        Exit Function
    ElseIf eType <> ucsTypVar Then
        g_uMem.Longs(lTop) = g_uMem.Longs(lTop + 2)
        g_uMem.Longs(lTop + 1) = g_uMem.Longs(lTop + 3)
        ConvertFromVariant = ConvertSlot(eType, eTo, lTop)
    ElseIf lKind = VT_EMPTY Then
        g_uMem.Longs(lTop) = 0
        g_uMem.Longs(lTop + 1) = 0
    ElseIf lKind = VT_DECIMAL And eTo = ucsTypStr Then
        sText = g_uMem.Variants(lTop \ 4)
        g_uMem.Longs(lTop) = 0
        g_uMem.Strings(lTop) = sText
    ElseIf lKind = VT_DECIMAL Then
        dblValue = g_uMem.Variants(lTop \ 4)
        g_uMem.Doubles(lTop \ 2) = dblValue
        ConvertFromVariant = ConvertSlot(ucsTypDbl, eTo, lTop)
    Else
        ReleaseVariant lTop
        ConvertFromVariant = IIf(lKind = VT_NULL, ucsErrInvalidNull, ucsErrTypeMismatch)
    End If
    If ConvertFromVariant <> ucsErrNone Then
        g_uMem.Longs(lTop) = VT_EMPTY
    End If
End Function

'--- a condition: Null counts as False
Public Function TestVariant(ByVal lTop As Long) As UcsErrorEnum
    If g_uMem.Ints(lTop * 2) = VT_NULL Then
        g_uMem.Longs(lTop) = 0
    Else
        TestVariant = ConvertFromVariant(ucsTypBool, lTop)
    End If
End Function

'--- 0 Empty, 1 Null, 2 an argument that is left out
Public Sub PushSpecialVariant(ByVal lValue As Long, ByVal lTop As Long)
    g_uMem.Longs(lTop + 1) = 0
    g_uMem.Longs(lTop + 2) = 0
    g_uMem.Longs(lTop + 3) = 0
    Select Case lValue
    Case 0
        g_uMem.Longs(lTop) = VT_EMPTY
    Case 1
        g_uMem.Longs(lTop) = VT_NULL
    Case Else
        g_uMem.Longs(lTop) = VT_ERROR
        g_uMem.Longs(lTop + 2) = DISP_E_PARAMNOTFOUND
    End Select
End Sub

'--- the address in the slot becomes a Variant that refers to the variable there
Public Sub ReferVariant(ByVal eType As UcsDataTypeEnum, ByVal lTop As Long)
    g_uMem.Longs(lTop + 2) = g_uMem.Longs(lTop)
    g_uMem.Longs(lTop + 3) = 0
    g_uMem.Longs(lTop + 1) = 0
    g_uMem.Longs(lTop) = pvGetVariantKind(eType) Or VT_BYREF
End Sub

Public Function IsMissingVariant(ByVal lTop As Long) As Boolean
    IsMissingVariant = (g_uMem.Ints(lTop * 2) = VT_ERROR And g_uMem.Longs(lTop + 2) = DISP_E_PARAMNOTFOUND)
End Function

'--- for the debugger, the slot becomes a String
Public Sub DescribeVariant(ByVal lTop As Long)
    Dim lKind           As Long
    Dim sText           As String

    lKind = g_uMem.Ints(lTop * 2)
    Select Case lKind
    Case VT_EMPTY
        sText = "Empty"
    Case VT_NULL
        sText = "Null"
    Case VT_ERROR
        sText = "Error " & (g_uMem.Longs(lTop + 2) And &HFFFF&)
        If g_uMem.Longs(lTop + 2) = DISP_E_PARAMNOTFOUND Then
            sText = "Missing"
        End If
    Case VT_BSTR
        sText = """" & Replace(g_uMem.Strings(lTop + 2), """", """""") & """"
    Case Else
        If ConvertFromVariant(ucsTypStr, lTop) = ucsErrNone Then
            Exit Sub
        End If
        sText = TypeName(g_uMem.Variants(lTop \ 4))
    End Select
    ReleaseVariant lTop
    g_uMem.Longs(lTop) = 0
    g_uMem.Strings(lTop) = sText
End Sub

'--- after an error the operands stay on the stack
Public Function CalculateVariants(ByVal eFamily As UcsOpcodeEnum, lTop As Long) As UcsErrorEnum
    Dim lLeft           As Long
    Dim lRight          As Long
    Dim bUnary          As Boolean
    Dim vResult         As Variant

    On Error GoTo EH
    lRight = lTop \ 4
    lLeft = lRight - 1
    With g_uMem
        Select Case eFamily
        Case ucsOpcAddVar And &HFF0
            vResult = .Variants(lLeft) + .Variants(lRight)
        Case ucsOpcSubVar And &HFF0
            vResult = .Variants(lLeft) - .Variants(lRight)
        Case ucsOpcMulVar And &HFF0
            vResult = .Variants(lLeft) * .Variants(lRight)
        Case ucsOpcDivVar And &HFF0
            vResult = .Variants(lLeft) / .Variants(lRight)
        Case ucsOpcIDivVar And &HFF0
            vResult = .Variants(lLeft) \ .Variants(lRight)
        Case ucsOpcModVar And &HFF0
            vResult = .Variants(lLeft) Mod .Variants(lRight)
        Case ucsOpcPowVar And &HFF0
            vResult = .Variants(lLeft) ^ .Variants(lRight)
        Case ucsOpcConcatVar
            vResult = .Variants(lLeft) & .Variants(lRight)
        Case ucsOpcEqVar And &HFF0
            vResult = (.Variants(lLeft) = .Variants(lRight))
        Case ucsOpcNeVar And &HFF0
            vResult = (.Variants(lLeft) <> .Variants(lRight))
        Case ucsOpcLtVar And &HFF0
            vResult = (.Variants(lLeft) < .Variants(lRight))
        Case ucsOpcLeVar And &HFF0
            vResult = (.Variants(lLeft) <= .Variants(lRight))
        Case ucsOpcGtVar And &HFF0
            vResult = (.Variants(lLeft) > .Variants(lRight))
        Case ucsOpcGeVar And &HFF0
            vResult = (.Variants(lLeft) >= .Variants(lRight))
        Case ucsOpcAndVar And &HFF0
            vResult = .Variants(lLeft) And .Variants(lRight)
        Case ucsOpcOrVar And &HFF0
            vResult = .Variants(lLeft) Or .Variants(lRight)
        Case ucsOpcXorVar And &HFF0
            vResult = .Variants(lLeft) Xor .Variants(lRight)
        Case ucsOpcEqvVar And &HFF0
            vResult = .Variants(lLeft) Eqv .Variants(lRight)
        Case ucsOpcImpVar And &HFF0
            vResult = .Variants(lLeft) Imp .Variants(lRight)
        Case ucsOpcNegVar And &HFF0
            bUnary = True
            vResult = -.Variants(lRight)
        Case ucsOpcNotVar And &HFF0
            bUnary = True
            vResult = Not .Variants(lRight)
        End Select
        ReleaseVariant lTop
        If Not bUnary Then
            lTop = lTop - LNG_SLOT_SIZE \ 4
            ReleaseVariant lTop
        End If
        .Variants(lTop \ 4) = vResult
    End With
    Exit Function
EH:
    CalculateVariants = Err.Number
End Function
