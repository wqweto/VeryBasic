Attribute VB_Name = "mdTypes"
'=========================================================================
'
' VeryBasic
'
' Data types and the result types of operators, which are those of VB6
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsOperatorEnum
    ucsOprNone = 0
    ucsOprAdd
    ucsOprSub
    ucsOprMul
    ucsOprDiv
    ucsOprIDiv
    ucsOprMod
    ucsOprPow
    ucsOprConcat
    ucsOprEq
    ucsOprNe
    ucsOprLt
    ucsOprLe
    ucsOprGt
    ucsOprGe
    ucsOprAnd
    ucsOprOr
    ucsOprXor
    ucsOprEqv
    ucsOprImp
    ucsOprNot
    ucsOprNeg
    ucsOprLike
    ucsOprIs
End Enum

'=========================================================================
' Constants and member variables
'=========================================================================

'--- operand of CompareTyped
Public Const LNG_COMPARE_OPERATOR       As Long = 7
Public Const LNG_COMPARE_LEFT           As Long = 8
Public Const LNG_COMPARE_RIGHT          As Long = 16
Public Const LNG_COMPARE_TEXT           As Long = 32
'--- target
Public g_bX64                       As Boolean

'=========================================================================
' Functions
'=========================================================================

'--- a LongPtr is the same as a Long in an x86 program
Public Function GetPointerType() As UcsDataTypeEnum
    GetPointerType = IIf(g_bX64, ucsTypPtr, ucsTypLong)
End Function

Public Function GetPointerSize() As Long
    GetPointerSize = IIf(g_bX64, 8, 4)
End Function

'--- of the program that is compiled
Public Function GetSlotSize() As Long
    GetSlotSize = IIf(g_bX64, 32, 16)
End Function

Public Function GetTypeText(ByVal eType As UcsDataTypeEnum) As String
    Select Case eType
    Case ucsTypBool
        GetTypeText = "Boolean"
    Case ucsTypByte
        GetTypeText = "Byte"
    Case ucsTypInt
        GetTypeText = "Integer"
    Case ucsTypLong
        GetTypeText = "Long"
    Case ucsTypPtr
        GetTypeText = "LongPtr"
    Case ucsTypSng
        GetTypeText = "Single"
    Case ucsTypDbl
        GetTypeText = "Double"
    Case ucsTypCur
        GetTypeText = "Currency"
    Case ucsTypDate
        GetTypeText = "Date"
    Case ucsTypStr
        GetTypeText = "String"
    Case ucsTypObj
        GetTypeText = "Object"
    Case ucsTypVar
        GetTypeText = "Variant"
    End Select
End Function

Public Function IsNumericType(ByVal eType As UcsDataTypeEnum) As Boolean
    Select Case eType
    Case ucsTypByte, ucsTypInt, ucsTypLong, ucsTypPtr, ucsTypSng, ucsTypDbl, ucsTypCur
        IsNumericType = True
    End Select
End Function

'--- both operands are converted to eCalc and the outcome of the operation to eResult
Public Sub GetBinaryTypes(ByVal eOperator As UcsOperatorEnum, ByVal eLeft As UcsDataTypeEnum, ByVal eRight As UcsDataTypeEnum, eCalc As UcsDataTypeEnum, eResult As UcsDataTypeEnum)
    If eLeft = ucsTypVar Or eRight = ucsTypVar Then
        eCalc = ucsTypVar
        eResult = ucsTypVar
        Exit Sub
    End If
    Select Case eOperator
    Case ucsOprAdd, ucsOprSub, ucsOprMul
        eResult = pvGetArithmeticType(eOperator, eLeft, eRight)
        eCalc = eResult
        If eResult = ucsTypDate Then
            eCalc = ucsTypDbl
        End If
    Case ucsOprDiv
        eCalc = ucsTypDbl
        If pvGetArithmeticType(ucsOprMul, eLeft, eRight) = ucsTypSng Then
            eCalc = ucsTypSng
        End If
        eResult = eCalc
    Case ucsOprPow
        eCalc = ucsTypDbl
        eResult = ucsTypDbl
    Case ucsOprConcat
        eCalc = ucsTypStr
        eResult = ucsTypStr
    Case ucsOprEq, ucsOprNe, ucsOprLt, ucsOprLe, ucsOprGt, ucsOprGe
        eCalc = pvGetCompareType(eLeft, eRight)
        eResult = ucsTypBool
    Case ucsOprIDiv, ucsOprMod
        eCalc = pvGetWholeType(eLeft, eRight)
        eResult = eCalc
    Case Else
        If eLeft = ucsTypBool And eRight = ucsTypBool Then
            eCalc = ucsTypBool
        Else
            eCalc = pvGetWholeType(eLeft, eRight)
        End If
        eResult = eCalc
    End Select
End Sub

Public Function GetUnaryType(ByVal eOperator As UcsOperatorEnum, ByVal eOperand As UcsDataTypeEnum) As UcsDataTypeEnum
    If eOperator = ucsOprNot Then
        Select Case eOperand
        Case ucsTypBool, ucsTypByte, ucsTypInt, ucsTypPtr, ucsTypVar
            GetUnaryType = eOperand
        Case Else
            GetUnaryType = ucsTypLong
        End Select
    Else
        Select Case eOperand
        Case ucsTypBool, ucsTypByte
            GetUnaryType = ucsTypInt
        Case ucsTypStr
            GetUnaryType = ucsTypDbl
        Case Else
            GetUnaryType = eOperand
        End Select
    End If
End Function

'--- Abs, Int, Fix and Round
Public Function GetSameType(ByVal eArgument As UcsDataTypeEnum) As UcsDataTypeEnum
    Select Case eArgument
    Case ucsTypBool
        GetSameType = ucsTypInt
    Case ucsTypStr
        GetSameType = ucsTypDbl
    Case Else
        GetSameType = eArgument
    End Select
End Function

Private Function pvGetArithmeticType(ByVal eOperator As UcsOperatorEnum, ByVal eLeft As UcsDataTypeEnum, ByVal eRight As UcsDataTypeEnum) As UcsDataTypeEnum
    If eLeft = ucsTypDate Or eRight = ucsTypDate Then
        If eOperator = ucsOprMul Or (eOperator = ucsOprSub And eLeft = eRight) Then
            pvGetArithmeticType = ucsTypDbl
        Else
            pvGetArithmeticType = ucsTypDate
        End If
    ElseIf eLeft = ucsTypStr And eRight = ucsTypStr And eOperator = ucsOprAdd Then
        pvGetArithmeticType = ucsTypStr
    ElseIf eLeft = ucsTypCur Or eRight = ucsTypCur Then
        pvGetArithmeticType = ucsTypCur
        If eOperator = ucsOprMul Then
            Select Case True
            Case pvIsFloating(eLeft), pvIsFloating(eRight)
                pvGetArithmeticType = ucsTypDbl
            End Select
        End If
    ElseIf eLeft = ucsTypDbl Or eRight = ucsTypDbl Or eLeft = ucsTypStr Or eRight = ucsTypStr Then
        pvGetArithmeticType = ucsTypDbl
    ElseIf eLeft = ucsTypSng Or eRight = ucsTypSng Then
        pvGetArithmeticType = ucsTypSng
        If eLeft = ucsTypLong Or eRight = ucsTypLong Or eLeft = ucsTypPtr Or eRight = ucsTypPtr Then
            pvGetArithmeticType = ucsTypDbl
        End If
    Else
        pvGetArithmeticType = pvGetWholeType(eLeft, eRight)
    End If
End Function

Private Function pvGetCompareType(ByVal eLeft As UcsDataTypeEnum, ByVal eRight As UcsDataTypeEnum) As UcsDataTypeEnum
    If eLeft = eRight Then
        pvGetCompareType = eLeft
    ElseIf eLeft = ucsTypBool And eRight = ucsTypStr Or eLeft = ucsTypStr And eRight = ucsTypBool Then
        pvGetCompareType = ucsTypBool
    ElseIf eLeft = ucsTypBool And eRight = ucsTypByte Or eLeft = ucsTypByte And eRight = ucsTypBool Then
        pvGetCompareType = ucsTypByte
    ElseIf eLeft = ucsTypSng And (pvIsFloating(eRight) Or eRight = ucsTypCur) Or eRight = ucsTypSng And (pvIsFloating(eLeft) Or eLeft = ucsTypCur) Then
        pvGetCompareType = ucsTypSng
    ElseIf eLeft = ucsTypStr Or eRight = ucsTypStr Then
        pvGetCompareType = pvGetArithmeticType(ucsOprAdd, eLeft, eRight)
    ElseIf eLeft = ucsTypDate Or eRight = ucsTypDate Then
        pvGetCompareType = ucsTypDbl
    ElseIf pvIsFloating(eLeft) And eRight = ucsTypCur Or eLeft = ucsTypCur And pvIsFloating(eRight) Then
        pvGetCompareType = ucsTypDbl
    Else
        pvGetCompareType = pvGetArithmeticType(ucsOprAdd, eLeft, eRight)
    End If
End Function

Private Function pvGetWholeType(ByVal eLeft As UcsDataTypeEnum, ByVal eRight As UcsDataTypeEnum) As UcsDataTypeEnum
    If eLeft = ucsTypByte And eRight = ucsTypByte Then
        pvGetWholeType = ucsTypByte
    ElseIf eLeft <= ucsTypInt And eRight <= ucsTypInt Then
        pvGetWholeType = ucsTypInt
    ElseIf eLeft = ucsTypPtr Or eRight = ucsTypPtr Then
        pvGetWholeType = ucsTypPtr
    Else
        pvGetWholeType = ucsTypLong
    End If
End Function

Private Function pvIsFloating(ByVal eType As UcsDataTypeEnum) As Boolean
    pvIsFloating = (eType = ucsTypSng Or eType = ucsTypDbl Or eType = ucsTypStr)
End Function
