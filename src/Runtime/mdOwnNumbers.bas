Attribute VB_Name = "mdOwnNumbers"
'=========================================================================
'
' VeryBasic
'
' Functions for numbers, money and formats of the runtime that does not
' need msvbvm60.dll. A function like OwnSin is called for Sin
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- locales
Private Const LOCALE_USER_DEFAULT           As Long = &H400
'--- types of a Variant
Private Const VT_DECIMAL                    As Long = 14
Private Const VT_I8                         As Long = 20
'--- HRESULT
Private Const DISP_E_TYPEMISMATCH           As Long = &H80020005
Private Const DISP_E_OVERFLOW               As Long = &H8002000A

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)
Private Declare Function MathAtn CDecl Lib "msvcrt" Alias "atan" (ByVal dblValue As Double) As Double
Private Declare Function MathCos CDecl Lib "msvcrt" Alias "cos" (ByVal dblValue As Double) As Double
Private Declare Function MathExp CDecl Lib "msvcrt" Alias "exp" (ByVal dblValue As Double) As Double
Private Declare Function MathLog CDecl Lib "msvcrt" Alias "log" (ByVal dblValue As Double) As Double
Private Declare Function MathSin CDecl Lib "msvcrt" Alias "sin" (ByVal dblValue As Double) As Double
Private Declare Function MathSqr CDecl Lib "msvcrt" Alias "sqrt" (ByVal dblValue As Double) As Double
Private Declare Function MathTan CDecl Lib "msvcrt" Alias "tan" (ByVal dblValue As Double) As Double
Private Declare Function VarAbs Lib "oleaut32" (pvarIn As Variant, pvarResult As Variant) As Long
Private Declare Function VarDateFromStr Lib "oleaut32" (ByVal strIn As LongPtr, ByVal lcid As Long, ByVal dwFlags As Long, pdateOut As Date) As Long
Private Declare Function VarFix Lib "oleaut32" (pvarIn As Variant, pvarResult As Variant) As Long
Private Declare Function VarFormat Lib "oleaut32" (pvarIn As Variant, ByVal pstrFormat As LongPtr, ByVal iFirstDay As Long, ByVal iFirstWeek As Long, ByVal dwFlags As Long, pbstrOut As String) As Long
Private Declare Function VarFormatCurrency Lib "oleaut32" (pvarIn As Variant, ByVal iNumDig As Long, ByVal iIncLead As Long, ByVal iUseParens As Long, ByVal iGroup As Long, ByVal dwFlags As Long, pbstrOut As String) As Long
Private Declare Function VarFormatDateTime Lib "oleaut32" (pvarIn As Variant, ByVal iNamedFormat As Long, ByVal dwFlags As Long, pbstrOut As String) As Long
Private Declare Function VarFormatNumber Lib "oleaut32" (pvarIn As Variant, ByVal iNumDig As Long, ByVal iIncLead As Long, ByVal iUseParens As Long, ByVal iGroup As Long, ByVal dwFlags As Long, pbstrOut As String) As Long
Private Declare Function VarFormatPercent Lib "oleaut32" (pvarIn As Variant, ByVal iNumDig As Long, ByVal iIncLead As Long, ByVal iUseParens As Long, ByVal iGroup As Long, ByVal dwFlags As Long, pbstrOut As String) As Long
Private Declare Function VariantChangeType Lib "oleaut32" (pvargDest As Variant, pvarSrc As Variant, ByVal wFlags As Integer, ByVal vt As Integer) As Long
Private Declare Function VarInt Lib "oleaut32" (pvarIn As Variant, pvarResult As Variant) As Long
Private Declare Function VarMonthName Lib "oleaut32" (ByVal iMonth As Long, ByVal fAbbrev As Long, ByVal dwFlags As Long, pbstrOut As String) As Long
Private Declare Function VarRound Lib "oleaut32" (pvarIn As Variant, ByVal cDecimals As Long, pvarResult As Variant) As Long
Private Declare Function VarWeekdayName Lib "oleaut32" (ByVal iWeekday As Long, ByVal fAbbrev As Long, ByVal iFirstDay As Long, ByVal dwFlags As Long, pbstrOut As String) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_RANDOM_START          As Long = &H50000
Private Const LNG_RANDOM_FACTOR         As Long = &HFD43FD
Private Const LNG_RANDOM_STEP           As Long = &HC39EC3
Private Const DBL_RANDOM_RANGE          As Double = 16777216
Private Const DBL_MAX_EXP               As Double = 709.782712893384

Private m_lRandom                   As Long
Private m_bRandomReady              As Boolean

'=========================================================================
' Functions
'=========================================================================

'--- an error of a function of oleaut32
Public Sub CheckAutomation(ByVal hResult As Long)
    If hResult < 0 Then
        On Error GoTo 0
        Select Case hResult
        Case DISP_E_TYPEMISMATCH
            Err.Raise ucsErrTypeMismatch
        Case DISP_E_OVERFLOW
            Err.Raise ucsErrOverflow
        Case Else
            Err.Raise ucsErrInvalidCall
        End Select
    End If
End Sub

'--- not for an error value, which the functions of Windows accept
Private Sub pvCheckValue(vValue As Variant)
    If VarType(vValue) = vbError Then
        On Error GoTo 0
        Err.Raise ucsErrTypeMismatch
    End If
End Sub

Private Sub pvCheckArgument(ByVal bValid As Boolean)
    If Not bValid Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
End Sub

'--- calculations

Public Function OwnAbs(vValue As Variant) As Variant
    pvCheckValue vValue
    CheckAutomation VarAbs(vValue, OwnAbs)
End Function

Public Function OwnFix(vValue As Variant) As Variant
    pvCheckValue vValue
    CheckAutomation VarFix(vValue, OwnFix)
End Function

Public Function OwnInt(vValue As Variant) As Variant
    pvCheckValue vValue
    CheckAutomation VarInt(vValue, OwnInt)
End Function

Public Function OwnRound(vValue As Variant, ByVal lDigits As Long) As Variant
    pvCheckArgument lDigits >= 0
    pvCheckValue vValue
    CheckAutomation VarRound(vValue, lDigits, OwnRound)
End Function

Public Function OwnSgn(vValue As Variant) As Integer
    Dim dblValue        As Double

    pvCheckValue vValue
    dblValue = vValue
    OwnSgn = -(dblValue > 0) + (dblValue < 0)
End Function

Public Function OwnAtn(ByVal dblValue As Double) As Double
    OwnAtn = MathAtn(dblValue)
End Function

Public Function OwnCos(ByVal dblValue As Double) As Double
    OwnCos = MathCos(dblValue)
End Function

Public Function OwnExp(ByVal dblValue As Double) As Double
    If dblValue > DBL_MAX_EXP Then
        On Error GoTo 0
        Err.Raise ucsErrOverflow
    End If
    OwnExp = MathExp(dblValue)
End Function

Public Function OwnLog(ByVal dblValue As Double) As Double
    pvCheckArgument dblValue > 0
    OwnLog = MathLog(dblValue)
End Function

Public Function OwnSin(ByVal dblValue As Double) As Double
    OwnSin = MathSin(dblValue)
End Function

Public Function OwnSqr(ByVal dblValue As Double) As Double
    pvCheckArgument dblValue >= 0
    OwnSqr = MathSqr(dblValue)
End Function

Public Function OwnTan(ByVal dblValue As Double) As Double
    OwnTan = MathTan(dblValue)
End Function

'--- random numbers have 24 bits and are the same ones that VB6 gives

Public Function OwnRnd(ByVal sngValue As Single) As Single
    Dim lBits           As Long

    pvStartRandom
    If sngValue < 0 Then
        Call CopyMemory(VarPtr(lBits), VarPtr(sngValue), 4)
        m_lRandom = pvKeepBits(CDbl(lBits And &HFFFFFF) + ((lBits And &H7F000000) \ &H1000000 Or &H80))
    End If
    If sngValue <> 0 Then
        m_lRandom = pvKeepBits(pvMultiply(m_lRandom, LNG_RANDOM_FACTOR) + LNG_RANDOM_STEP)
    End If
    OwnRnd = m_lRandom / DBL_RANDOM_RANGE
End Function

Public Sub OwnRandomize(vValue As Variant)
    Dim aBits(0 To 1)   As Long
    Dim dblValue        As Double

    pvStartRandom
    If IsMissing(vValue) Then
        dblValue = OwnTimer()
    Else
        dblValue = vValue
    End If
    Call CopyMemory(VarPtr(aBits(0)), VarPtr(dblValue), 8)
    aBits(0) = (aBits(1) And &HFFFF&) Xor ((aBits(1) And &H7FFF0000) \ &H10000 Or IIf(aBits(1) < 0, &H8000&, 0))
    m_lRandom = (m_lRandom And &HFF) Or aBits(0) * &H100
End Sub

Private Sub pvStartRandom()
    If Not m_bRandomReady Then
        m_bRandomReady = True
        m_lRandom = LNG_RANDOM_START
    End If
End Sub

'--- the lowest 24 bits
Private Function pvKeepBits(ByVal dblValue As Double) As Long
    pvKeepBits = dblValue - Int(dblValue / DBL_RANDOM_RANGE) * DBL_RANDOM_RANGE
End Function

'--- in two parts, because a Double keeps only 53 bits
Private Function pvMultiply(ByVal lLeft As Long, ByVal lRight As Long) As Double
    pvMultiply = CDbl(lLeft) * (lRight And &HFFF) + pvKeepBits(CDbl(lLeft) * (lRight \ &H1000)) * 4096#
End Function

'--- colors

Public Function OwnQBColor(ByVal nColor As Integer) As Long
    Dim lBright         As Long

    pvCheckArgument nColor >= 0 And nColor <= 15
    Select Case nColor
    Case 7
        OwnQBColor = &HC0C0C0
    Case 8
        OwnQBColor = &H808080
    Case Else
        lBright = IIf(nColor > 8, 255, 128)
        OwnQBColor = Sgn(nColor And 4) * lBright + Sgn(nColor And 2) * lBright * &H100 + (nColor And 1) * lBright * &H10000
    End Select
End Function

Public Function OwnRGB(ByVal nRed As Integer, ByVal nGreen As Integer, ByVal nBlue As Integer) As Long
    pvCheckArgument nRed >= 0 And nGreen >= 0 And nBlue >= 0
    OwnRGB = IIf(nRed > 255, 255, nRed) + IIf(nGreen > 255, 255, nGreen) * &H100& + IIf(nBlue > 255, 255, nBlue) * &H10000
End Function

'--- values of other types

Public Function OwnCDec(vValue As Variant) As Variant
    pvCheckValue vValue
    If IsNull(vValue) Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidNull
    End If
    CheckAutomation VariantChangeType(OwnCDec, vValue, 0, VT_DECIMAL)
End Function

Public Function OwnIsDate(vValue As Variant) As Boolean
    Dim dValue          As Date

    If VarType(vValue) = vbDate Then
        OwnIsDate = True
    ElseIf VarType(vValue) = vbString Then
        '--- not for a text that is only a number
        OwnIsDate = (VarDateFromStr(StrPtr(CStr(vValue)), LOCALE_USER_DEFAULT, 0, dValue) = 0)
    End If
End Function

Public Function OwnIsNumeric(vValue As Variant) As Boolean
    Dim dblValue        As Double

    Select Case VarType(vValue)
    Case vbEmpty, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbBoolean, vbDecimal, vbByte, VT_I8
        OwnIsNumeric = True
    Case vbString
        On Error GoTo QH
        dblValue = CDbl(vValue)
        OwnIsNumeric = True
    End Select
QH:
End Function

'--- money. bDue is not 0 when payments are at the start of a period

Public Function OwnSLN(ByVal dblCost As Double, ByVal dblSalvage As Double, ByVal dblLife As Double) As Double
    pvCheckArgument dblLife <> 0
    OwnSLN = (dblCost - dblSalvage) / dblLife
End Function

Public Function OwnSYD(ByVal dblCost As Double, ByVal dblSalvage As Double, ByVal dblLife As Double, ByVal dblPeriod As Double) As Double
    pvCheckArgument dblSalvage >= 0 And dblPeriod <= dblLife And dblPeriod > 0
    OwnSYD = (dblCost - dblSalvage) / (dblLife * (dblLife + 1)) * (dblLife + 1 - dblPeriod) * 2
End Function

Public Function OwnDDB(ByVal dblCost As Double, ByVal dblSalvage As Double, ByVal dblLife As Double, ByVal dblPeriod As Double, ByVal dblFactor As Double) As Double
    Dim dblRest         As Double
    Dim dblSpent        As Double

    pvCheckArgument dblFactor > 0 And dblSalvage >= 0 And dblPeriod > 0 And dblPeriod <= dblLife
    If dblCost <= 0 Then
        Exit Function
    End If
    If dblLife < 2 Or dblLife = 2 And dblPeriod <= 1 Then
        OwnDDB = dblCost - dblSalvage
        Exit Function
    ElseIf dblLife = 2 And dblPeriod > 1 Then
        Exit Function
    End If
    If dblPeriod <= 1 Then
        OwnDDB = dblCost * dblFactor / dblLife
        If OwnDDB > dblCost - dblSalvage Then
            OwnDDB = dblCost - dblSalvage
        End If
        Exit Function
    End If
    dblRest = (dblLife - dblFactor) / dblLife
    OwnDDB = dblFactor * dblCost / dblLife * dblRest ^ (dblPeriod - 1)
    dblSpent = dblCost * (1 - dblRest ^ dblPeriod) - dblCost + dblSalvage
    If dblSpent > 0 Then
        OwnDDB = OwnDDB - dblSpent
    End If
    If OwnDDB < 0 Then
        OwnDDB = 0
    End If
End Function

Public Function OwnFV(ByVal dblRate As Double, ByVal dblPeriods As Double, ByVal dblPayment As Double, ByVal dblValue As Double, ByVal lDue As Long) As Double
    Dim dblGrowth       As Double

    If dblRate = 0 Then
        OwnFV = -dblValue - dblPayment * dblPeriods
    Else
        dblGrowth = (1 + dblRate) ^ dblPeriods
        OwnFV = -dblValue * dblGrowth - dblPayment / dblRate * IIf(lDue <> 0, 1 + dblRate, 1#) * (dblGrowth - 1)
    End If
End Function

Public Function OwnPV(ByVal dblRate As Double, ByVal dblPeriods As Double, ByVal dblPayment As Double, ByVal dblFuture As Double, ByVal lDue As Long) As Double
    Dim dblGrowth       As Double

    If dblRate = 0 Then
        OwnPV = -dblFuture - dblPayment * dblPeriods
    Else
        dblGrowth = (1 + dblRate) ^ dblPeriods
        OwnPV = -(dblFuture + dblPayment * IIf(lDue <> 0, 1 + dblRate, 1#) * ((dblGrowth - 1) / dblRate)) / dblGrowth
    End If
End Function

Public Function OwnPmt(ByVal dblRate As Double, ByVal dblPeriods As Double, ByVal dblValue As Double, ByVal dblFuture As Double, ByVal lDue As Long) As Double
    Dim dblGrowth       As Double

    pvCheckArgument dblPeriods <> 0
    If dblRate = 0 Then
        OwnPmt = (-dblFuture - dblValue) / dblPeriods
    Else
        dblGrowth = (1 + dblRate) ^ dblPeriods
        OwnPmt = (-dblFuture - dblValue * dblGrowth) / (IIf(lDue <> 0, 1 + dblRate, 1#) * (dblGrowth - 1)) * dblRate
    End If
End Function

Public Function OwnIPmt(ByVal dblRate As Double, ByVal dblPeriod As Double, ByVal dblPeriods As Double, ByVal dblValue As Double, ByVal dblFuture As Double, ByVal lDue As Long) As Double
    Dim dblPayment      As Double

    pvCheckArgument dblPeriod > 0 And dblPeriod < dblPeriods + 1
    If lDue <> 0 And dblPeriod = 1 Then
        Exit Function
    End If
    dblPayment = OwnPmt(dblRate, dblPeriods, dblValue, dblFuture, lDue)
    If lDue <> 0 Then
        dblValue = dblValue + dblPayment
    End If
    OwnIPmt = OwnFV(dblRate, dblPeriod - IIf(lDue <> 0, 2, 1), dblPayment, dblValue, 0) * dblRate
End Function

Public Function OwnPPmt(ByVal dblRate As Double, ByVal dblPeriod As Double, ByVal dblPeriods As Double, ByVal dblValue As Double, ByVal dblFuture As Double, ByVal lDue As Long) As Double
    pvCheckArgument dblPeriod > 0 And dblPeriod < dblPeriods + 1
    OwnPPmt = OwnPmt(dblRate, dblPeriods, dblValue, dblFuture, lDue) - OwnIPmt(dblRate, dblPeriod, dblPeriods, dblValue, dblFuture, lDue)
End Function

Public Function OwnNPer(ByVal dblRate As Double, ByVal dblPayment As Double, ByVal dblValue As Double, ByVal dblFuture As Double, ByVal lDue As Long) As Double
    Dim dblStep         As Double
    Dim dblFirst        As Double
    Dim dblLast         As Double

    pvCheckArgument dblRate > -1
    If dblRate = 0 Then
        pvCheckArgument dblPayment <> 0
        OwnNPer = -(dblValue + dblFuture) / dblPayment
        Exit Function
    End If
    dblStep = dblPayment * IIf(lDue <> 0, 1 + dblRate, 1#) / dblRate
    dblLast = -dblFuture + dblStep
    dblFirst = dblValue + dblStep
    If dblLast < 0 And dblFirst < 0 Then
        dblLast = -dblLast
        dblFirst = -dblFirst
    End If
    pvCheckArgument dblLast > 0 And dblFirst > 0
    OwnNPer = (Log(dblLast) - Log(dblFirst)) / Log(1 + dblRate)
End Function

Public Function OwnRate(ByVal dblPeriods As Double, ByVal dblPayment As Double, ByVal dblValue As Double, ByVal dblFuture As Double, ByVal lDue As Long, ByVal dblGuess As Double) As Double
    Const DBL_STEP      As Double = 0.00001
    Const DBL_EXACT     As Double = 0.0000001
    Dim dblRate         As Double
    Dim dblResult       As Double
    Dim dblOtherRate    As Double
    Dim dblOther        As Double
    Dim lIdx            As Long
    Dim dblSwap         As Double

    pvCheckArgument dblPeriods > 0
    dblRate = dblGuess
    dblResult = pvCheckRate(dblRate, dblPeriods, dblPayment, dblValue, dblFuture, lDue)
    dblOtherRate = IIf(dblResult > 0, dblRate / 2, dblRate * 2)
    dblOther = pvCheckRate(dblOtherRate, dblPeriods, dblPayment, dblValue, dblFuture, lDue)
    For lIdx = 0 To 39
        If dblOther = dblResult Then
            dblRate = dblRate + IIf(dblOtherRate > dblRate, -DBL_STEP, DBL_STEP)
            dblResult = pvCheckRate(dblRate, dblPeriods, dblPayment, dblValue, dblFuture, lDue)
            pvCheckArgument dblOther <> dblResult
        End If
        dblRate = dblOtherRate - (dblOtherRate - dblRate) * dblOther / (dblOther - dblResult)
        dblResult = pvCheckRate(dblRate, dblPeriods, dblPayment, dblValue, dblFuture, lDue)
        If Abs(dblResult) < DBL_EXACT Then
            OwnRate = dblRate
            Exit Function
        End If
        dblSwap = dblResult
        dblResult = dblOther
        dblOther = dblSwap
        dblSwap = dblRate
        dblRate = dblOtherRate
        dblOtherRate = dblSwap
    Next
    pvCheckArgument False
End Function

'--- the last item is the first one to be divided, so that each has the rate as many times as its place
Private Function pvDiscount(vValues As Variant, ByVal dblRate As Double) As Double
    Dim lIdx            As Long

    For lIdx = UBound(vValues) To LBound(vValues) Step -1
        pvDiscount = pvDiscount / (1 + dblRate) + vValues(lIdx)
    Next
End Function

Private Function pvTakePayments(vValues As Variant, ByVal bPositive As Boolean) As Double()
    Dim aResult()       As Double
    Dim lIdx            As Long

    aResult = vValues
    For lIdx = LBound(aResult) To UBound(aResult)
        If (aResult(lIdx) > 0) <> bPositive Then
            aResult(lIdx) = 0
        End If
    Next
    pvTakePayments = aResult
End Function

Private Sub pvCheckPayments(vValues As Variant)
    Dim aValues()       As Double

    aValues = vValues
    On Error GoTo EH
    If UBound(aValues) >= LBound(aValues) Then
        Exit Sub
    End If
EH:
    On Error GoTo 0
    pvCheckArgument False
End Sub

Public Function OwnNPV(ByVal dblRate As Double, vValues As Variant) As Double
    pvCheckPayments vValues
    pvCheckArgument dblRate <> -1
    OwnNPV = pvDiscount(vValues, dblRate) / (1 + dblRate)
End Function

Public Function OwnMIRR(vValues As Variant, ByVal dblFinance As Double, ByVal dblReinvest As Double) As Double
    Dim lCount          As Long
    Dim dblPaid         As Double
    Dim dblGained       As Double

    pvCheckPayments vValues
    pvCheckArgument dblFinance <> -1 And dblReinvest <> -1
    lCount = UBound(vValues) - LBound(vValues) + 1
    pvCheckArgument lCount > 1
    dblPaid = pvDiscount(pvTakePayments(vValues, bPositive:=False), dblFinance)
    dblGained = pvDiscount(pvTakePayments(vValues, bPositive:=True), dblReinvest) * (1 + dblReinvest) ^ (lCount - 1)
    If dblPaid = 0 Then
        On Error GoTo 0
        Err.Raise ucsErrDivisionByZero
    End If
    OwnMIRR = (-dblGained / dblPaid) ^ (1 / (lCount - 1)) - 1
End Function

Public Function OwnIRR(vValues As Variant, ByVal dblGuess As Double) As Double
    Const DBL_STEP      As Double = 0.00001
    Const DBL_EXACT     As Double = 0.0000001
    Dim dblLimit        As Double
    Dim dblRate         As Double
    Dim dblResult       As Double
    Dim dblOtherRate    As Double
    Dim dblOther        As Double
    Dim lIdx            As Long
    Dim dblSwap         As Double

    pvCheckPayments vValues
    pvCheckArgument dblGuess > -1 And UBound(vValues) > LBound(vValues)
    For lIdx = LBound(vValues) To UBound(vValues)
        If Abs(vValues(lIdx)) > dblLimit Then
            dblLimit = Abs(vValues(lIdx))
        End If
    Next
    dblLimit = dblLimit * DBL_EXACT * 0.01
    dblRate = dblGuess
    dblResult = pvDiscount(vValues, dblRate)
    dblOtherRate = dblRate + IIf(dblResult > 0, DBL_STEP, -DBL_STEP)
    pvCheckArgument dblOtherRate > -1
    dblOther = pvDiscount(vValues, dblOtherRate)
    For lIdx = 0 To 39
        If dblOther = dblResult Then
            dblRate = dblRate + IIf(dblOtherRate > dblRate, -DBL_STEP, DBL_STEP)
            dblResult = pvDiscount(vValues, dblRate)
            pvCheckArgument dblOther <> dblResult
        End If
        dblRate = dblOtherRate - (dblOtherRate - dblRate) * dblOther / (dblOther - dblResult)
        If dblRate <= -1 Then
            dblRate = (dblOtherRate - 1) * 0.5
        End If
        dblResult = pvDiscount(vValues, dblRate)
        If Abs(dblResult) < dblLimit And Abs(dblRate - dblOtherRate) < DBL_EXACT * 0.001 Then
            OwnIRR = dblRate
            Exit Function
        End If
        dblSwap = dblResult
        dblResult = dblOther
        dblOther = dblSwap
        dblSwap = dblRate
        dblRate = dblOtherRate
        dblOtherRate = dblSwap
    Next
    pvCheckArgument False
End Function

'--- the range of the numbers in which one is, such as " 1: 5"
Public Function OwnPartition(ByVal lNumber As Long, ByVal lStart As Long, ByVal lStop As Long, ByVal lInterval As Long) As String
    Dim sLower          As String
    Dim sUpper          As String
    Dim lWidth          As Long

    pvCheckArgument lStart >= 0 And lStop > lStart And lInterval >= 1
    If lNumber < lStart Then
        sUpper = lStart - 1
    ElseIf lNumber > lStop Then
        sLower = lStop + 1
    Else
        lNumber = lNumber - (lNumber - lStart) Mod lInterval
        sLower = lNumber
        sUpper = IIf(lNumber > lStop - lInterval + 1, lStop, lNumber + lInterval - 1)
    End If
    lWidth = Len(CStr(lStop + 1))
    If Len(CStr(lStart - 1)) > lWidth Then
        lWidth = Len(CStr(lStart - 1))
    End If
    OwnPartition = Right$(Space$(lWidth) & sLower, lWidth) & ":" & Right$(Space$(lWidth) & sUpper, lWidth)
End Function

'--- 0 when the rate is right
Private Function pvCheckRate(ByVal dblRate As Double, ByVal dblPeriods As Double, ByVal dblPayment As Double, ByVal dblValue As Double, ByVal dblFuture As Double, ByVal lDue As Long) As Double
    Dim dblGrowth       As Double

    If dblRate = 0 Then
        pvCheckRate = dblValue + dblPayment * dblPeriods + dblFuture
    Else
        dblGrowth = (dblRate + 1) ^ dblPeriods
        pvCheckRate = dblValue * dblGrowth + dblPayment * IIf(lDue <> 0, 1 + dblRate, 1#) * (dblGrowth - 1) / dblRate + dblFuture
    End If
End Function

'--- formats

Public Function OwnFormat(vValue As Variant, sFormat As String, ByVal lFirstDay As Long, ByVal lFirstWeek As Long) As String
    CheckAutomation VarFormat(vValue, StrPtr(sFormat), lFirstDay, lFirstWeek, 0, OwnFormat)
End Function

Public Function OwnFormatCurrency(vValue As Variant, ByVal lDigits As Long, ByVal lLeading As Long, ByVal lParens As Long, ByVal lGroup As Long) As String
    CheckAutomation VarFormatCurrency(vValue, lDigits, lLeading, lParens, lGroup, 0, OwnFormatCurrency)
End Function

Public Function OwnFormatNumber(vValue As Variant, ByVal lDigits As Long, ByVal lLeading As Long, ByVal lParens As Long, ByVal lGroup As Long) As String
    CheckAutomation VarFormatNumber(vValue, lDigits, lLeading, lParens, lGroup, 0, OwnFormatNumber)
End Function

Public Function OwnFormatPercent(vValue As Variant, ByVal lDigits As Long, ByVal lLeading As Long, ByVal lParens As Long, ByVal lGroup As Long) As String
    CheckAutomation VarFormatPercent(vValue, lDigits, lLeading, lParens, lGroup, 0, OwnFormatPercent)
End Function

Public Function OwnFormatDateTime(ByVal dValue As Date, ByVal lFormat As Long) As String
    Dim vValue          As Variant

    vValue = dValue
    CheckAutomation VarFormatDateTime(vValue, lFormat, 0, OwnFormatDateTime)
End Function

Public Function OwnMonthName(ByVal lMonth As Long, ByVal bAbbreviate As Boolean) As String
    CheckAutomation VarMonthName(lMonth, bAbbreviate, 0, OwnMonthName)
End Function

Public Function OwnWeekdayName(ByVal lWeekday As Long, ByVal bAbbreviate As Boolean, ByVal lFirstDay As Long) As String
    CheckAutomation VarWeekdayName(lWeekday, bAbbreviate, lFirstDay, 0, OwnWeekdayName)
End Function
