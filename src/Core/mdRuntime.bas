Attribute VB_Name = "mdRuntime"
'=========================================================================
'
' VeryBasic
'
' Operations of the VM that are more than moving values. They return an
' error number instead of raising a VB6 error
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- for SafeArray features
Private Const FADF_STATIC                   As Long = &H2
Private Const FADF_FIXEDSIZE                As Long = &H10
'--- VARTYPE
Private Const VT_I8                         As Integer = 20
'--- HRESULT
Private Const DISP_E_TYPEMISMATCH           As Long = &H80020005
Private Const DISP_E_OVERFLOW               As Long = &H8002000A
Private Const DISP_E_DIVBYZERO              As Long = &H80020012
'--- for VarXxxFromStr
Private Const LOCALE_USER_DEFAULT           As Long = &H400

Private Declare Function VarBoolFromStr Lib "oleaut32" (ByVal strIn As LongPtr, ByVal lcid As Long, ByVal dwFlags As Long, pboolOut As Boolean) As Long
Private Declare Function VarCyAdd Lib "oleaut32" (ByVal cyLeft As Currency, ByVal cyRight As Currency, pcyResult As Currency) As Long
Private Declare Function VarCyFromR8 Lib "oleaut32" (ByVal dblIn As Double, pcyOut As Currency) As Long
Private Declare Function VarCyFromStr Lib "oleaut32" (ByVal strIn As LongPtr, ByVal lcid As Long, ByVal dwFlags As Long, pcyOut As Currency) As Long
Private Declare Function VarCyMul Lib "oleaut32" (ByVal cyLeft As Currency, ByVal cyRight As Currency, pcyResult As Currency) As Long
Private Declare Function VarCySub Lib "oleaut32" (ByVal cyLeft As Currency, ByVal cyRight As Currency, pcyResult As Currency) As Long
Private Declare Function VarDateFromStr Lib "oleaut32" (ByVal strIn As LongPtr, ByVal lcid As Long, ByVal dwFlags As Long, pdateOut As Date) As Long
Private Declare Function VarI4FromStr Lib "oleaut32" (ByVal strIn As LongPtr, ByVal lcid As Long, ByVal dwFlags As Long, plOut As Long) As Long
#If Win64 Then
Private Declare Function VarI8FromStr Lib "oleaut32" (ByVal strIn As LongPtr, ByVal lcid As Long, ByVal dwFlags As Long, plOut As LongPtr) As Long
#End If
Private Declare Function VarR8FromStr Lib "oleaut32" (ByVal strIn As LongPtr, ByVal lcid As Long, ByVal dwFlags As Long, pdblOut As Double) As Long
Private Declare Function VarR8Pow Lib "oleaut32" (ByVal dblLeft As Double, ByVal dblRight As Double, pdblResult As Double) As Long
Private Declare Function VarMul Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarDiv Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarIdiv Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarMod Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarAdd Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VariantChangeType Lib "oleaut32" (pvargDest As Variant, pvarSrc As Variant, ByVal wFlags As Integer, ByVal vt As Integer) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)

Private Type SAFEARRAY1D
    cDims               As Integer
    fFeatures           As Integer
    cbElements          As Long
    cLocks              As Long
    pvData              As LongPtr
    cElements           As Long
    lLbound             As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

#If Win64 Then
Public Const LNG_SLOT_SIZE              As Long = 32
Public Const LNG_VARIANT_SIZE           As Long = 24
Public Const LNG_VARIANT_HIGH           As Long = 4
#Else
Public Const LNG_SLOT_SIZE              As Long = 16
Public Const LNG_VARIANT_SIZE           As Long = 16
Public Const LNG_VARIANT_HIGH           As Long = 3
#End If
'--- values
Public Const LNG_VARIANT_DATA           As Long = 2
Private Const DBL_WIDE                  As Double = 9.2233720368547758E+18
Public Const LNG_MIN_LONG               As Long = &H80000000
Public Const LNG_MAX_LONG               As Long = &H7FFFFFFF
Private Const LNG_EXPONENT_MASK         As Long = &H7FF00000
'--- safe operands
Public Const DBL_SAFE_ADD               As Double = 8E+307
Public Const DBL_SAFE_MUL               As Double = 1E+150
Public Const DBL_SAFE_DIV               As Double = 1E-150
'--- limits of types
Private Const DBL_MAX_SINGLE            As Double = 3.40282356779733E+38
Private Const DBL_MIN_DATE              As Double = -657435
Private Const DBL_MAX_DATE              As Double = 2958466

Public g_uMem                       As UcsMemoryType
Public g_bMapped                    As Boolean
Private m_aHeaders(0 To 9)          As SAFEARRAY1D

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

'=========================================================================
' Functions
'=========================================================================

Public Sub MapMemory()
    If g_bMapped Then
        Exit Sub
    End If
    g_bMapped = True
    pvMapArray 0, 1
    pvMapArray 1, 2
    pvMapArray 2, 4
    pvMapArray 3, 4
    pvMapArray 4, 8
    pvMapArray 5, 8
    pvMapArray 6, 8
    pvMapArray 7, 4
    pvMapArray 8, 16
    pvMapArray 9, 4
End Sub

Public Sub UnmapMemory()
    Dim lIdx            As Long
    Dim lpNull          As LongPtr

    If Not g_bMapped Then
        Exit Sub
    End If
    For lIdx = 0 To UBound(m_aHeaders)
        Call CopyMemory(VarPtr(g_uMem) + lIdx * LenB(lpNull), VarPtr(lpNull), LenB(lpNull))
    Next
    g_bMapped = False
End Sub

Public Function ParseNumber(sText As String, ByVal lLocale As Long, dblResult As Double) As UcsErrorEnum
    ParseNumber = pvGetError(VarR8FromStr(StrPtr(sText), lLocale, 0, dblResult))
End Function

Public Function ParseCurrency(sText As String, ByVal lLocale As Long, cyResult As Currency) As UcsErrorEnum
    ParseCurrency = pvGetError(VarCyFromStr(StrPtr(sText), lLocale, 0, cyResult))
End Function

'--- a number of 64 bits in a Variant, or a Long when it fits in one. The text has only digits, or starts with &H or &O
Public Function ParseWide(sText As String, vResult As Variant) As Boolean
    Dim vValue          As Variant

    If VariantChangeType(vValue, sText, 0, VT_I8) = 0 Then
        ShrinkWide vValue, vResult
        ParseWide = True
    End If
End Function

Public Sub ShrinkWide(vValue As Variant, vResult As Variant)
    If vValue >= -2147483648# And vValue <= 2147483647# Then
        vResult = CLng(vValue)
    Else
        vResult = vValue
    End If
End Sub

'--- the value of another type as a number of 64 bits. Windows refuses a Double over 2 ^ 61, so its halves are converted
Public Function ConvertToWide(vValue As Variant, vResult As Variant) As Long
    Dim dblHigh         As Double
    Dim vHigh           As Variant
    Dim vLow            As Variant
    Dim vFactor         As Variant

    If VarType(vValue) = vbDouble Then
        If Abs(vValue) >= 2 ^ 53 And vValue >= -(2 ^ 63) And vValue < 2 ^ 63 Then
            dblHigh = Int(vValue / 2 ^ 32)
            Call VariantChangeType(vHigh, dblHigh, 0, VT_I8)
            Call VariantChangeType(vFactor, 2 ^ 32, 0, VT_I8)
            Call VariantChangeType(vLow, vValue - dblHigh * 2 ^ 32, 0, VT_I8)
            Call VarMul(vHigh, vFactor, vHigh)
            ConvertToWide = VarAdd(vHigh, vLow, vResult)
            Exit Function
        End If
    End If
    ConvertToWide = VariantChangeType(vResult, vValue, 0, VT_I8)
End Function

'--- the halves of the number in a Variant
Public Sub GetWideParts(vValue As Variant, lLow As Long, lHigh As Long)
    Dim aParts(0 To 1)  As Long

    Call CopyMemory(VarPtr(aParts(0)), VarPtr(vValue) + 8, 8)
    lLow = aParts(0)
    lHigh = aParts(1)
End Sub

Public Function CreateWide(ByVal lLow As Long, ByVal lHigh As Long) As Variant
    Dim aParts(0 To 1)  As Long
    Dim nKind           As Integer

    aParts(0) = lLow
    aParts(1) = lHigh
    nKind = VT_I8
    CreateWide = 0&
    Call CopyMemory(VarPtr(CreateWide), VarPtr(nKind), 2)
    Call CopyMemory(VarPtr(CreateWide) + 8, VarPtr(aParts(0)), 8)
End Function

Public Function ParseDate(sText As String, ByVal lLocale As Long, dResult As Date) As UcsErrorEnum
    ParseDate = pvGetError(VarDateFromStr(StrPtr(sText), lLocale, 0, dResult))
End Function

'--- a value is in the slot at lTop, which is an address divided by 4

Public Function ConvertSlot(ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    If eFrom = eTo Then
        Exit Function
    End If
    If (eFrom = ucsTypPtr And eTo <> ucsTypVar) Or (eTo = ucsTypPtr And eFrom <> ucsTypVar) Then
        ConvertSlot = pvConvertPointer(eFrom, eTo, lTop)
        Exit Function
    End If
    If eFrom = ucsTypVar Then
        ConvertSlot = ConvertFromVariant(eTo, lTop)
    ElseIf eTo = ucsTypVar Then
        ConvertToVariant eFrom, lTop
    ElseIf eTo = ucsTypArr Then
        pvConvertToBytes lTop
    ElseIf eFrom >= LNG_TYPE_FIRST Then
        ConvertBytesToString lTop
    ElseIf eFrom = ucsTypStr Then
        ConvertSlot = pvConvertFromString(eTo, lTop)
    ElseIf eTo = ucsTypStr Then
        pvConvertToString eFrom, lTop
    Else
        ConvertSlot = pvConvertNumber(eFrom, eTo, lTop)
    End If
End Function

'--- the slot has a byte array, which is released
Public Sub ConvertBytesToString(ByVal lTop As LongPtr)
    Dim lpArray         As LongPtr
    Dim lSize           As Long
    Dim sText           As String

    lpArray = g_uMem.Pointers(lTop)
    lSize = CountArrayElements(lpArray)
    If lSize > 0 Then
        sText = LeftB$(String$((lSize + 1) \ 2, 0), lSize)
        Call CopyMemory(StrPtr(sText), GetItemAddress(lpArray, 0), lSize)
    End If
    ReleaseArray lpArray
    g_uMem.Pointers(lTop) = 0
    g_uMem.Strings(lTop) = sText
End Sub

'--- lTop is a free slot
Public Sub LoadValue(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, ByVal lTop As LongPtr)
    Select Case eType
    Case ucsTypByte
        g_uMem.Bytes(lTop * 4) = g_uMem.Bytes(lpValue)
    Case ucsTypBool, ucsTypInt
        g_uMem.Ints(lTop * 2) = g_uMem.Ints(lpValue \ 2)
    Case ucsTypLong, ucsTypSng
        g_uMem.Longs(lTop) = g_uMem.Longs(lpValue \ 4)
    Case ucsTypStr
        g_uMem.Pointers(lTop) = 0
        g_uMem.Strings(lTop) = g_uMem.Strings(lpValue \ 4)
    Case ucsTypVar
        LoadVariant lTop, lpValue
    Case ucsTypObj
        g_uMem.Pointers(lTop) = g_uMem.Pointers(lpValue \ 4)
        AddReference g_uMem.Pointers(lTop)
    Case ucsTypArr
        g_uMem.Pointers(lTop) = CopyArray(g_uMem.Pointers(lpValue \ 4))
    Case Is >= LNG_TYPE_FIRST
        LoadValue GetSlotType(g_aTypes, eType), lpValue, lTop
    Case Else
        g_uMem.Longs(lTop) = g_uMem.Longs(lpValue \ 4)
        g_uMem.Longs(lTop + 1) = g_uMem.Longs(lpValue \ 4 + 1)
    End Select
End Sub

'--- moves the value out of the slot
Public Function StoreValue(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lpOld           As LongPtr

    Select Case eType
    Case ucsTypByte
        g_uMem.Bytes(lpValue) = g_uMem.Bytes(lTop * 4)
    Case ucsTypBool, ucsTypInt
        g_uMem.Ints(lpValue \ 2) = g_uMem.Ints(lTop * 2)
    Case ucsTypLong, ucsTypSng
        g_uMem.Longs(lpValue \ 4) = g_uMem.Longs(lTop)
    Case ucsTypStr
        g_uMem.Strings(lpValue \ 4) = vbNullString
        g_uMem.Pointers(lpValue \ 4) = g_uMem.Pointers(lTop)
    Case ucsTypVar
        StoreValue = StoreVariant(lpValue, lTop)
    Case ucsTypObj, ucsTypArr
        '--- first the new value, because the old one can lead to this variable
        lpOld = g_uMem.Pointers(lpValue \ 4)
        If eType = ucsTypArr Then
            If IsArrayLocked(lpOld) Then
                StoreValue = ucsErrArrayLocked
                Exit Function
            End If
        End If
        g_uMem.Pointers(lpValue \ 4) = g_uMem.Pointers(lTop)
        If eType = ucsTypObj Then
            ReleaseReference lpOld
        Else
            ReleaseArray lpOld
        End If
    Case Is >= LNG_TYPE_FIRST
        StoreValue = StoreValue(GetSlotType(g_aTypes, eType), lpValue, lTop)
    Case Else
        g_uMem.Longs(lpValue \ 4) = g_uMem.Longs(lTop)
        g_uMem.Longs(lpValue \ 4 + 1) = g_uMem.Longs(lTop + 1)
    End Select
End Function

'--- releases what a variable or a slot owns and leaves it empty
Public Sub ReleaseValue(ByVal eType As UcsDataTypeEnum, ByVal lTop As LongPtr)
    Dim lpValue         As LongPtr

    Select Case eType
    Case ucsTypStr
        g_uMem.Strings(lTop) = vbNullString
    Case ucsTypVar
        ReleaseVariant lTop
    Case ucsTypObj
        lpValue = g_uMem.Pointers(lTop)
        g_uMem.Pointers(lTop) = 0
        ReleaseReference lpValue
    Case ucsTypArr
        lpValue = g_uMem.Pointers(lTop)
        g_uMem.Pointers(lTop) = 0
        ReleaseArray lpValue
    Case Is >= LNG_TYPE_FIRST
        If GetSlotType(g_aTypes, eType) <> ucsTypRec Then
            ReleaseValue GetSlotType(g_aTypes, eType), lTop
        ElseIf g_uMem.Pointers(lTop) <> 0 Then
            lpValue = g_uMem.Pointers(lTop)
            g_uMem.Pointers(lTop) = 0
            If g_aTypes(eType).IsOwned Then
                ReleaseMemory eType, lpValue
            End If
            FreeMemory lpValue
        End If
    End Select
End Sub

Public Function HasOwnedValue(ByVal eType As UcsDataTypeEnum) As Boolean
    HasOwnedValue = (eType = ucsTypStr Or eType = ucsTypVar Or eType = ucsTypObj Or eType >= LNG_TYPE_FIRST)
End Function

Public Function CalculateSlots(ByVal eFamily As UcsOpcodeEnum, ByVal eType As UcsDataTypeEnum, ByVal lLeft As LongPtr, ByVal lRight As LongPtr) As UcsErrorEnum
    Select Case eType
    Case ucsTypDbl
        CalculateSlots = pvCalculateDouble(eFamily, lLeft, lRight)
    Case ucsTypSng
        CalculateSlots = pvCalculateSingle(eFamily, lLeft, lRight)
    Case ucsTypCur
        CalculateSlots = pvCalculateCurrency(eFamily, lLeft, lRight)
    Case ucsTypByte
        CalculateSlots = pvCalculateByte(eFamily, lLeft, lRight)
    Case ucsTypInt
        CalculateSlots = pvCalculateInteger(eFamily, lLeft, lRight)
    Case ucsTypLong
        CalculateSlots = pvCalculateLong(eFamily, lLeft, lRight)
    Case ucsTypPtr
        CalculateSlots = pvCalculatePointer(eFamily, lLeft, lRight)
    End Select
End Function

Public Function NegateSlot(ByVal eType As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    Select Case eType
    Case ucsTypInt
        If g_uMem.Ints(lTop * 2) = &H8000 Then
            NegateSlot = ucsErrOverflow
        Else
            g_uMem.Ints(lTop * 2) = -g_uMem.Ints(lTop * 2)
        End If
    Case ucsTypLong
        If g_uMem.Longs(lTop) = &H80000000 Then
            NegateSlot = ucsErrOverflow
        Else
            g_uMem.Longs(lTop) = -g_uMem.Longs(lTop)
        End If
    Case ucsTypPtr
        NegateSlot = pvCalculatePointer(ucsOpcNegPtr And LNG_OPCODE_FAMILY, lTop, lTop)
    Case ucsTypSng
        g_uMem.Singles(lTop) = -g_uMem.Singles(lTop)
    Case ucsTypDbl, ucsTypDate
        g_uMem.Doubles(lTop \ 2) = -g_uMem.Doubles(lTop \ 2)
    Case ucsTypCur
        NegateSlot = pvGetError(VarCySub(0, g_uMem.Currencies(lTop \ 2), g_uMem.Currencies(lTop \ 2)))
    End Select
End Function

'--- negative, zero or positive as the left is less than, equal to or greater than the right
Public Function CompareSlots(ByVal eType As UcsDataTypeEnum, ByVal lLeft As LongPtr, ByVal lRight As LongPtr) As Long
    Select Case eType
    Case ucsTypByte
        CompareSlots = Sgn(CLng(g_uMem.Bytes(lLeft * 4)) - g_uMem.Bytes(lRight * 4))
    Case ucsTypBool, ucsTypInt
        CompareSlots = Sgn(CLng(g_uMem.Ints(lLeft * 2)) - g_uMem.Ints(lRight * 2))
    Case ucsTypLong
        If g_uMem.Longs(lLeft) < g_uMem.Longs(lRight) Then
            CompareSlots = -1
        ElseIf g_uMem.Longs(lLeft) > g_uMem.Longs(lRight) Then
            CompareSlots = 1
        End If
    Case ucsTypPtr
        '--- the same 8 bytes
        If g_uMem.Currencies(lLeft \ 2) < g_uMem.Currencies(lRight \ 2) Then
            CompareSlots = -1
        ElseIf g_uMem.Currencies(lLeft \ 2) > g_uMem.Currencies(lRight \ 2) Then
            CompareSlots = 1
        End If
    Case ucsTypSng
        If g_uMem.Singles(lLeft) < g_uMem.Singles(lRight) Then
            CompareSlots = -1
        ElseIf g_uMem.Singles(lLeft) > g_uMem.Singles(lRight) Then
            CompareSlots = 1
        End If
    Case ucsTypDbl, ucsTypDate
        If g_uMem.Doubles(lLeft \ 2) < g_uMem.Doubles(lRight \ 2) Then
            CompareSlots = -1
        ElseIf g_uMem.Doubles(lLeft \ 2) > g_uMem.Doubles(lRight \ 2) Then
            CompareSlots = 1
        End If
    Case ucsTypCur
        If g_uMem.Currencies(lLeft \ 2) < g_uMem.Currencies(lRight \ 2) Then
            CompareSlots = -1
        ElseIf g_uMem.Currencies(lLeft \ 2) > g_uMem.Currencies(lRight \ 2) Then
            CompareSlots = 1
        End If
    Case ucsTypStr
        CompareSlots = StrComp(g_uMem.Strings(lLeft), g_uMem.Strings(lRight), vbBinaryCompare)
    End Select
End Function

'--- Like, or a comparison that ignores case
Public Function CompareTexts(ByVal eOpcode As UcsOpcodeEnum, lTop As LongPtr) As UcsErrorEnum
    Dim sLeft           As String
    Dim sRight          As String
    Dim lResult         As Long

    On Error GoTo EH
    sLeft = g_uMem.Strings(lTop - LNG_SLOT_SIZE \ 4)
    sRight = g_uMem.Strings(lTop)
    Select Case eOpcode
    Case ucsOpcLike
        lResult = (sLeft Like sRight)
    Case ucsOpcLikeText
        lResult = pvIsLikeText(sLeft, sRight)
    Case Else
        lResult = StrComp(sLeft, sRight, vbTextCompare)
    End Select
    g_uMem.Strings(lTop) = vbNullString
    lTop = lTop - LNG_SLOT_SIZE \ 4
    g_uMem.Strings(lTop) = vbNullString
    g_uMem.Longs(lTop) = lResult
    Exit Function
EH:
    CompareTexts = Err.Number
End Function

Private Function pvIsLikeText(sLeft As String, sRight As String) As Boolean
    pvIsLikeText = (LCase$(sLeft) Like LCase$(sRight))
End Function

Private Sub pvMapArray(ByVal lIdx As Long, ByVal lSize As Long)
    Dim lpHeader        As LongPtr

    With m_aHeaders(lIdx)
        .cDims = 1
        .fFeatures = FADF_STATIC Or FADF_FIXEDSIZE
        .cbElements = lSize
#If VeryBasic = 0 Then
        '--- 4 GB, an address in the second half is a negative number
        .lLbound = &H80000000 \ lSize
        .pvData = &H80000000
        Select Case lSize
        Case 1
            .cElements = &HFFFFFFFF
        Case 2
            .cElements = &H80000000
        Case Else
            .cElements = 2 * (&H40000000 \ lSize)
        End Select
#Else
        .cElements = &H7FFFFFFF \ lSize
#End If
    End With
    lpHeader = VarPtr(m_aHeaders(lIdx))
    Call CopyMemory(VarPtr(g_uMem) + lIdx * LenB(lpHeader), VarPtr(lpHeader), LenB(lpHeader))
End Sub

Private Function pvGetError(ByVal hResult As Long) As UcsErrorEnum
    Select Case hResult
    Case 0
        pvGetError = ucsErrNone
    Case DISP_E_TYPEMISMATCH
        pvGetError = ucsErrTypeMismatch
    Case DISP_E_OVERFLOW
        pvGetError = ucsErrOverflow
    Case DISP_E_DIVBYZERO
        pvGetError = ucsErrDivisionByZero
    Case Else
        pvGetError = ucsErrInvalidCall
    End Select
End Function

Private Function pvConvertFromString(ByVal eTo As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim sText           As String
    Dim eError          As UcsErrorEnum
    Dim bValue          As Boolean
    Dim cyValue         As Currency
    Dim dValue          As Date
    Dim lValue          As Long
    Dim dblValue        As Double

    sText = g_uMem.Strings(lTop)
    g_uMem.Strings(lTop) = vbNullString
    Select Case eTo
    Case ucsTypBool
        eError = pvGetError(VarBoolFromStr(StrPtr(sText), LOCALE_USER_DEFAULT, 0, bValue))
        g_uMem.Ints(lTop * 2) = bValue
    Case ucsTypCur
        eError = pvGetError(VarCyFromStr(StrPtr(sText), LOCALE_USER_DEFAULT, 0, cyValue))
        g_uMem.Currencies(lTop \ 2) = cyValue
    Case ucsTypDate
        eError = ParseDate(sText, LOCALE_USER_DEFAULT, dValue)
        g_uMem.Dates(lTop \ 2) = dValue
        If eError <> ucsErrNone Then
            '--- a number is accepted too
            If ParseNumber(sText, LOCALE_USER_DEFAULT, dblValue) = ucsErrNone Then
                g_uMem.Doubles(lTop \ 2) = dblValue
                If pvConvertNumber(ucsTypDbl, ucsTypDate, lTop) = ucsErrNone Then
                    eError = ucsErrNone
                End If
            End If
        End If
    Case ucsTypLong
        eError = pvGetError(VarI4FromStr(StrPtr(sText), LOCALE_USER_DEFAULT, 0, lValue))
        g_uMem.Longs(lTop) = lValue
    Case Else
        eError = ParseNumber(sText, LOCALE_USER_DEFAULT, dblValue)
        If eError = ucsErrNone Then
            If eTo = ucsTypInt And dblValue > 32767 And dblValue <= 65535 And InStr(sText, "&") <> 0 Then
                '--- &HFFFF is -1
                dblValue = dblValue - 65536
            End If
            g_uMem.Doubles(lTop \ 2) = dblValue
            eError = pvConvertNumber(ucsTypDbl, eTo, lTop)
        End If
    End Select
    If eError <> ucsErrNone Then
        g_uMem.Longs(lTop) = 0
        g_uMem.Longs(lTop + 1) = 0
    End If
    pvConvertFromString = eError
End Function

Private Sub pvConvertToString(ByVal eFrom As UcsDataTypeEnum, ByVal lTop As LongPtr)
    Dim sText           As String

    Select Case eFrom
    Case ucsTypBool
        sText = CStr(CBool(g_uMem.Ints(lTop * 2)))
    Case ucsTypByte
        sText = CStr(g_uMem.Bytes(lTop * 4))
    Case ucsTypInt
        sText = CStr(g_uMem.Ints(lTop * 2))
    Case ucsTypLong
        sText = CStr(g_uMem.Longs(lTop))
    Case ucsTypSng
        sText = CStr(g_uMem.Singles(lTop))
    Case ucsTypDbl
        sText = CStr(g_uMem.Doubles(lTop \ 2))
    Case ucsTypCur
        sText = CStr(g_uMem.Currencies(lTop \ 2))
    Case ucsTypDate
        sText = CStr(g_uMem.Dates(lTop \ 2))
    End Select
    '--- the slot holds a number, which must not be released as a string
    g_uMem.Pointers(lTop) = 0
    g_uMem.Strings(lTop) = sText
End Sub

Private Sub pvConvertToBytes(ByVal lTop As LongPtr)
    Dim lpArray         As LongPtr

    lpArray = CreateByteArray(g_uMem.Pointers(lTop), LenB(g_uMem.Strings(lTop)))
    g_uMem.Strings(lTop) = vbNullString
    g_uMem.Pointers(lTop) = lpArray
End Sub

Private Function pvConvertNumber(ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim dblValue        As Double

    Select Case eFrom
    Case ucsTypBool, ucsTypInt
        dblValue = g_uMem.Ints(lTop * 2)
    Case ucsTypByte
        dblValue = g_uMem.Bytes(lTop * 4)
    Case ucsTypLong
        dblValue = g_uMem.Longs(lTop)
    Case ucsTypSng
        dblValue = g_uMem.Singles(lTop)
    Case ucsTypDbl, ucsTypDate
        dblValue = g_uMem.Doubles(lTop \ 2)
    Case ucsTypCur
        dblValue = g_uMem.Currencies(lTop \ 2)
    End Select
    pvConvertNumber = ucsErrOverflow
    Select Case eTo
    Case ucsTypBool
        g_uMem.Ints(lTop * 2) = (dblValue <> 0)
    Case ucsTypByte
        '--- True becomes 255
        If eFrom = ucsTypBool Then
            dblValue = Abs(dblValue) * 255
        End If
        If dblValue < -0.5 Or dblValue >= 255.5 Then
            Exit Function
        End If
        g_uMem.Bytes(lTop * 4) = dblValue
    Case ucsTypInt
        If dblValue < -32768.5 Or dblValue >= 32767.5 Then
            Exit Function
        End If
        g_uMem.Ints(lTop * 2) = dblValue
    Case ucsTypLong
        If dblValue < -2147483648.5 Or dblValue >= 2147483647.5 Then
            Exit Function
        End If
        g_uMem.Longs(lTop) = dblValue
    Case ucsTypSng
        If Abs(dblValue) >= DBL_MAX_SINGLE Then
            Exit Function
        End If
        g_uMem.Singles(lTop) = dblValue
    Case ucsTypDbl
        g_uMem.Doubles(lTop \ 2) = dblValue
    Case ucsTypCur
        pvConvertNumber = pvGetError(VarCyFromR8(dblValue, g_uMem.Currencies(lTop \ 2)))
        Exit Function
    Case ucsTypDate
        If dblValue <= DBL_MIN_DATE Or dblValue >= DBL_MAX_DATE Then
            Exit Function
        End If
        g_uMem.Doubles(lTop \ 2) = dblValue
    End Select
    pvConvertNumber = ucsErrNone
End Function

Private Function pvCalculateDouble(ByVal eFamily As UcsOpcodeEnum, ByVal lLeft As LongPtr, ByVal lRight As LongPtr) As UcsErrorEnum
    Dim dblLeft         As Double
    Dim dblRight        As Double
    Dim vLeft           As Variant
    Dim vRight          As Variant
    Dim vResult         As Variant
    Dim eError          As UcsErrorEnum
    Dim dblResult       As Double

    dblLeft = g_uMem.Doubles(lLeft \ 2)
    dblRight = g_uMem.Doubles(lRight \ 2)
    If eFamily = (ucsOpcSubDbl And LNG_OPCODE_FAMILY) Then
        dblRight = -dblRight
    End If
    vLeft = dblLeft
    vRight = dblRight
    Select Case eFamily
    Case ucsOpcAddDbl And LNG_OPCODE_FAMILY, ucsOpcSubDbl And LNG_OPCODE_FAMILY
        If Abs(dblLeft) < DBL_SAFE_ADD And Abs(dblRight) < DBL_SAFE_ADD Then
            dblResult = dblLeft + dblRight
        Else
            eError = pvGetError(VarAdd(vLeft, vRight, vResult))
        End If
    Case ucsOpcMulDbl And LNG_OPCODE_FAMILY
        If Abs(dblLeft) < DBL_SAFE_MUL And Abs(dblRight) < DBL_SAFE_MUL Then
            dblResult = dblLeft * dblRight
        Else
            eError = pvGetError(VarMul(vLeft, vRight, vResult))
        End If
    Case ucsOpcDivDbl And LNG_OPCODE_FAMILY
        If dblRight = 0 Then
            eError = ucsErrDivisionByZero
            If dblLeft = 0 Then
                eError = ucsErrOverflow
            End If
        ElseIf Abs(dblLeft) < DBL_SAFE_MUL And Abs(dblRight) > DBL_SAFE_DIV Then
            dblResult = dblLeft / dblRight
        Else
            eError = pvGetError(VarDiv(vLeft, vRight, vResult))
        End If
    Case ucsOpcPowDbl And LNG_OPCODE_FAMILY
        If (dblLeft = 0 And dblRight < 0) Or (dblLeft < 0 And dblRight <> Int(dblRight)) Then
            eError = ucsErrInvalidCall
        Else
            eError = pvGetError(VarR8Pow(dblLeft, dblRight, dblResult))
            If eError = ucsErrNone And pvIsInfinite(dblResult) Then
                eError = ucsErrOverflow
            End If
        End If
    End Select
    If eError = ucsErrNone Then
        If Not IsEmpty(vResult) Then
            dblResult = vResult
        End If
        g_uMem.Doubles(lLeft \ 2) = dblResult
    End If
    pvCalculateDouble = eError
End Function

Private Function pvIsInfinite(dblValue As Double) As Boolean
    Dim lHigh           As Long

    Call CopyMemory(VarPtr(lHigh), VarPtr(dblValue) + 4, 4)
    pvIsInfinite = ((lHigh And LNG_EXPONENT_MASK) = LNG_EXPONENT_MASK)
End Function

Private Function pvCalculateSingle(ByVal eFamily As UcsOpcodeEnum, ByVal lLeft As LongPtr, ByVal lRight As LongPtr) As UcsErrorEnum
    Dim dblLeft         As Double
    Dim dblRight        As Double
    Dim dblResult       As Double

    dblLeft = g_uMem.Singles(lLeft)
    dblRight = g_uMem.Singles(lRight)
    Select Case eFamily
    Case ucsOpcAddSng And LNG_OPCODE_FAMILY
        dblResult = dblLeft + dblRight
    Case ucsOpcSubSng And LNG_OPCODE_FAMILY
        dblResult = dblLeft - dblRight
    Case ucsOpcMulSng And LNG_OPCODE_FAMILY
        dblResult = dblLeft * dblRight
    Case ucsOpcDivSng And LNG_OPCODE_FAMILY
        If dblRight = 0 Then
            pvCalculateSingle = ucsErrDivisionByZero
            If dblLeft = 0 Then
                pvCalculateSingle = ucsErrOverflow
            End If
            Exit Function
        End If
        dblResult = dblLeft / dblRight
    End Select
    If Abs(dblResult) >= DBL_MAX_SINGLE Then
        pvCalculateSingle = ucsErrOverflow
    Else
        g_uMem.Singles(lLeft) = dblResult
    End If
End Function

Private Function pvCalculateCurrency(ByVal eFamily As UcsOpcodeEnum, ByVal lLeft As LongPtr, ByVal lRight As LongPtr) As UcsErrorEnum
    Dim cyLeft          As Currency
    Dim cyRight         As Currency
    Dim cyResult        As Currency
    Dim hResult         As Long

    cyLeft = g_uMem.Currencies(lLeft \ 2)
    cyRight = g_uMem.Currencies(lRight \ 2)
    Select Case eFamily
    Case ucsOpcAddCur And LNG_OPCODE_FAMILY
        hResult = VarCyAdd(cyLeft, cyRight, cyResult)
    Case ucsOpcSubCur And LNG_OPCODE_FAMILY
        hResult = VarCySub(cyLeft, cyRight, cyResult)
    Case ucsOpcMulCur And LNG_OPCODE_FAMILY
        hResult = VarCyMul(cyLeft, cyRight, cyResult)
    End Select
    pvCalculateCurrency = pvGetError(hResult)
    If hResult = 0 Then
        g_uMem.Currencies(lLeft \ 2) = cyResult
    End If
End Function

Private Function pvCalculateByte(ByVal eFamily As UcsOpcodeEnum, ByVal lLeft As LongPtr, ByVal lRight As LongPtr) As UcsErrorEnum
    Dim lResult         As Long

    pvCalculateByte = pvCalculateSmall(eFamily, g_uMem.Bytes(lLeft * 4), g_uMem.Bytes(lRight * 4), lResult)
    If pvCalculateByte = ucsErrNone Then
        If lResult < 0 Or lResult > 255 Then
            pvCalculateByte = ucsErrOverflow
        Else
            g_uMem.Bytes(lLeft * 4) = lResult
        End If
    End If
End Function

Private Function pvCalculateInteger(ByVal eFamily As UcsOpcodeEnum, ByVal lLeft As LongPtr, ByVal lRight As LongPtr) As UcsErrorEnum
    Dim lResult         As Long

    pvCalculateInteger = pvCalculateSmall(eFamily, g_uMem.Ints(lLeft * 2), g_uMem.Ints(lRight * 2), lResult)
    If pvCalculateInteger = ucsErrNone Then
        If lResult < -32768 Or lResult > 32767 Then
            pvCalculateInteger = ucsErrOverflow
        Else
            g_uMem.Ints(lLeft * 2) = lResult
        End If
    End If
End Function

'--- the operands have at most 16 bits, so the result cannot exceed a Long
Private Function pvCalculateSmall(ByVal eFamily As UcsOpcodeEnum, ByVal lLeft As Long, ByVal lRight As Long, lResult As Long) As UcsErrorEnum
    Select Case eFamily
    Case ucsOpcAddInt And LNG_OPCODE_FAMILY
        lResult = lLeft + lRight
    Case ucsOpcSubInt And LNG_OPCODE_FAMILY
        lResult = lLeft - lRight
    Case ucsOpcMulInt And LNG_OPCODE_FAMILY
        lResult = lLeft * lRight
    Case ucsOpcIDivInt And LNG_OPCODE_FAMILY, ucsOpcModInt And LNG_OPCODE_FAMILY
        If lRight = 0 Then
            pvCalculateSmall = ucsErrDivisionByZero
        ElseIf eFamily = (ucsOpcIDivInt And LNG_OPCODE_FAMILY) Then
            lResult = lLeft \ lRight
        Else
            lResult = lLeft Mod lRight
        End If
    End Select
End Function

Private Function pvCalculateLong(ByVal eFamily As UcsOpcodeEnum, ByVal lLeft As LongPtr, ByVal lRight As LongPtr) As UcsErrorEnum
    Dim lDivisor        As Long

    lDivisor = g_uMem.Longs(lRight)
    If lDivisor = 0 Then
        pvCalculateLong = ucsErrDivisionByZero
    ElseIf eFamily = (ucsOpcIDivLong And LNG_OPCODE_FAMILY) Then
        If lDivisor = -1 And g_uMem.Longs(lLeft) = &H80000000 Then
            pvCalculateLong = ucsErrOverflow
        Else
            g_uMem.Longs(lLeft) = g_uMem.Longs(lLeft) \ lDivisor
        End If
    ElseIf lDivisor = -1 Then
        g_uMem.Longs(lLeft) = 0
    Else
        g_uMem.Longs(lLeft) = g_uMem.Longs(lLeft) Mod lDivisor
    End If
End Function

#If Win64 Then
'--- a LongPtr has more digits than a Double
Private Function pvConvertPointer(ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim sText           As String
    Dim lValue          As LongPtr

    If eTo = ucsTypPtr Then
        Select Case eFrom
        Case ucsTypBool, ucsTypInt
            lValue = g_uMem.Ints(lTop * 2)
        Case ucsTypByte
            lValue = g_uMem.Bytes(lTop * 4)
        Case ucsTypLong
            lValue = g_uMem.Longs(lTop)
        Case ucsTypStr
            sText = g_uMem.Strings(lTop)
            g_uMem.Strings(lTop) = vbNullString
            pvConvertPointer = pvGetError(VarI8FromStr(StrPtr(sText), LOCALE_USER_DEFAULT, 0, lValue))
        Case Else
            pvConvertPointer = pvConvertNumber(eFrom, ucsTypDbl, lTop)
            If pvConvertPointer = ucsErrNone Then
                If g_uMem.Doubles(lTop \ 2) >= -DBL_WIDE And g_uMem.Doubles(lTop \ 2) < DBL_WIDE Then
                    lValue = g_uMem.Doubles(lTop \ 2)
                Else
                    pvConvertPointer = ucsErrOverflow
                End If
            End If
        End Select
        g_uMem.Pointers(lTop) = lValue
        Exit Function
    End If
    lValue = g_uMem.Pointers(lTop)
    Select Case eTo
    Case ucsTypBool
        g_uMem.Ints(lTop * 2) = (lValue <> 0)
    Case ucsTypStr
        g_uMem.Pointers(lTop) = 0
        g_uMem.Strings(lTop) = CStr(lValue)
    Case ucsTypByte, ucsTypInt, ucsTypLong
        If lValue < LNG_MIN_LONG Or lValue > LNG_MAX_LONG Then
            pvConvertPointer = ucsErrOverflow
        Else
            pvConvertPointer = pvConvertNumber(ucsTypLong, eTo, lTop)
        End If
    Case Else
        g_uMem.Doubles(lTop \ 2) = lValue
        pvConvertPointer = pvConvertNumber(ucsTypDbl, eTo, lTop)
    End Select
End Function

Private Function pvCalculatePointer(ByVal eFamily As UcsOpcodeEnum, ByVal lLeft As LongPtr, ByVal lRight As LongPtr) As UcsErrorEnum
    Dim lValue          As LongPtr
    Dim lOther          As LongPtr

    On Error GoTo EH
    lValue = g_uMem.Pointers(lLeft)
    lOther = g_uMem.Pointers(lRight)
    Select Case eFamily
    Case ucsOpcAddPtr And LNG_OPCODE_FAMILY
        lValue = lValue + lOther
    Case ucsOpcSubPtr And LNG_OPCODE_FAMILY
        lValue = lValue - lOther
    Case ucsOpcMulPtr And LNG_OPCODE_FAMILY
        lValue = lValue * lOther
    Case ucsOpcIDivPtr And LNG_OPCODE_FAMILY
        lValue = lValue \ lOther
    Case ucsOpcModPtr And LNG_OPCODE_FAMILY
        lValue = lValue Mod lOther
    Case ucsOpcNegPtr And LNG_OPCODE_FAMILY
        lValue = 0 - lValue
    End Select
    g_uMem.Pointers(lLeft) = lValue
    Exit Function
EH:
    pvCalculatePointer = Err.Number
End Function
#Else
'--- a LongLong in a program of 32 bits. Windows converts and multiplies it, a sum is that of two Currency values
Private Function pvConvertPointer(ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim vValue          As Variant
    Dim vResult         As Variant
    Dim lLow            As Long
    Dim lHigh           As Long
    Dim sText           As String
    Dim hResult         As Long

    If eTo = ucsTypPtr Then
        Select Case eFrom
        Case ucsTypBool, ucsTypInt
            lLow = g_uMem.Ints(lTop * 2)
            lHigh = lLow < 0
        Case ucsTypByte
            lLow = g_uMem.Bytes(lTop * 4)
        Case ucsTypLong
            lLow = g_uMem.Longs(lTop)
            lHigh = lLow < 0
        Case Else
            Select Case eFrom
            Case ucsTypStr
                sText = g_uMem.Strings(lTop)
                g_uMem.Strings(lTop) = vbNullString
                vValue = sText
            Case ucsTypCur
                vValue = g_uMem.Currencies(lTop \ 2)
            Case Else
                pvConvertPointer = pvConvertNumber(eFrom, ucsTypDbl, lTop)
                vValue = g_uMem.Doubles(lTop \ 2)
            End Select
            hResult = ConvertToWide(vValue, vResult)
            If hResult <> 0 Then
                pvConvertPointer = pvGetError(hResult)
                Exit Function
            End If
            GetWideParts vResult, lLow, lHigh
        End Select
        g_uMem.Longs(lTop) = lLow
        g_uMem.Longs(lTop + 1) = lHigh
        Exit Function
    End If
    lLow = g_uMem.Longs(lTop)
    lHigh = g_uMem.Longs(lTop + 1)
    vValue = CreateWide(lLow, lHigh)
    Select Case eTo
    Case ucsTypBool
        g_uMem.Ints(lTop * 2) = (lLow <> 0 Or lHigh <> 0)
    Case ucsTypStr
        hResult = VariantChangeType(vResult, vValue, 0, vbString)
        sText = vResult
        g_uMem.Pointers(lTop) = 0
        g_uMem.Strings(lTop) = sText
    Case ucsTypByte, ucsTypInt, ucsTypLong
        If lHigh <> CLng(lLow < 0) Then
            pvConvertPointer = ucsErrOverflow
        Else
            pvConvertPointer = pvConvertNumber(ucsTypLong, eTo, lTop)
        End If
    Case ucsTypCur
        hResult = VariantChangeType(vResult, vValue, 0, vbCurrency)
        If hResult = 0 Then
            g_uMem.Currencies(lTop \ 2) = vResult
        End If
        pvConvertPointer = pvGetError(hResult)
    Case Else
        hResult = VariantChangeType(vResult, vValue, 0, vbDouble)
        g_uMem.Doubles(lTop \ 2) = vResult
        pvConvertPointer = pvConvertNumber(ucsTypDbl, eTo, lTop)
    End Select
End Function

Private Function pvCalculatePointer(ByVal eFamily As UcsOpcodeEnum, ByVal lLeft As LongPtr, ByVal lRight As LongPtr) As UcsErrorEnum
    Dim cyResult        As Currency
    Dim vLeft           As Variant
    Dim vRight          As Variant
    Dim vResult         As Variant
    Dim hResult         As Long

    Select Case eFamily
    Case ucsOpcAddPtr And LNG_OPCODE_FAMILY
        hResult = VarCyAdd(g_uMem.Currencies(lLeft \ 2), g_uMem.Currencies(lRight \ 2), cyResult)
    Case ucsOpcSubPtr And LNG_OPCODE_FAMILY
        hResult = VarCySub(g_uMem.Currencies(lLeft \ 2), g_uMem.Currencies(lRight \ 2), cyResult)
    Case ucsOpcNegPtr And LNG_OPCODE_FAMILY
        hResult = VarCySub(0, g_uMem.Currencies(lLeft \ 2), cyResult)
    Case Else
        vLeft = CreateWide(g_uMem.Longs(lLeft), g_uMem.Longs(lLeft + 1))
        vRight = CreateWide(g_uMem.Longs(lRight), g_uMem.Longs(lRight + 1))
        Select Case eFamily
        Case ucsOpcMulPtr And LNG_OPCODE_FAMILY
            hResult = VarMul(vLeft, vRight, vResult)
        Case ucsOpcIDivPtr And LNG_OPCODE_FAMILY
            hResult = VarIdiv(vLeft, vRight, vResult)
        Case ucsOpcModPtr And LNG_OPCODE_FAMILY
            hResult = VarMod(vLeft, vRight, vResult)
        End Select
        If hResult = 0 Then
            If VarType(vResult) <> VT_I8 Then
                hResult = DISP_E_OVERFLOW
            Else
                GetWideParts vResult, g_uMem.Longs(lLeft), g_uMem.Longs(lLeft + 1)
            End If
        End If
        pvCalculatePointer = pvGetError(hResult)
        Exit Function
    End Select
    If hResult = 0 Then
        g_uMem.Currencies(lLeft \ 2) = cyResult
    End If
    pvCalculatePointer = pvGetError(hResult)
End Function
#End If
