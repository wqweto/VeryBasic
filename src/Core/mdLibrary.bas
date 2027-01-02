Attribute VB_Name = "mdLibrary"
'=========================================================================
'
' VeryBasic
'
' Built-in functions. They are those of VB6, so a failing one is the only
' place where the VM catches a VB6 error
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Const REGDB_E_CLASSNOTREG           As Long = &H80040154
'--- VARTYPE
Private Const VT_I8                         As Long = 20

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)
Private Declare Function SetLocalTime Lib "kernel32" (lpSystemTime As SYSTEMTIME) As Long
Private Declare Function VariantTimeToSystemTime Lib "oleaut32" (ByVal vTime As Double, lpSystemTime As SYSTEMTIME) As Long

Private Type SYSTEMTIME
    wYear               As Integer
    wMonth              As Integer
    wDayOfWeek          As Integer
    wDay                As Integer
    wHour               As Integer
    wMinute             As Integer
    wSecond             As Integer
    wMilliseconds       As Integer
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_SLOT                  As Long = LNG_SLOT_SIZE \ 4
Private Const DBL_MAX_EXP               As Double = 709.782712893384

Public g_sProgramFile               As String
Public g_sCommand                   As String
Private m_sPrinted                  As String

'--- the result of the function that runs, in the variable for its type
Private Type UcsResultType
    Text                As String
    Whole               As Long
    Real                As Double
    Small               As Single
    Moment              As Date
    Mixed               As Variant
    Address             As LongPtr
End Type

'=========================================================================
' Functions
'=========================================================================

'--- the rest cannot be compiled yet
Public Function IsBuiltinReady(ByVal eBuiltin As UcsBuiltinEnum) As Boolean
    IsBuiltinReady = (Left$(GetBuiltinName(eBuiltin), 6) <> "Debug.")
End Function

'--- after an error the arguments stay on the stack
Public Function CallBuiltin(ByVal eBuiltin As UcsBuiltinEnum, lTop As LongPtr) As UcsErrorEnum
    Dim uResult         As UcsResultType
    Dim lCount          As Long
    Dim eType           As UcsDataTypeEnum
    Dim lArg            As LongPtr
    Dim lIdx            As Long

    On Error GoTo EH
    GetBuiltinStack eBuiltin, lCount, eType
    lArg = lTop - (lCount - 1) * LNG_SLOT
    CallBuiltin = pvCallString(eBuiltin, lArg, uResult)
    If CallBuiltin <> ucsErrNone Then
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        If GetParamType(eBuiltin, lIdx) = LNG_TYPE_ARGUMENTS Then
            ReleaseValue ucsTypArr, lArg + lIdx * LNG_SLOT
        Else
            ReleaseValue GetParamType(eBuiltin, lIdx), lArg + lIdx * LNG_SLOT
        End If
    Next
    lTop = lArg - LNG_SLOT
    If eType <> ucsTypNone Then
        lTop = lArg
        Select Case eType
        Case ucsTypStr
            g_uMem.Pointers(lTop) = 0
            g_uMem.Strings(lTop) = uResult.Text
        Case ucsTypDbl
            g_uMem.Doubles(lTop \ 2) = uResult.Real
        Case ucsTypSng
            g_uMem.Singles(lTop) = uResult.Small
        Case ucsTypDate
            g_uMem.Dates(lTop \ 2) = uResult.Moment
        Case ucsTypVar
            g_uMem.Longs(lTop) = 0
            LoadVariant lTop, VarPtr(uResult.Mixed)
        Case ucsTypObj, ucsTypArr, ucsTypPtr
            g_uMem.Pointers(lTop) = uResult.Address
        Case Else
            g_uMem.Longs(lTop) = uResult.Whole
        End Select
    End If
    Exit Function
EH:
    CallBuiltin = Err.Number
    If Err.Description <> GetErrorText(Err.Number) And Not g_uErr.IsRaised Then
        '--- the text of another program is kept
        SetError Err.Number, g_uErr.Line
        g_uErr.Description = Err.Description
        g_uErr.Source = Err.Source
        g_uErr.IsRaised = True
    End If
End Function

Private Function pvCallString(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As LongPtr, uResult As UcsResultType) As UcsErrorEnum
    With g_uMem
        Select Case eBuiltin
        Case ucsBltAsc
            uResult.Whole = Asc(.Strings(lArg))
        Case ucsBltAscB
            uResult.Whole = AscB(.Strings(lArg))
        Case ucsBltAscW
            uResult.Whole = AscW(.Strings(lArg))
        Case ucsBltChr
            uResult.Text = Chr$(.Longs(lArg))
        Case ucsBltChrB
            uResult.Text = ChrB$(.Longs(lArg))
        Case ucsBltChrW
            uResult.Text = ChrW$(.Longs(lArg))
        Case ucsBltInStr
            uResult.Whole = InStr(.Longs(lArg), .Strings(lArg + LNG_SLOT), .Strings(lArg + 2 * LNG_SLOT), .Longs(lArg + 3 * LNG_SLOT))
        Case ucsBltInStrB
            uResult.Whole = InStrB(.Longs(lArg), .Strings(lArg + LNG_SLOT), .Strings(lArg + 2 * LNG_SLOT), .Longs(lArg + 3 * LNG_SLOT))
        Case ucsBltInStrRev
            uResult.Whole = InStrRev(.Strings(lArg), .Strings(lArg + LNG_SLOT), .Longs(lArg + 2 * LNG_SLOT), .Longs(lArg + 3 * LNG_SLOT))
        Case ucsBltLCase
            uResult.Text = LCase$(.Strings(lArg))
        Case ucsBltLeft
            uResult.Text = Left$(.Strings(lArg), .Longs(lArg + LNG_SLOT))
        Case ucsBltLeftB
            uResult.Text = LeftB$(.Strings(lArg), .Longs(lArg + LNG_SLOT))
        Case ucsBltLen
            uResult.Whole = Len(.Strings(lArg))
        Case ucsBltLenB
            uResult.Whole = LenB(.Strings(lArg))
        Case ucsBltLTrim
            uResult.Text = LTrim$(.Strings(lArg))
        Case ucsBltMid
            If .Longs(lArg + 2 * LNG_SLOT) = &H7FFFFFFF Then
                uResult.Text = Mid$(.Strings(lArg), .Longs(lArg + LNG_SLOT))
            Else
                uResult.Text = Mid$(.Strings(lArg), .Longs(lArg + LNG_SLOT), .Longs(lArg + 2 * LNG_SLOT))
            End If
        Case ucsBltMidB
            If .Longs(lArg + 2 * LNG_SLOT) = &H7FFFFFFF Then
                uResult.Text = MidB$(.Strings(lArg), .Longs(lArg + LNG_SLOT))
            Else
                uResult.Text = MidB$(.Strings(lArg), .Longs(lArg + LNG_SLOT), .Longs(lArg + 2 * LNG_SLOT))
            End If
        Case ucsBltReplace
            uResult.Text = Replace(.Strings(lArg), .Strings(lArg + LNG_SLOT), .Strings(lArg + 2 * LNG_SLOT), .Longs(lArg + 3 * LNG_SLOT), .Longs(lArg + 4 * LNG_SLOT), .Longs(lArg + 5 * LNG_SLOT))
        Case ucsBltRight
            uResult.Text = Right$(.Strings(lArg), .Longs(lArg + LNG_SLOT))
        Case ucsBltRightB
            uResult.Text = RightB$(.Strings(lArg), .Longs(lArg + LNG_SLOT))
        Case ucsBltRTrim
            uResult.Text = RTrim$(.Strings(lArg))
        Case ucsBltSpace
            uResult.Text = Space$(.Longs(lArg))
        Case ucsBltStrComp
            uResult.Whole = StrComp(.Strings(lArg), .Strings(lArg + LNG_SLOT), .Longs(lArg + 2 * LNG_SLOT))
        Case ucsBltStrConv
            If .Pointers(lArg) = 0 Then
                '--- a text without an address keeps none, for API functions
            ElseIf .Longs(lArg + 2 * LNG_SLOT) = 0 Then
                uResult.Text = StrConv(.Strings(lArg), .Longs(lArg + LNG_SLOT))
            Else
                uResult.Text = StrConv(.Strings(lArg), .Longs(lArg + LNG_SLOT), .Longs(lArg + 2 * LNG_SLOT))
            End If
        Case ucsBltStrReverse
            uResult.Text = StrReverse(.Strings(lArg))
        Case ucsBltTrim
            uResult.Text = Trim$(.Strings(lArg))
        Case ucsBltUCase
            uResult.Text = UCase$(.Strings(lArg))
        Case ucsBltVal
            uResult.Real = Val(.Strings(lArg))
        Case Else
            pvCallString = pvCallMath(eBuiltin, lArg, uResult)
        End Select
    End With
End Function

Private Function pvCallMath(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As LongPtr, uResult As UcsResultType) As UcsErrorEnum
    Dim dblArg          As Double

    With g_uMem
        dblArg = .Doubles(lArg \ 2)
        pvCallMath = pvCheckMath(eBuiltin, dblArg)
        If pvCallMath <> ucsErrNone Then
            Exit Function
        End If
        Select Case eBuiltin
        Case ucsBltAtn
            uResult.Real = Atn(dblArg)
        Case ucsBltCos
            uResult.Real = Cos(dblArg)
        Case ucsBltExp
            uResult.Real = Exp(dblArg)
        Case ucsBltLog
            uResult.Real = Log(dblArg)
        Case ucsBltRnd
            uResult.Small = Rnd(.Singles(lArg))
        Case ucsBltSin
            uResult.Real = Sin(dblArg)
        Case ucsBltSqr
            uResult.Real = Sqr(dblArg)
        Case ucsBltTan
            uResult.Real = Tan(dblArg)
        Case ucsBltDDB
            uResult.Real = DDB(dblArg, .Doubles((lArg + LNG_SLOT) \ 2), .Doubles((lArg + 2 * LNG_SLOT) \ 2), .Doubles((lArg + 3 * LNG_SLOT) \ 2), .Doubles((lArg + 4 * LNG_SLOT) \ 2))
        Case ucsBltFV
            uResult.Real = FV(dblArg, .Doubles((lArg + LNG_SLOT) \ 2), .Doubles((lArg + 2 * LNG_SLOT) \ 2), .Doubles((lArg + 3 * LNG_SLOT) \ 2), .Longs(lArg + 4 * LNG_SLOT))
        Case ucsBltIPmt
            uResult.Real = IPmt(dblArg, .Doubles((lArg + LNG_SLOT) \ 2), .Doubles((lArg + 2 * LNG_SLOT) \ 2), .Doubles((lArg + 3 * LNG_SLOT) \ 2), .Doubles((lArg + 4 * LNG_SLOT) \ 2), .Longs(lArg + 5 * LNG_SLOT))
        Case ucsBltNPer
            uResult.Real = NPer(dblArg, .Doubles((lArg + LNG_SLOT) \ 2), .Doubles((lArg + 2 * LNG_SLOT) \ 2), .Doubles((lArg + 3 * LNG_SLOT) \ 2), .Longs(lArg + 4 * LNG_SLOT))
        Case ucsBltPmt
            uResult.Real = Pmt(dblArg, .Doubles((lArg + LNG_SLOT) \ 2), .Doubles((lArg + 2 * LNG_SLOT) \ 2), .Doubles((lArg + 3 * LNG_SLOT) \ 2), .Longs(lArg + 4 * LNG_SLOT))
        Case ucsBltPPmt
            uResult.Real = PPmt(dblArg, .Doubles((lArg + LNG_SLOT) \ 2), .Doubles((lArg + 2 * LNG_SLOT) \ 2), .Doubles((lArg + 3 * LNG_SLOT) \ 2), .Doubles((lArg + 4 * LNG_SLOT) \ 2), .Longs(lArg + 5 * LNG_SLOT))
        Case ucsBltPV
            uResult.Real = PV(dblArg, .Doubles((lArg + LNG_SLOT) \ 2), .Doubles((lArg + 2 * LNG_SLOT) \ 2), .Doubles((lArg + 3 * LNG_SLOT) \ 2), .Longs(lArg + 4 * LNG_SLOT))
        Case ucsBltRate
            uResult.Real = Rate(dblArg, .Doubles((lArg + LNG_SLOT) \ 2), .Doubles((lArg + 2 * LNG_SLOT) \ 2), .Doubles((lArg + 3 * LNG_SLOT) \ 2), .Longs(lArg + 4 * LNG_SLOT), .Doubles((lArg + 5 * LNG_SLOT) \ 2))
        Case ucsBltIRR
            uResult.Real = IRR(pvGetNumbers(.Variants(lArg \ LNG_SLOT)), .Doubles((lArg + LNG_SLOT) \ 2))
        Case ucsBltMIRR
            uResult.Real = MIRR(pvGetNumbers(.Variants(lArg \ LNG_SLOT)), .Doubles((lArg + LNG_SLOT) \ 2), .Doubles((lArg + 2 * LNG_SLOT) \ 2))
        Case ucsBltNPV
            uResult.Real = NPV(dblArg, pvGetNumbers(.Variants((lArg + LNG_SLOT) \ LNG_SLOT)))
        Case ucsBltPartition
            uResult.Text = Partition(.Longs(lArg), .Longs(lArg + LNG_SLOT), .Longs(lArg + 2 * LNG_SLOT), .Longs(lArg + 3 * LNG_SLOT))
        Case ucsBltSLN
            uResult.Real = SLN(dblArg, .Doubles((lArg + LNG_SLOT) \ 2), .Doubles((lArg + 2 * LNG_SLOT) \ 2))
        Case ucsBltSYD
            uResult.Real = SYD(dblArg, .Doubles((lArg + LNG_SLOT) \ 2), .Doubles((lArg + 2 * LNG_SLOT) \ 2), .Doubles((lArg + 3 * LNG_SLOT) \ 2))
        Case Else
            pvCallMath = pvCallDate(eBuiltin, lArg, uResult)
        End Select
    End With
End Function

'--- the program is compiled without the checks that would find these
Private Function pvCheckMath(ByVal eBuiltin As UcsBuiltinEnum, ByVal dblArg As Double) As UcsErrorEnum
    Select Case eBuiltin
    Case ucsBltSqr
        If dblArg < 0 Then
            pvCheckMath = ucsErrInvalidCall
        End If
    Case ucsBltLog
        If dblArg <= 0 Then
            pvCheckMath = ucsErrInvalidCall
        End If
    Case ucsBltExp
        If dblArg > DBL_MAX_EXP Then
            pvCheckMath = ucsErrOverflow
        End If
    End Select
End Function

'--- the clock of the computer, only for a user that has the right to change it
Private Function pvSetClock(ByVal dblMoment As Double) As UcsErrorEnum
    Dim uTime           As SYSTEMTIME

    If VariantTimeToSystemTime(dblMoment, uTime) = 0 Then
        pvSetClock = ucsErrInvalidCall
    ElseIf SetLocalTime(uTime) = 0 Then
        pvSetClock = ucsErrPermissionDenied
    End If
End Function

Private Function pvCallDate(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As LongPtr, uResult As UcsResultType) As UcsErrorEnum
    With g_uMem
        Select Case eBuiltin
        Case ucsBltDate
            uResult.Moment = Date
        Case ucsBltDateAdd
            uResult.Moment = DateAdd(.Strings(lArg), .Doubles((lArg + LNG_SLOT) \ 2), .Dates((lArg + 2 * LNG_SLOT) \ 2))
        Case ucsBltDateDiff
            uResult.Whole = DateDiff(.Strings(lArg), .Dates((lArg + LNG_SLOT) \ 2), .Dates((lArg + 2 * LNG_SLOT) \ 2), .Longs(lArg + 3 * LNG_SLOT), .Longs(lArg + 4 * LNG_SLOT))
        Case ucsBltDatePart
            uResult.Whole = DatePart(.Strings(lArg), .Dates((lArg + LNG_SLOT) \ 2), .Longs(lArg + 2 * LNG_SLOT), .Longs(lArg + 3 * LNG_SLOT))
        Case ucsBltDateSerial
            uResult.Moment = DateSerial(.Ints(lArg * 2), .Ints((lArg + LNG_SLOT) * 2), .Ints((lArg + 2 * LNG_SLOT) * 2))
        Case ucsBltDateValue
            uResult.Moment = DateValue(.Strings(lArg))
        Case ucsBltDay
            uResult.Whole = Day(.Dates(lArg \ 2))
        Case ucsBltHour
            uResult.Whole = Hour(.Dates(lArg \ 2))
        Case ucsBltMinute
            uResult.Whole = Minute(.Dates(lArg \ 2))
        Case ucsBltMonth
            uResult.Whole = Month(.Dates(lArg \ 2))
        Case ucsBltMonthName
            uResult.Text = MonthName(.Longs(lArg), .Ints((lArg + LNG_SLOT) * 2) <> 0)
        Case ucsBltNow
            uResult.Moment = Now
        Case ucsBltSecond
            uResult.Whole = Second(.Dates(lArg \ 2))
        Case ucsBltLetDate
            pvCallDate = pvSetClock(Int(.Doubles(lArg \ 2)) + CDbl(Time))
        Case ucsBltLetTime
            pvCallDate = pvSetClock(CDbl(Date) + .Doubles(lArg \ 2) - Fix(.Doubles(lArg \ 2)))
        Case ucsBltTime
            uResult.Moment = Time
        Case ucsBltTimer
            uResult.Small = Timer
        Case ucsBltTimeSerial
            uResult.Moment = TimeSerial(.Ints(lArg * 2), .Ints((lArg + LNG_SLOT) * 2), .Ints((lArg + 2 * LNG_SLOT) * 2))
        Case ucsBltTimeValue
            uResult.Moment = TimeValue(.Strings(lArg))
        Case ucsBltWeekday
            uResult.Whole = Weekday(.Dates(lArg \ 2), .Longs(lArg + LNG_SLOT))
        Case ucsBltWeekdayName
            uResult.Text = WeekdayName(.Longs(lArg), .Ints((lArg + LNG_SLOT) * 2) <> 0, .Longs(lArg + 2 * LNG_SLOT))
        Case ucsBltYear
            uResult.Whole = Year(.Dates(lArg \ 2))
        Case ucsBltFormatDateTime
            uResult.Text = FormatDateTime(.Variants(lArg \ LNG_SLOT), .Longs(lArg + LNG_SLOT))
        Case Else
            pvCallDate = pvCallObject(eBuiltin, lArg, uResult)
        End Select
    End With
End Function

'--- Err and Erl
Private Function pvCallObject(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As LongPtr, uResult As UcsResultType) As UcsErrorEnum
    With g_uMem
        Select Case eBuiltin
        Case ucsBltErl
            uResult.Whole = g_uErr.Line
        Case ucsBltErrClear
            ClearError
        Case ucsBltError
            If IsError(.Variants(lArg \ LNG_SLOT)) Then
                uResult.Text = g_uErr.Description
            Else
                uResult.Text = Error$(.Variants(lArg \ LNG_SLOT))
            End If
        Case ucsBltErrDescription
            uResult.Text = g_uErr.Description
        Case ucsBltErrHelpContext
            uResult.Whole = g_uErr.HelpContext
        Case ucsBltErrHelpFile
            uResult.Text = g_uErr.HelpFile
        Case ucsBltErrLastDllError
            uResult.Whole = g_uErr.LastDllError
        Case ucsBltErrNumber
            uResult.Whole = g_uErr.Number
        Case ucsBltErrSource
            uResult.Text = g_uErr.Source
        Case ucsBltLetErrDescription
            g_uErr.Description = .Strings(lArg)
        Case ucsBltLetErrHelpContext
            g_uErr.HelpContext = .Longs(lArg)
        Case ucsBltLetErrHelpFile
            g_uErr.HelpFile = .Strings(lArg)
        Case ucsBltLetErrNumber
            g_uErr.Number = .Longs(lArg)
        Case ucsBltLetErrSource
            g_uErr.Source = .Strings(lArg)
        Case Else
            pvCallObject = pvCallVariant(eBuiltin, lArg \ LNG_SLOT, uResult)
        End Select
    End With
End Function

'--- lArg is the address of the first argument divided by the size of a slot
Private Function pvCallVariant(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As LongPtr, uResult As UcsResultType) As UcsErrorEnum
    Dim sText           As String

    With g_uMem
        Select Case eBuiltin
        Case ucsBltAbs
            uResult.Mixed = Abs(.Variants(lArg))
        Case ucsBltCDec
            uResult.Mixed = CDec(.Variants(lArg))
        Case ucsBltCVErr
            uResult.Mixed = CVErr(.Longs(lArg * LNG_SLOT))
        Case ucsBltFix
            uResult.Mixed = Fix(.Variants(lArg))
        Case ucsBltHex
            uResult.Text = pvFormatBits(.Variants(lArg), 4)
        Case ucsBltIIf
            LoadVariant VarPtr(uResult.Mixed) \ 4, (lArg + IIf(.Ints(lArg * LNG_SLOT * 2) <> 0, 1, 2)) * LNG_SLOT_SIZE
        Case ucsBltInt
            uResult.Mixed = Int(.Variants(lArg))
        Case ucsBltIsArray
            uResult.Whole = IsArray(.Variants(lArg))
        Case ucsBltIsDate
            uResult.Whole = IsDate(.Variants(lArg))
        Case ucsBltIsEmpty
            uResult.Whole = IsEmpty(.Variants(lArg))
        Case ucsBltIsError
            uResult.Whole = IsError(.Variants(lArg))
        Case ucsBltIsMissing
            uResult.Whole = IsMissingVariant(lArg * LNG_SLOT)
            If IsArray(.Variants(lArg)) Then
                '--- a ParamArray without arguments
                uResult.Whole = (pvCountItems(lArg * LNG_SLOT) = 0)
            End If
        Case ucsBltIsMissingVar
            uResult.Whole = IsMissingVariant(lArg * LNG_SLOT)
        Case ucsBltIsNull
            uResult.Whole = IsNull(.Variants(lArg))
        Case ucsBltIsNumeric
            uResult.Whole = IsNumeric(.Variants(lArg)) Or VarType(.Variants(lArg)) = VT_I8
        Case ucsBltIsObject
            uResult.Whole = IsObject(.Variants(lArg))
        Case ucsBltKeepNullVar
            If IsNull(.Variants(.Pointers(lArg * LNG_SLOT + LNG_SLOT) \ LNG_SLOT_SIZE)) Or IsNull(.Variants(.Pointers(lArg * LNG_SLOT + 2 * LNG_SLOT) \ LNG_SLOT_SIZE)) Then
                uResult.Mixed = Null
            Else
                LoadVariant VarPtr(uResult.Mixed) \ 4, lArg * LNG_SLOT_SIZE
            End If
        Case ucsBltFailVar
            pvCallVariant = .Longs(lArg * LNG_SLOT)
            Exit Function
        Case ucsBltCheckJumpVar
            If .Longs(lArg * LNG_SLOT) < 0 Or .Longs(lArg * LNG_SLOT) > 255 Then
                pvCallVariant = ucsErrInvalidCall
                Exit Function
            End If
            uResult.Whole = .Longs(lArg * LNG_SLOT)
        Case ucsBltPopReturnVar
            sText = .Strings(.Pointers(lArg * LNG_SLOT) \ 4)
            If LenB(sText) = 0 Then
                pvCallVariant = ucsErrReturnWithoutGoSub
                Exit Function
            End If
            uResult.Whole = AscW(Right$(sText, 1))
            .Strings(.Pointers(lArg * LNG_SLOT) \ 4) = Left$(sText, Len(sText) - 1)
        Case ucsBltPushReturnVar
            sText = .Strings(.Pointers(lArg * LNG_SLOT) \ 4) & ChrW$(.Longs((lArg + 1) * LNG_SLOT))
            .Strings(.Pointers(lArg * LNG_SLOT) \ 4) = sText
        Case ucsBltSkipNullVar
            If Not IsNull(.Variants(lArg)) Then
                LoadVariant VarPtr(uResult.Mixed) \ 4, lArg * LNG_SLOT_SIZE
            End If
        Case ucsBltOct
            uResult.Text = pvFormatBits(.Variants(lArg), 3)
        Case ucsBltRandomize
            If IsMissingVariant(lArg * LNG_SLOT) Then
                Randomize
            Else
                Randomize .Variants(lArg)
            End If
        Case ucsBltRound
            uResult.Mixed = Round(.Variants(lArg), .Longs((lArg + 1) * LNG_SLOT))
        Case ucsBltSgn
            uResult.Whole = Sgn(.Variants(lArg))
        Case ucsBltStr
            uResult.Text = Str$(.Variants(lArg))
        Case ucsBltString
            uResult.Text = String$(.Longs(lArg * LNG_SLOT), .Variants(lArg + 1))
        Case ucsBltTypeName
            uResult.Text = GetVariantTypeName(lArg * LNG_SLOT)
        Case ucsBltVarType
            uResult.Whole = pvGetVarType(lArg * LNG_SLOT)
        Case Else
            pvCallVariant = pvCallText(eBuiltin, lArg, uResult)
        End Select
    End With
End Function

Private Function pvCallText(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As LongPtr, uResult As UcsResultType) As UcsErrorEnum
    With g_uMem
        Select Case eBuiltin
        Case ucsBltDir
            '--- continues the list if there is no argument
            If IsMissingVariant(lArg * LNG_SLOT) Then
                uResult.Text = Dir$
            Else
                uResult.Text = Dir$(.Variants(lArg), .Longs((lArg + 1) * LNG_SLOT))
            End If
        Case ucsBltEnviron
            uResult.Text = Environ$(.Variants(lArg))
        Case ucsBltErrRaise
            pvCallText = pvRaiseError(lArg)
        Case ucsBltFormat
            uResult.Text = Format$(.Variants(lArg), .Strings((lArg + 1) * LNG_SLOT), .Longs((lArg + 2) * LNG_SLOT), .Longs((lArg + 3) * LNG_SLOT))
        Case ucsBltFormatCurrency
            uResult.Text = FormatCurrency(.Variants(lArg), .Longs((lArg + 1) * LNG_SLOT), .Longs((lArg + 2) * LNG_SLOT), .Longs((lArg + 3) * LNG_SLOT), .Longs((lArg + 4) * LNG_SLOT))
        Case ucsBltFormatNumber
            uResult.Text = FormatNumber(.Variants(lArg), .Longs((lArg + 1) * LNG_SLOT), .Longs((lArg + 2) * LNG_SLOT), .Longs((lArg + 3) * LNG_SLOT), .Longs((lArg + 4) * LNG_SLOT))
        Case ucsBltFormatPercent
            uResult.Text = FormatPercent(.Variants(lArg), .Longs((lArg + 1) * LNG_SLOT), .Longs((lArg + 2) * LNG_SLOT), .Longs((lArg + 3) * LNG_SLOT), .Longs((lArg + 4) * LNG_SLOT))
        Case ucsBltInputBox
            uResult.Text = InputBox(.Strings(lArg * LNG_SLOT), .Strings((lArg + 1) * LNG_SLOT), .Strings((lArg + 2) * LNG_SLOT), .Variants(lArg + 3), .Variants(lArg + 4), .Variants(lArg + 5), .Variants(lArg + 6))
        Case ucsBltMsgBox
            uResult.Whole = MsgBox(.Strings(lArg * LNG_SLOT), .Longs((lArg + 1) * LNG_SLOT), .Variants(lArg + 2), .Variants(lArg + 3), .Variants(lArg + 4))
        Case Else
            pvCallText = pvCallSystem(eBuiltin, lArg * LNG_SLOT, uResult)
        End Select
    End With
End Function

'--- as in VB6 what is left out keeps its value from the last error, unless Err was cleared
'--- Hex and Oct, those of VB6 do not take a LongLong
Private Function pvFormatBits(vValue As Variant, ByVal lBits As Long) As String
    Dim aParts(0 To 1)  As Long
    Dim lPlace          As Long
    Dim lDigit          As Long
    Dim lIdx            As Long

    If VarType(vValue) <> VT_I8 Then
        pvFormatBits = IIf(lBits = 4, Hex$(vValue), Oct$(vValue))
        Exit Function
    End If
    GetWideParts vValue, aParts(0), aParts(1)
    For lPlace = 0 To 63
        If pvHasBit(aParts(lPlace \ 32), lPlace Mod 32) Then
            lDigit = lDigit + 2 ^ lIdx
        End If
        lIdx = lIdx + 1
        If lIdx = lBits Or lPlace = 63 Then
            pvFormatBits = Hex$(lDigit) & pvFormatBits
            lDigit = 0
            lIdx = 0
        End If
    Next
    Do While Left$(pvFormatBits, 1) = "0" And Len(pvFormatBits) > 1
        pvFormatBits = Mid$(pvFormatBits, 2)
    Loop
End Function

Private Function pvHasBit(ByVal lValue As Long, ByVal lBit As Long) As Boolean
    If lBit = 31 Then
        pvHasBit = (lValue < 0)
    Else
        pvHasBit = ((lValue And 2 ^ lBit) <> 0)
    End If
End Function

Private Function pvRaiseError(ByVal lArg As LongPtr) As UcsErrorEnum
    Dim lNumber         As Long
    Dim uError          As UcsErrorState

    lNumber = g_uMem.Longs(lArg * LNG_SLOT)
    If lNumber = 0 Or lNumber > LNG_MAX_ERROR Then
        pvRaiseError = ucsErrInvalidCall
        Exit Function
    ElseIf lNumber = REGDB_E_CLASSNOTREG Then
        '--- only here, a method that returns it keeps the number
        lNumber = ucsErrCannotCreate
    ElseIf lNumber < 0 Then
        lNumber = GetAutomationError(lNumber)
    End If
    uError = g_uErr
    uError.Number = lNumber
    If Not IsMissingVariant((lArg + 1) * LNG_SLOT) Then
        uError.Source = g_uMem.Variants(lArg + 1)
    End If
    If Not IsMissingVariant((lArg + 2) * LNG_SLOT) Then
        uError.Description = g_uMem.Variants(lArg + 2)
    ElseIf LenB(uError.Description) = 0 Then
        '--- the numbers from 1000 up are errors of the compiler
        uError.Description = GetErrorText(IIf(lNumber >= ucsErrAssertion, ucsErrAssertion - 1, lNumber))
    End If
    If Not IsMissingVariant((lArg + 3) * LNG_SLOT) Then
        uError.HelpFile = g_uMem.Variants(lArg + 3)
    End If
    If Not IsMissingVariant((lArg + 4) * LNG_SLOT) Then
        uError.HelpContext = g_uMem.Variants(lArg + 4)
    End If
    uError.IsRaised = True
    g_uErr = uError
    pvRaiseError = lNumber
End Function

Private Function pvCallSystem(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As LongPtr, uResult As UcsResultType) As UcsErrorEnum
    With g_uMem
        Select Case eBuiltin
        Case ucsBltAppActivate
            AppActivate .Strings(lArg), .Ints((lArg + LNG_SLOT) * 2) <> 0
        Case ucsBltBeep
            Beep
        Case ucsBltChDir
            ChDir .Strings(lArg)
        Case ucsBltChDrive
            ChDrive .Strings(lArg)
        Case ucsBltCurDir
            uResult.Text = CurDir$(.Strings(lArg))
        Case ucsBltDeleteSetting
            pvDeleteSetting .Strings(lArg), .Strings(lArg + LNG_SLOT), .Strings(lArg + 2 * LNG_SLOT)
        Case ucsBltDoEvents
            uResult.Whole = DoEvents()
        Case ucsBltFileCopy
            Select Case True
            Case IsFileOpen(.Strings(lArg)), IsFileOpen(.Strings(lArg + LNG_SLOT))
                pvCallSystem = ucsErrFileOpen
            Case Else
                FileCopy .Strings(lArg), .Strings(lArg + LNG_SLOT)
            End Select
        Case ucsBltFileDateTime
            uResult.Moment = FileDateTime(.Strings(lArg))
        Case ucsBltFileLen
            uResult.Whole = FileLen(.Strings(lArg))
        Case ucsBltGetAttr
            uResult.Whole = GetAttr(.Strings(lArg))
        Case ucsBltGetAllSettings
            uResult.Mixed = GetAllSettings(.Strings(lArg), .Strings(lArg + LNG_SLOT))
        Case ucsBltGetSetting
            uResult.Text = GetSetting(.Strings(lArg), .Strings(lArg + LNG_SLOT), .Strings(lArg + 2 * LNG_SLOT), .Strings(lArg + 3 * LNG_SLOT))
        Case ucsBltKill
            If IsFileOpen(.Strings(lArg)) Then
                pvCallSystem = ucsErrFileOpen
            Else
                Kill .Strings(lArg)
            End If
        Case ucsBltMkDir
            MkDir .Strings(lArg)
        Case ucsBltQBColor
            uResult.Whole = QBColor(.Ints(lArg * 2))
        Case ucsBltRGB
            uResult.Whole = RGB(.Ints(lArg * 2), .Ints((lArg + LNG_SLOT) * 2), .Ints((lArg + 2 * LNG_SLOT) * 2))
        Case ucsBltRmDir
            RmDir .Strings(lArg)
        Case ucsBltSavePicture
            SavePicture GetObjectAt(.Pointers(lArg)), .Strings(lArg + LNG_SLOT)
        Case ucsBltSaveSetting
            SaveSetting .Strings(lArg), .Strings(lArg + LNG_SLOT), .Strings(lArg + 2 * LNG_SLOT), .Strings(lArg + 3 * LNG_SLOT)
        Case ucsBltSendKeys
            SendKeys .Strings(lArg), .Ints((lArg + LNG_SLOT) * 2) <> 0
        Case ucsBltSetAttr
            SetAttr .Strings(lArg), .Longs(lArg + LNG_SLOT)
        Case ucsBltShell
            uResult.Real = Shell(.Strings(lArg), .Longs(lArg + LNG_SLOT))
        Case Else
            pvCallSystem = pvCallArray(eBuiltin, lArg, uResult)
        End Select
    End With
End Function

Private Sub pvDeleteSetting(sApp As String, sSection As String, sKey As String)
    If LenB(sKey) <> 0 Then
        DeleteSetting sApp, sSection, sKey
    ElseIf LenB(sSection) <> 0 Then
        DeleteSetting sApp, sSection
    Else
        DeleteSetting sApp
    End If
End Sub

'--- the payments of the financial functions
Private Function pvGetNumbers(vValues As Variant) As Double()
    pvGetNumbers = vValues
End Function

'--- an object without a default member is one
Private Function pvGetVarType(ByVal lArg As LongPtr) As Long
    On Error GoTo EH
    pvGetVarType = VarType(g_uMem.Variants(lArg \ LNG_SLOT))
    Exit Function
EH:
    pvGetVarType = vbObject
End Function

Private Function pvCountItems(ByVal lArg As LongPtr) As Long
    Dim lpVariable      As LongPtr

    If GetVariantArray(GetVariantTarget(lArg * 4) \ 4, lpVariable) Then
        pvCountItems = CountArrayElements(g_uMem.Pointers(lpVariable \ 4))
    End If
End Function

'--- arrays and addresses

Private Function pvCallArray(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As LongPtr, uResult As UcsResultType) As UcsErrorEnum
    With g_uMem
        Select Case eBuiltin
        Case ucsBltArray, ucsBltArrayFrom1Var
            If eBuiltin = ucsBltArrayFrom1Var Then
                .Longs(.Pointers(lArg) \ 4 + ucsArpLower) = 1
            End If
            SetVariantArray VarPtr(uResult.Mixed) \ 4, .Pointers(lArg)
            .Pointers(lArg) = 0
        Case ucsBltArrayCountVar
            uResult.Whole = pvCountObjects(.Pointers(.Pointers(lArg) \ 4))
        Case ucsBltArrayElementVar
            uResult.Address = pvGetObject(.Pointers(.Pointers(lArg) \ 4), .Longs(lArg + LNG_SLOT))
        Case ucsBltArrayFirstVar, ucsBltArrayLastVar, ucsBltArrayTrimVar
            pvCallArray = pvGetControlBound(eBuiltin, .Pointers(.Pointers(lArg) \ 4), .Longs(lArg + LNG_SLOT), uResult.Whole)
        Case ucsBltClassViewVar
            uResult.Address = GetClassView(.Pointers(lArg), .Longs(lArg + LNG_SLOT))
            AddReference uResult.Address
        Case ucsBltArrayItemVar
            uResult.Address = pvGetFirstObject(.Pointers(.Pointers(lArg) \ 4))
        Case ucsBltCallByName
            pvCallArray = InvokeByName(.Pointers(lArg), .Strings(lArg + LNG_SLOT), .Longs(lArg + 2 * LNG_SLOT), .Pointers(lArg + 3 * LNG_SLOT), uResult.Mixed)
        Case ucsBltChoose
            pvChooseItem .Pointers(lArg + LNG_SLOT), Int(.Doubles(lArg \ 2)) - 1, uResult
        Case ucsBltFilter
            uResult.Mixed = Filter(.Variants(lArg \ LNG_SLOT), .Strings(lArg + LNG_SLOT), .Ints((lArg + 2 * LNG_SLOT) * 2) <> 0, .Longs(lArg + 3 * LNG_SLOT))
            uResult.Address = pvTakeArray(uResult.Mixed)
        Case ucsBltJoin
            uResult.Text = Join(.Variants(lArg \ LNG_SLOT), .Strings(lArg + LNG_SLOT))
        Case ucsBltLBound, ucsBltUBound
            pvCallArray = GetArrayBound(.Pointers(.Pointers(lArg) \ 4), .Longs(lArg + LNG_SLOT), eBuiltin = ucsBltUBound, uResult.Whole)
        Case ucsBltLBoundVar, ucsBltUBoundVar
            pvCallArray = pvGetVariantBound(.Pointers(lArg), .Longs(lArg + LNG_SLOT), eBuiltin = ucsBltUBoundVar, uResult.Whole)
        Case ucsBltObjPtr, ucsBltStrPtr, ucsBltVarPtr
            uResult.Address = .Pointers(lArg)
            If eBuiltin = ucsBltStrPtr Then
                uResult.Address = .Pointers(uResult.Address \ 4)
            ElseIf eBuiltin = ucsBltObjPtr And uResult.Address <> 0 Then
                '--- makes the tree of the keys of a Collection
                uResult.Address = ObjPtr(GetObjectAt(uResult.Address))
            End If
#If Win64 = 0 Then
            uResult.Whole = uResult.Address
#End If
        Case ucsBltSplit
            uResult.Mixed = Split(.Strings(lArg), .Strings(lArg + LNG_SLOT), .Longs(lArg + 2 * LNG_SLOT), .Longs(lArg + 3 * LNG_SLOT))
            uResult.Address = pvTakeArray(uResult.Mixed)
        Case ucsBltSwitch
            pvCallArray = pvSwitchItem(.Pointers(lArg), uResult)
        Case ucsBltLetLSet
            LSet .Strings(.Pointers(lArg) \ 4) = .Strings(lArg + LNG_SLOT)
        Case ucsBltLetRSet
            RSet .Strings(.Pointers(lArg) \ 4) = .Strings(lArg + LNG_SLOT)
        Case ucsBltLetBytes
            Call CopyMemory(.Pointers(lArg), .Pointers(lArg + LNG_SLOT), .Longs(lArg + 2 * LNG_SLOT))
        Case ucsBltLetMid
            If .Longs(lArg + 2 * LNG_SLOT) = &H7FFFFFFF Then
                Mid$(.Strings(.Pointers(lArg) \ 4), .Longs(lArg + LNG_SLOT)) = .Strings(lArg + 3 * LNG_SLOT)
            Else
                Mid$(.Strings(.Pointers(lArg) \ 4), .Longs(lArg + LNG_SLOT), .Longs(lArg + 2 * LNG_SLOT)) = .Strings(lArg + 3 * LNG_SLOT)
            End If
        Case ucsBltLetMidB
            If .Longs(lArg + 2 * LNG_SLOT) = &H7FFFFFFF Then
                MidB$(.Strings(.Pointers(lArg) \ 4), .Longs(lArg + LNG_SLOT)) = .Strings(lArg + 3 * LNG_SLOT)
            Else
                MidB$(.Strings(.Pointers(lArg) \ 4), .Longs(lArg + LNG_SLOT), .Longs(lArg + 2 * LNG_SLOT)) = .Strings(lArg + 3 * LNG_SLOT)
            End If
        Case Else
            pvCallArray = pvCallProgram(eBuiltin, lArg, uResult)
        End Select
    End With
End Function

'--- the Variant is left without the array
Private Function pvTakeArray(vArray As Variant) As LongPtr
    Dim lpVariable      As LongPtr

    If GetVariantArray(VarPtr(vArray) \ 4, lpVariable) Then
        pvTakeArray = g_uMem.Pointers(lpVariable \ 4)
        g_uMem.Longs(VarPtr(vArray) \ 4) = 0
    End If
End Function

Private Function pvGetVariantBound(ByVal lpVariant As LongPtr, ByVal lDimension As Long, ByVal bUpper As Boolean, lResult As Long) As UcsErrorEnum
    Dim lpVariable      As LongPtr

    If GetVariantArray(GetVariantTarget(lpVariant) \ 4, lpVariable) Then
        pvGetVariantBound = GetArrayBound(g_uMem.Pointers(lpVariable \ 4), lDimension, bUpper, lResult)
    Else
        pvGetVariantBound = ucsErrTypeMismatch
    End If
End Function

'--- the elements of an array of controls that are there
Private Function pvCountObjects(ByVal lpArray As LongPtr) As Long
    Dim lIdx            As Long

    For lIdx = 0 To CountArrayElements(lpArray) - 1
        If g_uMem.Pointers(GetItemAddress(lpArray, lIdx) \ 4) <> 0 Then
            pvCountObjects = pvCountObjects + 1
        End If
    Next
End Function

'--- the bounds of a control array after Load or Unload of the element lIndex
Private Function pvGetControlBound(ByVal eBuiltin As UcsBuiltinEnum, ByVal lpArray As LongPtr, ByVal lIndex As Long, lResult As Long) As UcsErrorEnum
    Const ERR_INDEX     As Long = 341
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim lIdx            As Long

    pvGetControlBound = GetArrayBound(lpArray, 1, False, lFirst)
    If pvGetControlBound = ucsErrNone Then
        pvGetControlBound = GetArrayBound(lpArray, 1, True, lLast)
    End If
    If pvGetControlBound <> ucsErrNone Then
        Exit Function
    End If
    Select Case eBuiltin
    Case ucsBltArrayFirstVar
        lResult = IIf(lIndex < lFirst, lIndex, lFirst)
    Case ucsBltArrayLastVar
        lResult = IIf(lIndex > lLast, lIndex, lLast)
        If lIndex < 0 Then
            pvGetControlBound = ERR_INDEX
        ElseIf lIndex >= lFirst And lIndex <= lLast Then
            If g_uMem.Pointers(GetItemAddress(lpArray, lIndex - lFirst) \ 4) <> 0 Then
                pvGetControlBound = ucsErrAlreadyLoaded
            End If
        End If
    Case Else
        lResult = lFirst
        For lIdx = lFirst To lLast
            If g_uMem.Pointers(GetItemAddress(lpArray, lIdx - lFirst) \ 4) <> 0 Then
                lResult = lIdx
            End If
        Next
    End Select
End Function

'--- 0 for an element that is not there
Private Function pvGetObject(ByVal lpArray As LongPtr, ByVal lIndex As Long) As LongPtr
    If lpArray = 0 Then
        Exit Function
    End If
    lIndex = lIndex - g_uMem.Longs(lpArray \ 4 + ucsArpLower)
    If lIndex >= 0 And lIndex < CountArrayElements(lpArray) Then
        pvGetObject = g_uMem.Pointers(GetItemAddress(lpArray, lIndex) \ 4)
        If pvGetObject <> 0 Then
            AddReference pvGetObject
        End If
    End If
End Function

Private Function pvGetFirstObject(ByVal lpArray As LongPtr) As LongPtr
    Dim lIdx            As Long

    For lIdx = 0 To CountArrayElements(lpArray) - 1
        pvGetFirstObject = g_uMem.Pointers(GetItemAddress(lpArray, lIdx) \ 4)
        If pvGetFirstObject <> 0 Then
            AddReference pvGetFirstObject
            Exit For
        End If
    Next
End Function

Private Sub pvChooseItem(ByVal lpArray As LongPtr, ByVal lIndex As Long, uResult As UcsResultType)
    uResult.Mixed = Null
    If lIndex >= 0 And lIndex < CountArrayElements(lpArray) Then
        LoadVariant VarPtr(uResult.Mixed) \ 4, GetItemAddress(lpArray, lIndex)
    End If
End Sub

'--- pairs of a condition and a value
Private Function pvSwitchItem(ByVal lpArray As LongPtr, uResult As UcsResultType) As UcsErrorEnum
    Dim lIdx            As Long
    Dim vCondition      As Variant

    uResult.Mixed = Null
    If CountArrayElements(lpArray) Mod 2 <> 0 Then
        pvSwitchItem = ucsErrInvalidCall
        Exit Function
    End If
    For lIdx = 0 To CountArrayElements(lpArray) - 1 Step 2
        vCondition = Empty
        LoadVariant VarPtr(vCondition) \ 4, GetItemAddress(lpArray, lIdx)
        If CBool(vCondition) Then
            LoadVariant VarPtr(uResult.Mixed) \ 4, GetItemAddress(lpArray, lIdx + 1)
            Exit For
        End If
    Next
End Function

'--- Debug, pictures and objects of other programs
Private Function pvCallProgram(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As LongPtr, uResult As UcsResultType) As UcsErrorEnum
    Dim oObject         As Object

    With g_uMem
        Select Case eBuiltin
        Case ucsBltCommand
            uResult.Text = g_sCommand
        Case ucsBltCreateObject
            If LenB(.Strings(lArg + LNG_SLOT)) <> 0 Then
                Set oObject = CreateObject(.Strings(lArg), .Strings(lArg + LNG_SLOT))
            ElseIf pvFindClass(.Strings(lArg), HasProject:=True) <> ucsTypNone Then
                uResult.Address = pvCreateClass(.Strings(lArg))
                Exit Function
            Else
                Set oObject = CreateObject(.Strings(lArg))
            End If
            uResult.Address = pvKeepObject(oObject)
        Case ucsBltHasClassVar
            uResult.Whole = (pvFindClass(.Strings(lArg), HasProject:=True) <> ucsTypNone)
        Case ucsBltCreateClassVar
            uResult.Address = pvCreateClass(.Strings(lArg))
        Case ucsBltGetObject
            If IsMissingVariant(lArg + LNG_SLOT) Then
                Set oObject = GetObject(.Variants(lArg \ LNG_SLOT))
            ElseIf IsMissingVariant(lArg) Then
                Set oObject = GetObject(, .Variants(lArg \ LNG_SLOT + 1))
            Else
                Set oObject = GetObject(.Variants(lArg \ LNG_SLOT), .Variants(lArg \ LNG_SLOT + 1))
            End If
            uResult.Address = pvKeepObject(oObject)
        Case ucsBltLoadPicture
            Set oObject = LoadPicture(.Variants(lArg \ LNG_SLOT), .Variants(lArg \ LNG_SLOT + 1), .Variants(lArg \ LNG_SLOT + 2), .Variants(lArg \ LNG_SLOT + 3), .Variants(lArg \ LNG_SLOT + 4))
            uResult.Address = pvKeepObject(oObject)
        Case ucsBltLoadResData
            pvCallProgram = GetResourceData(.Variants(lArg \ LNG_SLOT), .Variants(lArg \ LNG_SLOT + 1), uResult.Mixed)
        Case ucsBltLoadResPicture
            pvCallProgram = GetResourcePicture(.Variants(lArg \ LNG_SLOT), .Ints((lArg + LNG_SLOT) * 2), uResult.Address)
        Case ucsBltLoadResString
            pvCallProgram = GetResourceString(.Longs(lArg), uResult.Text)
        Case ucsBltDebugPrint
            pvPrint pvFormatPrint(.Pointers(lArg), .Ints((lArg + LNG_SLOT) * 2) <> 0, Len(m_sPrinted))
        Case Else
            pvCallProgram = pvCallFile(eBuiltin, lArg, uResult)
        End Select
    End With
End Function

'--- with the name of its project in front, as other programs know a class of a DLL, or without it
Private Function pvFindClass(sName As String, ByVal HasProject As Boolean) As UcsDataTypeEnum
    Dim eType           As UcsDataTypeEnum

    pvFindClass = ucsTypNone
    For eType = LNG_TYPE_FIRST To UBound(g_aTypes)
        If g_aTypes(eType).Kind = ucsKndClass Then
            If LenB(sName) <> 0 Then
                If StrComp(IIf(HasProject, g_aTypes(eType).ProgId, g_aTypes(eType).Name), sName, vbTextCompare) = 0 Then
                    pvFindClass = eType
                    Exit Function
                End If
            End If
        End If
    Next
End Function

'--- an object of a class of the program by its name, for Forms.Add
Private Function pvCreateClass(sName As String) As LongPtr
    Dim eType           As UcsDataTypeEnum
    Dim eError          As UcsErrorEnum

    eType = pvFindClass(sName, HasProject:=(InStr(sName, ".") <> 0))
    If eType = ucsTypNone Then
        On Error GoTo 0
        Err.Raise ucsErrCannotCreate
    End If
    eError = CreateSharedObject(eType, pvCreateClass)
    If eError <> ucsErrNone Then
        On Error GoTo 0
        Err.Raise eError, , g_uErr.Description
    End If
End Function
Private Function pvCallFile(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As LongPtr, uResult As UcsResultType) As UcsErrorEnum
    With g_uMem
        Select Case eBuiltin
        Case ucsBltEOF, ucsBltLoc, ucsBltLOF, ucsBltSeek
            pvCallFile = GetFileState(eBuiltin, .Longs(lArg), 1, uResult.Whole)
        Case ucsBltFileAttr
            pvCallFile = GetFileState(eBuiltin, .Longs(lArg), .Longs(lArg + LNG_SLOT), uResult.Whole)
        Case ucsBltFreeFile
            pvCallFile = GetFreeFile(.Longs(lArg), uResult.Whole)
        Case ucsBltInput
            pvCallFile = ReadCharacters(.Longs(lArg + LNG_SLOT), .Longs(lArg), False, uResult.Text)
        Case ucsBltInputB
            pvCallFile = ReadCharacters(.Longs(lArg + LNG_SLOT), .Longs(lArg), True, uResult.Text)
        Case ucsBltReset
            CloseAllFiles
        Case ucsBltFileClose
            pvCallFile = CloseFiles(.Pointers(lArg))
        Case ucsBltFileInput
            pvCallFile = ReadItem(.Longs(lArg), .Longs(lArg + LNG_SLOT), uResult.Mixed)
        Case ucsBltFileLineInput
            pvCallFile = ReadTextLine(.Longs(lArg), uResult.Text)
        Case ucsBltFileLock
            pvCallFile = LockRange(.Longs(lArg), .Ints((lArg + LNG_SLOT) * 2) <> 0, .Longs(lArg + 2 * LNG_SLOT), .Longs(lArg + 3 * LNG_SLOT))
        Case ucsBltFileOpen
            pvCallFile = OpenFile(.Strings(lArg), .Longs(lArg + LNG_SLOT), .Longs(lArg + 2 * LNG_SLOT), .Longs(lArg + 3 * LNG_SLOT), .Longs(lArg + 4 * LNG_SLOT), .Longs(lArg + 5 * LNG_SLOT))
        Case ucsBltFilePrint
            pvCallFile = PrintText(.Longs(lArg), pvFormatPrint(.Pointers(lArg + 2 * LNG_SLOT), .Ints((lArg + LNG_SLOT) * 2) <> 0, GetPrintColumn(.Longs(lArg)), Width:=GetPrintWidth(.Longs(lArg))))
        Case ucsBltFileRename
            pvCallFile = RenameFile(.Strings(lArg), .Strings(lArg + LNG_SLOT))
        Case ucsBltFileSeek
            pvCallFile = SeekFile(.Longs(lArg), .Longs(lArg + LNG_SLOT))
        Case ucsBltFileWidth
            pvCallFile = SetPrintWidth(.Longs(lArg), .Longs(lArg + LNG_SLOT))
        Case ucsBltSpc
            uResult.Mixed = MakePrintSpaces(.Longs(lArg))
        Case ucsBltTab
            uResult.Mixed = MakePrintColumn(.Longs(lArg))
        Case ucsBltFileWrite
            pvCallFile = PrintText(.Longs(lArg), FormatWrite(.Pointers(lArg + 2 * LNG_SLOT), .Ints((lArg + LNG_SLOT) * 2) <> 0))
        Case Else
            Debug.Assert False
            pvCallFile = ucsErrInvalidCall
        End Select
    End With
End Function
Private Function pvKeepObject(oObject As Object) As LongPtr
    pvKeepObject = ObjPtr(oObject)
    AddReference pvKeepObject
End Function

'--- keeps the last line, because the zones start from its beginning
Private Sub pvPrint(sText As String)
    m_sPrinted = m_sPrinted & sText
    m_sPrinted = Mid$(m_sPrinted, InStrRev(m_sPrinted, vbLf) + 1)
#If STUB = 0 Then
    SendPrintedText sText
#End If
End Sub

'--- as Debug.Print of VB6: numbers with a space on both sides, a comma goes to the next zone
Private Function pvFormatPrint(ByVal lpArray As LongPtr, ByVal bNewLine As Boolean, ByVal lColumn As Long, Optional ByVal Width As Long) As String
    Dim lIdx            As Long
    Dim lItem           As LongPtr
    Dim lError          As Long

    For lIdx = 0 To CountArrayElements(lpArray) - 1
        lItem = GetItemAddress(lpArray, lIdx) \ 4
        lError = 0
        If g_uMem.Ints(lItem * 2) = vbError Then
            lError = g_uMem.Longs(lItem + LNG_VARIANT_DATA) And &HFFFF&
        End If
        If IsMissingVariant(lItem) Then
            AddPrintMove pvFormatPrint, 0, lColumn, Width
        ElseIf IsPrintMove(lError) Then
            AddPrintMove pvFormatPrint, lError, lColumn, Width
        Else
            AddPrintItem pvFormatPrint, pvFormatItem(lItem), lColumn, Width
        End If
    Next
    If bNewLine Then
        pvFormatPrint = pvFormatPrint & vbCrLf
    End If
End Function

Private Function pvFormatItem(ByVal lItem As LongPtr) As String
    Dim vItem           As Variant

    LoadVariant VarPtr(vItem) \ 4, lItem * 4
    Select Case VarType(vItem)
    Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
        pvFormatItem = vItem & " "
        If Left$(pvFormatItem, 1) <> "-" Then
            pvFormatItem = " " & pvFormatItem
        End If
    Case vbDate
        pvFormatItem = vItem & " "
    Case vbNull
        pvFormatItem = "Null"
    Case vbError
        pvFormatItem = "Error " & (g_uMem.Longs(lItem + LNG_VARIANT_DATA) And &HFFFF&)
    Case Else
        pvFormatItem = vItem
    End Select
End Function