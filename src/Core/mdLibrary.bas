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
' Constants and member variables
'=========================================================================

Private Const LNG_SLOT                  As Long = LNG_SLOT_SIZE \ 4
Private Const DBL_MAX_EXP               As Double = 709.782712893384

'--- the result of the function that runs, in the variable for its type
Private Type UcsResultType
    Text                As String
    Whole               As Long
    Real                As Double
    Small               As Single
    Moment              As Date
    Mixed               As Variant
End Type

'=========================================================================
' Functions
'=========================================================================

'--- the rest cannot be compiled yet
Public Function IsBuiltinReady(ByVal eBuiltin As UcsBuiltinEnum) As Boolean
    Dim uBuiltin        As UcsBuiltinType
    Dim lIdx            As Long

    GetBuiltin eBuiltin, uBuiltin
    For lIdx = 0 To uBuiltin.ParamCount - 1
        If Not pvIsSimpleType(uBuiltin.Params(lIdx).DataType) Then
            Exit Function
        End If
    Next
    If Left$(uBuiltin.Name, 4) = "App." Or Left$(uBuiltin.Name, 6) = "Debug." Or eBuiltin = ucsBltCommand Then
        Exit Function
    End If
    IsBuiltinReady = (uBuiltin.DataType = ucsTypNone Or uBuiltin.DataType = LNG_TYPE_SAME Or pvIsSimpleType(uBuiltin.DataType))
End Function

Private Function pvIsSimpleType(ByVal eType As UcsDataTypeEnum) As Boolean
    Select Case eType
    Case ucsTypBool, ucsTypByte, ucsTypInt, ucsTypLong, ucsTypSng, ucsTypDbl, ucsTypCur, ucsTypDate, ucsTypStr, ucsTypVar
        pvIsSimpleType = True
    End Select
End Function

'--- after an error the arguments stay on the stack
Public Function CallBuiltin(ByVal eBuiltin As UcsBuiltinEnum, lTop As Long) As UcsErrorEnum
    Dim uResult         As UcsResultType
    Dim lCount          As Long
    Dim eType           As UcsDataTypeEnum
    Dim lArg            As Long
    Dim lIdx            As Long

    On Error GoTo EH
    GetBuiltinStack eBuiltin, lCount, eType
    lArg = lTop - (lCount - 1) * LNG_SLOT
    CallBuiltin = pvCallString(eBuiltin, lArg, uResult)
    If CallBuiltin <> ucsErrNone Then
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        ReleaseValue GetParamType(eBuiltin, lIdx), lArg + lIdx * LNG_SLOT
    Next
    lTop = lArg - LNG_SLOT
    If eType <> ucsTypNone Then
        lTop = lArg
        Select Case eType
        Case ucsTypStr
            g_uMem.Longs(lTop) = 0
            g_uMem.Strings(lTop) = uResult.Text
        Case ucsTypDbl
            g_uMem.Doubles(lTop \ 2) = uResult.Real
        Case ucsTypSng
            g_uMem.Singles(lTop) = uResult.Small
        Case ucsTypDate
            g_uMem.Dates(lTop \ 2) = uResult.Moment
        Case ucsTypVar
            g_uMem.Longs(lTop) = 0
            g_uMem.Variants(lTop \ 4) = uResult.Mixed
        Case Else
            g_uMem.Longs(lTop) = uResult.Whole
        End Select
    End If
    Exit Function
EH:
    CallBuiltin = Err.Number
End Function

Private Function pvCallString(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As Long, uResult As UcsResultType) As UcsErrorEnum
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
            uResult.Whole = InStr(.Longs(lArg), .Strings(lArg + 4), .Strings(lArg + 8), .Longs(lArg + 12))
        Case ucsBltInStrB
            uResult.Whole = InStrB(.Longs(lArg), .Strings(lArg + 4), .Strings(lArg + 8), .Longs(lArg + 12))
        Case ucsBltInStrRev
            uResult.Whole = InStrRev(.Strings(lArg), .Strings(lArg + 4), .Longs(lArg + 8), .Longs(lArg + 12))
        Case ucsBltLCase
            uResult.Text = LCase$(.Strings(lArg))
        Case ucsBltLeft
            uResult.Text = Left$(.Strings(lArg), .Longs(lArg + 4))
        Case ucsBltLeftB
            uResult.Text = LeftB$(.Strings(lArg), .Longs(lArg + 4))
        Case ucsBltLen
            uResult.Whole = Len(.Strings(lArg))
        Case ucsBltLenB
            uResult.Whole = LenB(.Strings(lArg))
        Case ucsBltLTrim
            uResult.Text = LTrim$(.Strings(lArg))
        Case ucsBltMid
            If .Longs(lArg + 8) = &H7FFFFFFF Then
                uResult.Text = Mid$(.Strings(lArg), .Longs(lArg + 4))
            Else
                uResult.Text = Mid$(.Strings(lArg), .Longs(lArg + 4), .Longs(lArg + 8))
            End If
        Case ucsBltMidB
            If .Longs(lArg + 8) = &H7FFFFFFF Then
                uResult.Text = MidB$(.Strings(lArg), .Longs(lArg + 4))
            Else
                uResult.Text = MidB$(.Strings(lArg), .Longs(lArg + 4), .Longs(lArg + 8))
            End If
        Case ucsBltReplace
            uResult.Text = Replace(.Strings(lArg), .Strings(lArg + 4), .Strings(lArg + 8), .Longs(lArg + 12), .Longs(lArg + 16), .Longs(lArg + 20))
        Case ucsBltRight
            uResult.Text = Right$(.Strings(lArg), .Longs(lArg + 4))
        Case ucsBltRightB
            uResult.Text = RightB$(.Strings(lArg), .Longs(lArg + 4))
        Case ucsBltRTrim
            uResult.Text = RTrim$(.Strings(lArg))
        Case ucsBltSpace
            uResult.Text = Space$(.Longs(lArg))
        Case ucsBltStrComp
            uResult.Whole = StrComp(.Strings(lArg), .Strings(lArg + 4), .Longs(lArg + 8))
        Case ucsBltStrConv
            If .Longs(lArg + 8) = 0 Then
                uResult.Text = StrConv(.Strings(lArg), .Longs(lArg + 4))
            Else
                uResult.Text = StrConv(.Strings(lArg), .Longs(lArg + 4), .Longs(lArg + 8))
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

Private Function pvCallMath(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As Long, uResult As UcsResultType) As UcsErrorEnum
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
            uResult.Real = DDB(dblArg, .Doubles(lArg \ 2 + 2), .Doubles(lArg \ 2 + 4), .Doubles(lArg \ 2 + 6), .Doubles(lArg \ 2 + 8))
        Case ucsBltFV
            uResult.Real = FV(dblArg, .Doubles(lArg \ 2 + 2), .Doubles(lArg \ 2 + 4), .Doubles(lArg \ 2 + 6), .Longs(lArg + 16))
        Case ucsBltIPmt
            uResult.Real = IPmt(dblArg, .Doubles(lArg \ 2 + 2), .Doubles(lArg \ 2 + 4), .Doubles(lArg \ 2 + 6), .Doubles(lArg \ 2 + 8), .Longs(lArg + 20))
        Case ucsBltNPer
            uResult.Real = NPer(dblArg, .Doubles(lArg \ 2 + 2), .Doubles(lArg \ 2 + 4), .Doubles(lArg \ 2 + 6), .Longs(lArg + 16))
        Case ucsBltPmt
            uResult.Real = Pmt(dblArg, .Doubles(lArg \ 2 + 2), .Doubles(lArg \ 2 + 4), .Doubles(lArg \ 2 + 6), .Longs(lArg + 16))
        Case ucsBltPPmt
            uResult.Real = PPmt(dblArg, .Doubles(lArg \ 2 + 2), .Doubles(lArg \ 2 + 4), .Doubles(lArg \ 2 + 6), .Doubles(lArg \ 2 + 8), .Longs(lArg + 20))
        Case ucsBltPV
            uResult.Real = PV(dblArg, .Doubles(lArg \ 2 + 2), .Doubles(lArg \ 2 + 4), .Doubles(lArg \ 2 + 6), .Longs(lArg + 16))
        Case ucsBltRate
            uResult.Real = Rate(dblArg, .Doubles(lArg \ 2 + 2), .Doubles(lArg \ 2 + 4), .Doubles(lArg \ 2 + 6), .Longs(lArg + 16), .Doubles(lArg \ 2 + 10))
        Case ucsBltSLN
            uResult.Real = SLN(dblArg, .Doubles(lArg \ 2 + 2), .Doubles(lArg \ 2 + 4))
        Case ucsBltSYD
            uResult.Real = SYD(dblArg, .Doubles(lArg \ 2 + 2), .Doubles(lArg \ 2 + 4), .Doubles(lArg \ 2 + 6))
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

Private Function pvCallDate(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As Long, uResult As UcsResultType) As UcsErrorEnum
    With g_uMem
        Select Case eBuiltin
        Case ucsBltDate
            uResult.Moment = Date
        Case ucsBltDateAdd
            uResult.Moment = DateAdd(.Strings(lArg), .Doubles(lArg \ 2 + 2), .Dates(lArg \ 2 + 4))
        Case ucsBltDateDiff
            uResult.Whole = DateDiff(.Strings(lArg), .Dates(lArg \ 2 + 2), .Dates(lArg \ 2 + 4), .Longs(lArg + 12), .Longs(lArg + 16))
        Case ucsBltDatePart
            uResult.Whole = DatePart(.Strings(lArg), .Dates(lArg \ 2 + 2), .Longs(lArg + 8), .Longs(lArg + 12))
        Case ucsBltDateSerial
            uResult.Moment = DateSerial(.Ints(lArg * 2), .Ints(lArg * 2 + 8), .Ints(lArg * 2 + 16))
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
            uResult.Text = MonthName(.Longs(lArg), .Ints(lArg * 2 + 8) <> 0)
        Case ucsBltNow
            uResult.Moment = Now
        Case ucsBltSecond
            uResult.Whole = Second(.Dates(lArg \ 2))
        Case ucsBltTime
            uResult.Moment = Time
        Case ucsBltTimer
            uResult.Small = Timer
        Case ucsBltTimeSerial
            uResult.Moment = TimeSerial(.Ints(lArg * 2), .Ints(lArg * 2 + 8), .Ints(lArg * 2 + 16))
        Case ucsBltTimeValue
            uResult.Moment = TimeValue(.Strings(lArg))
        Case ucsBltWeekday
            uResult.Whole = Weekday(.Dates(lArg \ 2), .Longs(lArg + 4))
        Case ucsBltWeekdayName
            uResult.Text = WeekdayName(.Longs(lArg), .Ints(lArg * 2 + 8) <> 0, .Longs(lArg + 8))
        Case ucsBltYear
            uResult.Whole = Year(.Dates(lArg \ 2))
        Case ucsBltFormatDateTime
            uResult.Text = FormatDateTime(.Dates(lArg \ 2), .Longs(lArg + 4))
        Case Else
            pvCallDate = pvCallObject(eBuiltin, lArg, uResult)
        End Select
    End With
End Function

'--- Console, Err and Erl
Private Function pvCallObject(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As Long, uResult As UcsResultType) As UcsErrorEnum
    With g_uMem
        Select Case eBuiltin
        Case ucsBltConsoleReadLine
            If Not ReadInputLine(uResult.Text) Then
                pvCallObject = ucsErrPastEndOfFile
            End If
        Case ucsBltConsoleWrite
            WriteOutput .Strings(lArg)
        Case ucsBltConsoleWriteLine
            WriteOutput .Strings(lArg) & vbCrLf
        Case ucsBltConsoleWriteError
            WriteErrorOutput .Strings(lArg) & vbCrLf
        Case ucsBltErl
            uResult.Whole = g_uErr.Line
        Case ucsBltErrClear
            ClearError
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
            pvCallObject = pvCallVariant(eBuiltin, lArg \ 4, uResult)
        End Select
    End With
End Function

'--- lArg is an address divided by 16
Private Function pvCallVariant(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As Long, uResult As UcsResultType) As UcsErrorEnum
    With g_uMem
        Select Case eBuiltin
        Case ucsBltAbs
            uResult.Mixed = Abs(.Variants(lArg))
        Case ucsBltCDec
            uResult.Mixed = CDec(.Variants(lArg))
        Case ucsBltCVErr
            uResult.Mixed = CVErr(.Longs(lArg * 4))
        Case ucsBltFix
            uResult.Mixed = Fix(.Variants(lArg))
        Case ucsBltHex
            uResult.Text = Hex$(.Variants(lArg))
        Case ucsBltIIf
            uResult.Mixed = .Variants(lArg + IIf(.Ints(lArg * 8) <> 0, 1, 2))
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
            uResult.Whole = IsMissingVariant(lArg * 4)
        Case ucsBltIsNull
            uResult.Whole = IsNull(.Variants(lArg))
        Case ucsBltIsNumeric
            uResult.Whole = IsNumeric(.Variants(lArg))
        Case ucsBltIsObject
            uResult.Whole = IsObject(.Variants(lArg))
        Case ucsBltOct
            uResult.Text = Oct$(.Variants(lArg))
        Case ucsBltRandomize
            If IsMissingVariant(lArg * 4) Then
                Randomize
            Else
                Randomize .Variants(lArg)
            End If
        Case ucsBltRound
            uResult.Mixed = Round(.Variants(lArg), .Longs(lArg * 4 + 4))
        Case ucsBltSgn
            uResult.Whole = Sgn(.Variants(lArg))
        Case ucsBltStr
            uResult.Text = Str$(.Variants(lArg))
        Case ucsBltString
            uResult.Text = String$(.Longs(lArg * 4), .Variants(lArg + 1))
        Case ucsBltTypeName
            uResult.Text = TypeName(.Variants(lArg))
        Case ucsBltVarType
            uResult.Whole = VarType(.Variants(lArg))
        Case Else
            pvCallVariant = pvCallText(eBuiltin, lArg, uResult)
        End Select
    End With
End Function

Private Function pvCallText(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As Long, uResult As UcsResultType) As UcsErrorEnum
    With g_uMem
        Select Case eBuiltin
        Case ucsBltDir
            '--- continues the list if there is no argument
            If IsMissingVariant(lArg * 4) Then
                uResult.Text = Dir$
            Else
                uResult.Text = Dir$(.Variants(lArg), .Longs(lArg * 4 + 4))
            End If
        Case ucsBltEnviron
            uResult.Text = Environ$(.Variants(lArg))
        Case ucsBltErrRaise
            pvCallText = pvRaiseError(lArg)
        Case ucsBltFormat
            uResult.Text = Format$(.Variants(lArg), .Strings(lArg * 4 + 4), .Longs(lArg * 4 + 8), .Longs(lArg * 4 + 12))
        Case ucsBltFormatCurrency
            uResult.Text = FormatCurrency(.Variants(lArg), .Longs(lArg * 4 + 4), .Longs(lArg * 4 + 8), .Longs(lArg * 4 + 12), .Longs(lArg * 4 + 16))
        Case ucsBltFormatNumber
            uResult.Text = FormatNumber(.Variants(lArg), .Longs(lArg * 4 + 4), .Longs(lArg * 4 + 8), .Longs(lArg * 4 + 12), .Longs(lArg * 4 + 16))
        Case ucsBltFormatPercent
            uResult.Text = FormatPercent(.Variants(lArg), .Longs(lArg * 4 + 4), .Longs(lArg * 4 + 8), .Longs(lArg * 4 + 12), .Longs(lArg * 4 + 16))
        Case ucsBltInputBox
            uResult.Text = InputBox(.Strings(lArg * 4), .Strings(lArg * 4 + 4), .Strings(lArg * 4 + 8), .Variants(lArg + 3), .Variants(lArg + 4))
        Case ucsBltMsgBox
            uResult.Whole = MsgBox(.Strings(lArg * 4), .Longs(lArg * 4 + 4), .Variants(lArg + 2), .Variants(lArg + 3), .Variants(lArg + 4))
        Case Else
            pvCallText = pvCallSystem(eBuiltin, lArg * 4, uResult)
        End Select
    End With
End Function

'--- what is left out keeps its value if this is the same error again
Private Function pvRaiseError(ByVal lArg As Long) As UcsErrorEnum
    Dim lNumber         As Long
    Dim uError          As UcsErrorState

    lNumber = g_uMem.Longs(lArg * 4)
    If lNumber = 0 Then
        pvRaiseError = ucsErrInvalidCall
        Exit Function
    End If
    uError.LastDllError = g_uErr.LastDllError
    If lNumber = g_uErr.Number Then
        uError = g_uErr
    End If
    uError.Number = lNumber
    If Not IsMissingVariant(lArg * 4 + 4) Then
        uError.Source = g_uMem.Variants(lArg + 1)
    End If
    If Not IsMissingVariant(lArg * 4 + 8) Then
        uError.Description = g_uMem.Variants(lArg + 2)
    ElseIf LenB(uError.Description) = 0 Then
        uError.Description = GetErrorText(lNumber)
    End If
    If Not IsMissingVariant(lArg * 4 + 12) Then
        uError.HelpFile = g_uMem.Variants(lArg + 3)
    End If
    If Not IsMissingVariant(lArg * 4 + 16) Then
        uError.HelpContext = g_uMem.Variants(lArg + 4)
    End If
    uError.IsRaised = True
    g_uErr = uError
    pvRaiseError = lNumber
End Function

Private Function pvCallSystem(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As Long, uResult As UcsResultType) As UcsErrorEnum
    With g_uMem
        Select Case eBuiltin
        Case ucsBltAppActivate
            AppActivate .Strings(lArg), .Ints(lArg * 2 + 8) <> 0
        Case ucsBltBeep
            Beep
        Case ucsBltChDir
            ChDir .Strings(lArg)
        Case ucsBltChDrive
            ChDrive .Strings(lArg)
        Case ucsBltCurDir
            uResult.Text = CurDir$(.Strings(lArg))
        Case ucsBltDeleteSetting
            pvDeleteSetting .Strings(lArg), .Strings(lArg + 4), .Strings(lArg + 8)
        Case ucsBltDoEvents
            uResult.Whole = DoEvents()
        Case ucsBltFileCopy
            FileCopy .Strings(lArg), .Strings(lArg + 4)
        Case ucsBltFileDateTime
            uResult.Moment = FileDateTime(.Strings(lArg))
        Case ucsBltFileLen
            uResult.Whole = FileLen(.Strings(lArg))
        Case ucsBltGetAttr
            uResult.Whole = GetAttr(.Strings(lArg))
        Case ucsBltGetSetting
            uResult.Text = GetSetting(.Strings(lArg), .Strings(lArg + 4), .Strings(lArg + 8), .Strings(lArg + 12))
        Case ucsBltKill
            Kill .Strings(lArg)
        Case ucsBltMkDir
            MkDir .Strings(lArg)
        Case ucsBltQBColor
            uResult.Whole = QBColor(.Ints(lArg * 2))
        Case ucsBltRGB
            uResult.Whole = RGB(.Ints(lArg * 2), .Ints(lArg * 2 + 8), .Ints(lArg * 2 + 16))
        Case ucsBltRmDir
            RmDir .Strings(lArg)
        Case ucsBltSaveSetting
            SaveSetting .Strings(lArg), .Strings(lArg + 4), .Strings(lArg + 8), .Strings(lArg + 12)
        Case ucsBltSendKeys
            SendKeys .Strings(lArg), .Ints(lArg * 2 + 8) <> 0
        Case ucsBltSetAttr
            SetAttr .Strings(lArg), .Longs(lArg + 4)
        Case ucsBltShell
            uResult.Real = Shell(.Strings(lArg), .Longs(lArg + 4))
        Case Else
            Debug.Assert False
            pvCallSystem = ucsErrInvalidCall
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
