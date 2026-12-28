Attribute VB_Name = "mdOwnDates"
'=========================================================================
'
' VeryBasic
'
' Dates of the runtime that does not need msvbvm60.dll. A function like
' OwnDateAdd is called for DateAdd
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- for VarDateFromStr
Private Const VAR_TIMEVALUEONLY             As Long = 1
Private Const VAR_DATEVALUEONLY             As Long = 2
'--- locales
Private Const LOCALE_USER_DEFAULT           As Long = &H400
Private Const LOCALE_IFIRSTDAYOFWEEK        As Long = &H100C
Private Const LOCALE_IFIRSTWEEKOFYEAR       As Long = &H100D
Private Const LOCALE_RETURN_NUMBER          As Long = &H20000000
'--- calendars
Private Const CAL_GREGORIAN                 As Long = 1
Private Const CAL_ITWODIGITYEARMAX          As Long = &H30
Private Const CAL_RETURN_NUMBER             As Long = &H20000000

Private Declare Sub GetLocalTime Lib "kernel32" (lpSystemTime As SYSTEMTIME)
Private Declare Function GetCalendarInfo Lib "kernel32" Alias "GetCalendarInfoW" (ByVal Locale As Long, ByVal Calendar As Long, ByVal CalType As Long, ByVal lpCalData As LongPtr, ByVal cchData As Long, lpValue As Long) As Long
Private Declare Function GetLocaleInfo Lib "kernel32" Alias "GetLocaleInfoW" (ByVal Locale As Long, ByVal LCType As Long, lpLCData As Long, ByVal cchData As Long) As Long
Private Declare Function VarDateFromStr Lib "oleaut32" (ByVal strIn As LongPtr, ByVal lcid As Long, ByVal dwFlags As Long, pdateOut As Date) As Long
Private Declare Function VariantTimeToSystemTime Lib "oleaut32" (ByVal vtime As Date, lpSystemTime As SYSTEMTIME) As Long

Private Type SYSTEMTIME
    Year                As Integer
    Month               As Integer
    DayOfWeek           As Integer
    Day                 As Integer
    Hour                As Integer
    Minute              As Integer
    Second              As Integer
    Milliseconds        As Integer
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_DAY                   As Long = 86400
'--- 1 January 100 and 31 December 9999
Private Const LNG_FIRST_DATE            As Long = -657434
Private Const LNG_LAST_DATE             As Long = 2958465
'=========================================================================
' Functions
'=========================================================================

Private Sub pvCheckArgument(ByVal bValid As Boolean)
    If Not bValid Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
End Sub

'--- now

Public Function OwnDate() As Date
    OwnDate = Int(OwnNow())
End Function

Public Function OwnNow() As Date
    Dim uTime           As SYSTEMTIME

    Call GetLocalTime(uTime)
    OwnNow = pvGetDays(uTime.Year, uTime.Month, uTime.Day) + pvGetSeconds(uTime) / LNG_DAY
End Function

Public Function OwnTime() As Date
    Dim uTime           As SYSTEMTIME

    Call GetLocalTime(uTime)
    OwnTime = pvGetSeconds(uTime) / LNG_DAY
End Function

Public Function OwnTimer() As Single
    Dim uTime           As SYSTEMTIME

    Call GetLocalTime(uTime)
    OwnTimer = pvGetSeconds(uTime) + uTime.Milliseconds / 1000
End Function

Private Function pvGetSeconds(uTime As SYSTEMTIME) As Long
    pvGetSeconds = uTime.Hour * 3600& + uTime.Minute * 60& + uTime.Second
End Function

'--- parts of a date

Private Function pvSplitDate(ByVal dValue As Date) As SYSTEMTIME
    pvCheckArgument VariantTimeToSystemTime(dValue, pvSplitDate) <> 0
End Function

Public Function OwnYear(ByVal dValue As Date) As Integer
    OwnYear = pvSplitDate(dValue).Year
End Function

Public Function OwnMonth(ByVal dValue As Date) As Integer
    OwnMonth = pvSplitDate(dValue).Month
End Function

Public Function OwnDay(ByVal dValue As Date) As Integer
    OwnDay = pvSplitDate(dValue).Day
End Function

Public Function OwnHour(ByVal dValue As Date) As Integer
    OwnHour = pvSplitDate(dValue).Hour
End Function

Public Function OwnMinute(ByVal dValue As Date) As Integer
    OwnMinute = pvSplitDate(dValue).Minute
End Function

Public Function OwnSecond(ByVal dValue As Date) As Integer
    OwnSecond = pvSplitDate(dValue).Second
End Function

Public Function OwnWeekday(ByVal dValue As Date, ByVal lFirstDay As Long) As Integer
    pvCheckArgument lFirstDay >= 0 And lFirstDay <= 7
    OwnWeekday = (pvSplitDate(dValue).DayOfWeek + 8 - pvGetFirstDay(lFirstDay)) Mod 7 + 1
End Function

'--- 1 is Sunday, 0 asks Windows, where Monday is 0
Private Function pvGetFirstDay(ByVal lFirstDay As Long) As Long
    pvGetFirstDay = lFirstDay
    If lFirstDay = 0 Then
        Call GetLocaleInfo(LOCALE_USER_DEFAULT, LOCALE_IFIRSTDAYOFWEEK Or LOCALE_RETURN_NUMBER, pvGetFirstDay, 2)
        pvGetFirstDay = (pvGetFirstDay + 1) Mod 7 + 1
    End If
End Function

'--- making a date

'--- the number of a day, the month can be outside of the year
Private Function pvGetDays(ByVal lYear As Long, ByVal lMonth As Long, ByVal lDay As Long) As Double
    lYear = lYear + Int((lMonth - 1) / 12)
    lMonth = lMonth - 12 * Int((lMonth - 1) / 12)
    '--- the year starts in March, so the last day of February is at its end
    If lMonth < 3 Then
        lYear = lYear - 1
        lMonth = lMonth + 12
    End If
    pvGetDays = 365# * lYear + Int(lYear / 4) - Int(lYear / 100) + Int(lYear / 400) + (153 * (lMonth - 3) + 2) \ 5 + lDay - 693900
End Function

'--- the time counts away from midnight before the year 1900 too
Private Function pvJoinDate(ByVal dblDays As Double, ByVal dblTime As Double) As Date
    pvCheckArgument dblDays >= LNG_FIRST_DATE And dblDays <= LNG_LAST_DATE
    If dblDays < 0 Then
        pvJoinDate = dblDays - dblTime
    Else
        pvJoinDate = dblDays + dblTime
    End If
End Function

Public Function OwnDateSerial(ByVal nYear As Integer, ByVal nMonth As Integer, ByVal nDay As Integer) As Date
    Dim lYear           As Long
    Dim lLast           As Long

    lYear = nYear
    If lYear < 0 Then
        lYear = lYear + 2000
    ElseIf lYear < 100 Then
        If GetCalendarInfo(LOCALE_USER_DEFAULT, CAL_GREGORIAN, CAL_ITWODIGITYEARMAX Or CAL_RETURN_NUMBER, 0, 0, lLast) = 0 Then
            lLast = 2029
        End If
        lYear = lYear + (lLast \ 100) * 100
        If lYear > lLast Then
            lYear = lYear - 100
        End If
    End If
    OwnDateSerial = pvJoinDate(pvGetDays(lYear, nMonth, nDay), 0)
End Function

Public Function OwnTimeSerial(ByVal nHour As Integer, ByVal nMinute As Integer, ByVal nSecond As Integer) As Date
    OwnTimeSerial = (nHour * 3600# + nMinute * 60# + nSecond) / LNG_DAY
End Function

Private Function pvAddSeconds(ByVal dValue As Date, ByVal dblSeconds As Double) As Date
    Dim uTime           As SYSTEMTIME
    Dim dblDays         As Double

    uTime = pvSplitDate(dValue)
    dblSeconds = dblSeconds + pvGetSeconds(uTime)
    dblDays = Int(dblSeconds / LNG_DAY)
    pvAddSeconds = pvJoinDate(pvGetDays(uTime.Year, uTime.Month, uTime.Day) + dblDays, (dblSeconds - dblDays * LNG_DAY) / LNG_DAY)
End Function

Public Function OwnDateValue(sText As String) As Date
    CheckAutomation VarDateFromStr(StrPtr(sText), LOCALE_USER_DEFAULT, VAR_DATEVALUEONLY, OwnDateValue)
End Function

Public Function OwnTimeValue(sText As String) As Date
    CheckAutomation VarDateFromStr(StrPtr(sText), LOCALE_USER_DEFAULT, VAR_TIMEVALUEONLY, OwnTimeValue)
End Function

'--- intervals

Public Function OwnDateAdd(sInterval As String, ByVal dblNumber As Double, ByVal dValue As Date) As Date
    Dim uTime           As SYSTEMTIME
    Dim lNumber         As Long
    Dim lMonths         As Long
    Dim lLast           As Long

    uTime = pvSplitDate(dValue)
    lNumber = Fix(dblNumber)
    Select Case LCase$(sInterval)
    Case "yyyy", "q", "m"
        lMonths = lNumber * Choose(InStr("yqm", LCase$(Left$(sInterval, 1))), 12, 3, 1)
        '--- the last day of a shorter month
        lLast = pvGetDays(uTime.Year, uTime.Month + lMonths + 1, 1) - pvGetDays(uTime.Year, uTime.Month + lMonths, 1)
        If uTime.Day > lLast Then
            uTime.Day = lLast
        End If
        OwnDateAdd = pvJoinDate(pvGetDays(uTime.Year, uTime.Month + lMonths, uTime.Day), pvGetSeconds(uTime) / LNG_DAY)
    Case "y", "d", "w"
        OwnDateAdd = pvJoinDate(pvGetDays(uTime.Year, uTime.Month, uTime.Day) + lNumber, pvGetSeconds(uTime) / LNG_DAY)
    Case "ww"
        OwnDateAdd = pvJoinDate(pvGetDays(uTime.Year, uTime.Month, uTime.Day) + lNumber * 7#, pvGetSeconds(uTime) / LNG_DAY)
    Case "h"
        OwnDateAdd = pvAddSeconds(dValue, lNumber * 3600#)
    Case "n"
        OwnDateAdd = pvAddSeconds(dValue, lNumber * 60#)
    Case "s"
        OwnDateAdd = pvAddSeconds(dValue, lNumber)
    Case Else
        pvCheckArgument False
    End Select
End Function

Public Function OwnDateDiff(sInterval As String, ByVal dFirst As Date, ByVal dLast As Date, ByVal lFirstDay As Long, ByVal lFirstWeek As Long) As Long
    Dim uFirst          As SYSTEMTIME
    Dim uLast           As SYSTEMTIME
    Dim dblFirst        As Double
    Dim dblLast         As Double

    uFirst = pvSplitDate(dFirst)
    uLast = pvSplitDate(dLast)
    dblFirst = pvGetDays(uFirst.Year, uFirst.Month, uFirst.Day)
    dblLast = pvGetDays(uLast.Year, uLast.Month, uLast.Day)
    Select Case LCase$(sInterval)
    Case "yyyy"
        OwnDateDiff = uLast.Year - uFirst.Year
    Case "q"
        OwnDateDiff = (uLast.Year - uFirst.Year) * 4 + (uLast.Month - 1) \ 3 - (uFirst.Month - 1) \ 3
    Case "m"
        OwnDateDiff = (uLast.Year - uFirst.Year) * 12& + uLast.Month - uFirst.Month
    Case "y", "d"
        OwnDateDiff = dblLast - dblFirst
    Case "w"
        OwnDateDiff = Fix((dblLast - dblFirst) / 7)
    Case "ww"
        '--- from the first day of the week of each one
        dblFirst = dblFirst - OwnWeekday(dFirst, lFirstDay)
        dblLast = dblLast - OwnWeekday(dLast, lFirstDay)
        OwnDateDiff = (dblLast - dblFirst) / 7
    Case "h"
        OwnDateDiff = (dblLast - dblFirst) * 24 + uLast.Hour - uFirst.Hour
    Case "n"
        OwnDateDiff = (dblLast - dblFirst) * 1440 + (uLast.Hour * 60& + uLast.Minute) - (uFirst.Hour * 60& + uFirst.Minute)
    Case "s"
        OwnDateDiff = (dblLast - dblFirst) * LNG_DAY + pvGetSeconds(uLast) - pvGetSeconds(uFirst)
    Case Else
        pvCheckArgument False
    End Select
End Function

Public Function OwnDatePart(sInterval As String, ByVal dValue As Date, ByVal lFirstDay As Long, ByVal lFirstWeek As Long) As Integer
    Dim uTime           As SYSTEMTIME

    uTime = pvSplitDate(dValue)
    Select Case LCase$(sInterval)
    Case "yyyy"
        OwnDatePart = uTime.Year
    Case "q"
        OwnDatePart = (uTime.Month - 1) \ 3 + 1
    Case "m"
        OwnDatePart = uTime.Month
    Case "y"
        OwnDatePart = pvGetDays(uTime.Year, uTime.Month, uTime.Day) - pvGetDays(uTime.Year, 1, 1) + 1
    Case "d"
        OwnDatePart = uTime.Day
    Case "w"
        OwnDatePart = OwnWeekday(dValue, lFirstDay)
    Case "ww"
        OwnDatePart = pvGetWeek(uTime, lFirstDay, lFirstWeek)
    Case "h"
        OwnDatePart = uTime.Hour
    Case "n"
        OwnDatePart = uTime.Minute
    Case "s"
        OwnDatePart = uTime.Second
    Case Else
        pvCheckArgument False
    End Select
End Function

'--- the first week has 1 January, at least four days or all seven
Private Function pvGetWeek(uTime As SYSTEMTIME, ByVal lFirstDay As Long, ByVal lFirstWeek As Long) As Long
    Dim dblDay          As Double
    Dim lDays           As Long
    Dim lYear           As Long
    Dim dblStart        As Double

    pvCheckArgument lFirstWeek >= 0 And lFirstWeek <= 3
    If lFirstWeek = 0 Then
        Call GetLocaleInfo(LOCALE_USER_DEFAULT, LOCALE_IFIRSTWEEKOFYEAR Or LOCALE_RETURN_NUMBER, lFirstWeek, 2)
        lFirstWeek = Choose(lFirstWeek + 1, vbFirstJan1, vbFirstFullWeek, vbFirstFourDays)
    End If
    lDays = Choose(lFirstWeek, 1, 4, 7)
    dblDay = pvGetDays(uTime.Year, uTime.Month, uTime.Day)
    lYear = uTime.Year + IIf(lFirstWeek = vbFirstJan1, 0, 1)
    Do
        dblStart = pvGetDays(lYear, 1, 1)
        dblStart = dblStart - OwnWeekday(dblStart, lFirstDay) + 1
        If dblStart + 7 - pvGetDays(lYear, 1, 1) < lDays Then
            dblStart = dblStart + 7
        End If
        lYear = lYear - 1
    Loop While dblStart > dblDay
    pvGetWeek = (dblDay - dblStart) \ 7 + 1
End Function
