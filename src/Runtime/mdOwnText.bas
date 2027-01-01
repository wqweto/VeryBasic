Attribute VB_Name = "mdOwnText"
'=========================================================================
'
' VeryBasic
'
' Text functions of the runtime that does not need msvbvm60.dll. A function
' like OwnTrim is called for Trim in the code of the runtime
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- VARTYPE
Private Const VT_I8                         As Long = 20
'--- for LCMapString
Private Const LCMAP_LOWERCASE               As Long = &H100
Private Const LCMAP_UPPERCASE               As Long = &H200
Private Const LCMAP_HIRAGANA                As Long = &H100000
Private Const LCMAP_KATAKANA                As Long = &H200000
Private Const LCMAP_HALFWIDTH               As Long = &H400000
Private Const LCMAP_FULLWIDTH               As Long = &H800000
'--- for CompareString
Private Const NORM_IGNORECASE               As Long = 1
Private Const NORM_IGNOREKANATYPE           As Long = &H10000
Private Const NORM_IGNOREWIDTH              As Long = &H20000
'--- locales
Private Const LOCALE_USER_DEFAULT           As Long = &H400
Private Const LOCALE_ENGLISH                As Long = &H409
Private Const LOCALE_IDEFAULTANSICODEPAGE   As Long = &H1004
Private Const LOCALE_RETURN_NUMBER          As Long = &H20000000
Private Const LOCALE_NOUSEROVERRIDE         As Long = &H80000000
'--- types of a Variant
Private Const VT_BSTR                       As Long = 8

Private Declare Sub SetNoTexts Lib "own" Alias "vb_no_texts" (ByVal lpVariant As LongPtr)
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)
Private Declare Function CompareString Lib "kernel32" Alias "CompareStringW" (ByVal Locale As Long, ByVal dwCmpFlags As Long, ByVal lpString1 As LongPtr, ByVal cchCount1 As Long, ByVal lpString2 As LongPtr, ByVal cchCount2 As Long) As Long
Private Declare Function GetLocaleInfo Lib "kernel32" Alias "GetLocaleInfoW" (ByVal Locale As Long, ByVal LCType As Long, lpLCData As Long, ByVal cchData As Long) As Long
Private Declare Function LCMapString Lib "kernel32" Alias "LCMapStringW" (ByVal Locale As Long, ByVal dwMapFlags As Long, ByVal lpSrcStr As LongPtr, ByVal cchSrc As Long, ByVal lpDestStr As LongPtr, ByVal cchDest As Long) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
Private Declare Function SysAllocStringByteLen Lib "oleaut32" (ByVal lpText As LongPtr, ByVal cbLength As Long) As String
Private Declare Function VariantChangeTypeEx Lib "oleaut32" (pvargDest As Variant, pvarSrc As Variant, ByVal lcid As Long, ByVal wFlags As Integer, ByVal vt As Integer) As Long
Private Declare Function VarR8FromStr Lib "oleaut32" (ByVal strIn As LongPtr, ByVal lcid As Long, ByVal dwFlags As Long, pdblOut As Double) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long

'=========================================================================
' Functions
'=========================================================================

'--- a text with room for the number of bytes, which have any value
Private Function pvAllocText(ByVal lBytes As Long) As String
    If lBytes < 0 Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
    pvAllocText = SysAllocStringByteLen(0, lBytes)
    If StrPtr(pvAllocText) = 0 Then
        On Error GoTo 0
        Err.Raise ucsErrOutOfMemory
    End If
End Function

'--- the code page of the locale, 0 is the one of the system
Private Function pvGetCodePage(ByVal lLocale As Long) As Long
    If lLocale <> 0 Then
        If GetLocaleInfo(lLocale, LOCALE_IDEFAULTANSICODEPAGE Or LOCALE_RETURN_NUMBER, pvGetCodePage, 2) = 0 Then
            On Error GoTo 0
            Err.Raise ucsErrInvalidCall
        End If
    End If
End Function

'--- characters

Public Function OwnAsc(sText As String) As Integer
    Dim baChar(0 To 7)  As Byte
    Dim lSize           As Long

    If LenB(sText) = 0 Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
    lSize = WideCharToMultiByte(0, 0, StrPtr(sText), 1, VarPtr(baChar(0)), 8, 0, 0)
    OwnAsc = baChar(0)
    If lSize > 1 Then
        OwnAsc = (baChar(0) And &H7F) * &H100 Or baChar(1)
        If baChar(0) > 127 Then
            OwnAsc = OwnAsc Or &H8000
        End If
    End If
End Function

Public Function OwnAscB(sText As String) As Byte
    If LenB(sText) = 0 Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
    Call CopyMemory(VarPtr(OwnAscB), StrPtr(sText), 1)
End Function

Public Function OwnChr(ByVal lCode As Long) As String
    Dim baChar(0 To 1)  As Byte

    '--- two bytes are possible only for languages that have such characters
    If lCode < -32768 Or lCode > 65535 Or (lCode And &HFF00&) <> 0 And LenB(pvGetAnsiPair(lCode)) = 0 Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
    If (lCode And &HFF00&) <> 0 Then
        OwnChr = pvGetAnsiPair(lCode)
        Exit Function
    End If
    baChar(0) = lCode And &HFF
    OwnChr = pvAllocText(2)
    Call MultiByteToWideChar(0, 0, VarPtr(baChar(0)), 1, StrPtr(OwnChr), 1)
End Function

Private Function pvGetAnsiPair(ByVal lCode As Long) As String
    Dim baChar(0 To 1)  As Byte

    baChar(0) = (lCode And &HFF00&) \ &H100
    baChar(1) = lCode And &HFF
    pvGetAnsiPair = pvAllocText(4)
    If MultiByteToWideChar(0, 0, VarPtr(baChar(0)), 2, StrPtr(pvGetAnsiPair), 2) <> 1 Then
        pvGetAnsiPair = vbNullString
    Else
        pvGetAnsiPair = Left$(pvGetAnsiPair, 1)
    End If
End Function

Public Function OwnChrB(ByVal lCode As Long) As String
    Dim bytCode         As Byte

    bytCode = lCode And &HFF
    OwnChrB = pvAllocText(1)
    Call CopyMemory(StrPtr(OwnChrB), VarPtr(bytCode), 1)
End Function

Public Function OwnSpace(ByVal lCount As Long) As String
    OwnSpace = pvFillText(lCount, ucsChrSpace)
End Function

Private Function pvFillText(ByVal lCount As Long, ByVal lChar As Long) As String
    Dim lDone           As Long
    Dim lSize           As Long

    If lCount < 0 Or lCount > &H3FFFFFFF Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
    pvFillText = pvAllocText(lCount * 2)
    If lCount = 0 Then
        Exit Function
    End If
    Call CopyMemory(StrPtr(pvFillText), VarPtr(lChar), 2)
    lDone = 2
    Do While lDone < lCount * 2
        lSize = lDone
        If lSize > lCount * 2 - lDone Then
            lSize = lCount * 2 - lDone
        End If
        Call CopyMemory(StrPtr(pvFillText) + lDone, StrPtr(pvFillText), lSize)
        lDone = lDone + lSize
    Loop
End Function

Public Function OwnString(ByVal lCount As Long, vChar As Variant) As String
    Dim lCode           As Long

    Select Case VarType(vChar)
    Case vbString
        If LenB(CStr(vChar)) = 0 Then
            On Error GoTo 0
            Err.Raise ucsErrInvalidCall
        End If
        lCode = AscW(CStr(vChar))
    Case Else
        lCode = AscW(OwnChr(CInt(vChar) And &HFF))
    End Select
    OwnString = pvFillText(lCount, lCode)
End Function

'--- parts

Public Function OwnLTrim(sText As String) As String
    Dim lIdx            As Long

    For lIdx = 1 To Len(sText)
        If AscW(Mid$(sText, lIdx, 1)) <> ucsChrSpace Then
            Exit For
        End If
    Next
    OwnLTrim = Mid$(sText, lIdx)
End Function

Public Function OwnRTrim(sText As String) As String
    Dim lIdx            As Long

    For lIdx = Len(sText) To 1 Step -1
        If AscW(Mid$(sText, lIdx, 1)) <> ucsChrSpace Then
            Exit For
        End If
    Next
    OwnRTrim = Left$(sText, lIdx)
End Function

Public Function OwnTrim(sText As String) As String
    OwnTrim = OwnLTrim(OwnRTrim(sText))
End Function

Public Function OwnLeftB(sText As String, ByVal lCount As Long) As String
    OwnLeftB = OwnMidB(sText, 1, lCount)
End Function

Public Function OwnRightB(sText As String, ByVal lCount As Long) As String
    Dim lStart          As Long

    lStart = LenB(sText) - lCount + 1
    If lStart < 1 Then
        lStart = 1
    End If
    OwnRightB = OwnMidB(sText, lStart, lCount)
End Function

Public Function OwnMidB(sText As String, ByVal lStart As Long, ByVal lCount As Long) As String
    Dim lSize           As Long

    If lStart < 1 Or lCount < 0 Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
    lSize = LenB(sText) - lStart + 1
    If lSize > lCount Then
        lSize = lCount
    End If
    If lSize > 0 Then
        OwnMidB = pvAllocText(lSize)
        Call CopyMemory(StrPtr(OwnMidB), StrPtr(sText) + lStart - 1, lSize)
    Else
        OwnMidB = ""
    End If
End Function

Public Function OwnStrReverse(sText As String) As String
    Dim lIdx            As Long
    Dim lLast           As Long

    OwnStrReverse = sText
    lLast = Len(sText)
    For lIdx = 1 To lLast
        Mid$(OwnStrReverse, lIdx, 1) = Mid$(sText, lLast - lIdx + 1, 1)
    Next
End Function

'--- comparing and searching. A value of lCompare that is not 0 or 1 is a locale

Private Function pvIsSameText(ByVal lpLeft As LongPtr, ByVal lpRight As LongPtr, ByVal lCount As Long, ByVal lCompare As Long) As Boolean
    pvIsSameText = (CompareString(GetCompareLocale(lCompare), NORM_IGNORECASE Or NORM_IGNOREKANATYPE Or NORM_IGNOREWIDTH, lpLeft, lCount, lpRight, lCount) = 2)
End Function

Public Function GetCompareLocale(ByVal lCompare As Long) As Long
    GetCompareLocale = lCompare
    If lCompare = vbTextCompare Then
        GetCompareLocale = LOCALE_USER_DEFAULT
    End If
End Function

'--- the place of the text from the character lStart on, 0 if it is not there
Public Function FindText(ByVal lStart As Long, sText As String, sFind As String, ByVal lCompare As Long) As Long
    Dim lIdx            As Long

    If lStart < 1 Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
    If lCompare = vbBinaryCompare Then
        FindText = InStr(lStart, sText, sFind)
        Exit Function
    End If
    If Len(sText) = 0 Then
        Exit Function
    End If
    If Len(sFind) = 0 Then
        FindText = lStart
        Exit Function
    End If
    For lIdx = lStart To Len(sText) - Len(sFind) + 1
        If pvIsSameText(StrPtr(sText) + 2 * lIdx - 2, StrPtr(sFind), Len(sFind), lCompare) Then
            FindText = lIdx
            Exit Function
        End If
    Next
End Function

Public Function OwnInStrRev(sText As String, sFind As String, ByVal lStart As Long, ByVal lCompare As Long) As Long
    Dim lIdx            As Long
    Dim lFirst          As Long

    If lStart = 0 Or lStart < -1 Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
    If lStart = -1 Then
        lStart = Len(sText)
    End If
    If Len(sText) = 0 Or lStart > Len(sText) Then
        Exit Function
    End If
    If Len(sFind) = 0 Then
        OwnInStrRev = lStart
        Exit Function
    End If
    lFirst = AscW(sFind)
    For lIdx = lStart - Len(sFind) + 1 To 1 Step -1
        If lCompare = vbBinaryCompare Then
            If AscW(Mid$(sText, lIdx, 1)) = lFirst Then
                If Mid$(sText, lIdx, Len(sFind)) = sFind Then
                    Exit For
                End If
            End If
        ElseIf pvIsSameText(StrPtr(sText) + 2 * lIdx - 2, StrPtr(sFind), Len(sFind), lCompare) Then
            Exit For
        End If
    Next
    If lIdx > 0 Then
        OwnInStrRev = lIdx
    End If
End Function

Public Function OwnStrComp(sLeft As String, sRight As String, ByVal lCompare As Long) As Integer
    Dim lpLeft          As LongPtr
    Dim lpRight         As LongPtr
    Dim lEmpty          As Long

    If lCompare = vbBinaryCompare Then
        If sLeft <> sRight Then
            OwnStrComp = IIf(sLeft < sRight, -1, 1)
        End If
    Else
        '--- Windows does not take 0 for an empty text
        lpLeft = IIf(StrPtr(sLeft) = 0, VarPtr(lEmpty), StrPtr(sLeft))
        lpRight = IIf(StrPtr(sRight) = 0, VarPtr(lEmpty), StrPtr(sRight))
        OwnStrComp = CompareString(GetCompareLocale(lCompare), NORM_IGNORECASE Or NORM_IGNOREKANATYPE Or NORM_IGNOREWIDTH, lpLeft, Len(sLeft), lpRight, Len(sRight)) - 2
        If OwnStrComp = -2 Then
            On Error GoTo 0
            Err.Raise ucsErrInvalidCall
        End If
    End If
End Function

Public Function OwnReplace(sText As String, sFind As String, sReplace As String, ByVal lStart As Long, ByVal lCount As Long, ByVal lCompare As Long) As String
    Dim lFrom           As Long
    Dim lPos            As Long

    If lStart < 1 Or lCount < -1 Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
    '--- never vbNullString, as in VB6
    OwnReplace = ""
    If lStart > Len(sText) Then
        Exit Function
    End If
    lFrom = lStart
    If Len(sFind) <> 0 Then
        Do While lCount <> 0
            lPos = FindText(lFrom, sText, sFind, lCompare)
            If lPos = 0 Then
                Exit Do
            End If
            OwnReplace = OwnReplace & Mid$(sText, lFrom, lPos - lFrom)
            OwnReplace = OwnReplace & sReplace
            lFrom = lPos + Len(sFind)
            lCount = lCount - 1
        Loop
    End If
    OwnReplace = OwnReplace & Mid$(sText, lFrom)
End Function

'--- arrays of texts

Public Function OwnSplit(sText As String, sDelimiter As String, ByVal lLimit As Long, ByVal lCompare As Long) As String()
    Dim aParts()        As String
    Dim lCount          As Long
    Dim lFrom           As Long
    Dim lPos            As Long

    If lLimit < -1 Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
    If Len(sDelimiter) = 0 Then
        If Len(sText) = 0 Then
            '--- as VB6 does
            On Error GoTo 0
            Err.Raise ucsErrOutOfStringSpace
        End If
        lLimit = 1
    End If
    If Len(sText) = 0 Or lLimit = 0 Then
        OwnSplit = pvGetNoTexts()
        Exit Function
    End If
    ReDim aParts(0 To 15) As String
    lFrom = 1
    Do While lCount + 1 <> lLimit
        lPos = FindText(lFrom, sText, sDelimiter, lCompare)
        If lPos = 0 Then
            Exit Do
        End If
        If lCount > UBound(aParts) Then
            ReDim Preserve aParts(0 To 2 * lCount) As String
        End If
        aParts(lCount) = Mid$(sText, lFrom, lPos - lFrom)
        lCount = lCount + 1
        lFrom = lPos + Len(sDelimiter)
    Loop
    ReDim Preserve aParts(0 To lCount) As String
    aParts(lCount) = Mid$(sText, lFrom)
    OwnSplit = aParts
End Function

Private Function pvGetNoTexts() As String()
    Dim vArray          As Variant

    Call SetNoTexts(VarPtr(vArray))
    pvGetNoTexts = vArray
End Function

Public Function OwnJoin(vParts As Variant, sDelimiter As String) As String
    Dim lIdx            As Long
    Dim sPart           As String

    For lIdx = LBound(vParts) To UBound(vParts)
        If lIdx > LBound(vParts) Then
            OwnJoin = OwnJoin & sDelimiter
        End If
        sPart = vParts(lIdx)
        OwnJoin = OwnJoin & sPart
    Next
End Function

Public Function OwnFilter(vParts As Variant, sFind As String, ByVal bInclude As Boolean, ByVal lCompare As Long) As String()
    Dim aFound()        As String
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim sPart           As String

    ReDim aFound(0 To 15) As String
    For lIdx = LBound(vParts) To UBound(vParts)
        sPart = vParts(lIdx)
        If (FindText(1, sPart, sFind, lCompare) <> 0 Or Len(sFind) = 0) = bInclude Then
            If lCount > UBound(aFound) Then
                ReDim Preserve aFound(0 To 2 * lCount) As String
            End If
            aFound(lCount) = sPart
            lCount = lCount + 1
        End If
    Next
    If lCount = 0 Then
        OwnFilter = pvGetNoTexts()
    Else
        ReDim Preserve aFound(0 To lCount - 1) As String
        OwnFilter = aFound
    End If
End Function

'--- conversions

Public Function OwnLCase(sText As String) As String
    OwnLCase = pvMapText(sText, LCMAP_LOWERCASE, LOCALE_USER_DEFAULT)
End Function

Public Function OwnUCase(sText As String) As String
    OwnUCase = pvMapText(sText, LCMAP_UPPERCASE, LOCALE_USER_DEFAULT)
End Function

Private Function pvMapText(sText As String, ByVal lFlags As Long, ByVal lLocale As Long) As String
    Dim lCount          As Long

    If Len(sText) = 0 Then
        pvMapText = ""
        Exit Function
    End If
    lCount = LCMapString(lLocale, lFlags, StrPtr(sText), Len(sText), 0, 0)
    If lCount = 0 Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
    pvMapText = pvAllocText(lCount * 2)
    Call LCMapString(lLocale, lFlags, StrPtr(sText), Len(sText), StrPtr(pvMapText), lCount)
End Function

Public Function OwnStrConv(sText As String, ByVal lConversion As Long, ByVal lId As Long) As String
    Dim lCodePage       As Long
    Dim lLocale         As Long
    Dim lFlags          As Long

    If StrPtr(sText) = 0 Then
        '--- a text without an address keeps none, for API functions
        Exit Function
    End If
    lCodePage = pvGetCodePage(lId)
    lLocale = lId
    If lLocale = 0 Then
        lLocale = LOCALE_USER_DEFAULT
    End If
    Select Case lConversion
    Case 0
        OwnStrConv = sText
        Exit Function
    Case vbUnicode
        OwnStrConv = pvToUnicode(sText, lCodePage)
        Exit Function
    Case vbFromUnicode
        OwnStrConv = pvFromUnicode(sText, lCodePage)
        Exit Function
    End Select
    If (lConversion And Not (vbProperCase Or vbWide Or vbNarrow Or vbKatakana Or vbHiragana)) <> 0 Or lConversion > vbProperCase And Not pvIsWideLocale(lLocale) Then
        On Error GoTo 0
        Err.Raise ucsErrInvalidCall
    End If
    Select Case lConversion And vbProperCase
    Case vbUpperCase
        lFlags = LCMAP_UPPERCASE
    Case vbLowerCase, vbProperCase
        lFlags = LCMAP_LOWERCASE
    End Select
    If (lConversion And vbWide) <> 0 Then
        lFlags = lFlags Or LCMAP_FULLWIDTH
    End If
    If (lConversion And vbNarrow) <> 0 Then
        lFlags = lFlags Or LCMAP_HALFWIDTH
    End If
    If (lConversion And vbKatakana) <> 0 Then
        lFlags = lFlags Or LCMAP_KATAKANA
    End If
    If (lConversion And vbHiragana) <> 0 Then
        lFlags = lFlags Or LCMAP_HIRAGANA
    End If
    '--- VB6 loses the characters that are not in the code page
    OwnStrConv = pvMapText(pvToUnicode(pvFromUnicode(sText, lCodePage), lCodePage), lFlags, lLocale)
    If (lConversion And vbProperCase) = vbProperCase Then
        pvStartWords OwnStrConv, lLocale
    End If
End Function

'--- languages that have wide and narrow forms of characters
Private Function pvIsWideLocale(ByVal lLocale As Long) As Boolean
    Const LNG_JAPANESE  As Long = 932
    Const LNG_SIMPLIFIED_CHINESE As Long = 936
    Const LNG_KOREAN    As Long = 949
    Const LNG_TRADITIONAL_CHINESE As Long = 950

    Select Case pvGetCodePage(lLocale)
    Case LNG_JAPANESE, LNG_SIMPLIFIED_CHINESE, LNG_KOREAN, LNG_TRADITIONAL_CHINESE
        pvIsWideLocale = True
    End Select
End Function

Private Function pvToUnicode(sText As String, ByVal lCodePage As Long) As String
    Dim lCount          As Long

    If LenB(sText) <> 0 Then
        lCount = MultiByteToWideChar(lCodePage, 0, StrPtr(sText), LenB(sText), 0, 0)
        pvToUnicode = pvAllocText(lCount * 2)
        Call MultiByteToWideChar(lCodePage, 0, StrPtr(sText), LenB(sText), StrPtr(pvToUnicode), lCount)
    Else
        pvToUnicode = ""
    End If
End Function

Private Function pvFromUnicode(sText As String, ByVal lCodePage As Long) As String
    Dim lCount          As Long

    If Len(sText) <> 0 Then
        lCount = WideCharToMultiByte(lCodePage, 0, StrPtr(sText), Len(sText), 0, 0, 0, 0)
        pvFromUnicode = pvAllocText(lCount)
        Call WideCharToMultiByte(lCodePage, 0, StrPtr(sText), Len(sText), StrPtr(pvFromUnicode), lCount, 0, 0)
    Else
        pvFromUnicode = ""
    End If
End Function

'--- the first letter of each word becomes a capital
Private Sub pvStartWords(sText As String, ByVal lLocale As Long)
    Dim lIdx            As Long
    Dim bStart          As Boolean

    bStart = True
    For lIdx = 1 To Len(sText)
        Select Case AscW(Mid$(sText, lIdx, 1))
        Case 0, ucsChrTab To ucsChrReturn, ucsChrSpace
            bStart = True
        Case Else
            If bStart Then
                Mid$(sText, lIdx, 1) = pvMapText(Mid$(sText, lIdx, 1), LCMAP_UPPERCASE, lLocale)
                bStart = False
            End If
        End Select
    Next
End Sub

'--- numbers

'--- the number at the start of the text, spaces in it do not count
Public Function OwnVal(sText As String) As Double
    Dim sNumber         As String
    Dim lIdx            As Long
    Dim sChar           As String
    Dim bPoint          As Boolean
    Dim bDigits         As Boolean
    Dim lExponent       As Long

    For lIdx = 1 To Len(sText)
        sChar = Mid$(sText, lIdx, 1)
        Select Case sChar
        Case " ", vbTab, vbCr, vbLf
            '--- nothing
        Case "0" To "9"
            If AscW(sChar) > ucsChr9 Then
                Exit For
            End If
            sNumber = sNumber & sChar
            bDigits = True
        Case "+", "-"
            If Len(sNumber) <> 0 And lExponent <> Len(sNumber) Then
                Exit For
            End If
            sNumber = sNumber & sChar
        Case "."
            If bPoint Or lExponent <> 0 Then
                Exit For
            End If
            bPoint = True
            sNumber = sNumber & sChar
        Case "E", "e", "D", "d"
            If lExponent <> 0 Or Not bDigits Then
                Exit For
            End If
            sNumber = sNumber & "E"
            lExponent = Len(sNumber)
        Case "&"
            If Len(sNumber) <> 0 Then
                Exit For
            End If
            OwnVal = pvGetRadixValue(Mid$(sText, lIdx + 1))
            Exit Function
        Case Else
            Exit For
        End Select
    Next
    If Not bDigits Then
        Exit Function
    End If
    '--- an exponent without digits does not count
    Do While InStr("E+-", Right$(sNumber, 1)) <> 0
        sNumber = Left$(sNumber, Len(sNumber) - 1)
    Loop
    If VarR8FromStr(StrPtr(sNumber), LOCALE_ENGLISH, LOCALE_NOUSEROVERRIDE, OwnVal) <> 0 Then
        On Error GoTo 0
        Err.Raise ucsErrOverflow
    End If
    pvCheckSuffix sChar, OwnVal, bPoint Or lExponent <> 0
End Function

'--- a type character after the number limits it
Private Sub pvCheckSuffix(sChar As String, ByVal dblValue As Double, ByVal bIsReal As Boolean)
    Dim dblLimit        As Double

    On Error GoTo 0
    Select Case sChar
    Case "%"
        dblLimit = 32767
    Case "&"
        dblLimit = 2147483647#
    Case "@"
        dblLimit = 922337203685477#
        bIsReal = False
    Case Else
        Exit Sub
    End Select
    If bIsReal Then
        Err.Raise ucsErrTypeMismatch
    ElseIf Abs(dblValue) >= dblLimit + 1 Then
        Err.Raise ucsErrOverflow
    End If
End Sub

'--- after the sign of a hexadecimal or octal number. Four hexadecimal digits are an Integer
Private Function pvGetRadixValue(sText As String) As Double
    Dim lBits           As Long
    Dim lIdx            As Long
    Dim lDigit          As Long
    Dim dblValue        As Double
    Dim sChar           As String
    Dim bStarted        As Boolean

    lBits = 3
    For lIdx = 1 To Len(sText)
        sChar = Mid$(sText, lIdx, 1)
        lDigit = InStr("0123456789ABCDEFabcdef", sChar) - 1
        If lDigit > 15 Then
            lDigit = lDigit - 6
        End If
        If Not bStarted And (sChar = "H" Or sChar = "h") Then
            lBits = 4
            bStarted = True
        ElseIf Not bStarted And (sChar = "O" Or sChar = "o") Then
            bStarted = True
        ElseIf InStr(" " & vbTab & vbCr & vbLf, sChar) <> 0 Then
            '--- nothing
        ElseIf lDigit >= 0 And lDigit < 2 ^ lBits Then
            bStarted = True
            dblValue = dblValue * 2 ^ lBits + lDigit
            '--- only the last 32 bits count
            dblValue = dblValue - Int(dblValue / 4294967296#) * 4294967296#
        Else
            Exit For
        End If
    Next
    If dblValue > 65535 And sChar = "%" Then
        On Error GoTo 0
        Err.Raise ucsErrOverflow
    End If
    If dblValue > 2147483647# Then
        dblValue = dblValue - 4294967296#
    ElseIf dblValue > 32767 And dblValue < 65536 And sChar <> "&" Then
        dblValue = dblValue - 65536
    End If
    pvGetRadixValue = dblValue
End Function

'--- always with a point, and with a space in place of a plus
Public Function OwnStr(vValue As Variant) As String
    Dim vNumber         As Variant
    Dim vText           As Variant

    vNumber = vValue
    Select Case VarType(vValue)
    Case vbBoolean, vbDate, vbNull
        OwnStr = CStr(vValue)
        Exit Function
    Case vbString
        vNumber = CDbl(vValue)
    Case vbEmpty
        vNumber = 0
    End Select
    If VarType(vValue) = vbError Then
        On Error GoTo 0
        Err.Raise ucsErrTypeMismatch
    ElseIf VariantChangeTypeEx(vText, vNumber, LOCALE_ENGLISH, 1, VT_BSTR) <> 0 Then
        On Error GoTo 0
        Err.Raise ucsErrTypeMismatch
    End If
    OwnStr = vText
    If Left$(OwnStr, 2) = "0." Then
        OwnStr = Mid$(OwnStr, 2)
    ElseIf Left$(OwnStr, 3) = "-0." Then
        OwnStr = "-" & Mid$(OwnStr, 3)
    End If
    If Left$(OwnStr, 1) <> "-" Then
        OwnStr = " " & OwnStr
    End If
End Function

Public Function OwnHex(vValue As Variant) As String
    OwnHex = pvFormatBits(vValue, 4)
End Function

Public Function OwnOct(vValue As Variant) As String
    OwnOct = pvFormatBits(vValue, 3)
End Function

#If Win64 Then
Private Function pvFormatWideBits(ByVal lValue As LongPtr, ByVal lBits As Long) As String
    Dim lMask           As LongPtr
    Dim lFactor         As LongPtr
    Dim lDigit          As LongPtr

    lFactor = 2 ^ lBits
    lMask = 2 ^ (64 - lBits)
    Do
        lDigit = lValue And (lFactor - 1)
        pvFormatWideBits = ChrW$(CLng(lDigit) + IIf(lDigit > 9, ucsChrUpperA - 10, ucsChr0)) & pvFormatWideBits
        '--- shifts the bits without the sign
        lValue = ((lValue - lDigit) \ lFactor) And (lMask - 1)
    Loop While lValue <> 0
End Function
#End If

Private Function pvFormatBits(vValue As Variant, ByVal lBits As Long) As String
    Dim lValue          As Long
    Dim lDigit          As Long

    If VarType(vValue) = vbError Then
        On Error GoTo 0
        Err.Raise ucsErrTypeMismatch
    End If
#If Win64 Then
    If VarType(vValue) = VT_I8 Then
        pvFormatBits = pvFormatWideBits(vValue, lBits)
        Exit Function
    End If
#End If
    lValue = CLng(vValue)
    If VarType(vValue) = vbInteger Or VarType(vValue) = vbBoolean Then
        lValue = lValue And &HFFFF&
    End If
    Do
        lDigit = lValue And (2 ^ lBits - 1)
        pvFormatBits = ChrW$(lDigit + IIf(lDigit > 9, ucsChrUpperA - 10, ucsChr0)) & pvFormatBits
        '--- shifts the bits without the sign
        If lValue < 0 Then
            lValue = (lValue And &H7FFFFFFF) \ 2 ^ lBits Or 2 ^ (31 - lBits)
        Else
            lValue = lValue \ 2 ^ lBits
        End If
    Loop While lValue <> 0
End Function
