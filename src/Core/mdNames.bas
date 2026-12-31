Attribute VB_Name = "mdNames"
'=========================================================================
'
' VeryBasic
'
' Gives every name a number, the same one regardless of case. Reserved
' words come first, so their numbers are the values of UcsKeywordEnum
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsKeywordEnum
    ucsKwdNone = 0
    ucsKwdAddressOf
    ucsKwdAnd
    ucsKwdAs
    ucsKwdBoolean
    ucsKwdByRef
    ucsKwdByte
    ucsKwdByVal
    ucsKwdCall
    ucsKwdCase
    ucsKwdClass
    ucsKwdConst
    ucsKwdCurrency
    ucsKwdDate
    ucsKwdDeclare
    ucsKwdDim
    ucsKwdDo
    ucsKwdDouble
    ucsKwdEach
    ucsKwdElse
    ucsKwdElseIf
    ucsKwdEnd
    ucsKwdEnum
    ucsKwdEqv
    ucsKwdEvent
    ucsKwdExit
    ucsKwdFalse
    ucsKwdFor
    ucsKwdFriend
    ucsKwdFunction
    ucsKwdGoTo
    ucsKwdIf
    ucsKwdImp
    ucsKwdImplements
    ucsKwdImport
    ucsKwdIn
    ucsKwdInteger
    ucsKwdIs
    ucsKwdLet
    ucsKwdLike
    ucsKwdLong
    ucsKwdLongPtr
    ucsKwdLoop
    ucsKwdMe
    ucsKwdMod
    ucsKwdNew
    ucsKwdNext
    ucsKwdNot
    ucsKwdNothing
    ucsKwdObject
    ucsKwdOn
    ucsKwdOption
    ucsKwdOptional
    ucsKwdOr
    ucsKwdParamArray
    ucsKwdPreserve
    ucsKwdPrivate
    ucsKwdProperty
    ucsKwdPublic
    ucsKwdRaiseEvent
    ucsKwdReDim
    ucsKwdResume
    ucsKwdSelect
    ucsKwdSet
    ucsKwdSingle
    ucsKwdStatic
    ucsKwdStep
    ucsKwdString
    ucsKwdSub
    ucsKwdThen
    ucsKwdTo
    ucsKwdTrue
    ucsKwdType
    ucsKwdTypeOf
    ucsKwdUntil
    ucsKwdVariant
    ucsKwdWend
    ucsKwdWhile
    ucsKwdWith
    ucsKwdWithEvents
    ucsKwdXor
    ucsKwdMax
End Enum

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_KEYWORDS              As String = "AddressOf And As Boolean ByRef Byte ByVal Call Case Class Const Currency Date Declare Dim Do Double " & _
                                                    "Each Else ElseIf End Enum Eqv Event Exit False For Friend Function GoTo If Imp Implements Import In Integer Is " & _
                                                    "Let Like Long LongPtr Loop Me Mod New Next Not Nothing Object On Option Optional Or ParamArray Preserve Private Property Public " & _
                                                    "RaiseEvent ReDim Resume Select Set Single Static Step String Sub Then To True Type TypeOf " & _
                                                    "Until Variant Wend While With WithEvents Xor"
Private Const LNG_BUCKETS               As Long = 65536
Private Const LNG_MAX_WORD              As Long = 255

Private m_aNames()                  As UcsNameType
Private m_lCount                    As Long
Private m_aBuckets()                As Long
Private m_aKeys()                   As Integer
Private m_lKeys                     As Long
Private m_aWord(0 To LNG_MAX_WORD)  As Integer

'--- Position is that of the small letters in m_aKeys, 0 for a name that has other characters than those of ASCII
Private Type UcsNameType
    Text                As String
    Key                 As String
    Hash                As Long
    NextName            As Long
    Position            As Long
    Size                As Long
End Type

'=========================================================================
' Functions
'=========================================================================

Public Function InternName(sText As String) As Long
    Dim vElem           As Variant

    If m_lCount = 0 Then
        ReDim m_aNames(1 To 1024) As UcsNameType
        ReDim m_aBuckets(0 To LNG_BUCKETS - 1) As Long
        ReDim m_aKeys(1 To 16384) As Integer
        For Each vElem In Split(STR_KEYWORDS, " ")
            pvAddName CStr(vElem)
        Next
        Debug.Assert m_lCount = ucsKwdMax - 1
    End If
    InternName = pvAddName(sText)
End Function

'--- the same for a part of a source, given as its characters and as a text. Most names are already there, and are found without
'--- a string for them
Public Function InternWord(aChars() As Integer, ByVal lStart As Long, ByVal lSize As Long, sText As String) As Long
    Dim lIdx            As Long
    Dim lChar           As Long
    Dim lHash           As Long
    Dim lName           As Long
    Dim lKey            As Long

    If m_lCount <> 0 And lSize <= LNG_MAX_WORD Then
        For lIdx = 0 To lSize - 1
            lChar = aChars(lStart + lIdx)
            If lChar < 0 Or lChar > ucsChrDelete Then
                Exit For
            ElseIf lChar >= ucsChrUpperA And lChar <= ucsChrUpperZ Then
                lChar = lChar + ucsChrLowerA - ucsChrUpperA
            End If
            m_aWord(lIdx) = lChar
            lHash = (lHash * 31 + lChar) And &HFFFFFF
        Next
        If lIdx = lSize Then
            lName = m_aBuckets(lHash And (LNG_BUCKETS - 1))
        End If
        Do While lName <> 0
            If m_aNames(lName).Hash = lHash And m_aNames(lName).Size = lSize And m_aNames(lName).Position <> 0 Then
                lKey = m_aNames(lName).Position
                For lIdx = 0 To lSize - 1
                    If m_aKeys(lKey + lIdx) <> m_aWord(lIdx) Then
                        Exit For
                    End If
                Next
                If lIdx = lSize Then
                    InternWord = lName
                    Exit Function
                End If
            End If
            lName = m_aNames(lName).NextName
        Loop
    End If
    InternWord = InternName(Mid$(sText, lStart, lSize))
End Function

'--- True if some text has the name
Public Function HasName(sText As String) As Boolean
    Dim lCount          As Long

    lCount = m_lCount
    HasName = (InternName(sText) <= lCount)
End Function

Public Function GetNameText(ByVal lName As Long) As String
    If lName > 0 And lName <= m_lCount Then
        GetNameText = m_aNames(lName).Text
    End If
End Function

Public Function GetNameCount() As Long
    GetNameCount = m_lCount
End Function

Public Function GetKeywordType(ByVal eKeyword As UcsKeywordEnum) As UcsDataTypeEnum
    Select Case eKeyword
    Case ucsKwdBoolean
        GetKeywordType = ucsTypBool
    Case ucsKwdByte
        GetKeywordType = ucsTypByte
    Case ucsKwdInteger
        GetKeywordType = ucsTypInt
    Case ucsKwdLong
        GetKeywordType = ucsTypLong
    Case ucsKwdSingle
        GetKeywordType = ucsTypSng
    Case ucsKwdDouble
        GetKeywordType = ucsTypDbl
    Case ucsKwdCurrency
        GetKeywordType = ucsTypCur
    Case ucsKwdDate
        GetKeywordType = ucsTypDate
    Case ucsKwdString
        GetKeywordType = ucsTypStr
    Case ucsKwdLongPtr
        GetKeywordType = GetPointerType()
    Case ucsKwdObject
        GetKeywordType = ucsTypObj
    Case ucsKwdVariant
        GetKeywordType = ucsTypVar
    Case Else
        GetKeywordType = ucsTypNone
    End Select
End Function

Private Function pvAddName(sText As String) As Long
    Dim sKey            As String
    Dim baKey()         As Byte
    Dim lIdx            As Long
    Dim lChar           As Long
    Dim lHash           As Long
    Dim lName           As Long

    '--- most texts are written as the first one, so the small letters are needed only for the others
    baKey = sText
    For lIdx = 0 To UBound(baKey) Step 2
        lChar = baKey(lIdx)
        If baKey(lIdx + 1) <> 0 Or lChar > ucsChrDelete Then
            lChar = 0
        ElseIf lChar >= ucsChrUpperA And lChar <= ucsChrUpperZ Then
            lChar = lChar + ucsChrLowerA - ucsChrUpperA
        End If
        lHash = (lHash * 31 + lChar) And &HFFFFFF
    Next
    lName = m_aBuckets(lHash And (LNG_BUCKETS - 1))
    Do While lName <> 0
        If m_aNames(lName).Hash = lHash Then
            If m_aNames(lName).Text = sText Then
                pvAddName = lName
                Exit Function
            End If
            If LenB(sKey) = 0 Then
                sKey = LCase$(sText)
            End If
            If m_aNames(lName).Key = sKey Then
                pvAddName = lName
                Exit Function
            End If
        End If
        lName = m_aNames(lName).NextName
    Loop
    If m_lCount = UBound(m_aNames) Then
        ReDim Preserve m_aNames(1 To 2 * m_lCount) As UcsNameType
    End If
    m_lCount = m_lCount + 1
    With m_aNames(m_lCount)
        .Text = sText
        .Key = LCase$(sText)
        .Hash = lHash
        .NextName = m_aBuckets(lHash And (LNG_BUCKETS - 1))
        .Size = Len(sText)
        .Position = pvAddKey(baKey)
    End With
    m_aBuckets(lHash And (LNG_BUCKETS - 1)) = m_lCount
    pvAddName = m_lCount
End Function

Private Function pvAddKey(baKey() As Byte) As Long
    Dim lIdx            As Long
    Dim lChar           As Long

    Do While m_lKeys + UBound(baKey) \ 2 + 1 > UBound(m_aKeys)
        ReDim Preserve m_aKeys(1 To 2 * UBound(m_aKeys)) As Integer
    Loop
    For lIdx = 0 To UBound(baKey) Step 2
        lChar = baKey(lIdx)
        If baKey(lIdx + 1) <> 0 Or lChar > ucsChrDelete Then
            Exit Function
        ElseIf lChar >= ucsChrUpperA And lChar <= ucsChrUpperZ Then
            lChar = lChar + ucsChrLowerA - ucsChrUpperA
        End If
        m_aKeys(m_lKeys + lIdx \ 2 + 1) = lChar
    Next
    pvAddKey = m_lKeys + 1
    m_lKeys = m_lKeys + UBound(baKey) \ 2 + 1
End Function
