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

Private m_aNames()                  As UcsNameType
Private m_lCount                    As Long
Private m_aBuckets()                As Long

Private Type UcsNameType
    Text                As String
    Key                 As String
    Hash                As Long
    NextName            As Long
End Type

'=========================================================================
' Functions
'=========================================================================

Public Function InternName(sText As String) As Long
    Dim vElem           As Variant

    If m_lCount = 0 Then
        ReDim m_aNames(1 To 1024) As UcsNameType
        ReDim m_aBuckets(0 To LNG_BUCKETS - 1) As Long
        For Each vElem In Split(STR_KEYWORDS, " ")
            pvAddName CStr(vElem)
        Next
        Debug.Assert m_lCount = ucsKwdMax - 1
    End If
    InternName = pvAddName(sText)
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
    End With
    m_aBuckets(lHash And (LNG_BUCKETS - 1)) = m_lCount
    pvAddName = m_lCount
End Function
