Attribute VB_Name = "mdScanner"
'=========================================================================
'
' VeryBasic
'
' Splits source text into tokens. Defines the syntax tree they belong to
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsTokenEnum
    ucsTokEndOfFile = 0
    ucsTokEndOfLine
    ucsTokColon
    ucsTokName
    ucsTokKeyword
    ucsTokLiteral
    ucsTokInvalid
    ucsTokOpenParen
    ucsTokCloseParen
    ucsTokComma
    ucsTokDot
    ucsTokEqual
    ucsTokNotEqual
    ucsTokLess
    ucsTokLessEqual
    ucsTokGreater
    ucsTokGreaterEqual
    ucsTokPlus
    ucsTokMinus
    ucsTokMultiply
    ucsTokDivide
    ucsTokIntDivide
    ucsTokPower
    ucsTokConcat
    ucsTokBang
    ucsTokHash
    ucsTokAssign
    ucsTokSemicolon
    ucsTokFileNumber
End Enum

Public Enum UcsNodeEnum
    ucsNodModule = 1
    ucsNodVariable
    ucsNodConstant
    ucsNodProcedure
    ucsNodParameter
    ucsNodBlock
    ucsNodType
    ucsNodField
    ucsNodEnum
    ucsNodClass
    ucsNodEvent
    ucsNodDeclare
    ucsNodImplements
    ucsNodImport
    ucsNodOption
    ucsNodAttribute
    ucsNodTypeName
    ucsNodBounds
    ucsNodBound
    '--- statements
    ucsNodAssign
    ucsNodCallStatement
    ucsNodIf
    ucsNodBranch
    ucsNodFor
    ucsNodDo
    ucsNodExit
    ucsNodEnd
    ucsNodStop
    ucsNodReturn
    ucsNodForEach
    ucsNodSelect
    ucsNodCase
    ucsNodCaseItem
    ucsNodWith
    ucsNodOnError
    ucsNodResume
    ucsNodGoTo
    ucsNodGoSub
    ucsNodOnJump
    ucsNodLabel
    ucsNodReDim
    ucsNodReDimItem
    ucsNodErase
    ucsNodRaiseEvent
    ucsNodFileData
    ucsNodFileInput
    '--- expressions
    ucsNodLiteral
    ucsNodName
    ucsNodMember
    ucsNodCall
    ucsNodParen
    ucsNodUnary
    ucsNodBinary
    ucsNodNew
    ucsNodTypeOf
    ucsNodAddressOf
    ucsNodNothing
    ucsNodMe
    ucsNodWithTarget
    ucsNodNamedArgument
    ucsNodOmitted
    ucsNodByVal
End Enum

Public Enum UcsNodeFlagEnum
    ucsFlgByVal = 1
    ucsFlgUntil = 2
    ucsFlgTestAtEnd = 4
    ucsFlgConstant = 8
    ucsFlgPublic = &H10
    ucsFlgPrivate = &H20
    ucsFlgFriend = &H40
    ucsFlgStatic = &H80
    ucsFlgOptional = &H100
    ucsFlgParamArray = &H200
    ucsFlgArray = &H400
    ucsFlgNew = &H800
    ucsFlgWithEvents = &H1000
    ucsFlgGet = &H2000
    ucsFlgLet = &H4000
    ucsFlgSet = &H8000&
    ucsFlgCDecl = &H10000
    ucsFlgAnsi = &H20000
    ucsFlgPreserve = &H40000
    ucsFlgNext = &H80000
    ucsFlgBang = &H100000
    ucsFlgPrint = &H200000
    ucsFlgNoNewLine = &H400000
    ucsFlgLeft = &H800000
    ucsFlgRight = &H1000000
    ucsFlgLibrary = &H2000000
    ucsFlgProject = &H4000000
    ucsFlgBuffer = &H4000000
    ucsFlgAny = &H8000000
    ucsFlgPartial = &H10000000
    ucsFlgCast = &H20000000
    ucsFlgOutput = &H40000000
End Enum

Public Type UcsToken
    Kind                As UcsTokenEnum
    DataType            As UcsDataTypeEnum
    NameId              As Long
    Line                As Long
    Column              As Long
    Position            As Long
    Size                As Long
    Digits              As Long
    IsBracketed         As Boolean
    Value               As Variant
End Type

'--- the binder fills Access, Index and Symbol
Public Type UcsNode
    Kind                As UcsNodeEnum
    Token               As Long
    EndToken            As Long
    FirstChild          As Long
    LastChild           As Long
    NextNode            As Long
    NameId              As Long
    DataType            As UcsDataTypeEnum
    Operator            As UcsOperatorEnum
    Flags               As UcsNodeFlagEnum
    Access              As UcsAccessEnum
    Index               As Long
    Symbol              As Long
    TypeNode            As Long
    Bounds              As Long
    Value               As Variant
End Type

Public Type UcsSyntaxTree
    Tokens()            As UcsToken
    TokenCount          As Long
    Nodes()             As UcsNode
    NodeCount           As Long
    Root                As Long
End Type

'=========================================================================
' API
'=========================================================================

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LCID_ENGLISH              As Long = &H409
Private Const STR_OPERATOR_WORDS        As String = " and or xor eqv imp is mod then else to step goto gosub "

'--- source
Private m_sText                     As String
Private m_aChars()                  As Integer
'--- place
Private m_lPos                      As Long
Private m_lLine                     As Long
Private m_lLineStart                As Long
'--- context
Private m_lRemName                  As Long
Private m_lParens                   As Long
Private m_lArrayParens              As Long

'=========================================================================
' Functions
'=========================================================================

Public Sub ScanSource(sText As String, uTree As UcsSyntaxTree, uDiags As UcsDiagnostics)
    m_sText = sText
    ReDim m_aChars(1 To Len(sText) + 3) As Integer
    If LenB(sText) <> 0 Then
        Call CopyMemory(VarPtr(m_aChars(1)), StrPtr(sText), LenB(sText))
    End If
    m_lPos = 1
    m_lLine = 1
    m_lLineStart = 1
    m_lRemName = InternName("Rem")
    m_lParens = 0
    m_lArrayParens = 0
    uTree.TokenCount = 0
    ReDim uTree.Tokens(1 To 1024) As UcsToken
    Do
        pvSkipSpace
        If uTree.TokenCount = UBound(uTree.Tokens) Then
            ReDim Preserve uTree.Tokens(1 To 2 * uTree.TokenCount) As UcsToken
        End If
        uTree.TokenCount = uTree.TokenCount + 1
        If pvIsFileNumber(uTree) Then
            pvScanFileNumber uTree.Tokens(uTree.TokenCount)
        Else
            pvScanToken uTree.Tokens(uTree.TokenCount), uDiags
            pvCheckKeyword uTree
            pvTrackParens uTree
        End If
        If pvIsRemark(uTree) Then
            pvSkipLine
            uTree.TokenCount = uTree.TokenCount - 1
        ElseIf uTree.Tokens(uTree.TokenCount).Kind = ucsTokEndOfFile Then
            Exit Do
        End If
    Loop
    m_sText = vbNullString
    Erase m_aChars
End Sub

'--- without a copy of their nodes and tokens
Public Sub SwapTrees(uFirst As UcsSyntaxTree, uSecond As UcsSyntaxTree)
    Dim baBuffer()      As Byte

    ReDim baBuffer(0 To LenB(uFirst) - 1) As Byte
    Call CopyMemory(VarPtr(baBuffer(0)), VarPtr(uFirst), LenB(uFirst))
    Call CopyMemory(VarPtr(uFirst), VarPtr(uSecond), LenB(uFirst))
    Call CopyMemory(VarPtr(uSecond), VarPtr(baBuffer(0)), LenB(uFirst))
End Sub

'--- the elements of Array() can be hexadecimal numbers of any length, see pvBindTypedArray
Private Sub pvTrackParens(uTree As UcsSyntaxTree)
    Select Case uTree.Tokens(uTree.TokenCount).Kind
    Case ucsTokOpenParen
        m_lParens = m_lParens + 1
        If m_lArrayParens = 0 And uTree.TokenCount > 1 Then
            With uTree.Tokens(uTree.TokenCount - 1)
                If .Kind = ucsTokName And .Size = 5 Then
                    If LCase$(Mid$(m_sText, .Position, .Size)) = "array" Then
                        m_lArrayParens = m_lParens
                    End If
                End If
            End With
        End If
    Case ucsTokCloseParen
        If m_lArrayParens = m_lParens Then
            m_lArrayParens = 0
        End If
        m_lParens = m_lParens - 1
    Case ucsTokEndOfLine
        m_lParens = 0
        m_lArrayParens = 0
    End Select
End Sub

Private Function pvIsRemark(uTree As UcsSyntaxTree) As Boolean
    If uTree.Tokens(uTree.TokenCount).NameId <> m_lRemName Or uTree.Tokens(uTree.TokenCount).IsBracketed Then
        Exit Function
    End If
    pvIsRemark = True
    If uTree.TokenCount > 1 Then
        If uTree.Tokens(uTree.TokenCount - 1).Kind = ucsTokLiteral Then
            '--- only behind the number of a line
            pvIsRemark = pvIsLineStart(uTree, uTree.TokenCount - 1)
        ElseIf uTree.Tokens(uTree.TokenCount - 1).Kind > ucsTokColon Then
            pvIsRemark = False
        End If
    End If
End Function

Private Function pvIsLineStart(uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    pvIsLineStart = True
    If lToken > 1 Then
        pvIsLineStart = (uTree.Tokens(lToken - 1).Kind = ucsTokEndOfLine)
    End If
End Function

Private Sub pvSkipSpace()
    Dim lNext           As Long

    Do
        Select Case m_aChars(m_lPos)
        Case ucsChrTab, ucsChrSpace, ucsChrNoBreakSpace
            m_lPos = m_lPos + 1
        Case ucsChrApostrophe
            pvSkipLine
        Case ucsChrUnderscore
            '--- line continuation is an underscore after a space with nothing behind it
            If m_lPos = m_lLineStart Then
                Exit Do
            End If
            If m_aChars(m_lPos - 1) <> ucsChrSpace And m_aChars(m_lPos - 1) <> ucsChrTab Then
                Exit Do
            End If
            lNext = m_lPos + 1
            Do While m_aChars(lNext) = ucsChrSpace Or m_aChars(lNext) = ucsChrTab
                lNext = lNext + 1
            Loop
            If m_aChars(lNext) <> ucsChrReturn And m_aChars(lNext) <> ucsChrLineFeed Then
                Exit Do
            End If
            m_lPos = lNext
            pvSkipLineBreak
        Case Else
            Exit Do
        End Select
    Loop
End Sub

'--- the rest of a comment. As in VB6 an underscore at its end takes the next line in
Private Sub pvSkipLine()
    Do
        Do While m_lPos <= Len(m_sText) And m_aChars(m_lPos) <> ucsChrReturn And m_aChars(m_lPos) <> ucsChrLineFeed
            m_lPos = m_lPos + 1
        Loop
        If m_lPos > Len(m_sText) Or m_lPos < 3 Then
            Exit Do
        ElseIf m_aChars(m_lPos - 1) <> ucsChrUnderscore Then
            Exit Do
        ElseIf m_aChars(m_lPos - 2) <> ucsChrSpace And m_aChars(m_lPos - 2) <> ucsChrTab Then
            Exit Do
        End If
        pvSkipLineBreak
    Loop
End Sub

Private Sub pvSkipLineBreak()
    If m_aChars(m_lPos) = ucsChrReturn And m_aChars(m_lPos + 1) = ucsChrLineFeed Then
        m_lPos = m_lPos + 2
    Else
        m_lPos = m_lPos + 1
    End If
    m_lLine = m_lLine + 1
    m_lLineStart = m_lPos
End Sub

Private Sub pvScanToken(uToken As UcsToken, uDiags As UcsDiagnostics)
    Dim lChar           As Long

    uToken.Line = m_lLine
    uToken.Column = m_lPos - m_lLineStart + 1
    uToken.Position = m_lPos
    uToken.DataType = ucsTypNone
    uToken.NameId = 0
    lChar = m_aChars(m_lPos)
    If m_lPos > Len(m_sText) Then
        uToken.Kind = ucsTokEndOfFile
    ElseIf lChar = ucsChrReturn Or lChar = ucsChrLineFeed Then
        uToken.Kind = ucsTokEndOfLine
        pvSkipLineBreak
    ElseIf pvIsNameStart(lChar) Then
        pvScanName uToken
    ElseIf pvIsDigit(lChar) Or (lChar = ucsChrDot And pvIsDigit(m_aChars(m_lPos + 1))) Then
        pvScanNumber uToken, uDiags
    ElseIf lChar = ucsChrAmpersand And pvIsRadixPrefix(m_aChars(m_lPos + 1)) Then
        pvScanRadixNumber uToken, uDiags
    ElseIf lChar = ucsChrQuote Then
        pvScanString uToken, uDiags
    ElseIf lChar = ucsChrOpenBracket Then
        pvScanBracketName uToken, uDiags
    ElseIf lChar = ucsChrHash And pvIsDirective() Then
        uToken.Kind = ucsTokHash
        m_lPos = m_lPos + 1
    ElseIf lChar = ucsChrHash Then
        pvScanDate uToken, uDiags
    Else
        pvScanSymbol uToken, uDiags
    End If
    uToken.Size = m_lPos - uToken.Position
End Sub

'--- # in front of the number of an open file, which would be the start of a date anywhere else
Private Function pvIsFileNumber(uTree As UcsSyntaxTree) As Boolean
    Dim lToken          As Long
    Dim lDepth          As Long

    lToken = uTree.TokenCount - 1
    If m_aChars(m_lPos) <> ucsChrHash Or lToken < 1 Then
        Exit Function
    End If
    Select Case uTree.Tokens(lToken).Kind
    Case ucsTokKeyword
        pvIsFileNumber = (uTree.Tokens(lToken).NameId = ucsKwdAs)
    Case ucsTokName
        pvIsFileNumber = pvIsFileWord(uTree, lToken)
    Case ucsTokComma
        '--- Close #1, #2 and Input(5, #1)
        Do While lToken > 0 And lDepth >= 0
            Select Case uTree.Tokens(lToken).Kind
            Case ucsTokEndOfLine, ucsTokColon
                Exit Function
            Case ucsTokCloseParen
                lDepth = lDepth + 1
            Case ucsTokOpenParen
                lDepth = lDepth - 1
            Case ucsTokName
                If lDepth = 0 And pvIsFileWord(uTree, lToken) Then
                    pvIsFileNumber = (StrComp(GetNameText(uTree.Tokens(lToken).NameId), "Close", vbTextCompare) = 0)
                    Exit Function
                End If
            End Select
            lToken = lToken - 1
        Loop
        If lToken > 0 Then
            If uTree.Tokens(lToken).Kind = ucsTokName Then
                pvIsFileNumber = (LCase$(GetNameText(uTree.Tokens(lToken).NameId)) Like "input*")
            End If
        End If
    End Select
End Function

'--- some words have a meaning only at one place, anywhere else they can be the name of a variable
Private Sub pvCheckKeyword(uTree As UcsSyntaxTree)
    Dim lToken          As Long
    Dim eBefore         As UcsKeywordEnum
    Dim bKeyword        As Boolean

    lToken = uTree.TokenCount
    If uTree.Tokens(lToken).Kind <> ucsTokKeyword Then
        Exit Sub
    ElseIf lToken > 1 Then
        If uTree.Tokens(lToken - 1).Kind = ucsTokKeyword Then
            eBefore = uTree.Tokens(lToken - 1).NameId
        End If
    End If
    Select Case uTree.Tokens(lToken).NameId
    Case ucsKwdObject
        '--- As Object, TypeOf x Is Object
        bKeyword = (eBefore = ucsKwdAs Or eBefore = ucsKwdIs)
    Case ucsKwdStep
        bKeyword = pvIsStep(uTree, lToken)
    Case ucsKwdProperty
        Select Case eBefore
        Case ucsKwdPublic, ucsKwdPrivate, ucsKwdFriend, ucsKwdStatic, ucsKwdEnd, ucsKwdExit
            bKeyword = True
        Case Else
            If lToken = 1 Then
                bKeyword = True
            Else
                bKeyword = (uTree.Tokens(lToken - 1).Kind <= ucsTokColon)
            End If
        End Select
    Case Else
        bKeyword = True
    End Select
    If Not bKeyword Then
        uTree.Tokens(lToken).Kind = ucsTokName
    End If
End Sub

'--- in a For, after To and an operand
Private Function pvIsStep(uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    Dim bTo             As Boolean

    If lToken < 5 Then
        Exit Function
    End If
    Select Case uTree.Tokens(lToken - 1).Kind
    Case ucsTokName, ucsTokLiteral, ucsTokCloseParen
        lToken = lToken - 1
    Case ucsTokKeyword
        Select Case uTree.Tokens(lToken - 1).NameId
        Case ucsKwdTrue, ucsKwdFalse
            lToken = lToken - 1
        Case Else
            Exit Function
        End Select
    Case Else
        Exit Function
    End Select
    Do While lToken > 0
        If uTree.Tokens(lToken).Kind <= ucsTokColon Then
            Exit Do
        ElseIf uTree.Tokens(lToken).Kind = ucsTokKeyword Then
            Select Case uTree.Tokens(lToken).NameId
            Case ucsKwdTo
                bTo = True
            Case ucsKwdStep
                Exit Do
            Case ucsKwdFor
                pvIsStep = bTo
                Exit Do
            End Select
        End If
        lToken = lToken - 1
    Loop
End Function

Private Function pvIsFileWord(uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    If uTree.Tokens(lToken).IsBracketed Then
        Exit Function
    ElseIf lToken > 1 Then
        If uTree.Tokens(lToken - 1).Kind = ucsTokDot Then
            Exit Function
        End If
    End If
    Select Case LCase$(GetNameText(uTree.Tokens(lToken).NameId))
    Case "close", "get", "put", "seek", "print", "write", "input", "lock", "unlock", "width"
        pvIsFileWord = True
    End Select
End Function

Private Sub pvScanFileNumber(uToken As UcsToken)
    uToken.Line = m_lLine
    uToken.Column = m_lPos - m_lLineStart + 1
    uToken.Position = m_lPos
    uToken.DataType = ucsTypNone
    uToken.NameId = 0
    uToken.IsBracketed = False
    uToken.Kind = ucsTokFileNumber
    uToken.Size = 1
    m_lPos = m_lPos + 1
End Sub

Private Sub pvScanName(uToken As UcsToken)
    Do While pvIsNameStart(m_aChars(m_lPos)) Or pvIsDigit(m_aChars(m_lPos)) Or m_aChars(m_lPos) = ucsChrUnderscore
        m_lPos = m_lPos + 1
    Loop
    uToken.NameId = InternWord(m_aChars, uToken.Position, m_lPos - uToken.Position, m_sText)
    uToken.Kind = ucsTokName
    If uToken.NameId < ucsKwdMax Then
        uToken.Kind = ucsTokKeyword
    End If
    uToken.DataType = pvScanNameCharacter()
End Sub

'--- a name in brackets can have any characters and is never a reserved word or a statement
Private Sub pvScanBracketName(uToken As UcsToken, uDiags As UcsDiagnostics)
    Dim lNext           As Long

    lNext = m_lPos + 1
    Do While lNext <= Len(m_sText) And m_aChars(lNext) <> ucsChrCloseBracket And m_aChars(lNext) <> ucsChrReturn And m_aChars(lNext) <> ucsChrLineFeed
        lNext = lNext + 1
    Loop
    If m_aChars(lNext) <> ucsChrCloseBracket Or LenB(Trim$(Mid$(m_sText, m_lPos + 1, lNext - m_lPos - 1))) = 0 Then
        pvScanSymbol uToken, uDiags
        Exit Sub
    End If
    uToken.Kind = ucsTokName
    uToken.IsBracketed = True
    uToken.NameId = InternName(Mid$(m_sText, m_lPos + 1, lNext - m_lPos - 1))
    m_lPos = lNext + 1
    uToken.DataType = pvScanNameCharacter()
End Sub

'--- # in front of a word is a directive when nothing precedes it on the line
Private Function pvIsDirective() As Boolean
    Dim lIdx            As Long

    For lIdx = m_lLineStart To m_lPos - 1
        If m_aChars(lIdx) <> ucsChrSpace And m_aChars(lIdx) <> ucsChrTab Then
            Exit Function
        End If
    Next
    pvIsDirective = pvIsNameStart(m_aChars(m_lPos + 1))
End Function

'--- of a name, where it counts only if nothing that could be an operand is attached to it
Private Function pvScanNameCharacter() As UcsDataTypeEnum
    pvScanNameCharacter = ucsTypNone
    If pvIsNameStart(m_aChars(m_lPos + 1)) Or pvIsDigit(m_aChars(m_lPos + 1)) Or m_aChars(m_lPos + 1) = ucsChrQuote Or m_aChars(m_lPos + 1) = ucsChrOpenBracket Then
        If m_aChars(m_lPos) <> ucsChrDollar Then
            Exit Function
        End If
    End If
    pvScanNameCharacter = pvScanTypeCharacter()
End Function

Private Function pvScanTypeCharacter() As UcsDataTypeEnum
    pvScanTypeCharacter = ucsTypNone
    Select Case m_aChars(m_lPos)
    Case ucsChrPercent
        pvScanTypeCharacter = ucsTypInt
    Case ucsChrAmpersand
        pvScanTypeCharacter = ucsTypLong
    Case ucsChrExclamation
        pvScanTypeCharacter = ucsTypSng
    Case ucsChrHash
        pvScanTypeCharacter = ucsTypDbl
    Case ucsChrAt
        pvScanTypeCharacter = ucsTypCur
    Case ucsChrDollar
        pvScanTypeCharacter = ucsTypStr
    End Select
    If pvScanTypeCharacter <> ucsTypNone Then
        m_lPos = m_lPos + 1
    End If
End Function

'--- 5^ is a LongLong when no operand of a power comes after it
Private Function pvScanNumberCharacter() As UcsDataTypeEnum
    Dim lNext           As Long

    pvScanNumberCharacter = ucsTypNone
    If m_aChars(m_lPos) <> ucsChrCaret Then
        pvScanNumberCharacter = pvScanTypeCharacter()
        Exit Function
    End If
    lNext = m_lPos + 1
    Do While m_aChars(lNext) = ucsChrSpace
        lNext = lNext + 1
    Loop
    If pvIsNameStart(m_aChars(lNext)) Then
        If Not pvIsOperatorWord(lNext) Then
            Exit Function
        End If
    ElseIf pvIsDigit(m_aChars(lNext)) Then
        Exit Function
    Else
        Select Case m_aChars(lNext)
        Case ucsChrOpenParen, ucsChrDot, ucsChrMinus, ucsChrQuote, ucsChrOpenBracket, ucsChrHash, ucsChrUnderscore
            Exit Function
        Case ucsChrAmpersand
            If pvIsNameStart(m_aChars(lNext + 1)) Then
                Exit Function
            End If
        End Select
    End If
    m_lPos = m_lPos + 1
    pvScanNumberCharacter = ucsTypPtr
End Function

Private Function pvIsOperatorWord(ByVal lPos As Long) As Boolean
    Dim lEnd            As Long

    lEnd = lPos
    Do While pvIsNameStart(m_aChars(lEnd))
        lEnd = lEnd + 1
    Loop
    pvIsOperatorWord = (InStr(STR_OPERATOR_WORDS, " " & LCase$(Mid$(m_sText, lPos, lEnd - lPos)) & " ") <> 0)
End Function

Private Sub pvScanNumber(uToken As UcsToken, uDiags As UcsDiagnostics)
    Dim bWhole          As Boolean
    Dim lNext           As Long
    Dim sNumber         As String
    Dim dblValue        As Double
    Dim eType           As UcsDataTypeEnum
    Dim bValid          As Boolean
    Dim cyValue         As Currency

    bWhole = True
    pvSkipDigits
    If m_aChars(m_lPos) = ucsChrDot Then
        bWhole = False
        m_lPos = m_lPos + 1
        pvSkipDigits
    End If
    Select Case m_aChars(m_lPos)
    Case ucsChrUpperD, ucsChrUpperE, ucsChrLowerD, ucsChrLowerE
        lNext = m_lPos + 1
        If m_aChars(lNext) = ucsChrPlus Or m_aChars(lNext) = ucsChrMinus Then
            lNext = lNext + 1
        End If
        If pvIsDigit(m_aChars(lNext)) Then
            bWhole = False
            m_lPos = lNext
            pvSkipDigits
        End If
    End Select
    sNumber = Replace(UCase$(Mid$(m_sText, uToken.Position, m_lPos - uToken.Position)), "D", "E")
    eType = pvScanNumberCharacter()
    bValid = (ParseNumber(sNumber, LCID_ENGLISH, dblValue) = ucsErrNone)
    uToken.Kind = ucsTokLiteral
    If eType = ucsTypNone Then
        eType = ucsTypDbl
        If bWhole And dblValue <= 32767 Then
            eType = ucsTypInt
        ElseIf bWhole And dblValue <= 2147483647# Then
            eType = ucsTypLong
        End If
    End If
    uToken.DataType = eType
    uToken.Value = 0
    If bValid Then
        Select Case eType
        Case ucsTypInt
            bValid = (dblValue < 32767.5)
            If bValid Then
                uToken.Value = CInt(dblValue)
            End If
        Case ucsTypLong
            bValid = (dblValue < 2147483647.5)
            If bValid Then
                uToken.Value = CLng(dblValue)
            End If
        Case ucsTypSng
            bValid = (dblValue < 3.402823E+38)
            If bValid Then
                uToken.Value = CSng(dblValue)
            End If
        Case ucsTypCur
            bValid = (ParseCurrency(sNumber, LCID_ENGLISH, cyValue) = ucsErrNone)
            uToken.Value = cyValue
        Case ucsTypDbl
            uToken.Value = dblValue
        Case ucsTypPtr
            bValid = bWhole And ParseWide(sNumber, uToken.Value)
        Case Else
            bValid = False
        End Select
    End If
    If Not bValid Then
        AddDiagnostic uDiags, ucsErrInvalidNumber, uToken.Line, uToken.Column, Param:=Mid$(m_sText, uToken.Position, m_lPos - uToken.Position)
    End If
End Sub

'--- one that is too long for a number has its digits as value, only in Array()
Private Sub pvScanRadixNumber(uToken As UcsToken, uDiags As UcsDiagnostics)
    Dim lRadix          As Long
    Dim lDigit          As Long
    Dim dblValue        As Double
    Dim lDigits         As Long
    Dim sNumber         As String
    Dim eType           As UcsDataTypeEnum

    lRadix = 8
    If m_aChars(m_lPos + 1) = ucsChrUpperH Or m_aChars(m_lPos + 1) = ucsChrLowerH Then
        lRadix = 16
    End If
    m_lPos = m_lPos + 2
    Do
        Select Case m_aChars(m_lPos)
        Case ucsChr0 To ucsChr9
            lDigit = m_aChars(m_lPos) - ucsChr0
        Case ucsChrUpperA To ucsChrUpperF
            lDigit = m_aChars(m_lPos) - ucsChrUpperA + 10
        Case ucsChrLowerA To ucsChrLowerF
            lDigit = m_aChars(m_lPos) - ucsChrLowerA + 10
        Case Else
            lDigit = lRadix
        End Select
        If lDigit >= lRadix Then
            Exit Do
        End If
        If dblValue <= 4294967295# Then
            dblValue = dblValue * lRadix + lDigit
        End If
        lDigits = lDigits + 1
        m_lPos = m_lPos + 1
    Loop
    sNumber = Mid$(m_sText, uToken.Position, m_lPos - uToken.Position)
    eType = pvScanNumberCharacter()
    uToken.Kind = ucsTokLiteral
    uToken.Value = 0
    uToken.DataType = eType
    If eType = ucsTypPtr Then
        If Not ParseWide(sNumber, uToken.Value) Then
            AddDiagnostic uDiags, ucsErrInvalidNumber, uToken.Line, uToken.Column, Param:=sNumber
        End If
        Exit Sub
    End If
    If lRadix = 16 And eType = ucsTypNone Then
        uToken.Digits = lDigits
        If dblValue > 4294967295# And m_lArrayParens > 0 And m_lArrayParens = m_lParens Then
            uToken.DataType = ucsTypLong
            uToken.Value = Mid$(m_sText, uToken.Position + 2, lDigits)
            Exit Sub
        End If
    End If
    If lDigits = 0 Or dblValue > 4294967295# Or (eType <> ucsTypNone And eType <> ucsTypInt And eType <> ucsTypLong) Or (eType = ucsTypInt And dblValue > 65535#) Then
        uToken.DataType = ucsTypLong
        AddDiagnostic uDiags, ucsErrInvalidNumber, uToken.Line, uToken.Column, Param:=Mid$(m_sText, uToken.Position, m_lPos - uToken.Position)
        Exit Sub
    End If
    If eType = ucsTypNone Then
        uToken.DataType = ucsTypLong
        If dblValue <= 65535# Then
            uToken.DataType = ucsTypInt
        End If
    End If
    If uToken.DataType = ucsTypInt Then
        If dblValue > 32767 Then
            dblValue = dblValue - 65536#
        End If
        uToken.Value = CInt(dblValue)
    Else
        If dblValue > 2147483647# Then
            dblValue = dblValue - 4294967296#
        End If
        uToken.Value = CLng(dblValue)
    End If
End Sub

Private Sub pvScanString(uToken As UcsToken, uDiags As UcsDiagnostics)
    Dim bClosed         As Boolean

    m_lPos = m_lPos + 1
    Do While m_lPos <= Len(m_sText) And m_aChars(m_lPos) <> ucsChrReturn And m_aChars(m_lPos) <> ucsChrLineFeed
        If m_aChars(m_lPos) = ucsChrQuote Then
            If m_aChars(m_lPos + 1) <> ucsChrQuote Then
                bClosed = True
                Exit Do
            End If
            m_lPos = m_lPos + 1
        End If
        m_lPos = m_lPos + 1
    Loop
    uToken.Kind = ucsTokLiteral
    uToken.DataType = ucsTypStr
    uToken.Value = Replace(Mid$(m_sText, uToken.Position + 1, m_lPos - uToken.Position - 1), """""", """")
    If bClosed Then
        m_lPos = m_lPos + 1
    Else
        AddDiagnostic uDiags, ucsErrOpenString, uToken.Line, uToken.Column
    End If
End Sub

Private Sub pvScanDate(uToken As UcsToken, uDiags As UcsDiagnostics)
    Dim lNext           As Long
    Dim sDate           As String
    Dim dValue          As Date

    lNext = m_lPos + 1
    Do While lNext <= Len(m_sText) And m_aChars(lNext) <> ucsChrHash And m_aChars(lNext) <> ucsChrReturn And m_aChars(lNext) <> ucsChrLineFeed
        lNext = lNext + 1
    Loop
    If m_aChars(lNext) <> ucsChrHash Then
        pvScanSymbol uToken, uDiags
        Exit Sub
    End If
    sDate = Mid$(m_sText, m_lPos + 1, lNext - m_lPos - 1)
    m_lPos = lNext + 1
    If ParseDate(sDate, LCID_ENGLISH, dValue) <> ucsErrNone Then
        AddDiagnostic uDiags, ucsErrInvalidDate, uToken.Line, uToken.Column, Param:=sDate
    End If
    uToken.Kind = ucsTokLiteral
    uToken.DataType = ucsTypDate
    uToken.Value = dValue
End Sub

Private Sub pvScanSymbol(uToken As UcsToken, uDiags As UcsDiagnostics)
    Dim lChar           As Long
    Dim lNext           As Long

    lChar = m_aChars(m_lPos)
    lNext = m_aChars(m_lPos + 1)
    m_lPos = m_lPos + 1
    Select Case lChar
    Case ucsChrColon
        uToken.Kind = ucsTokColon
        If lNext = ucsChrEqual Then
            uToken.Kind = ucsTokAssign
        End If
    Case ucsChrSemicolon
        uToken.Kind = ucsTokSemicolon
    Case ucsChrExclamation
        uToken.Kind = ucsTokBang
    Case ucsChrOpenParen
        uToken.Kind = ucsTokOpenParen
    Case ucsChrCloseParen
        uToken.Kind = ucsTokCloseParen
    Case ucsChrComma
        uToken.Kind = ucsTokComma
    Case ucsChrDot
        uToken.Kind = ucsTokDot
    Case ucsChrPlus
        uToken.Kind = ucsTokPlus
    Case ucsChrMinus
        uToken.Kind = ucsTokMinus
    Case ucsChrAsterisk
        uToken.Kind = ucsTokMultiply
    Case ucsChrSlash
        uToken.Kind = ucsTokDivide
    Case ucsChrBackslash
        uToken.Kind = ucsTokIntDivide
    Case ucsChrCaret
        uToken.Kind = ucsTokPower
    Case ucsChrAmpersand
        uToken.Kind = ucsTokConcat
    Case ucsChrEqual
        uToken.Kind = ucsTokEqual
        If lNext = ucsChrLess Then
            uToken.Kind = ucsTokLessEqual
        ElseIf lNext = ucsChrGreater Then
            uToken.Kind = ucsTokGreaterEqual
        End If
    Case ucsChrLess
        uToken.Kind = ucsTokLess
        If lNext = ucsChrEqual Then
            uToken.Kind = ucsTokLessEqual
        ElseIf lNext = ucsChrGreater Then
            uToken.Kind = ucsTokNotEqual
        End If
    Case ucsChrGreater
        uToken.Kind = ucsTokGreater
        If lNext = ucsChrEqual Then
            uToken.Kind = ucsTokGreaterEqual
        ElseIf lNext = ucsChrLess Then
            uToken.Kind = ucsTokNotEqual
        End If
    Case Else
        uToken.Kind = ucsTokInvalid
        AddDiagnostic uDiags, ucsErrInvalidCharacter, uToken.Line, uToken.Column, Param:=Mid$(m_sText, uToken.Position, 1)
    End Select
    Select Case uToken.Kind
    Case ucsTokNotEqual, ucsTokLessEqual, ucsTokGreaterEqual, ucsTokAssign
        m_lPos = m_lPos + 1
    End Select
End Sub

Private Sub pvSkipDigits()
    Do While pvIsDigit(m_aChars(m_lPos))
        m_lPos = m_lPos + 1
    Loop
End Sub

Private Function pvIsDigit(ByVal lChar As Long) As Boolean
    pvIsDigit = (lChar >= ucsChr0 And lChar <= ucsChr9)
End Function

Private Function pvIsNameStart(ByVal lChar As Long) As Boolean
    Select Case lChar
    Case ucsChrUpperA To ucsChrUpperZ, ucsChrLowerA To ucsChrLowerZ
        pvIsNameStart = True
    Case Is < 0, ucsChrDelete + 1 To ucsChrNoBreakSpace - 1, Is > ucsChrNoBreakSpace
        pvIsNameStart = True
    End Select
End Function

Private Function pvIsRadixPrefix(ByVal lChar As Long) As Boolean
    Select Case lChar
    Case ucsChrUpperH, ucsChrLowerH, ucsChrUpperO, ucsChrLowerO
        pvIsRadixPrefix = True
    End Select
End Function
