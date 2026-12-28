Attribute VB_Name = "mdFormat"
'=========================================================================
'
' VeryBasic
'
' Fixes the indentation of a source and the case of its names. Works on
' tokens, so the code of all branches of #If is formatted
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_INDENT                As Long = 4
Private Const STR_OPTION_WORDS          As String = "Explicit Base Compare Text Binary Ansi Module"
Private Const STR_DECLARE_WORDS         As String = "Ansi PtrSafe CDecl Lib Alias"
Private Const STR_FILE_WORDS            As String = "Open Close Get Put Seek Print Write Input Line Name Lock Unlock"
Private Const STR_OPEN_WORDS            As String = "Input Output Append Binary Random Access Read Write Lock Shared Len"
Private Const STR_STATEMENT_WORDS       As String = "Attribute Erase LSet RSet DefBool DefByte DefCur DefDate DefDbl DefInt DefLng DefObj DefSng DefStr DefVar"
Private Const STR_KNOWN_NAMES           As String = "CBool CByte CCur CDate CDbl CInt CLng CSng CStr CVar Collection Debug Empty Err Null VBA7 VeryBasic Win32 Win64"
Private Const STR_LIBRARY_MODULES       As String = "App Console"

'--- letters of open blocks: P procedure, C Class, T Type, E Enum, S Select, B any other
Private Const STR_BLOCK_PROCEDURE       As String = "P"
Private Const STR_BLOCK_CLASS           As String = "C"
Private Const STR_BLOCK_TYPE            As String = "T"
Private Const STR_BLOCK_ENUM            As String = "E"
Private Const STR_BLOCK_OTHER           As String = "B"

'--- Fixed is a word whose case is already right, Member one that is written only after a dot. Local declares a name for one procedure
Private Enum UcsRoleEnum
    ucsRolNormal = 0
    ucsRolFixed
    ucsRolMember
    ucsRolLocal
End Enum

Private Enum UcsLineEnum
    ucsLinComment = 0
    ucsLinCode
    ucsLinDirective
    ucsLinContinued
End Enum

Private Type UcsLineType
    Kind                As UcsLineEnum
    Level               As Long
    Start               As Long
    Size                As Long
    TextStart           As Long
    Column              As Long
    NextLine            As Long
End Type

'--- the tokens from the name of a procedure to its end, where its parameters and local variables are known
Private Type UcsScopeType
    First               As Long
    Last                As Long
End Type

Private m_uTree                     As UcsSyntaxTree
Private m_sText                     As String
Private m_aRoles()                  As UcsRoleEnum
Private m_aLines()                  As UcsLineType
Private m_lLines                    As Long
Private m_sBlocks                   As String
Private m_aSaved()                  As String
Private m_lSaved                    As Long
Private m_aScopes()                 As UcsScopeType
Private m_lScopes                   As Long
Private m_aDeclared()               As String
Private m_aArguments()              As String
Private m_aLocals()                 As String
Private m_aKnown()                  As String

'=========================================================================
' Functions
'=========================================================================

'--- the source must have no syntax errors
Public Function FormatSource(sText As String) As String
    Dim uDiags          As UcsDiagnostics

    If LenB(sText) = 0 Then
        Exit Function
    End If
    m_sText = sText
    ScanSource sText, m_uTree, uDiags
    pvLoadKnownNames
    pvReadLines
    pvReadBlocks
    pvFixNames
    FormatSource = pvJoinLines()
    pvCheckTokens FormatSource
    pvClear
End Function

'--- how many blocks wait for their end after the text
Public Function CountOpenBlocks(sText As String) As Long
    Dim uDiags          As UcsDiagnostics

    m_sText = sText
    ScanSource sText, m_uTree, uDiags
    pvReadLines
    pvReadBlocks
    CountOpenBlocks = Len(m_sBlocks)
    pvClear
End Function

Private Sub pvClear()
    Dim uEmpty          As UcsSyntaxTree

    m_uTree = uEmpty
    m_sText = vbNullString
    Erase m_aRoles
    Erase m_aLines
    Erase m_aSaved
    Erase m_aScopes
    Erase m_aDeclared
    Erase m_aArguments
    Erase m_aLocals
    Erase m_aKnown
End Sub

'--- another case and other spaces at the ends of lines must not change what the compiler reads
Private Sub pvCheckTokens(sText As String)
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim lIdx            As Long
    Dim bSame           As Boolean

    ScanSource sText, uTree, uDiags
    bSame = (uTree.TokenCount = m_uTree.TokenCount)
    For lIdx = 1 To m_uTree.TokenCount
        If Not bSame Then
            Exit For
        End If
        With m_uTree.Tokens(lIdx)
            bSame = (.Kind = uTree.Tokens(lIdx).Kind And .Line = uTree.Tokens(lIdx).Line And .NameId = uTree.Tokens(lIdx).NameId And .DataType = uTree.Tokens(lIdx).DataType)
            If bSame And .Kind = ucsTokLiteral Then
                bSame = (.Value = uTree.Tokens(lIdx).Value)
            End If
        End With
    Next
    If Not bSame Then
        On Error GoTo 0
        Err.Raise vbObjectError, , "The formatted source is not the same program, line " & m_uTree.Tokens(IIf(lIdx > m_uTree.TokenCount, m_uTree.TokenCount, IIf(lIdx > 1, lIdx - 1, 1))).Line
    End If
End Sub

'--- lines

Private Sub pvReadLines()
    Dim lPos            As Long
    Dim lNext           As Long

    m_lLines = 0
    ReDim m_aLines(1 To 1024) As UcsLineType
    lPos = 1
    Do
        If m_lLines = UBound(m_aLines) Then
            ReDim Preserve m_aLines(1 To 2 * m_lLines) As UcsLineType
        End If
        m_lLines = m_lLines + 1
        m_aLines(m_lLines).Start = lPos
        lNext = pvFindLineBreak(lPos)
        m_aLines(m_lLines).Size = lNext - lPos
        pvMeasureIndent m_aLines(m_lLines)
        If lNext > Len(m_sText) Then
            Exit Do
        End If
        lPos = lNext + pvGetBreakSize(lNext)
    Loop
End Sub

Private Function pvFindLineBreak(ByVal lPos As Long) As Long
    Dim lFeed           As Long

    pvFindLineBreak = InStr(lPos, m_sText, vbCr)
    lFeed = InStr(lPos, m_sText, vbLf)
    If pvFindLineBreak = 0 Or (lFeed <> 0 And lFeed < pvFindLineBreak) Then
        pvFindLineBreak = lFeed
    End If
    If pvFindLineBreak = 0 Then
        pvFindLineBreak = Len(m_sText) + 1
    End If
End Function

Private Function pvGetBreakSize(ByVal lPos As Long) As Long
    If lPos <= Len(m_sText) Then
        pvGetBreakSize = IIf(Mid$(m_sText, lPos, 2) = vbCrLf, 2, 1)
    End If
End Function

Private Sub pvMeasureIndent(uLine As UcsLineType)
    uLine.TextStart = uLine.Start
    uLine.Column = 0
    Do While uLine.TextStart < uLine.Start + uLine.Size
        Select Case Mid$(m_sText, uLine.TextStart, 1)
        Case " "
            uLine.Column = uLine.Column + 1
        Case vbTab
            uLine.Column = (uLine.Column \ LNG_INDENT + 1) * LNG_INDENT
        Case Else
            Exit Do
        End Select
        uLine.TextStart = uLine.TextStart + 1
    Loop
End Sub

Private Function pvJoinLines() As String
    Dim aParts()        As String
    Dim lIdx            As Long
    Dim lColumn         As Long
    Dim lShift          As Long
    Dim lEnd            As Long

    ReDim aParts(1 To m_lLines) As String
    pvLinkCode
    For lIdx = 1 To m_lLines
        With m_aLines(lIdx)
            Select Case .Kind
            Case ucsLinCode, ucsLinDirective
                lColumn = .Level * LNG_INDENT
                lShift = lColumn - .Column
            Case ucsLinContinued
                lColumn = .Column + lShift
                If lColumn < 0 Then
                    lColumn = 0
                End If
            Case Else
                lColumn = pvGetCommentColumn(lIdx)
            End Select
            lEnd = .Start + .Size
            Do While lEnd > .TextStart
                Select Case Mid$(m_sText, lEnd - 1, 1)
                Case " ", vbTab
                    lEnd = lEnd - 1
                Case Else
                    Exit Do
                End Select
            Loop
            If lEnd = .TextStart + 1 And lColumn = 0 And Mid$(m_sText, .TextStart, 1) = "_" Then
                '--- without the space the line would not continue
                lColumn = 1
            End If
            If lEnd > .TextStart Then
                aParts(lIdx) = Space$(lColumn) & Mid$(m_sText, .TextStart, lEnd - .TextStart)
            End If
            aParts(lIdx) = aParts(lIdx) & Mid$(m_sText, .Start + .Size, pvGetBreakSize(.Start + .Size))
        End With
    Next
    pvJoinLines = Join(aParts, vbNullString)
End Function

'--- the first line with code after each one
Private Sub pvLinkCode()
    Dim lIdx            As Long
    Dim lNext           As Long

    For lIdx = m_lLines To 1 Step -1
        m_aLines(lIdx).NextLine = lNext
        If m_aLines(lIdx).Kind = ucsLinCode Then
            lNext = lIdx
        End If
    Next
End Sub

'--- a comment moves with the code under it if both start in the same column. Code that is commented out stays there
Private Function pvGetCommentColumn(ByVal lLine As Long) As Long
    pvGetCommentColumn = m_aLines(lLine).Level * LNG_INDENT
    If m_aLines(lLine).NextLine <> 0 Then
        If m_aLines(m_aLines(lLine).NextLine).Column = m_aLines(lLine).Column Then
            pvGetCommentColumn = m_aLines(m_aLines(lLine).NextLine).Level * LNG_INDENT
            Exit Function
        End If
    End If
    If m_aLines(lLine).Column = 0 Then
        pvGetCommentColumn = 0
    End If
End Function

'--- blocks

Private Sub pvReadBlocks()
    Dim lToken          As Long
    Dim lLine           As Long
    Dim lIdx            As Long

    ReDim m_aRoles(1 To m_uTree.TokenCount + 1) As UcsRoleEnum
    ReDim m_aDeclared(0 To GetNameCount()) As String
    ReDim m_aArguments(0 To GetNameCount()) As String
    ReDim m_aScopes(1 To 256) As UcsScopeType
    m_lScopes = 0
    ReDim m_aSaved(0 To 16) As String
    m_lSaved = 0
    m_sBlocks = vbNullString
    lToken = 1
    Do
        lLine = m_uTree.Tokens(lToken).Line
        m_aLines(lLine).Level = Len(m_sBlocks)
        If m_uTree.Tokens(lToken).Kind > ucsTokEndOfLine Then
            m_aLines(lLine).Kind = ucsLinCode
            If m_uTree.Tokens(lToken).Kind = ucsTokHash Then
                m_aLines(lLine).Kind = ucsLinDirective
                m_aLines(lLine).Level = 0
                pvReadDirective lToken
            Else
                pvReadCodeLine lToken, m_aLines(lLine).Level
            End If
            For lIdx = lLine + 1 To m_uTree.Tokens(lToken).Line
                m_aLines(lIdx).Kind = ucsLinContinued
            Next
        End If
        If m_uTree.Tokens(lToken).Kind = ucsTokEndOfFile Then
            Exit Do
        End If
        lToken = lToken + 1
    Loop
End Sub

'--- all branches start with the same open blocks
Private Sub pvReadDirective(lToken As Long)
    Dim lStart          As Long

    lStart = lToken + 1
    Do While m_uTree.Tokens(lToken).Kind > ucsTokEndOfLine
        lToken = lToken + 1
    Loop
    Select Case m_uTree.Tokens(lStart).NameId
    Case ucsKwdConst
        pvDeclareName lStart + 1
    Case ucsKwdIf
        m_lSaved = m_lSaved + 1
        If m_lSaved > UBound(m_aSaved) Then
            ReDim Preserve m_aSaved(0 To 2 * m_lSaved) As String
        End If
        m_aSaved(m_lSaved) = m_sBlocks
    Case ucsKwdElse, ucsKwdElseIf
        m_sBlocks = m_aSaved(m_lSaved)
    Case ucsKwdEnd
        If m_lSaved > 0 Then
            m_lSaved = m_lSaved - 1
        End If
    End Select
End Sub

'--- moves to the end of the line. lLevel is the one of the line itself
Private Sub pvReadCodeLine(lToken As Long, lLevel As Long)
    Dim bFirst          As Boolean
    Dim bInline         As Boolean
    Dim bCondition      As Boolean
    Dim lEnd            As Long
    Dim lDummy          As Long

    bFirst = True
    If pvIsLabel(lToken) Then
        pvDeclareName lToken, Role:=ucsRolLocal
        lToken = lToken + 1
        lLevel = 0
        bFirst = False
    End If
    Do While m_uTree.Tokens(lToken).Kind > ucsTokEndOfLine
        bCondition = (pvGetKeyword(lToken) = ucsKwdIf)
        lEnd = lToken
        Do While m_uTree.Tokens(lEnd).Kind > ucsTokColon
            If bCondition And pvGetKeyword(lEnd) = ucsKwdThen Then
                Exit Do
            ElseIf bInline And pvGetKeyword(lEnd) = ucsKwdElse Then
                Exit Do
            ElseIf m_uTree.Tokens(lEnd).Kind = ucsTokDot And m_uTree.Tokens(lEnd + 1).Kind = ucsTokKeyword Then
                '--- a member
                lEnd = lEnd + 1
            End If
            lEnd = lEnd + 1
        Loop
        If Not bCondition Then
            If bFirst Then
                pvReadStatement lToken, lEnd, lLevel
            Else
                pvReadStatement lToken, lEnd, lDummy
            End If
        ElseIf pvGetKeyword(lEnd) = ucsKwdThen And m_uTree.Tokens(lEnd + 1).Kind <= ucsTokEndOfLine Then
            pvOpenBlock STR_BLOCK_OTHER
        Else
            bInline = True
        End If
        bFirst = False
        lToken = lEnd
        If m_uTree.Tokens(lToken).Kind > ucsTokEndOfLine Then
            lToken = lToken + 1
        End If
    Loop
End Sub

Private Function pvIsLabel(ByVal lToken As Long) As Boolean
    Select Case m_uTree.Tokens(lToken).Kind
    Case ucsTokLiteral
        pvIsLabel = True
    Case ucsTokName
        pvIsLabel = (m_uTree.Tokens(lToken + 1).Kind = ucsTokColon And LCase$(GetNameText(m_uTree.Tokens(lToken).NameId)) <> "return")
    End Select
End Function

Private Sub pvReadStatement(ByVal lToken As Long, ByVal lEnd As Long, lLevel As Long)
    Dim lStart          As Long

    If lToken = lEnd Then
        Exit Sub
    End If
    If pvIsInside(STR_BLOCK_TYPE) Or pvIsInside(STR_BLOCK_ENUM) Then
        If pvGetKeyword(lToken) <> ucsKwdEnd Or m_uTree.Tokens(lToken + 1).Kind <> ucsTokKeyword Or m_uTree.Tokens(lToken + 1).NameId = ucsKwdAs Then
            pvDeclareName lToken, Role:=ucsRolMember
            Exit Sub
        End If
    End If
    lStart = lToken
    Do While pvIsModifier(pvGetKeyword(lToken)) And lToken < lEnd
        lToken = lToken + 1
    Loop
    If m_uTree.Tokens(lToken).Kind = ucsTokName And pvGetKeyword(lToken + 1) = ucsKwdClass And lToken + 1 < lEnd Then
        pvFixWords "Partial", lToken, lToken
        lToken = lToken + 1
    End If
    Select Case pvGetKeyword(lToken)
    Case ucsKwdSub, ucsKwdFunction, ucsKwdProperty
        If pvGetKeyword(lToken) = ucsKwdProperty Then
            lToken = lToken + 1
            pvFixWords "Get", lToken, lToken
        End If
        pvOpenBlock STR_BLOCK_PROCEDURE
        pvDeclareName lToken + 1
        pvAddScope lToken + 1, m_uTree.TokenCount
        pvFixWords "CDecl", lToken + 2, lToken + 2
        pvDeclareParameters lToken + 2, lEnd
    Case ucsKwdEvent
        pvDeclareName lToken + 1
        pvAddScope lToken + 1, lEnd
        pvDeclareParameters lToken + 2, lEnd
    Case ucsKwdDeclare
        pvReadDeclare lToken + 1, lEnd
    Case ucsKwdClass
        pvOpenBlock STR_BLOCK_CLASS
        pvDeclareName lToken + 1
    Case ucsKwdType
        pvOpenBlock STR_BLOCK_TYPE
        pvDeclareName lToken + 1
    Case ucsKwdEnum
        pvOpenBlock STR_BLOCK_ENUM
        pvDeclareName lToken + 1
    Case ucsKwdConst, ucsKwdDim
        pvDeclareList lToken + 1, lEnd
    Case ucsKwdFor, ucsKwdDo, ucsKwdWhile, ucsKwdWith, ucsKwdSelect
        pvOpenBlock STR_BLOCK_OTHER
    Case ucsKwdElse, ucsKwdElseIf, ucsKwdCase
        lLevel = Len(m_sBlocks) - 1
        If lLevel < 0 Then
            lLevel = 0
        End If
    Case ucsKwdLoop, ucsKwdWend
        pvCloseBlock lLevel
    Case ucsKwdNext
        pvCloseBlock lLevel
        For lToken = lToken + 1 To lEnd - 1
            If m_uTree.Tokens(lToken).Kind = ucsTokComma Then
                pvCloseBlock lLevel
            End If
        Next
    Case ucsKwdEnd
        If lToken + 1 < lEnd Then
            If pvIsInside(STR_BLOCK_PROCEDURE) And m_lScopes > 0 Then
                m_aScopes(m_lScopes).Last = lEnd
            End If
            pvCloseBlock lLevel
        End If
    Case ucsKwdOption
        pvFixWords STR_OPTION_WORDS, lToken + 1, lEnd - 1
    Case ucsKwdImport
        pvFixWords "Library", lToken + 1, lToken + 1
    Case ucsKwdOn
        pvFixWords "Error", lToken + 1, lToken + 1
    Case Else
        If lToken > lStart Then
            pvDeclareList lToken, lEnd
        ElseIf m_uTree.Tokens(lToken).Kind = ucsTokName Then
            pvFixFileWords lToken, lEnd
            If m_uTree.Tokens(lToken + 1).Kind <> ucsTokEqual Then
                pvFixWords "Return", lToken, lToken
            End If
            If lToken + 1 = lEnd Then
                pvFixWords "Stop", lToken, lToken
            ElseIf m_uTree.Tokens(lToken + 1).Kind = ucsTokName Or m_uTree.Tokens(lToken + 1).Kind = ucsTokKeyword Then
                pvFixWords STR_STATEMENT_WORDS, lToken, lToken
                If LCase$(GetNameText(m_uTree.Tokens(lToken).NameId)) Like "def*" And m_aRoles(lToken) = ucsRolFixed Then
                    pvFixLetters lToken + 1, lEnd - 1
                End If
            End If
        End If
    End Select
End Sub

'--- 0 for a name, also for one in brackets such as [Class]
Private Function pvGetKeyword(ByVal lToken As Long) As Long
    If m_uTree.Tokens(lToken).Kind = ucsTokKeyword Then
        pvGetKeyword = m_uTree.Tokens(lToken).NameId
    End If
End Function

'--- the statements for files, which are found by the # or the As in them
Private Sub pvFixFileWords(ByVal lFirst As Long, ByVal lEnd As Long)
    Dim lToken          As Long
    Dim lFor            As Long
    Dim lAs             As Long
    Dim bFile           As Boolean

    For lToken = lFirst + 1 To lEnd - 1
        If m_uTree.Tokens(lToken).Kind = ucsTokFileNumber Then
            bFile = True
        ElseIf pvGetKeyword(lToken) = ucsKwdFor Then
            lFor = lToken
        ElseIf pvGetKeyword(lToken) = ucsKwdAs Then
            bFile = True
            lAs = lToken
        End If
    Next
    If bFile Then
        pvFixWords STR_FILE_WORDS, lFirst, lFirst
        If m_uTree.Tokens(lFirst + 1).Kind = ucsTokName And m_uTree.Tokens(lFirst + 2).Kind = ucsTokFileNumber Then
            pvFixWords STR_FILE_WORDS, lFirst + 1, lFirst + 1
        End If
        If lFor > 0 And lFor < lAs Then
            pvFixWords STR_OPEN_WORDS, lFor + 1, lAs - 1
        End If
        If lAs > 0 And lEnd > lAs + 3 Then
            pvFixWords "Len", lAs + 2, lEnd - 1
        End If
    End If
End Sub

'--- the ranges of DefObj and the others like it
Private Sub pvFixLetters(ByVal lFirst As Long, ByVal lLast As Long)
    Dim lToken          As Long

    For lToken = lFirst To lLast
        If m_uTree.Tokens(lToken).Kind = ucsTokName Then
            pvSetName lToken, UCase$(pvGetTokenName(lToken))
            m_aRoles(lToken) = ucsRolFixed
        End If
    Next
End Sub

Private Function pvIsModifier(ByVal lName As Long) As Boolean
    Select Case lName
    Case ucsKwdPublic, ucsKwdPrivate, ucsKwdFriend, ucsKwdStatic
        pvIsModifier = True
    End Select
End Function

Private Sub pvOpenBlock(sLetter As String)
    m_sBlocks = m_sBlocks & sLetter
End Sub

Private Sub pvCloseBlock(lLevel As Long)
    If LenB(m_sBlocks) <> 0 Then
        m_sBlocks = Left$(m_sBlocks, Len(m_sBlocks) - 1)
    End If
    lLevel = Len(m_sBlocks)
End Sub

Private Function pvIsInside(sLetter As String) As Boolean
    pvIsInside = (Right$(m_sBlocks, 1) = sLetter)
End Function

'--- names

'--- the function has the name that the DLL knows if there is no Alias, so its case wins over other declarations
Private Sub pvReadDeclare(ByVal lToken As Long, ByVal lEnd As Long)
    Dim lStart          As Long
    Dim lName           As Long

    lStart = lToken
    Do While lToken < lEnd And m_uTree.Tokens(lToken).Kind = ucsTokName
        lToken = lToken + 1
    Loop
    pvFixWords STR_DECLARE_WORDS, lStart, lToken - 1
    lToken = lToken + 1
    lName = m_uTree.Tokens(lToken).NameId
    If lName <> 0 And lToken < lEnd Then
        m_aDeclared(lName) = pvGetTokenName(lToken)
        pvAddScope lToken, lEnd
        lStart = lToken + 1
        Do While lToken < lEnd And m_uTree.Tokens(lToken).Kind <> ucsTokOpenParen
            lToken = lToken + 1
        Loop
        pvFixWords STR_DECLARE_WORDS, lStart, lToken - 1
        pvDeclareParameters lToken, lEnd
    End If
End Sub

Private Sub pvDeclareParameters(ByVal lToken As Long, ByVal lEnd As Long)
    Dim lDepth          As Long
    Dim bStart          As Boolean

    Do While lToken < lEnd And m_uTree.Tokens(lToken).Kind <> ucsTokOpenParen
        lToken = lToken + 1
    Loop
    For lToken = lToken To lEnd - 1
        Select Case m_uTree.Tokens(lToken).Kind
        Case ucsTokOpenParen
            lDepth = lDepth + 1
            bStart = (lDepth = 1)
        Case ucsTokCloseParen
            lDepth = lDepth - 1
            If lDepth = 0 Then
                Exit For
            End If
        Case ucsTokComma
            bStart = (lDepth = 1)
        Case ucsTokName
            If bStart Then
                pvDeclareName lToken, Role:=ucsRolLocal
                If LenB(m_aArguments(m_uTree.Tokens(lToken).NameId)) = 0 Then
                    m_aArguments(m_uTree.Tokens(lToken).NameId) = pvGetTokenName(lToken)
                End If
            End If
            bStart = False
        End Select
    Next
End Sub

'--- names of variables or constants
Private Sub pvDeclareList(ByVal lToken As Long, ByVal lEnd As Long)
    Dim lDepth          As Long
    Dim bStart          As Boolean

    bStart = True
    For lToken = lToken To lEnd - 1
        Select Case m_uTree.Tokens(lToken).Kind
        Case ucsTokOpenParen
            lDepth = lDepth + 1
        Case ucsTokCloseParen
            lDepth = lDepth - 1
        Case ucsTokComma
            bStart = (lDepth = 0)
        Case ucsTokName
            If bStart Then
                pvDeclareName lToken, Role:=IIf(InStr(m_sBlocks, STR_BLOCK_PROCEDURE) > 0, ucsRolLocal, ucsRolNormal)
            End If
            bStart = False
        End Select
    Next
End Sub

'--- the first declaration of a name decides its case, for a local one only in its procedure
Private Sub pvDeclareName(ByVal lToken As Long, Optional ByVal Role As UcsRoleEnum)
    Dim lName           As Long

    If lToken > m_uTree.TokenCount Then
        Exit Sub
    End If
    lName = m_uTree.Tokens(lToken).NameId
    If lName <> 0 Then
        m_aRoles(lToken) = Role
        If Role <> ucsRolLocal And LenB(m_aDeclared(lName)) = 0 And m_uTree.Tokens(lToken).Kind <> ucsTokLiteral Then
            m_aDeclared(lName) = pvGetTokenName(lToken)
            If m_uTree.Tokens(lToken).Kind = ucsTokKeyword Then
                m_aDeclared(lName) = GetNameText(lName)
            End If
        End If
    End If
End Sub

Private Sub pvAddScope(ByVal lFirst As Long, ByVal lLast As Long)
    If m_lScopes = UBound(m_aScopes) Then
        ReDim Preserve m_aScopes(1 To 2 * m_lScopes) As UcsScopeType
    End If
    m_lScopes = m_lScopes + 1
    m_aScopes(m_lScopes).First = lFirst
    m_aScopes(m_lScopes).Last = lLast
End Sub

Private Sub pvLoadLocals(uScope As UcsScopeType)
    Dim lToken          As Long
    Dim lName           As Long

    ReDim m_aLocals(0 To UBound(m_aDeclared)) As String
    For lToken = uScope.First To uScope.Last
        If m_aRoles(lToken) = ucsRolLocal And m_uTree.Tokens(lToken).Kind = ucsTokName Then
            lName = m_uTree.Tokens(lToken).NameId
            If LenB(m_aLocals(lName)) = 0 Then
                m_aLocals(lName) = pvGetTokenName(lToken)
            End If
        End If
    Next
End Sub

'--- without brackets and type character
Private Function pvGetTokenName(ByVal lToken As Long) As String
    With m_uTree.Tokens(lToken)
        pvGetTokenName = Mid$(m_sText, .Position + pvGetNameOffset(lToken), Len(GetNameText(.NameId)))
    End With
End Function

Private Function pvGetNameOffset(ByVal lToken As Long) As Long
    pvGetNameOffset = Abs(Mid$(m_sText, m_uTree.Tokens(lToken).Position, 1) = "[")
End Function

'--- words that are reserved only in some statements
Private Sub pvFixWords(sWords As String, ByVal lFirst As Long, ByVal lLast As Long)
    Dim lToken          As Long
    Dim lPos            As Long
    Dim sName           As String

    If lLast > m_uTree.TokenCount Then
        lLast = m_uTree.TokenCount
    End If
    For lToken = lFirst To lLast
        If m_uTree.Tokens(lToken).Kind = ucsTokName And Not m_uTree.Tokens(lToken).IsBracketed Then
            sName = GetNameText(m_uTree.Tokens(lToken).NameId)
            lPos = InStr(1, " " & sWords & " ", " " & sName & " ", vbTextCompare)
            If lPos > 0 Then
                pvSetName lToken, Mid$(sWords, lPos, Len(sName))
                m_aRoles(lToken) = ucsRolFixed
            End If
        End If
    Next
End Sub

Private Sub pvSetName(ByVal lToken As Long, sName As String)
    Mid$(m_sText, m_uTree.Tokens(lToken).Position + pvGetNameOffset(lToken), Len(sName)) = sName
End Sub

Private Sub pvFixNames()
    Dim lToken          As Long
    Dim lName           As Long
    Dim bAfterDot       As Boolean
    Dim lScope          As Long

    ReDim m_aLocals(0 To UBound(m_aDeclared)) As String
    For lToken = 1 To m_uTree.TokenCount
        If lScope < m_lScopes Then
            If lToken = m_aScopes(lScope + 1).First Then
                lScope = lScope + 1
                pvLoadLocals m_aScopes(lScope)
            End If
        End If
        If lScope > 0 Then
            If lToken = m_aScopes(lScope).Last Then
                ReDim m_aLocals(0 To UBound(m_aDeclared)) As String
            End If
        End If
        lName = m_uTree.Tokens(lToken).NameId
        If m_uTree.Tokens(lToken).Kind = ucsTokLiteral Then
            pvFixNumber lToken
        ElseIf lName <> 0 And m_aRoles(lToken) <> ucsRolFixed Then
            If bAfterDot Or m_aRoles(lToken) = ucsRolMember Then
                If LenB(m_aDeclared(lName)) <> 0 Then
                    pvSetName lToken, m_aDeclared(lName)
                Else
                    pvFixMember lToken
                End If
            ElseIf m_uTree.Tokens(lToken).Kind = ucsTokKeyword Then
                pvSetName lToken, GetNameText(lName)
            ElseIf m_uTree.Tokens(lToken + 1).Kind = ucsTokAssign Then
                If LenB(m_aArguments(lName)) <> 0 Then
                    pvSetName lToken, m_aArguments(lName)
                End If
            ElseIf LenB(m_aLocals(lName)) <> 0 Then
                pvSetName lToken, m_aLocals(lName)
            ElseIf LenB(m_aDeclared(lName)) <> 0 Then
                pvSetName lToken, m_aDeclared(lName)
            ElseIf lName <= UBound(m_aKnown) Then
                If LenB(m_aKnown(lName)) <> 0 Then
                    pvSetName lToken, m_aKnown(lName)
                End If
            End If
        End If
        bAfterDot = (m_uTree.Tokens(lToken).Kind = ucsTokDot)
        If m_uTree.Tokens(lToken).Kind = ucsTokBang Then
            '--- a key of a collection, its case can matter
            m_aRoles(lToken + 1) = ucsRolFixed
        End If
    Next
End Sub

'--- hexadecimal and octal numbers
Private Sub pvFixNumber(ByVal lToken As Long)
    With m_uTree.Tokens(lToken)
        If Mid$(m_sText, .Position, 1) = "&" Then
            Mid$(m_sText, .Position, .Size) = UCase$(Mid$(m_sText, .Position, .Size))
        End If
    End With
End Sub

'--- a member of a module that is not in the source
Private Sub pvFixMember(ByVal lToken As Long)
    Dim lBase           As Long
    Dim sName           As String
    Dim lName           As Long

    If lToken < 3 Then
        Exit Sub
    End If
    lBase = m_uTree.Tokens(lToken - 2).NameId
    If lBase = 0 Then
        Exit Sub
    ElseIf LenB(m_aDeclared(lBase)) <> 0 Then
        Exit Sub
    End If
    sName = GetNameText(m_uTree.Tokens(lToken).NameId)
    lName = InternName(GetNameText(lBase) & "." & sName)
    If lName <= UBound(m_aKnown) Then
        If LenB(m_aKnown(lName)) <> 0 Then
            pvSetName lToken, Right$(m_aKnown(lName), Len(sName))
        End If
    End If
End Sub

'--- built-in functions and constants, and what the modules of the standard library have
Private Sub pvLoadKnownNames()
    Dim vElem           As Variant
    Dim lIdx            As Long
    Dim uConstant       As UcsConstantType

    ReDim m_aKnown(0 To 2048) As String
    For Each vElem In Split(STR_KNOWN_NAMES, " ")
        pvAddKnownName CStr(vElem)
    Next
    For lIdx = 1 To GetBuiltinCount()
        pvAddKnownName GetBuiltinName(lIdx)
    Next
    For lIdx = 1 To GetConstantCount()
        GetConstant lIdx, uConstant
        pvAddKnownName uConstant.Name
    Next
    For Each vElem In Split(STR_LIBRARY_MODULES, " ")
        pvAddKnownName CStr(vElem)
        pvAddModuleNames CStr(vElem)
    Next
End Sub

Private Sub pvAddKnownName(sName As String)
    Dim lName           As Long

    lName = InternName(sName)
    If lName > UBound(m_aKnown) Then
        ReDim Preserve m_aKnown(0 To 2 * lName) As String
    End If
    m_aKnown(lName) = sName
End Sub

Private Sub pvAddModuleNames(sModule As String)
    Dim sText           As String
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim lIdx            As Long

    If Not GetLibraryText(sModule, sText) Then
        Exit Sub
    End If
    ScanSource sText, uTree, uDiags
    For lIdx = 1 To uTree.TokenCount - 3
        If uTree.Tokens(lIdx).NameId = ucsKwdPublic Then
            '--- after Property comes also Get, Let or Set
            With uTree.Tokens(lIdx + IIf(uTree.Tokens(lIdx + 1).NameId = ucsKwdProperty, 3, 2))
                If .Kind = ucsTokName Then
                    pvAddKnownName sModule & "." & Mid$(sText, .Position, .Size)
                End If
            End With
        End If
    Next
End Sub
