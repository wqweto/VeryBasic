Attribute VB_Name = "mdFormat"
'=========================================================================
'
' VeryBasic
'
' Fixes the indentation of a source, the spaces in it and the case of its
' names. Works on tokens, so the code of all branches of #If is formatted.
' Spaces and numbers are written as VB6 does it
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

'--- indentation
Private Const LNG_INDENT                As Long = 4
'--- words
Private Const STR_OPTION_WORDS          As String = "Explicit Base Compare Text Binary Ansi Module"
Private Const STR_DECLARE_WORDS         As String = "Ansi PtrSafe CDecl Lib Alias"
Private Const STR_FILE_WORDS            As String = "Open Close Get Put Seek Print Write Input Line Name Lock Unlock"
Private Const STR_OPEN_WORDS            As String = "Input Output Append Binary Random Access Read Write Lock Shared Len"
Private Const STR_STATEMENT_WORDS       As String = "Attribute Erase LSet RSet DefBool DefByte DefCur DefDate DefDbl DefInt DefLng DefObj DefSng DefStr DefVar"
'--- names
Private Const STR_KNOWN_NAMES           As String = "Any CBool CByte CCur CDate CDbl CInt CLng CLngLng CSng CStr CVar Close Collection Debug Empty Err GoSub Load LongLong Null Print Reset Spc Tab Unload VBA7 VeryBasic Width Win32 Win64"
Private Const STR_LIBRARY_MODULES       As String = "App Console"
'--- open blocks
Private Const STR_BLOCK_PROCEDURE       As String = "P"
Private Const STR_BLOCK_CLASS           As String = "C"
Private Const STR_BLOCK_TYPE            As String = "T"
Private Const STR_BLOCK_ENUM            As String = "E"
Private Const STR_BLOCK_OTHER           As String = "B"
'--- space before tokens
Private Const LNG_GAP_NONE              As Long = 0
Private Const LNG_GAP_SPACE             As Long = 1
Private Const LNG_GAP_COLUMN            As Long = 2
'--- numbers and statements
Private Const LNG_MAX_DIGITS            As Long = 15
Private Const STR_FRAME                 As String = "Veb__Statement"

'--- source
Private m_sText                     As String
Private m_aChars()                  As Integer
Private m_uTree                     As UcsSyntaxTree
Private m_bKeepIndent               As Boolean
'--- tokens
Private m_aRoles()                  As UcsRoleEnum
Private m_aIsDeclaration()          As Boolean
Private m_aGaps()                   As Long
Private m_aKeepsColumn()            As Boolean
Private m_lNumber                   As Long
Private m_bArrayItem                As Boolean
'--- lines and blocks
Private m_aLines()                  As UcsLineType
Private m_lLines                    As Long
Private m_sBlocks                   As String
Private m_aSaved()                  As String
Private m_lSaved                    As Long
'--- names
Private m_aScopes()                 As UcsScopeType
Private m_lScopes                   As Long
Private m_aDeclared()               As String
Private m_aArguments()              As String
Private m_aLocals()                 As String
Private m_bHasNames                 As Boolean
Private m_aKnown()                  As String
Private m_bHasKnown                 As Boolean

'--- Fixed is a word whose case is already right, Member one that is written only after a dot. Local declares a name for one procedure
Private Enum UcsRoleEnum
    ucsRolNormal = 0
    ucsRolFixed
    ucsRolMember
    ucsRolLocal
    ucsRolLetter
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
    FirstToken          As Long
End Type

'--- the tokens from the name of a procedure to its end, where its parameters and local variables are known
Private Type UcsScopeType
    First               As Long
    Last                As Long
End Type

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
    pvMeasureGaps
    FormatSource = pvJoinLines()
    pvCheckTokens FormatSource
    pvClear
End Function

'--- one statement as VB6 writes it when the caret leaves it. The indentation stays. Block is the word from GetBlockWord.
'--- False if there is an error in it, then it stays as it is
Public Function FormatStatement(sText As String, sBlock As String, sFormatted As String) As Boolean
    Dim uDiags          As UcsDiagnostics
    Dim sHead           As String

    sFormatted = pvReplaceShorthand(sText)
    If LenB(sBlock) <> 0 Then
        sHead = sBlock & " " & STR_FRAME & IIf(sBlock = "Sub", "()", vbNullString) & vbCrLf
    End If
    m_sText = sHead & sFormatted
    ScanSource m_sText, m_uTree, uDiags
    If uDiags.Count = 0 And pvIsCorrect(m_sText & vbCrLf & IIf(LenB(sHead) <> 0, "End " & sBlock, vbNullString), Abs(LenB(sHead) <> 0)) Then
        m_bKeepIndent = True
        pvLoadKnownNames
        pvReadLines
        pvReadBlocks
        pvFixNames
        pvMeasureGaps
        sFormatted = Mid$(pvJoinLines(), Len(sHead) + 1)
        m_bKeepIndent = False
        FormatStatement = True
    End If
    pvClear
End Function

'--- the names that are declared on these lines have a new case, and get it everywhere in the file where they are used. A
'--- name of a procedure does not change another one with the same name outside of it. Those that other files can use too
'--- are added to cNames, each with its line
Public Function SpreadNames(sText As String, ByVal lFirst As Long, ByVal lLast As Long, cNames As Collection) As String
    Dim uDiags          As UcsDiagnostics
    Dim lToken          As Long

    m_sText = sText
    ScanSource sText, m_uTree, uDiags
    pvReadLines
    pvReadBlocks
    For lToken = 1 To m_uTree.TokenCount
        If m_uTree.Tokens(lToken).Line > lLast Then
            Exit For
        ElseIf m_uTree.Tokens(lToken).Line >= lFirst And m_aIsDeclaration(lToken) And m_uTree.Tokens(lToken).Kind = ucsTokName Then
            pvSpreadName lToken
            If m_aRoles(lToken) <> ucsRolLocal Then
                cNames.Add Array(m_uTree.Tokens(lToken).Line, pvGetTokenName(lToken))
            End If
        End If
    Next
    SpreadNames = m_sText
    pvClear
End Function

Private Sub pvSpreadName(ByVal lDeclaration As Long)
    Dim lName           As Long
    Dim sName           As String
    Dim bLocal          As Boolean
    Dim lToken          As Long
    Dim lScope          As Long
    Dim lOwn            As Long
    Dim aShadows()      As Boolean

    lName = m_uTree.Tokens(lDeclaration).NameId
    sName = pvGetTokenName(lDeclaration)
    bLocal = (m_aRoles(lDeclaration) = ucsRolLocal)
    ReDim aShadows(0 To m_lScopes) As Boolean
    '--- the scopes that have the name as a local one
    For lToken = 1 To m_uTree.TokenCount
        pvFindScope lToken, lScope
        If m_uTree.Tokens(lToken).NameId = lName And m_aIsDeclaration(lToken) And m_aRoles(lToken) = ucsRolLocal Then
            aShadows(lScope) = True
        End If
        If lToken = lDeclaration Then
            lOwn = lScope
        End If
    Next
    lScope = 0
    For lToken = 1 To m_uTree.TokenCount
        pvFindScope lToken, lScope
        If m_uTree.Tokens(lToken).NameId = lName And m_uTree.Tokens(lToken).Kind = ucsTokName Then
            If pvIsAfterDot(lToken) Or m_aRoles(lToken) = ucsRolMember Then
                If Not bLocal And m_uTree.Tokens(lToken - 1).Kind <> ucsTokBang Then
                    pvSetName lToken, sName
                End If
            ElseIf m_uTree.Tokens(lToken + 1).Kind = ucsTokAssign Then
                If LenB(m_aArguments(lName)) <> 0 And bLocal Then
                    pvSetName lToken, sName
                End If
            ElseIf bLocal Then
                If lScope = lOwn Then
                    pvSetName lToken, sName
                End If
            ElseIf Not aShadows(lScope) Then
                pvSetName lToken, sName
            End If
        End If
    Next
End Sub

'--- 0 outside of procedures. The tokens have to come one after the other
Private Sub pvFindScope(ByVal lToken As Long, lScope As Long)
    Static lNext        As Long

    If lToken = 1 Then
        lNext = 1
        lScope = 0
    End If
    If lScope > 0 Then
        If lToken > m_aScopes(lScope).Last Then
            lScope = 0
        End If
    End If
    If lNext <= m_lScopes Then
        If lToken = m_aScopes(lNext).First Then
            lScope = lNext
            lNext = lNext + 1
        End If
    End If
End Sub

'--- ? for Print, EndIf, Go To, Then 10, and = < for <=. They are other tokens, so they are changed in the text
Private Function pvReplaceShorthand(sText As String) As String
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim lIdx            As Long
    Dim sPair           As String
    Dim lEnd            As Long

    pvReplaceShorthand = sText
    If Left$(LTrim$(sText), 1) = "?" Then
        pvReplaceShorthand = Replace(sText, "?", "Print ", Count:=1)
    End If
    ScanSource pvReplaceShorthand, uTree, uDiags
    For lIdx = uTree.TokenCount - 1 To 1 Step -1
        sPair = vbNullString
        If uTree.Tokens(lIdx).Line = uTree.Tokens(lIdx + 1).Line Then
            Select Case uTree.Tokens(lIdx).Kind * 100 + uTree.Tokens(lIdx + 1).Kind
            Case ucsTokEqual * 100 + ucsTokLess, ucsTokLess * 100 + ucsTokEqual
                sPair = "<="
            Case ucsTokEqual * 100 + ucsTokGreater, ucsTokGreater * 100 + ucsTokEqual
                sPair = ">="
            Case ucsTokGreater * 100 + ucsTokLess, ucsTokLess * 100 + ucsTokGreater
                sPair = "<>"
            Case ucsTokKeyword * 100 + ucsTokLiteral
                If uTree.Tokens(lIdx).NameId = ucsKwdThen Then
                    pvReplaceShorthand = Left$(pvReplaceShorthand, uTree.Tokens(lIdx + 1).Position - 1) & "GoTo " & Mid$(pvReplaceShorthand, uTree.Tokens(lIdx + 1).Position)
                End If
            Case ucsTokName * 100 + ucsTokKeyword, ucsTokName * 100 + ucsTokName
                If LCase$(GetNameText(uTree.Tokens(lIdx).NameId)) = "go" Then
                    Select Case LCase$(GetNameText(uTree.Tokens(lIdx + 1).NameId))
                    Case "to"
                        sPair = "GoTo"
                    Case "sub"
                        sPair = "GoSub"
                    End Select
                End If
            End Select
            lEnd = uTree.Tokens(lIdx + 1).Position + uTree.Tokens(lIdx + 1).Size
        End If
        If LenB(sPair) = 0 And uTree.Tokens(lIdx).Kind = ucsTokName And uTree.Tokens(lIdx + 1).Kind <= ucsTokColon Then
            If LCase$(GetNameText(uTree.Tokens(lIdx).NameId)) = "endif" Then
                sPair = "End If"
                lEnd = uTree.Tokens(lIdx).Position + uTree.Tokens(lIdx).Size
            End If
        End If
        If LenB(sPair) <> 0 Then
            pvReplaceShorthand = Left$(pvReplaceShorthand, uTree.Tokens(lIdx).Position - 1) & sPair & Mid$(pvReplaceShorthand, lEnd)
        End If
    Next
End Function

'--- without the errors that are only there because the other statements of a block are missing
Private Function pvIsCorrect(sText As String, ByVal lSkip As Long) As Boolean
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim lIdx            As Long
    Dim lFirst          As Long

    pvIsCorrect = True
    For lIdx = m_uTree.TokenCount To 1 Step -1
        If m_uTree.Tokens(lIdx).Line > lSkip And m_uTree.Tokens(lIdx).Kind > ucsTokEndOfLine Then
            lFirst = lIdx
        End If
    Next
    If lFirst = 0 Then
        Exit Function
    End If
    Select Case pvGetKeyword(lFirst)
    Case ucsKwdNext, ucsKwdLoop, ucsKwdWend, ucsKwdElse, ucsKwdElseIf, ucsKwdCase, ucsKwdEnd
        Exit Function
    End Select
    If m_uTree.Tokens(lFirst).Kind = ucsTokHash Then
        Exit Function
    End If
    ParseSource sText, uTree, uDiags
    For lIdx = 1 To uDiags.Count
        If uDiags.Items(lIdx).Number <> ucsErrNotClosed Then
            pvIsCorrect = False
        End If
    Next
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

'--- the arrays of names are kept, there are many more names than one source has
Private Sub pvClear()
    Dim uEmpty          As UcsSyntaxTree
    Dim lIdx            As Long

    If m_bHasNames Then
        For lIdx = 1 To m_uTree.TokenCount
            m_aDeclared(m_uTree.Tokens(lIdx).NameId) = vbNullString
            m_aArguments(m_uTree.Tokens(lIdx).NameId) = vbNullString
            m_aLocals(m_uTree.Tokens(lIdx).NameId) = vbNullString
        Next
        m_bHasNames = False
    End If
    m_uTree = uEmpty
    m_sText = vbNullString
    Erase m_aRoles
    Erase m_aGaps
    Erase m_aKeepsColumn
    Erase m_aIsDeclaration
    Erase m_aLines
    Erase m_aSaved
    Erase m_aScopes
    Erase m_aChars
End Sub

'--- they are empty here, except after an error
Private Sub pvPrepareNames()
    Static lSize        As Long

    If m_bHasNames Or GetNameCount() > lSize Then
        lSize = 2 * GetNameCount()
        ReDim m_aDeclared(0 To lSize) As String
        ReDim m_aArguments(0 To lSize) As String
        ReDim m_aLocals(0 To lSize) As String
    End If
    m_bHasNames = True
End Sub

'--- with a 0 at the end
Private Sub pvLoadChars()
    ReDim m_aChars(1 To Len(m_sText) + 1) As Integer
    If LenB(m_sText) <> 0 Then
        Call CopyMemory(VarPtr(m_aChars(1)), StrPtr(m_sText), LenB(m_sText))
    End If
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

    pvLoadChars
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
        pvGetBreakSize = 1
        If m_aChars(lPos) = ucsChrReturn And m_aChars(lPos + 1) = ucsChrLineFeed Then
            pvGetBreakSize = 2
        End If
    End If
End Function

Private Sub pvMeasureIndent(uLine As UcsLineType)
    uLine.TextStart = uLine.Start
    uLine.Column = 0
    Do While uLine.TextStart < uLine.Start + uLine.Size
        Select Case m_aChars(uLine.TextStart)
        Case ucsChrSpace
            uLine.Column = uLine.Column + 1
        Case ucsChrTab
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
            If m_bKeepIndent Then
                lColumn = .Column
                If pvStartsWithLabel(m_aLines(lIdx)) Then
                    '--- goes to the start of the line, and the code after it stays
                    lColumn = 0
                    .TextStart = .Start
                End If
            End If
            lEnd = .Start + .Size
            Do While lEnd > .TextStart
                Select Case m_aChars(lEnd - 1)
                Case ucsChrSpace, ucsChrTab
                    lEnd = lEnd - 1
                Case Else
                    Exit Do
                End Select
            Loop
            If lEnd = .TextStart + 1 And lColumn = 0 Then
                If Mid$(m_sText, .TextStart, 1) = "_" Then
                    '--- without the space the line would not continue
                    lColumn = 1
                End If
            End If
            If lEnd > .TextStart Then
                aParts(lIdx) = Space$(lColumn) & pvGetLineText(m_aLines(lIdx), lEnd)
            End If
            aParts(lIdx) = aParts(lIdx) & Mid$(m_sText, .Start + .Size, pvGetBreakSize(.Start + .Size))
        End With
    Next
    pvJoinLines = Join(aParts, vbNullString)
End Function

Private Function pvStartsWithLabel(uLine As UcsLineType) As Boolean
    If uLine.Kind = ucsLinCode And uLine.FirstToken <> 0 Then
        pvStartsWithLabel = (pvIsLineNumber(uLine.FirstToken) Or (m_uTree.Tokens(uLine.FirstToken).Kind = ucsTokName And m_aRoles(uLine.FirstToken) = ucsRolLocal And m_uTree.Tokens(uLine.FirstToken + 1).Kind = ucsTokColon))
    End If
End Function

'--- without the indentation. A comment after the code keeps its column if there is room. A line in #If that is not code stays
'--- as it is
Private Function pvGetLineText(uLine As UcsLineType, ByVal lEnd As Long) As String
    Dim lToken          As Long
    Dim lPos            As Long
    Dim lStart          As Long
    Dim lGap            As Long
    Dim sToken          As String

    lToken = uLine.FirstToken
    lPos = uLine.TextStart
    If lToken <> 0 Then
        '--- what stays as it is from lStart on is copied at once
        lStart = lPos
        Do While m_uTree.Tokens(lToken).Kind > ucsTokEndOfLine And m_uTree.Tokens(lToken).Position < lEnd
            If m_uTree.Tokens(lToken).Kind = ucsTokInvalid Then
                pvGetLineText = Mid$(m_sText, uLine.TextStart, lEnd - uLine.TextStart)
                Exit Function
            End If
            lGap = m_aGaps(lToken)
            If lToken = uLine.FirstToken Then
                lGap = 0
            ElseIf lGap = LNG_GAP_COLUMN Then
                lGap = m_uTree.Tokens(lToken).Position - uLine.TextStart - Len(pvGetLineText) - (lPos - lStart)
                If lGap < 1 Then
                    lGap = 1
                End If
            End If
            If pvCanChange(lToken) Then
                sToken = pvGetTokenText(lToken)
                pvGetLineText = pvGetLineText & Mid$(m_sText, lStart, lPos - lStart) & Space$(lGap) & sToken
                lStart = m_uTree.Tokens(lToken).Position + m_uTree.Tokens(lToken).Size
            ElseIf Not pvIsGap(lPos, m_uTree.Tokens(lToken).Position, lGap) Then
                pvGetLineText = pvGetLineText & Mid$(m_sText, lStart, lPos - lStart) & Space$(lGap)
                lStart = m_uTree.Tokens(lToken).Position
            End If
            lPos = m_uTree.Tokens(lToken).Position + m_uTree.Tokens(lToken).Size
            lToken = lToken + 1
        Loop
        pvGetLineText = pvGetLineText & Mid$(m_sText, lStart, lPos - lStart)
        Do While lPos < lEnd And (m_aChars(lPos) = ucsChrSpace Or m_aChars(lPos) = ucsChrTab)
            lPos = lPos + 1
        Loop
        If lPos < lEnd Then
            If LCase$(Mid$(m_sText, lPos, 4)) = "rem " Then
                Mid$(m_sText, lPos, 3) = "Rem"
            End If
            lGap = lPos - uLine.TextStart - Len(pvGetLineText)
            If lGap < 1 Or Mid$(m_sText, lPos, 1) = "_" Then
                lGap = 1
            End If
            pvGetLineText = pvGetLineText & Space$(lGap)
        End If
    End If
    pvGetLineText = pvGetLineText & Mid$(m_sText, lPos, lEnd - lPos)
    If lToken = 0 And LCase$(Left$(pvGetLineText, 4)) = "rem " Then
        Mid$(pvGetLineText, 1, 3) = "Rem"
    End If
End Function

'--- True if there are as many spaces as there have to be and nothing else
Private Function pvIsGap(ByVal lStart As Long, ByVal lEnd As Long, ByVal lSize As Long) As Boolean
    Dim lIdx            As Long

    If lEnd - lStart = lSize Then
        For lIdx = lStart To lEnd - 1
            If m_aChars(lIdx) <> ucsChrSpace Then
                Exit Function
            End If
        Next
        pvIsGap = True
    End If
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
    ReDim m_aKeepsColumn(1 To m_uTree.TokenCount + 1) As Boolean
    ReDim m_aIsDeclaration(1 To m_uTree.TokenCount + 1) As Boolean
    pvPrepareNames
    m_lNumber = 0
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
    Select Case True
    Case pvIsInside(STR_BLOCK_TYPE), pvIsInside(STR_BLOCK_ENUM)
        If pvGetKeyword(lToken) <> ucsKwdEnd Or m_uTree.Tokens(lToken + 1).Kind <> ucsTokKeyword Or m_uTree.Tokens(lToken + 1).NameId = ucsKwdAs Then
            pvDeclareName lToken, Role:=ucsRolMember
            pvKeepColumns lToken, lEnd
            Exit Sub
        End If
    End Select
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
        pvKeepColumns lToken + 1, lEnd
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
        pvFixWords "Library Project", lToken + 1, lToken + 1
    Case ucsKwdOn
        pvFixWords "Local Error", lToken + 1, lToken + 2
    Case Else
        If lToken > lStart Then
            pvDeclareList lToken, lEnd
            pvKeepColumns lToken, lEnd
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
            m_aRoles(lToken) = ucsRolLetter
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

'--- spaces

Private Sub pvMeasureGaps()
    Dim lToken          As Long
    Dim lLine           As Long
    Dim bStart          As Boolean
    Dim lCallee         As Long
    Dim lUnary          As Long

    ReDim m_aGaps(1 To m_uTree.TokenCount + 1) As Long
    bStart = True
    For lToken = 1 To m_uTree.TokenCount
        If m_uTree.Tokens(lToken).Kind <= ucsTokEndOfLine Then
            bStart = True
        Else
            If m_uTree.Tokens(lToken).Line <> lLine Then
                lLine = m_uTree.Tokens(lToken).Line
                m_aLines(lLine).FirstToken = lToken
            End If
            If bStart Then
                lCallee = pvFindCallee(lToken)
            End If
            If lToken > 1 Then
                m_aGaps(lToken) = pvGetGap(lToken - 1, lToken, lCallee, lUnary)
            End If
            If pvIsSign(lToken) Then
                If bStart Then
                    lUnary = lToken
                ElseIf pvIsBeforeOperand(lToken - 1, lCallee) Then
                    lUnary = lToken
                End If
            End If
            '--- after a number of a line, a colon, Then or Else
            bStart = (bStart And m_uTree.Tokens(lToken).Kind = ucsTokLiteral) Or m_uTree.Tokens(lToken).Kind = ucsTokColon Or ((pvGetKeyword(lToken) = ucsKwdThen Or pvGetKeyword(lToken) = ucsKwdElse) And Not pvIsAfterDot(lToken))
        End If
    Next
End Sub

'--- after a colon and before As in declarations more spaces keep their column
Private Function pvGetGap(ByVal lLeft As Long, ByVal lRight As Long, ByVal lCallee As Long, ByVal lUnary As Long) As Long
    Dim eLeft           As UcsTokenEnum
    Dim eRight          As UcsTokenEnum

    eLeft = m_uTree.Tokens(lLeft).Kind
    eRight = m_uTree.Tokens(lRight).Kind
    pvGetGap = LNG_GAP_SPACE
    If eRight = ucsTokColon Or eRight = ucsTokCloseParen Or eRight = ucsTokAssign Or eLeft = ucsTokAssign Or eLeft = ucsTokOpenParen Then
        pvGetGap = LNG_GAP_NONE
    ElseIf eLeft = ucsTokColon Or pvIsLineNumber(lLeft) Then
        If pvGetSpaces(lRight) > 1 Then
            pvGetGap = LNG_GAP_COLUMN
        End If
    ElseIf eLeft = ucsTokDot Or eLeft = ucsTokBang Or eLeft = ucsTokHash Or lLeft = lUnary Then
        pvGetGap = LNG_GAP_NONE
    ElseIf eLeft = ucsTokFileNumber And m_uTree.Tokens(lLeft).Size = 1 Then
        pvGetGap = LNG_GAP_NONE
    ElseIf eRight = ucsTokDot Or eRight = ucsTokBang Then
        If pvGetSpaces(lRight) = 0 And (pvHasArguments(lLeft) Or Not pvIsBeforeOperand(lLeft, 0)) Then
            pvGetGap = LNG_GAP_NONE
        End If
    ElseIf eRight = ucsTokComma Or eRight = ucsTokSemicolon Then
        If eLeft <> ucsTokComma And eLeft <> ucsTokSemicolon And lLeft <> lCallee Then
            pvGetGap = LNG_GAP_NONE
        End If
    ElseIf pvIsRange(lLeft, lRight, lCallee) Then
        pvGetGap = LNG_GAP_NONE
    ElseIf eRight = ucsTokOpenParen Then
        If lLeft <> lCallee And pvHasArguments(lLeft) And Not pvIsLibraryName(lLeft) Then
            pvGetGap = LNG_GAP_NONE
        End If
    ElseIf m_aKeepsColumn(lRight) Then
        If pvGetSpaces(lRight) > 1 Then
            pvGetGap = LNG_GAP_COLUMN
        End If
    End If
End Function

'--- at the start of a line
Private Function pvIsLineNumber(ByVal lToken As Long) As Boolean
    If m_uTree.Tokens(lToken).Kind = ucsTokLiteral Then
        pvIsLineNumber = True
        If lToken > 1 Then
            pvIsLineNumber = (m_uTree.Tokens(lToken - 1).Kind <= ucsTokEndOfLine)
        End If
    End If
End Function

'--- True around the minus in DefObj A-Z and in Line (0, 0)-(10, 10)
Private Function pvIsRange(ByVal lLeft As Long, ByVal lRight As Long, ByVal lCallee As Long) As Boolean
    If m_uTree.Tokens(lRight).Kind = ucsTokMinus Then
        pvIsRange = (m_aRoles(lLeft) = ucsRolLetter)
        lLeft = lRight
    ElseIf m_uTree.Tokens(lLeft).Kind = ucsTokMinus Then
        pvIsRange = (m_aRoles(lRight) = ucsRolLetter)
    End If
    If m_uTree.Tokens(lLeft).Kind = ucsTokMinus And lCallee <> 0 And Not pvIsRange Then
        Select Case LCase$(GetNameText(m_uTree.Tokens(lCallee).NameId))
        Case "line", "scale"
            pvIsRange = (m_uTree.Tokens(lLeft - 1).Kind = ucsTokCloseParen And (m_uTree.Tokens(lLeft + 1).Kind = ucsTokOpenParen Or LCase$(GetNameText(m_uTree.Tokens(lLeft + 1).NameId)) = "step"))
        End Select
    End If
End Function

'--- a constant after Lib or Alias
Private Function pvIsLibraryName(ByVal lToken As Long) As Boolean
    If lToken > 1 And m_uTree.Tokens(lToken).Kind = ucsTokName Then
        If m_aRoles(lToken - 1) = ucsRolFixed Then
            pvIsLibraryName = (InStr(" lib alias ", " " & LCase$(GetNameText(m_uTree.Tokens(lToken - 1).NameId)) & " ") > 0)
        End If
    End If
End Function

'--- True for one of the numbers in Array(&H0001, &HFF), where the zeros can be bytes. The next number after a comma gets the
'--- same answer, there can be thousands of them
Private Function pvIsArrayItem(ByVal lToken As Long) As Boolean
    Dim lIdx            As Long

    If lToken > 2 And m_lNumber = lToken - 2 Then
        If m_uTree.Tokens(lToken - 1).Kind = ucsTokComma Then
            m_lNumber = lToken
            pvIsArrayItem = m_bArrayItem
            Exit Function
        End If
    End If
    For lIdx = lToken - 1 To 2 Step -1
        Select Case m_uTree.Tokens(lIdx).Kind
        Case ucsTokOpenParen
            pvIsArrayItem = (LCase$(GetNameText(m_uTree.Tokens(lIdx - 1).NameId)) = "array")
            Exit For
        Case ucsTokCloseParen
            lIdx = pvFindOpen(lIdx)
        Case ucsTokEndOfLine, ucsTokEndOfFile, ucsTokColon
            Exit For
        End Select
    Next
    m_lNumber = lToken
    m_bArrayItem = pvIsArrayItem
End Function

Private Function pvFindOpen(ByVal lToken As Long) As Long
    Dim lDepth          As Long

    For lToken = lToken To 1 Step -1
        If m_uTree.Tokens(lToken).Kind = ucsTokCloseParen Then
            lDepth = lDepth + 1
        ElseIf m_uTree.Tokens(lToken).Kind = ucsTokOpenParen Then
            lDepth = lDepth - 1
        End If
        If lDepth = 0 Then
            Exit For
        End If
    Next
    pvFindOpen = lToken
End Function

'--- those that are there now. A tab counts as many
Private Function pvGetSpaces(ByVal lToken As Long) As Long
    Dim lEnd            As Long
    Dim lIdx            As Long

    lEnd = m_uTree.Tokens(lToken - 1).Position + m_uTree.Tokens(lToken - 1).Size
    pvGetSpaces = m_uTree.Tokens(lToken).Position - lEnd
    For lIdx = lEnd To m_uTree.Tokens(lToken).Position - 1
        If m_aChars(lIdx) = ucsChrTab Then
            pvGetSpaces = LNG_INDENT
            Exit For
        End If
    Next
End Function

Private Function pvIsAfterDot(ByVal lToken As Long) As Boolean
    If lToken > 1 Then
        pvIsAfterDot = (m_uTree.Tokens(lToken - 1).Kind = ucsTokDot Or m_uTree.Tokens(lToken - 1).Kind = ucsTokBang)
    End If
End Function

Private Function pvIsSign(ByVal lToken As Long) As Boolean
    pvIsSign = (m_uTree.Tokens(lToken).Kind = ucsTokMinus Or m_uTree.Tokens(lToken).Kind = ucsTokPlus)
End Function

'--- True if a sign after the token belongs to the number behind it
Private Function pvIsBeforeOperand(ByVal lToken As Long, ByVal lCallee As Long) As Boolean
    Select Case m_uTree.Tokens(lToken).Kind
    Case ucsTokName, ucsTokLiteral, ucsTokCloseParen, ucsTokInvalid
        pvIsBeforeOperand = (lToken = lCallee)
    Case ucsTokKeyword
        Select Case m_uTree.Tokens(lToken).NameId
        Case ucsKwdMe, ucsKwdNothing, ucsKwdTrue, ucsKwdFalse, ucsKwdDate
            '--- a value
        Case Else
            pvIsBeforeOperand = Not pvIsAfterDot(lToken)
        End Select
    Case Else
        pvIsBeforeOperand = True
    End Select
End Function

'--- True if a parenthesis after the token has its arguments, bounds or parameters
Private Function pvHasArguments(ByVal lToken As Long) As Boolean
    Select Case m_uTree.Tokens(lToken).Kind
    Case ucsTokName, ucsTokCloseParen
        pvHasArguments = True
    Case ucsTokKeyword
        Select Case m_uTree.Tokens(lToken).NameId
        Case ucsKwdMe
            pvHasArguments = True
        Case ucsKwdStep
            '--- not in a loop
            pvHasArguments = (m_uTree.Tokens(lToken - 1).Kind = ucsTokMinus)
        Case Else
            pvHasArguments = pvIsAfterDot(lToken) Or GetKeywordType(m_uTree.Tokens(lToken).NameId) <> ucsTypNone
        End Select
        If lToken > 1 And Not pvHasArguments Then
            Select Case pvGetKeyword(lToken - 1)
            Case ucsKwdSub, ucsKwdFunction, ucsKwdEvent, ucsKwdLet, ucsKwdSet
                '--- a procedure with the name of a keyword
                pvHasArguments = True
            Case Else
                pvHasArguments = (pvGetKeyword(IIf(lToken > 2, lToken - 2, 1)) = ucsKwdProperty)
            End Select
        End If
    End Select
End Function

'--- the last token of the procedure in a statement such as Name.Member Argument, 0 if it is something else. The
'--- parentheses in Name (Argument) belong to the argument
Private Function pvFindCallee(ByVal lToken As Long) As Long
    Dim lNext           As Long

    If m_aRoles(lToken) = ucsRolMember Then
        '--- of a Type or Enum
        Exit Function
    ElseIf m_uTree.Tokens(lToken).Kind = ucsTokDot Then
        lToken = lToken + 1
    ElseIf m_uTree.Tokens(lToken).Kind <> ucsTokName And pvGetKeyword(lToken) <> ucsKwdMe Then
        Exit Function
    End If
    Do
        lNext = lToken + 1
        Do While m_uTree.Tokens(lNext).Kind = ucsTokOpenParen
            lNext = pvFindClose(lNext) + 1
        Loop
        Select Case m_uTree.Tokens(lNext).Kind
        Case ucsTokEqual
            Exit Function
        Case ucsTokDot, ucsTokBang
            If pvGetSpaces(lNext) > 0 Or m_uTree.Tokens(lNext + 1).Kind <= ucsTokEndOfLine Then
                Exit Do
            End If
            lToken = lNext + 1
        Case Else
            Exit Do
        End Select
    Loop
    pvFindCallee = lToken
End Function

'--- the last token of the statement if it is not there
Private Function pvFindClose(ByVal lToken As Long) As Long
    Dim lDepth          As Long

    Do
        If m_uTree.Tokens(lToken).Kind = ucsTokOpenParen Then
            lDepth = lDepth + 1
        ElseIf m_uTree.Tokens(lToken).Kind = ucsTokCloseParen Then
            lDepth = lDepth - 1
        End If
        If lDepth = 0 Or m_uTree.Tokens(lToken + 1).Kind <= ucsTokEndOfLine Then
            Exit Do
        End If
        lToken = lToken + 1
    Loop
    pvFindClose = lToken
End Function

'--- numbers

'--- False for a token that pvGetTokenText returns as it is: names, texts, and decimal numbers without zeros in front
Private Function pvCanChange(ByVal lToken As Long) As Boolean
    Dim lIdx            As Long

    With m_uTree.Tokens(lToken)
        Select Case .Kind
        Case ucsTokLessEqual, ucsTokGreaterEqual, ucsTokNotEqual
            pvCanChange = True
        Case ucsTokLiteral
            If m_aChars(.Position) = ucsChrQuote Then
                Exit Function
            End If
            pvCanChange = (.Size > 9 Or (m_aChars(.Position) = ucsChr0 And .Size > 1))
            For lIdx = .Position To .Position + .Size - 1
                If m_aChars(lIdx) < ucsChr0 Or m_aChars(lIdx) > ucsChr9 Then
                    pvCanChange = True
                    Exit For
                End If
            Next
        End Select
    End With
End Function

Private Function pvGetTokenText(ByVal lToken As Long) As String
    Dim sNumber         As String
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics

    With m_uTree.Tokens(lToken)
        pvGetTokenText = Mid$(m_sText, .Position, .Size)
        If .Kind = ucsTokLessEqual Then
            pvGetTokenText = "<="
        ElseIf .Kind = ucsTokGreaterEqual Then
            pvGetTokenText = ">="
        ElseIf .Kind = ucsTokNotEqual Then
            pvGetTokenText = "<>"
        ElseIf .Kind = ucsTokLiteral And pvGetTokenText Like "[0-9.&#]*" Then
            If Left$(pvGetTokenText, 1) = "#" Then
                sNumber = pvFormatDate(.Value)
            Else
                sNumber = pvFormatNumber(pvGetTokenText, pvIsArrayItem(lToken))
            End If
            If sNumber <> pvGetTokenText Then
                '--- only if it stays the same number with the same type
                ScanSource sNumber, uTree, uDiags
                If uTree.TokenCount > 0 And uDiags.Count = 0 Then
                    If uTree.Tokens(1).Kind = ucsTokLiteral And uTree.Tokens(1).Size = Len(sNumber) And uTree.Tokens(1).DataType = .DataType Then
                        If uTree.Tokens(1).Value = .Value Then
                            pvGetTokenText = sNumber
                        End If
                    End If
                End If
            End If
        End If
    End With
End Function

'--- as in the USA, with the whole year and with seconds
Private Function pvFormatDate(vValue As Variant) As String
    Dim dValue          As Date

    dValue = vValue
    If Int(CDbl(dValue)) <> 0 Then
        pvFormatDate = Month(dValue) & "/" & Day(dValue) & "/" & Year(dValue)
    End If
    If CDbl(dValue) <> Int(CDbl(dValue)) Or LenB(pvFormatDate) = 0 Then
        If LenB(pvFormatDate) <> 0 Then
            pvFormatDate = pvFormatDate & " "
        End If
        pvFormatDate = pvFormatDate & (Hour(dValue) + 11) Mod 12 + 1 & ":" & Right$("0" & Minute(dValue), 2) & ":" & Right$("0" & Second(dValue), 2) & IIf(Hour(dValue) < 12, " AM", " PM")
    End If
    pvFormatDate = "#" & pvFormatDate & "#"
End Function

'--- such as 0.5 for .50, 1# for 1.0 and &HF for &h0f
Private Function pvFormatNumber(sText As String, ByVal bKeepZeros As Boolean) As String
    Dim sDigits         As String
    Dim sSuffix         As String

    sDigits = UCase$(sText)
    If Right$(sDigits, 1) Like "[%&!#@^]" And Len(sDigits) > 1 Then
        sSuffix = Right$(sDigits, 1)
        sDigits = Left$(sDigits, Len(sDigits) - 1)
    End If
    If Left$(sDigits, 1) = "&" Then
        Do While Mid$(sDigits, 3, 1) = "0" And Len(sDigits) > 3 And Not bKeepZeros
            sDigits = Left$(sDigits, 2) & Mid$(sDigits, 4)
        Loop
        pvFormatNumber = sDigits & sSuffix
        Exit Function
    End If
    If InStr(sDigits, "E") > 0 Then
        If Len(sDigits) > LNG_MAX_DIGITS Then
            pvFormatNumber = sDigits & sSuffix
            Exit Function
        End If
        sDigits = Trim$(Str$(Val(sDigits)))
        If InStr(sDigits, "E") > 0 Then
            pvFormatNumber = sDigits & sSuffix
            Exit Function
        ElseIf LenB(sSuffix) = 0 Then
            sSuffix = "#"
        End If
    ElseIf InStr(sDigits, ".") > 0 Then
        Do While Right$(sDigits, 1) = "0"
            sDigits = Left$(sDigits, Len(sDigits) - 1)
        Loop
        If Right$(sDigits, 1) = "." Then
            sDigits = Left$(sDigits, Len(sDigits) - 1)
            If LenB(sSuffix) = 0 Then
                sSuffix = "#"
            End If
        End If
    ElseIf LenB(sSuffix) = 0 And Len(sDigits) > 9 And Len(sDigits) <= LNG_MAX_DIGITS Then
        If Val(sDigits) > 2147483647# Then
            sSuffix = "#"
        End If
    End If
    Do While Left$(sDigits, 1) = "0" And Len(sDigits) > 1
        sDigits = Mid$(sDigits, 2)
    Loop
    If Left$(sDigits, 1) = "." Or LenB(sDigits) = 0 Then
        sDigits = "0" & sDigits
    End If
    If sSuffix = "%" Or (sSuffix = "#" And InStr(sDigits, ".") > 0) Then
        sSuffix = vbNullString
    End If
    pvFormatNumber = sDigits & sSuffix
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
        m_aIsDeclaration(lToken) = True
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

'--- the types of variables are often written under each other
Private Sub pvKeepColumns(ByVal lToken As Long, ByVal lEnd As Long)
    Dim lDepth          As Long

    For lToken = lToken To lEnd - 1
        Select Case m_uTree.Tokens(lToken).Kind
        Case ucsTokOpenParen
            lDepth = lDepth + 1
        Case ucsTokCloseParen
            lDepth = lDepth - 1
        Case ucsTokKeyword
            If m_uTree.Tokens(lToken).NameId = ucsKwdAs And lDepth = 0 Then
                m_aKeepsColumn(lToken) = True
            End If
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
        m_aIsDeclaration(lToken) = True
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

Private Sub pvClearLocals(uScope As UcsScopeType)
    Dim lToken          As Long

    For lToken = uScope.First To uScope.Last
        m_aLocals(m_uTree.Tokens(lToken).NameId) = vbNullString
    Next
End Sub

Private Sub pvLoadLocals(uScope As UcsScopeType)
    Dim lToken          As Long
    Dim lName           As Long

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

    For lToken = 1 To m_uTree.TokenCount
        If lScope < m_lScopes Then
            If lToken = m_aScopes(lScope + 1).First Then
                If lScope > 0 Then
                    pvClearLocals m_aScopes(lScope)
                End If
                lScope = lScope + 1
                pvLoadLocals m_aScopes(lScope)
            End If
        End If
        If lScope > 0 Then
            If lToken = m_aScopes(lScope).Last Then
                pvClearLocals m_aScopes(lScope)
            End If
        End If
        lName = m_uTree.Tokens(lToken).NameId
        If m_uTree.Tokens(lToken).Kind = ucsTokLiteral Then
            pvFixNumber lToken
        ElseIf lName <> 0 And m_aRoles(lToken) <> ucsRolFixed And m_aRoles(lToken) <> ucsRolLetter Then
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

    If m_bHasKnown Then
        Exit Sub
    End If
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
    m_bHasKnown = True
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
