Attribute VB_Name = "mdLanguage"
'=========================================================================
'
' VeryBasic
'
' What an editor wants to know about a source text
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

'--- what is asked while a program is compiled: the names that fit at a place, or what a name there means and where
'--- else it is used. With ucsQryNotes the answers about all names are kept for later, see AskNotes. With ucsQryCases how
'--- the names on some lines are written where they are declared
Public Enum UcsQueryEnum
    ucsQryNone = 0
    ucsQryNames
    ucsQryTypes
    ucsQryEvents
    ucsQryUse
    ucsQryUses
    ucsQryNotes
    ucsQryCases
End Enum

'--- Level is 1 for the members of a class
Public Type UcsOutlineItem
    Level               As Long
    Kind                As String
    Name                As String
    Line                As Long
    EndLine             As Long
End Type

Public Type UcsNameItem
    Kind                As String
    Name                As String
End Type

Public Type UcsPlace
    File                As String
    Line                As Long
    Column              As Long
    Size                As Long
    IsFresh             As Boolean
End Type

'--- Name is how a library writes it. Otherwise the declaration is in this file of the program and on this line
Public Type UcsCaseType
    Line                As Long
    Column              As Long
    Name                As String
    Unit                As Long
    UnitLine            As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_QUERY                 As String = "VeryBasicQuery"
Private Const STR_PRINT                 As String = "Debug.Print "
Private Const STR_ARRAY_MEMBERS         As String = "Count Item LBound UBound"
Private Const STR_COLLECTION_MEMBERS    As String = "Add Count Item Remove"
Private Const LNG_MAX_BASES             As Long = 5

'--- query
Public g_eQuery                     As UcsQueryEnum
Public g_lQueryName                 As Long
'--- question
Private m_sFile                     As String
Private m_lLine                     As Long
Private m_lColumn                   As Long
Private m_bHasFile                  As Boolean
'--- list of names
Private m_aNames()                  As UcsNameItem
Private m_lNames                    As Long
Private m_aSeen()                   As Boolean
Private m_bListed                   As Boolean
Private m_bMembers                  As Boolean
'--- meaning of names
Private m_aKeys()                   As Long
Private m_aParts()                  As UcsNamePart
Private m_lParts                    As Long
Private m_aNotes()                  As UcsNoteType
Private m_lNotes                    As Long
'--- procedure compiled again
Private m_lTokens                   As Long
Private m_lProgramNotes             As Long
Private m_lFresh                    As Long
Private m_lSkipped                  As Long
'--- answer
Private m_aPlaces()                 As UcsPlace
Private m_lPlaces                   As Long
Private m_aCases()                  As UcsCaseType
Private m_lCases                    As Long
Private m_sText                     As String
Private m_sLibraryText              As String
Private m_sPlaceType                As String
Private m_sPlaceMember              As String

'--- a part of the name of an event handler, which is the name of a variable or of an event
Private Type UcsNamePart
    Token               As Long
    Offset              As Long
    Size                As Long
    Key                 As Long
End Type

'--- the description of a name without a declaration in the source
Private Type UcsNoteType
    Token               As Long
    Text                As String
    PlaceType           As String
    PlaceMember         As String
End Type

'=========================================================================
' Functions
'=========================================================================

'--- classes, procedures, types and enums in the order of the text
Public Sub ListOutline(sText As String, aItems() As UcsOutlineItem, lCount As Long)
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics

    ParseSource sText, uTree, uDiags
    lCount = 0
    ReDim aItems(1 To 64) As UcsOutlineItem
    pvAddOutline uTree, uTree.Root, 0, aItems, lCount
End Sub

Private Sub pvAddOutline(uTree As UcsSyntaxTree, ByVal lParent As Long, ByVal lLevel As Long, aItems() As UcsOutlineItem, lCount As Long)
    Dim lNode           As Long
    Dim sKind           As String

    lNode = uTree.Nodes(lParent).FirstChild
    Do While lNode <> 0
        sKind = vbNullString
        '--- statements outside of procedures are in one without a name
        If uTree.Nodes(lNode).NameId <> 0 Then
            sKind = pvGetOutlineKind(uTree, lNode)
        End If
        If LenB(sKind) <> 0 Then
            lCount = lCount + 1
            If lCount > UBound(aItems) Then
                ReDim Preserve aItems(1 To 2 * lCount) As UcsOutlineItem
            End If
            aItems(lCount).Level = lLevel
            aItems(lCount).Kind = sKind
            aItems(lCount).Name = GetNameText(uTree.Nodes(lNode).NameId)
            aItems(lCount).Line = uTree.Tokens(uTree.Nodes(lNode).Token).Line
            aItems(lCount).EndLine = uTree.Tokens(uTree.Nodes(lNode).EndToken).Line
            If uTree.Nodes(lNode).Kind = ucsNodClass Then
                pvAddOutline uTree, lNode, lLevel + 1, aItems, lCount
            End If
        End If
        lNode = uTree.Nodes(lNode).NextNode
    Loop
End Sub

Private Function pvGetOutlineKind(uTree As UcsSyntaxTree, ByVal lNode As Long) As String
    With uTree.Nodes(lNode)
        Select Case .Kind
        Case ucsNodClass
            pvGetOutlineKind = "class"
        Case ucsNodType
            pvGetOutlineKind = "type"
        Case ucsNodEnum
            pvGetOutlineKind = "enum"
        Case ucsNodProcedure
            If (.Flags And ucsFlgGet) <> 0 Then
                pvGetOutlineKind = "get"
            ElseIf (.Flags And ucsFlgLet) <> 0 Then
                pvGetOutlineKind = "let"
            ElseIf (.Flags And ucsFlgSet) <> 0 Then
                pvGetOutlineKind = "set"
            Else
                pvGetOutlineKind = "procedure"
            End If
        End Select
    End With
End Function

'--- the text before the query

'--- gives the kind of names that fit where the cursor is and the text to compile for them, where the statement has only
'--- the expression before the cursor. Start is the column of the word that is not finished
Public Function PrepareNames(sText As String, ByVal lLine As Long, ByVal lColumn As Long, sPrepared As String, lStart As Long) As UcsQueryEnum
    Dim aLines()        As String
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim sHead           As String
    Dim uTree           As UcsSyntaxTree
    Dim lPath           As Long
    Dim lName           As Long

    sPrepared = sText
    m_bMembers = False
    If Not pvGetHead(sText, lLine, lColumn, aLines, lFirst, lLast, sHead) Then
        Exit Function
    End If
    lStart = lColumn - Len(sHead)
    Do While IsNameChar(Right$(sHead, 1))
        sHead = Left$(sHead, Len(sHead) - 1)
    Loop
    lStart = lStart + Len(sHead)
    If Mid$(aLines(lLine - 1), lStart, 1) Like "#" Then
        Exit Function
    End If
    sHead = sHead & STR_QUERY
    pvScanHead sHead, uTree
    lName = uTree.TokenCount
    If lName = 0 Then
        Exit Function
    ElseIf GetNameText(uTree.Tokens(lName).NameId) <> STR_QUERY Then
        '--- in a comment or in a string
        Exit Function
    End If
    lPath = pvFindPathStart(uTree, lName)
    m_bMembers = (lPath < lName)
    PrepareNames = pvGetNamesKind(uTree, lPath)
    If PrepareNames = ucsQryNames Then
        sPrepared = pvReplaceStatement(aLines, lFirst, lLast, pvGetBefore(uTree, sHead, lPath) & STR_PRINT & Mid$(sHead, uTree.Tokens(lPath).Position))
    End If
End Function

'--- the procedure whose arguments are being written at the cursor. The new text has only its name, at lName. lArgument
'--- is the number of the argument, from 0
Public Function PrepareCall(sText As String, ByVal lLine As Long, ByVal lColumn As Long, sPrepared As String, lName As Long, lArgument As Long) As Boolean
    Dim aLines()        As String
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim sHead           As String
    Dim uTree           As UcsSyntaxTree
    Dim lCallee         As Long
    Dim lPath           As Long
    Dim sPath           As String

    If Not pvGetHead(sText, lLine, lColumn, aLines, lFirst, lLast, sHead) Then
        Exit Function
    End If
    pvScanHead sHead, uTree
    lCallee = pvFindCallee(uTree, lArgument)
    If lCallee = 0 Then
        Exit Function
    End If
    lPath = pvFindPathStart(uTree, lCallee)
    sPath = STR_PRINT
    If lPath > 1 Then
        If pvIsWord(uTree, lPath - 1, ucsKwdRaiseEvent) Then
            sPath = "RaiseEvent "
        ElseIf pvIsDeclaring(uTree, lPath - 1) Then
            Exit Function
        End If
    End If
    sPath = pvJoinLines(pvGetBefore(uTree, sHead, lPath) & sPath & Mid$(sHead, uTree.Tokens(lPath).Position, uTree.Tokens(lCallee).Position - uTree.Tokens(lPath).Position))
    lName = Len(sPath) + 1
    sPrepared = pvReplaceStatement(aLines, lFirst, lLast, sPath & Mid$(sHead, uTree.Tokens(lCallee).Position, uTree.Tokens(lCallee).Size))
    PrepareCall = True
End Function

'--- the statements before this one on the same line, such as With, whose object can be needed
Private Function pvGetBefore(uTree As UcsSyntaxTree, sHead As String, ByVal lPath As Long) As String
    Dim lIdx            As Long

    For lIdx = lPath - 1 To 1 Step -1
        If uTree.Tokens(lIdx).Kind = ucsTokColon Then
            pvGetBefore = Left$(sHead, uTree.Tokens(lIdx).Position) & " "
            Exit For
        End If
    Next
End Function

'--- the statement up to the cursor and the lines it is on, from 0
Private Function pvGetHead(sText As String, ByVal lLine As Long, ByVal lColumn As Long, aLines() As String, lFirst As Long, lLast As Long, sHead As String) As Boolean
    Dim lIdx            As Long

    aLines = Split(Replace(sText, vbCrLf, vbLf), vbLf)
    If lLine < 1 Or lLine > UBound(aLines) + 1 Or lColumn < 1 Then
        Exit Function
    End If
    lFirst = lLine - 1
    Do While lFirst > 0
        If Not pvIsContinued(aLines(lFirst - 1)) Then
            Exit Do
        End If
        lFirst = lFirst - 1
    Loop
    lLast = lLine - 1
    Do While lLast < UBound(aLines)
        If Not pvIsContinued(aLines(lLast)) Then
            Exit Do
        End If
        lLast = lLast + 1
    Loop
    For lIdx = lFirst To lLine - 2
        sHead = sHead & aLines(lIdx) & vbCrLf
    Next
    sHead = sHead & Left$(aLines(lLine - 1), lColumn - 1)
    pvGetHead = True
End Function

Private Function pvIsContinued(sLine As String) As Boolean
    pvIsContinued = (Right$(RTrim$(sLine), 2) = " _")
End Function

Public Function IsNameChar(sChar As String) As Boolean
    If LenB(sChar) <> 0 Then
        IsNameChar = (sChar Like "[A-Za-z0-9_]") Or AscW(sChar) > ucsChrDelete Or AscW(sChar) < 0
    End If
End Function

'--- without the end of the file
Private Sub pvScanHead(sHead As String, uTree As UcsSyntaxTree)
    Dim uDiags          As UcsDiagnostics

    ScanSource sHead, uTree, uDiags
    Do While uTree.TokenCount > 0
        If uTree.Tokens(uTree.TokenCount).Kind > ucsTokEndOfLine Then
            Exit Do
        End If
        uTree.TokenCount = uTree.TokenCount - 1
    Loop
End Sub

'--- the lines keep their numbers
Private Function pvReplaceStatement(aLines() As String, ByVal lFirst As Long, ByVal lLast As Long, sStatement As String) As String
    Dim lIdx            As Long

    aLines(lFirst) = pvJoinLines(sStatement)
    For lIdx = lFirst + 1 To lLast
        aLines(lIdx) = vbNullString
    Next
    pvReplaceStatement = Join(aLines, vbCrLf)
End Function

Private Function pvJoinLines(sText As String) As String
    Dim aLines()        As String
    Dim lIdx            As Long

    aLines = Split(Replace(sText, vbCrLf, vbLf), vbLf)
    For lIdx = 0 To UBound(aLines) - 1
        aLines(lIdx) = RTrim$(aLines(lIdx))
        If Right$(aLines(lIdx), 2) = " _" Then
            aLines(lIdx) = Left$(aLines(lIdx), Len(aLines(lIdx)) - 1)
        End If
        aLines(lIdx + 1) = LTrim$(aLines(lIdx + 1))
    Next
    pvJoinLines = Join(aLines, vbNullString)
End Function

'--- the first token of the names, dots and arguments that end with this name
Private Function pvFindPathStart(uTree As UcsSyntaxTree, ByVal lName As Long) As Long
    Dim lDepth          As Long

    pvFindPathStart = lName
    Do While pvFindPathStart > 1
        '--- here it is always a name
        If Not pvIsDot(uTree, pvFindPathStart - 1) Then
            Exit Do
        End If
        pvFindPathStart = pvFindPathStart - 1
        If pvFindPathStart = 1 Then
            Exit Do
        ElseIf Not pvIsAttached(uTree, pvFindPathStart) Then
            '--- the dot after With
            Exit Do
        End If
        pvFindPathStart = pvFindPathStart - 1
        Do While uTree.Tokens(pvFindPathStart).Kind = ucsTokCloseParen
            lDepth = 0
            Do
                If uTree.Tokens(pvFindPathStart).Kind = ucsTokCloseParen Then
                    lDepth = lDepth + 1
                ElseIf uTree.Tokens(pvFindPathStart).Kind = ucsTokOpenParen Then
                    lDepth = lDepth - 1
                End If
                pvFindPathStart = pvFindPathStart - 1
            Loop Until lDepth = 0 Or pvFindPathStart = 0
            If pvFindPathStart = 0 Then
                pvFindPathStart = 1
                Exit Function
            ElseIf Not pvIsNameToken(uTree, pvFindPathStart) And uTree.Tokens(pvFindPathStart).Kind <> ucsTokCloseParen Then
                '--- an expression in parentheses
                pvFindPathStart = pvFindPathStart + 1
                Exit Function
            End If
        Loop
    Loop
End Function

Private Function pvIsDot(uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    pvIsDot = (uTree.Tokens(lToken).Kind = ucsTokDot Or uTree.Tokens(lToken).Kind = ucsTokBang)
End Function

Private Function pvIsAttached(uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    pvIsAttached = (uTree.Tokens(lToken - 1).Position + uTree.Tokens(lToken - 1).Size = uTree.Tokens(lToken).Position)
End Function

Private Function pvIsNameToken(uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    pvIsNameToken = (uTree.Tokens(lToken).Kind = ucsTokName Or uTree.Tokens(lToken).Kind = ucsTokKeyword)
End Function

Private Function pvIsWord(uTree As UcsSyntaxTree, ByVal lToken As Long, ByVal eKeyword As UcsKeywordEnum) As Boolean
    If uTree.Tokens(lToken).Kind = ucsTokKeyword Then
        pvIsWord = (uTree.Tokens(lToken).NameId = eKeyword)
    End If
End Function

'--- lPath is the first token of the expression where the cursor is
Private Function pvGetNamesKind(uTree As UcsSyntaxTree, ByVal lPath As Long) As UcsQueryEnum
    Dim lIdx            As Long

    pvGetNamesKind = ucsQryNames
    If lPath = 1 Then
        Exit Function
    ElseIf uTree.Tokens(lPath - 1).Kind = ucsTokName Then
        '--- As Property Get, or two names one after the other
        If pvIsDeclaring(uTree, lPath - 1) Then
            pvGetNamesKind = ucsQryNone
        End If
    ElseIf uTree.Tokens(lPath - 1).Kind = ucsTokKeyword Then
        Select Case uTree.Tokens(lPath - 1).NameId
        Case ucsKwdAs, ucsKwdNew, ucsKwdImplements
            pvGetNamesKind = ucsQryTypes
        Case ucsKwdRaiseEvent
            pvGetNamesKind = ucsQryEvents
        Case ucsKwdIs
            For lIdx = 1 To lPath - 2
                If pvIsWord(uTree, lIdx, ucsKwdTypeOf) Then
                    pvGetNamesKind = ucsQryTypes
                End If
            Next
        Case ucsKwdLet, ucsKwdSet
            If lPath > 2 Then
                If pvIsWord(uTree, lPath - 2, ucsKwdProperty) Then
                    pvGetNamesKind = ucsQryNone
                End If
            End If
        Case ucsKwdDim, ucsKwdConst, ucsKwdSub, ucsKwdFunction, ucsKwdType, ucsKwdEnum, ucsKwdClass, ucsKwdEvent, ucsKwdWithEvents, ucsKwdOption, ucsKwdImport
            If lPath > 2 Then
                Select Case True
                Case pvIsWord(uTree, lPath - 2, ucsKwdEnd), pvIsWord(uTree, lPath - 2, ucsKwdExit)
                    Exit Function
                End Select
            End If
            pvGetNamesKind = ucsQryNone
        End Select
    End If
End Function

'--- True if the token is among the words at the start of a declaration
Private Function pvIsDeclaring(uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    Do While lToken > 0
        If uTree.Tokens(lToken).Kind <= ucsTokColon Then
            Exit Do
        ElseIf Not pvIsNameToken(uTree, lToken) Then
            Exit Function
        End If
        Select Case uTree.Tokens(lToken).NameId
        Case ucsKwdDim, ucsKwdConst, ucsKwdSub, ucsKwdFunction, ucsKwdProperty, ucsKwdEvent, ucsKwdDeclare, ucsKwdReDim, ucsKwdPrivate, ucsKwdPublic, ucsKwdStatic, ucsKwdFriend
            pvIsDeclaring = True
            Exit Do
        End Select
        lToken = lToken - 1
    Loop
End Function

'--- the last name before the parenthesis that is still open, or before the arguments of a statement
Private Function pvFindCallee(uTree As UcsSyntaxTree, lArgument As Long) As Long
    Dim lIdx            As Long
    Dim lDepth          As Long

    lArgument = 0
    For lIdx = uTree.TokenCount To 1 Step -1
        Select Case uTree.Tokens(lIdx).Kind
        Case ucsTokCloseParen
            lDepth = lDepth + 1
        Case ucsTokComma
            If lDepth = 0 Then
                lArgument = lArgument + 1
            End If
        Case ucsTokOpenParen
            If lDepth > 0 Then
                lDepth = lDepth - 1
            Else
                If lIdx > 1 Then
                    If uTree.Tokens(lIdx - 1).Kind = ucsTokName Then
                        pvFindCallee = lIdx - 1
                    ElseIf uTree.Tokens(lIdx - 1).Kind = ucsTokKeyword And lIdx > 2 Then
                        If pvIsDot(uTree, lIdx - 2) Then
                            pvFindCallee = lIdx - 1
                        End If
                    End If
                End If
                If pvFindCallee <> 0 Then
                    Exit Function
                End If
                '--- the commas were in an expression, for example Array of Print
                lArgument = 0
            End If
        Case ucsTokColon
            Exit For
        Case ucsTokKeyword
            If uTree.Tokens(lIdx).NameId = ucsKwdThen Or uTree.Tokens(lIdx).NameId = ucsKwdElse Then
                Exit For
            End If
        End Select
    Next
    pvFindCallee = pvFindStatementCallee(uTree, lIdx + 1)
End Function

'--- as in Name Argument, Argument. 0 if the statement is something else
Private Function pvFindStatementCallee(uTree As UcsSyntaxTree, ByVal lFirst As Long) As Long
    Dim lIdx            As Long
    Dim lDepth          As Long

    lIdx = lFirst
    If lIdx > uTree.TokenCount Then
        Exit Function
    ElseIf pvIsDot(uTree, lIdx) Then
        lIdx = lIdx + 1
    ElseIf uTree.Tokens(lIdx).Kind <> ucsTokName And Not pvIsWord(uTree, lIdx, ucsKwdMe) Then
        Exit Function
    End If
    Do While lIdx < uTree.TokenCount
        If uTree.Tokens(lIdx + 1).Kind = ucsTokOpenParen And (pvIsAttached(uTree, lIdx + 1) Or lDepth > 0) Then
            lDepth = lDepth + 1
        ElseIf uTree.Tokens(lIdx + 1).Kind = ucsTokCloseParen Then
            lDepth = lDepth - 1
        ElseIf lDepth = 0 And pvIsDot(uTree, lIdx + 1) And pvIsAttached(uTree, lIdx + 1) Then
            '--- the name behind it is next
        ElseIf lDepth = 0 And pvIsNameToken(uTree, lIdx + 1) And pvIsDot(uTree, lIdx) Then
            '--- a member
        ElseIf lDepth = 0 Then
            Exit Do
        End If
        lIdx = lIdx + 1
    Loop
    If lDepth <> 0 Or Not pvIsNameToken(uTree, lIdx) Then
        Exit Function
    ElseIf lIdx < uTree.TokenCount Then
        If uTree.Tokens(lIdx + 1).Kind = ucsTokEqual Then
            Exit Function
        End If
    End If
    pvFindStatementCallee = lIdx
End Function

'--- the query while the program is compiled

Public Sub StartQuery(ByVal eQuery As UcsQueryEnum, sFile As String, ByVal lLine As Long, ByVal lColumn As Long)
    m_lFresh = 0
    m_lProgramNotes = m_lNotes
    g_eQuery = eQuery
    g_lQueryName = InternName(STR_QUERY)
    m_sFile = GetFullPath(sFile)
    m_lLine = lLine
    m_lColumn = lColumn
    m_bHasFile = False
    m_bListed = False
    m_lNames = 0
    ReDim m_aNames(1 To 256) As UcsNameItem
    ReDim m_aSeen(0 To GetNameCount() + 256) As Boolean
    m_lPlaces = 0
    ReDim m_aPlaces(1 To 16) As UcsPlace
    m_sText = vbNullString
    m_sLibraryText = vbNullString
    m_sPlaceType = vbNullString
    m_sPlaceMember = vbNullString
End Sub

Public Sub EndQuery()
    g_eQuery = ucsQryNone
    Erase m_aSeen
    Erase m_aKeys
    Erase m_aParts
    Erase m_aNotes
End Sub

'--- asks about a name of the program that was compiled with ucsQryNotes and is still there
Public Sub AskNotes(ByVal eQuery As UcsQueryEnum, sFile As String, ByVal lLine As Long, ByVal lColumn As Long, aTexts() As String)
    StartQuery eQuery, sFile, lLine, lColumn
    FinishQuery aTexts
    g_eQuery = ucsQryNone
End Sub

'--- False if the file is not a part of the program
Public Function HasQueryFile() As Boolean
    HasQueryFile = m_bHasFile
End Function

Public Sub GetQueryNames(aNames() As UcsNameItem, lCount As Long)
    aNames = m_aNames
    lCount = m_lNames
End Sub

'--- the place of the declaration comes first
Public Sub GetQueryPlaces(aPlaces() As UcsPlace, lCount As Long, sText As String)
    aPlaces = m_aPlaces
    lCount = m_lPlaces
    sText = m_sText
End Sub

'--- the type of a type library, with the name of the library, and its member. Empty when the name comes from somewhere else
Public Sub GetQueryLibraryPlace(sType As String, sMember As String)
    sType = m_sPlaceType
    sMember = m_sPlaceMember
End Sub

'--- when the files are loaded
Public Sub InitQuery()
    ReDim m_aSeen(0 To GetNameCount() + 256) As Boolean
    m_lTokens = g_uTree.TokenCount
    ReDim m_aKeys(0 To m_lTokens) As Long
    m_lParts = 0
    ReDim m_aParts(1 To 16) As UcsNamePart
    m_lNotes = 0
    ReDim m_aNotes(1 To 16) As UcsNoteType
End Sub

'--- the kept program has this variable from now on, after all of its other tokens
Public Sub KeepVariable(ByVal lNode As Long)
    Dim lIdx            As Long

    If m_lTokens > 0 Then
        ReDim Preserve m_aKeys(0 To g_uTree.TokenCount) As Long
        For lIdx = m_lTokens + 1 To g_uTree.TokenCount
            m_aKeys(lIdx) = 0
        Next
        m_lTokens = g_uTree.TokenCount
        m_aKeys(g_uTree.Nodes(lNode).Token) = pvGetKey(g_uTree.Nodes(lNode).Symbol)
    End If
End Sub

'--- after a procedure was added to a program that is kept, as a file of its own. Skipped is GetProcedureText's
Public Sub ExtendQuery(ByVal lUnit As Long, ByVal lSkipped As Long)
    Dim lIdx            As Long

    m_lFresh = lUnit
    m_lSkipped = lSkipped
    If g_eQuery >= ucsQryUse Then
        If g_uTree.TokenCount > UBound(m_aKeys) Then
            ReDim Preserve m_aKeys(0 To (3 * g_uTree.TokenCount) \ 2) As Long
        End If
        For lIdx = m_lTokens + 1 To g_uTree.TokenCount
            m_aKeys(lIdx) = 0
        Next
    End If
End Sub

'--- the code of the other procedures has nothing for the answer
Public Function NeedsProcedure(ByVal lNode As Long) As Boolean
    If g_eQuery = ucsQryNone Or g_eQuery >= ucsQryUses Or g_uTree.Nodes(lNode).NameId = 0 Then
        NeedsProcedure = True
    ElseIf m_lLine >= g_uTree.Tokens(g_uTree.Nodes(lNode).Token).Line And m_lLine <= g_uTree.Tokens(g_uTree.Nodes(lNode).EndToken).Line Then
        NeedsProcedure = pvIsQueryUnit(g_lUnit)
    End If
End Function

Private Function pvIsQueryUnit(ByVal lUnit As Long) As Boolean
    pvIsQueryUnit = (StrComp(GetFullPath(g_aUnits(lUnit).FileName), m_sFile, vbTextCompare) = 0)
End Function

'--- the names are found while the symbols are still there. The texts are those of the files
Public Sub FinishQuery(aTexts() As String)
    Dim lUnit           As Long

    For lUnit = 1 To g_lUnits
        If pvIsQueryUnit(lUnit) Then
            m_bHasFile = True
            Exit For
        End If
    Next
    If m_bHasFile Then
        FinishQueryAt lUnit, pvFindClassAt(lUnit), aTexts
    End If
End Sub

'--- as if the place was in this file and class
Public Sub FinishQueryAt(ByVal lUnit As Long, ByVal eClass As UcsDataTypeEnum, aTexts() As String)
    m_bHasFile = True
    g_lUnit = lUnit
    g_eClass = eClass
    g_bModuleScope = True
    Select Case g_eQuery
    Case ucsQryNames
        If Not m_bListed And Not m_bMembers Then
            ListVisibleNames
        End If
        pvSortNames
    Case ucsQryTypes
        pvListTypes
        pvSortNames
    Case ucsQryEvents
        pvListEvents
        pvSortNames
    Case ucsQryUse, ucsQryUses
        pvFindUses IIf(m_lFresh <> 0, m_lFresh, lUnit), aTexts
    Case ucsQryCases
        pvFindCases
    End Select
End Sub

'--- of the lines from Line to Column in StartQuery
Public Sub GetQueryCases(aCases() As UcsCaseType, lCount As Long)
    aCases = m_aCases
    lCount = m_lCases
End Sub

'--- for the names in the text that was added last
Private Sub pvFindCases()
    Dim lToken          As Long

    m_lCases = 0
    ReDim m_aCases(1 To 16) As UcsCaseType
    For lToken = m_lTokens + 1 To g_uTree.TokenCount
        If lToken > g_aUnits(m_lFresh - 1).LastToken And g_uTree.Tokens(lToken).Line >= m_lLine And g_uTree.Tokens(lToken).Line <= m_lColumn Then
            If g_uTree.Tokens(lToken).Kind = ucsTokName Then
                pvFindCase lToken
            End If
        End If
    Next
    '--- the notes about this text are not for the program
    m_lNotes = m_lProgramNotes
End Sub

Private Sub pvFindCase(ByVal lToken As Long)
    Dim lKey            As Long
    Dim bAfterDot       As Boolean
    Dim lNode           As Long
    Dim lSymbol         As Long

    lKey = m_aKeys(lToken)
    If lToken > 1 Then
        bAfterDot = (g_uTree.Tokens(lToken - 1).Kind = ucsTokDot)
        If g_uTree.Tokens(lToken - 1).Kind = ucsTokBang Then
            '--- a key, its case can matter
            Exit Sub
        End If
    End If
    If lKey = 0 And bAfterDot And lToken > 3 Then
        '--- Library.Type
        Select Case g_uTree.Tokens(lToken - 3).NameId
        Case ucsKwdAs, ucsKwdNew
            pvAddTypeCase lToken
            Exit Sub
        End Select
    End If
    If lKey = 0 And Not bAfterDot And g_uTree.Tokens(lToken + 1).Kind = ucsTokAssign Then
        For lNode = 1 To g_uTree.NodeCount
            If g_uTree.Nodes(lNode).NameId = g_uTree.Tokens(lToken).NameId And g_uTree.Nodes(lNode).Kind = ucsNodParameter And g_uTree.Nodes(lNode).Token <> 0 Then
                lKey = lNode
                Exit For
            End If
        Next
    ElseIf lKey = 0 And Not bAfterDot And LenB(pvFindNote(lToken)) = 0 And Not pvIsDeclared(lToken) Then
        '--- the types in declarations and the constants in them
        Select Case g_uTree.Tokens(lToken - 1).NameId
        Case ucsKwdAs, ucsKwdNew, ucsKwdImplements
            lSymbol = FindTypeSymbol(g_uTree.Tokens(lToken).NameId)
            If lSymbol = 0 Then
                pvAddTypeCase lToken
                Exit Sub
            End If
        Case Else
            lSymbol = FindSymbol(g_uTree.Tokens(lToken).NameId, 0)
        End Select
        If lSymbol <> 0 Then
            lKey = pvGetKey(lSymbol)
        End If
    End If
    If lKey > 0 Then
        If g_uTree.Nodes(lKey).Token <> lToken Then
            pvAddCase lToken, vbNullString, g_uTree.Nodes(lKey).Token
        End If
    ElseIf lKey < 0 Then
        If g_aSymbols(-lKey).Kind = ucsSymUnit Then
            pvAddCase lToken, GetUnitTitle(g_aUnits(g_aSymbols(-lKey).Index).FileName), 0
        End If
    ElseIf LenB(pvFindNote(lToken)) <> 0 Then
        pvAddCase lToken, pvFindNote(lToken), 0
    End If
End Sub

'--- a type of a library
Private Sub pvAddTypeCase(ByVal lToken As Long)
    Dim lType           As Long
    Dim uType           As UcsLibraryType

    lType = FindLibraryType(0, GetNameText(g_uTree.Tokens(lToken).NameId))
    If lType <> 0 Then
        GetLibraryType lType, uType
        pvAddCase lToken, Mid$(uType.Name, InStrRev(uType.Name, ".") + 1), 0
    End If
End Sub

'--- the name of a declaration in the added text itself
Private Function pvIsDeclared(ByVal lToken As Long) As Boolean
    Dim lNode           As Long

    For lNode = g_uTree.NodeCount To 1 Step -1
        If g_uTree.Nodes(lNode).Token = lToken And g_uTree.Nodes(lNode).NameId = g_uTree.Tokens(lToken).NameId Then
            Select Case g_uTree.Nodes(lNode).Kind
            Case ucsNodClass, ucsNodType, ucsNodEnum, ucsNodProcedure, ucsNodDeclare, ucsNodEvent, ucsNodVariable, ucsNodConstant, ucsNodField, ucsNodParameter
                pvIsDeclared = True
                Exit For
            End Select
        ElseIf g_uTree.Nodes(lNode).Token <= m_lTokens And g_uTree.Nodes(lNode).Token <> 0 Then
            Exit For
        End If
    Next
End Function

Private Sub pvAddCase(ByVal lToken As Long, sName As String, ByVal lDeclaration As Long)
    m_lCases = m_lCases + 1
    If m_lCases > UBound(m_aCases) Then
        ReDim Preserve m_aCases(1 To 2 * m_lCases) As UcsCaseType
    End If
    With m_aCases(m_lCases)
        .Line = g_uTree.Tokens(lToken).Line + m_lSkipped
        .Column = g_uTree.Tokens(lToken).Column + Abs(g_uTree.Tokens(lToken).IsBracketed)
        .Name = sName
        If lDeclaration <> 0 Then
            .Name = GetNameText(g_uTree.Tokens(lDeclaration).NameId)
            .Unit = GetTokenUnit(lDeclaration)
            .UnitLine = g_uTree.Tokens(lDeclaration).Line
        End If
    End With
End Sub

Public Function GetUnitTitle(sFile As String) As String
    GetUnitTitle = Mid$(sFile, InStrRev(sFile, "\") + 1)
    If InStrRev(GetUnitTitle, ".") > 1 Then
        GetUnitTitle = Left$(GetUnitTitle, InStrRev(GetUnitTitle, ".") - 1)
    End If
End Function

Private Function pvFindClassAt(ByVal lUnit As Long) As UcsDataTypeEnum
    Dim lNode           As Long

    lNode = g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild
    Do While lNode <> 0
        If g_uTree.Nodes(lNode).Kind = ucsNodClass And g_uTree.Nodes(lNode).Symbol <> 0 Then
            If m_lLine > g_uTree.Tokens(g_uTree.Nodes(lNode).Token).Line And m_lLine <= g_uTree.Tokens(g_uTree.Nodes(lNode).EndToken).Line Then
                pvFindClassAt = g_aSymbols(g_uTree.Nodes(lNode).Symbol).DataType
            End If
        End If
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Function

'--- names that fit at a place

'--- those that the code that is compiled now can use without a dot
Public Sub ListVisibleNames()
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim lSymbol         As Long

    m_bListed = True
    For lIdx = 1 To ucsKwdMax - 1
        pvAddName "keyword", GetNameText(lIdx)
    Next
    For lIdx = 1 To g_lSymbols
        If pvIsVisible(lIdx) Then
            pvAddSymbol lIdx
        End If
    Next
    eType = g_eClass
    For lIdx = 1 To LNG_MAX_BASES
        lSymbol = 0
        If eType <> ucsTypNone Then
            lSymbol = FindBaseField(eType)
        End If
        If lSymbol = 0 Then
            Exit For
        End If
        eType = g_aSymbols(lSymbol).DataType
        pvListMembers eType, g_eClass
    Next
    lIdx = 1
    Do While GetGlobalType(lIdx) <> ucsTypNone
        pvListMembers GetGlobalType(lIdx), GetGlobalType(lIdx)
        lIdx = lIdx + 1
    Loop
    pvAddName "module", "Debug"
End Sub

Private Function pvIsVisible(ByVal lSymbol As Long) As Boolean
    Dim lName           As Long

    lName = g_aSymbols(lSymbol).NameId
    If lName = 0 Then
        Exit Function
    End If
    Select Case g_aSymbols(lSymbol).Kind
    Case ucsSymEnum
        pvIsVisible = (FindTypeSymbol(lName) = lSymbol)
    Case ucsSymType
        '--- used only after As and New
    Case Else
        If Not g_bModuleScope Then
            pvIsVisible = (FindLocal(lName) = lSymbol)
        End If
        If pvIsVisible Or g_aSymbols(lSymbol).IsEvent Then
            Exit Function
        End If
        Select Case g_aSymbols(lSymbol).Unit
        Case 0
            '--- LBoundVar and the like are for the compiler
            pvIsVisible = Not (g_aSymbols(lSymbol).Kind = ucsSymBuiltin And Right$(GetNameText(lName), 3) = "Var")
        Case -1
            '--- a file
            pvIsVisible = g_aUnits(g_aSymbols(lSymbol).Index).IsPrefix Or (Not g_aUnits(g_aSymbols(lSymbol).Index).IsLibrary And FindUnit(lName) = lSymbol)
        Case g_lUnit
            pvIsVisible = (g_aSymbols(lSymbol).Owner = g_eClass Or g_aSymbols(lSymbol).Owner = ucsTypNone)
        Case Else
            If g_aSymbols(lSymbol).Owner = ucsTypNone Then
                Select Case GetUnitView(g_aSymbols(lSymbol).Unit)
                Case ucsVewAll, ucsVewLibrary
                    pvIsVisible = g_aSymbols(lSymbol).IsPublic
                Case ucsVewTypes
                    pvIsVisible = g_aSymbols(lSymbol).IsPublic And g_aSymbols(lSymbol).EnumNode <> 0
                End Select
            Else
                '--- another part of the class
                pvIsVisible = (g_aSymbols(lSymbol).Owner = g_eClass)
            End If
        End Select
        If pvIsVisible And g_aSymbols(lSymbol).Unit >= 0 Then
            '--- not the variables of other procedures
            pvIsVisible = (FindDeclared(lName, g_aSymbols(lSymbol).Unit, g_aSymbols(lSymbol).Owner) = lSymbol)
        End If
    End Select
End Function

Private Sub pvAddSymbol(ByVal lSymbol As Long)
    pvAddName pvGetKindText(lSymbol), GetNameText(g_aSymbols(lSymbol).NameId)
End Sub

Private Function pvGetKindText(ByVal lSymbol As Long) As String
    With g_aSymbols(lSymbol)
        Select Case .Kind
        Case ucsSymGlobal, ucsSymLocal, ucsSymField
            pvGetKindText = "variable"
        Case ucsSymConstant
            pvGetKindText = "constant"
        Case ucsSymProcedure
            pvGetKindText = "procedure"
            If .IsEvent Then
                pvGetKindText = "event"
            ElseIf .LetNode <> 0 Or .SetNode <> 0 Or (g_uTree.Nodes(.Node).Flags And ucsFlgGet) <> 0 Then
                pvGetKindText = "property"
            End If
        Case ucsSymBuiltin, ucsSymConversion
            pvGetKindText = "procedure"
        Case ucsSymModule, ucsSymUnit
            pvGetKindText = "module"
        Case ucsSymType
            pvGetKindText = IIf(GetKind(.DataType) = ucsKndClass, "class", "type")
        Case ucsSymEnum
            pvGetKindText = "enum"
        End Select
    End With
End Function

'--- once. Names with other characters are for the compiler and the library
Private Sub pvAddName(sKind As String, sName As String)
    Dim lName           As Long

    If LenB(sName) = 0 Or Left$(sName, 1) = "_" Or InStr(sName, ":") > 0 Or sName = STR_QUERY Or InStr(sName, "__") > 0 Then
        Exit Sub
    End If
    lName = InternName(sName)
    If lName > UBound(m_aSeen) Then
        ReDim Preserve m_aSeen(0 To 2 * lName) As Boolean
    End If
    If m_aSeen(lName) Then
        Exit Sub
    End If
    m_aSeen(lName) = True
    m_lNames = m_lNames + 1
    If m_lNames > UBound(m_aNames) Then
        ReDim Preserve m_aNames(1 To 2 * m_lNames) As UcsNameItem
    End If
    m_aNames(m_lNames).Kind = sKind
    m_aNames(m_lNames).Name = sName
End Sub

Public Sub ListWords(sKind As String, sWords As String)
    Dim vElem           As Variant

    m_bListed = True
    For Each vElem In Split(sWords, " ")
        pvAddName sKind, CStr(vElem)
    Next
End Sub

'--- what can follow the dot after a value of the type
Public Sub ListTypeMembers(ByVal eType As UcsDataTypeEnum)
    Dim lIdx            As Long
    Dim eOuter          As UcsDataTypeEnum
    Dim lSymbol         As Long
    Dim lType           As Long
    Dim uMember         As UcsLibraryMember

    m_bListed = True
    Select Case GetKind(eType)
    Case ucsKndRecord
        For lIdx = 1 To g_uOutput.Types(eType).FieldCount
            If Left$(g_uOutput.Types(eType).Fields(lIdx).Name, Len(STR_PADDING)) <> STR_PADDING Then
                pvAddName "variable", g_uOutput.Types(eType).Fields(lIdx).Name
            End If
        Next
    Case ucsKndClass
        eOuter = eType
        For lIdx = 0 To LNG_MAX_BASES
            pvListMembers eType, eOuter
            lSymbol = FindBaseField(eType)
            If lSymbol = 0 Then
                Exit For
            End If
            eType = g_aSymbols(lSymbol).DataType
        Next
        If FindObjectField(eOuter) <> 0 Then
            ListTypeMembers g_aSymbols(FindObjectField(eOuter)).DataType
        End If
    Case ucsKndArray
        ListWords "property", STR_ARRAY_MEMBERS
    Case ucsKndExternal
        lType = FindTypeByName(g_uOutput.Types(eType).Name)
        If lType = 0 And LCase$(g_uOutput.Types(eType).Name) = "collection" Then
            ListWords "procedure", STR_COLLECTION_MEMBERS
        ElseIf lType <> 0 Then
            lIdx = 1
            Do While GetLibraryMember(lType, lIdx, uMember)
                pvAddName IIf(uMember.Kind = ucsMbrMethod, "procedure", "property"), uMember.Name
                lIdx = lIdx + 1
            Loop
        End If
    End Select
End Sub

Private Sub pvListMembers(ByVal eType As UcsDataTypeEnum, ByVal eOuter As UcsDataTypeEnum)
    Dim lIdx            As Long

    For lIdx = 1 To g_lSymbols
        If g_aSymbols(lIdx).Owner = eType Then
            Select Case True
            Case IsPublicMember(lIdx), pvIsPrivateMember(lIdx)
                If eType = eOuter Then
                    pvAddSymbol lIdx
                ElseIf IsBaseMember(lIdx, eOuter) Then
                    pvAddSymbol lIdx
                End If
            End Select
        End If
    Next
End Sub

'--- for the debugger, which can use them. Not the static variables, which have no name in the class
Private Function pvIsPrivateMember(ByVal lSymbol As Long) As Boolean
    If IsEvaluating() And Not g_aSymbols(lSymbol).IsPublic And Not g_aSymbols(lSymbol).IsEvent Then
        If g_aSymbols(lSymbol).Kind = ucsSymField Or g_aSymbols(lSymbol).Kind = ucsSymProcedure Then
            pvIsPrivateMember = (FindDeclared(g_aSymbols(lSymbol).NameId, g_aSymbols(lSymbol).Unit, g_aSymbols(lSymbol).Owner) = lSymbol)
        End If
    End If
End Function

Public Sub ListEnumMembers(ByVal lEnum As Long)
    Dim lIdx            As Long

    m_bListed = True
    For lIdx = 1 To g_lSymbols
        If g_aSymbols(lIdx).EnumNode <> 0 And g_aSymbols(lIdx).EnumNode = g_aSymbols(lEnum).Node Then
            pvAddSymbol lIdx
        End If
    Next
End Sub

'--- the public names of a file, 0 for those that are built in. Of a project its types and their constants
Public Sub ListUnitNames(ByVal lUnit As Long)
    Dim lIdx            As Long
    Dim lOther          As Long

    m_bListed = True
    For lIdx = 1 To g_lSymbols
        lOther = g_aSymbols(lIdx).Unit
        If lUnit > 0 And lOther > 0 And lOther <> lUnit And g_aSymbols(lIdx).IsPublic Then
            If g_aUnits(lUnit).IsProject And g_aUnits(lOther).Project = g_aUnits(lUnit).Project Then
                If g_aSymbols(lIdx).Kind = ucsSymType Or g_aSymbols(lIdx).Kind = ucsSymEnum Or g_aSymbols(lIdx).EnumNode <> 0 Then
                    pvAddSymbol lIdx
                End If
            End If
        End If
        If g_aSymbols(lIdx).Unit = lUnit And g_aSymbols(lIdx).Owner = ucsTypNone And g_aSymbols(lIdx).Kind <> ucsSymLocal And g_aSymbols(lIdx).Kind <> ucsSymUnit Then
            If g_aSymbols(lIdx).IsPublic Or lUnit = 0 Or lUnit = g_lUnit Then
                pvAddSymbol lIdx
            End If
        End If
    Next
End Sub

'--- as Err.Number
Public Sub ListBuiltinMembers(sModule As String)
    Dim lIdx            As Long
    Dim sName           As String

    m_bListed = True
    For lIdx = 1 To GetBuiltinCount()
        sName = GetBuiltinName(lIdx)
        If StrComp(Left$(sName, Len(sModule) + 1), sModule & ".", vbTextCompare) = 0 Then
            pvAddName IIf(GetBuiltinType(lIdx) = ucsTypNone, "procedure", "property"), Mid$(sName, Len(sModule) + 2)
        End If
    Next
End Sub

Private Sub pvListTypes()
    Dim lIdx            As Long

    For lIdx = 1 To ucsKwdMax - 1
        If GetKeywordType(lIdx) <> ucsTypNone Then
            pvAddName "keyword", GetNameText(lIdx)
        End If
    Next
    pvAddName "keyword", "New"
    pvAddName "class", "Collection"
    For lIdx = 1 To g_lSymbols
        If g_aSymbols(lIdx).Kind = ucsSymType Or g_aSymbols(lIdx).Kind = ucsSymEnum Then
            If FindTypeSymbol(g_aSymbols(lIdx).NameId) = lIdx Then
                pvAddSymbol lIdx
            End If
        End If
    Next
End Sub

Private Sub pvListEvents()
    Dim lIdx            As Long

    For lIdx = 1 To g_lSymbols
        If g_aSymbols(lIdx).IsEvent And g_aSymbols(lIdx).Owner = g_eClass Then
            pvAddSymbol lIdx
        End If
    Next
End Sub

Private Sub pvSortNames()
    Dim lStep           As Long
    Dim lIdx            As Long
    Dim uItem           As UcsNameItem
    Dim lJdx            As Long

    lStep = m_lNames \ 2
    Do While lStep > 0
        For lIdx = lStep + 1 To m_lNames
            uItem = m_aNames(lIdx)
            lJdx = lIdx
            Do While lJdx > lStep
                If StrComp(m_aNames(lJdx - lStep).Name, uItem.Name, vbTextCompare) <= 0 Then
                    Exit Do
                End If
                m_aNames(lJdx) = m_aNames(lJdx - lStep)
                lJdx = lJdx - lStep
            Loop
            m_aNames(lJdx) = uItem
        Next
        lStep = lStep \ 2
    Loop
End Sub

'--- what names mean

'--- the binder has found what the name in this node stands for
Public Sub NoteName(ByVal lNode As Long, ByVal lSymbol As Long)
    Dim lKey            As Long

    If g_eQuery >= ucsQryUse Then
        If g_aSymbols(lSymbol).NameId <> 0 Then
            lKey = pvGetKey(lSymbol)
            If g_eQuery = ucsQryNotes And lKey < 0 Then
                Select Case g_aSymbols(lSymbol).Kind
                Case ucsSymConstant, ucsSymProcedure, ucsSymGlobal
                    '--- those of type libraries are gone after the procedure
                    pvAddNote lNode, pvGetSymbolText(lSymbol)
                    lKey = 0
                End Select
            End If
            NoteNode lNode, lKey
        End If
    End If
End Sub

Private Sub pvAddNote(ByVal lNode As Long, sText As String)
    m_lNotes = m_lNotes + 1
    If m_lNotes > UBound(m_aNotes) Then
        ReDim Preserve m_aNotes(1 To 2 * m_lNotes) As UcsNoteType
    End If
    m_aNotes(m_lNotes).Token = g_uTree.Nodes(lNode).Token
    m_aNotes(m_lNotes).Text = sText
    m_aNotes(m_lNotes).PlaceType = vbNullString
    m_aNotes(m_lNotes).PlaceMember = vbNullString
End Sub

Private Function pvFindNote(ByVal lToken As Long) As String
    Dim lIdx            As Long

    For lIdx = m_lNotes To 1 Step -1
        If m_aNotes(lIdx).Token = lToken Then
            pvFindNote = m_aNotes(lIdx).Text
            If LenB(m_aNotes(lIdx).PlaceType) <> 0 Then
                m_sPlaceType = m_aNotes(lIdx).PlaceType
                m_sPlaceMember = m_aNotes(lIdx).PlaceMember
            End If
            Exit For
        End If
    Next
End Function

Public Sub NoteNode(ByVal lNode As Long, ByVal lKey As Long)
    If g_eQuery >= ucsQryUse Then
        m_aKeys(g_uTree.Nodes(lNode).Token) = lKey
    End If
End Sub

'--- lName is the name of a field in a UDT
Public Sub NoteField(ByVal lNode As Long, ByVal eType As UcsDataTypeEnum, ByVal lName As Long)
    Dim lField          As Long

    If g_eQuery >= ucsQryUse Then
        lField = g_uTree.Nodes(GetTypeNode(eType)).FirstChild
        Do While lField <> 0
            If g_uTree.Nodes(lField).NameId = lName Then
                NoteNode lNode, lField
                Exit Do
            End If
            lField = g_uTree.Nodes(lField).NextNode
        Loop
    End If
End Sub

'--- members from type libraries have no declaration that can be shown
Public Sub NoteLibraryMember(ByVal lNode As Long, ByVal lType As Long, uMember As UcsLibraryMember)
    Dim lToken          As Long

    If g_eQuery = ucsQryCases Then
        pvAddNote lNode, uMember.Name
    ElseIf g_eQuery = ucsQryNotes Then
        pvAddNote lNode, pvGetLibraryText(uMember)
        m_aNotes(m_lNotes).PlaceType = GetLibraryTypeName(lType)
        m_aNotes(m_lNotes).PlaceMember = uMember.Name
    ElseIf g_eQuery >= ucsQryUse Then
        lToken = g_uTree.Nodes(lNode).Token
        If g_uTree.Tokens(lToken).Line = m_lLine And g_uTree.Tokens(lToken).Column <= m_lColumn And g_uTree.Tokens(lToken).Column + g_uTree.Tokens(lToken).Size >= m_lColumn Then
            If pvIsQueryUnit(g_lUnit) Then
                m_sLibraryText = pvGetLibraryText(uMember)
                m_sPlaceType = GetLibraryTypeName(lType)
                m_sPlaceMember = uMember.Name
            End If
        End If
    End If
End Sub

'--- the members of a Collection are known without a type library
Public Sub NoteCollectionMember(ByVal lNode As Long)
    Dim eType           As UcsDataTypeEnum
    Dim lPos            As Long

    If g_eQuery = ucsQryCases And g_uTree.Nodes(lNode).Kind = ucsNodMember Then
        eType = g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).DataType
        If GetKind(eType) = ucsKndExternal Then
            If LCase$(g_uOutput.Types(eType).Name) = "collection" Then
                lPos = InStr(1, " " & STR_COLLECTION_MEMBERS & " ", " " & GetNodeName(lNode) & " ", vbTextCompare)
                If lPos > 0 Then
                    pvAddNote lNode, Mid$(STR_COLLECTION_MEMBERS, lPos, Len(GetNodeName(lNode)))
                End If
            End If
        End If
    End If
End Sub

'--- a part of the name in the declaration of an event handler
Public Sub NotePart(ByVal lNode As Long, ByVal lOffset As Long, ByVal lSize As Long, ByVal lKey As Long)
    If g_eQuery >= ucsQryUse Then
        m_lParts = m_lParts + 1
        If m_lParts > UBound(m_aParts) Then
            ReDim Preserve m_aParts(1 To 2 * m_lParts) As UcsNamePart
        End If
        m_aParts(m_lParts).Token = g_uTree.Nodes(lNode).Token
        m_aParts(m_lParts).Offset = lOffset
        m_aParts(m_lParts).Size = lSize
        m_aParts(m_lParts).Key = lKey
        If g_uTree.Nodes(lKey).Symbol > 0 Then
            m_aParts(m_lParts).Key = pvGetKey(g_uTree.Nodes(lKey).Symbol)
        End If
    End If
End Sub

'--- the procedures of a property have the same one, and also a class and the variable that VB_PredeclaredId makes
Private Function pvGetKey(ByVal lSymbol As Long) As Long
    pvGetKey = g_aSymbols(lSymbol).Node
    If pvGetKey = 0 Then
        pvGetKey = g_aSymbols(lSymbol).LetNode
    End If
    If pvGetKey = 0 Then
        pvGetKey = g_aSymbols(lSymbol).SetNode
    End If
    If g_uTree.Nodes(pvGetKey).Token = 0 Then
        '--- also a function of a type library, which has no place in the source
        pvGetKey = -lSymbol
    ElseIf g_uTree.Nodes(pvGetKey).Kind = ucsNodVariable And g_uTree.Nodes(pvGetKey).EndToken <> 0 And GetKind(g_aSymbols(lSymbol).DataType) = ucsKndClass Then
        If g_uTree.Nodes(GetTypeNode(g_aSymbols(lSymbol).DataType)).Token = g_uTree.Nodes(pvGetKey).Token Then
            pvGetKey = GetTypeNode(g_aSymbols(lSymbol).DataType)
        End If
    End If
End Function

Private Sub pvFindUses(ByVal lUnit As Long, aTexts() As String)
    Dim lToken          As Long
    Dim lKey            As Long
    Dim lIdx            As Long

    lToken = pvFindTokenAt(lUnit)
    If lToken = 0 Then
        Exit Sub
    End If
    lKey = m_aKeys(lToken)
    For lIdx = 1 To m_lParts
        If m_aParts(lIdx).Token = lToken Then
            If m_lColumn >= g_uTree.Tokens(lToken).Column + m_aParts(lIdx).Offset And m_lColumn <= g_uTree.Tokens(lToken).Column + m_aParts(lIdx).Offset + m_aParts(lIdx).Size Then
                lKey = m_aParts(lIdx).Key
            End If
        End If
    Next
    If lKey = 0 Then
        lKey = pvFindDeclaration(lToken)
    End If
    If lKey = 0 Then
        lKey = pvNoteLoopNames(0, lToken)
    End If
    If lKey = 0 Then
        m_sText = m_sLibraryText
        If LenB(m_sText) = 0 Then
            m_sText = pvFindNote(lToken)
        End If
    End If
    If lKey <= 0 And LenB(m_sPlaceType) = 0 Then
        pvFindLibraryPlace lToken, lKey
    End If
    If lKey = 0 Then
        If LenB(m_sText) = 0 Then
            m_sText = m_sPlaceType
        End If
        Exit Sub
    End If
    m_sText = pvGetDescription(lKey, aTexts)
    If lKey < 0 Then
        If g_aSymbols(-lKey).Kind = ucsSymUnit Then
            pvAddPlace g_aUnits(g_aSymbols(-lKey).Index).FileName, 1, 1, 0
        End If
    Else
        pvAddTokenPlace g_uTree.Nodes(lKey).Token
        If g_eQuery = ucsQryUses Then
            pvListUses lKey
        End If
    End If
End Sub

'--- a type, a constant or a function of a module in a type library
Private Sub pvFindLibraryPlace(ByVal lToken As Long, ByVal lKey As Long)
    If lKey < 0 Then
        If g_aSymbols(-lKey).Kind = ucsSymUnit Or g_aSymbols(-lKey).Kind = ucsSymBuiltin Or g_aSymbols(-lKey).Kind = ucsSymConversion Then
            Exit Sub
        End If
    End If
    If g_uTree.Tokens(lToken).Kind = ucsTokName Then
        If Not FindLibraryPlace(GetNameText(g_uTree.Tokens(lToken).NameId), m_sPlaceType, m_sPlaceMember) Then
            m_sPlaceType = vbNullString
            m_sPlaceMember = vbNullString
        End If
    End If
End Sub

'--- the name where the cursor is, or right before it
Private Function pvFindTokenAt(ByVal lUnit As Long) As Long
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim lIdx            As Long

    Do While GetUnitTokens(lUnit, lFirst, lLast)
        For lIdx = lFirst To lLast
            With g_uTree.Tokens(lIdx)
                If .Line > m_lLine Then
                    Exit For
                ElseIf .Line = m_lLine And (.Kind = ucsTokName Or .Kind = ucsTokKeyword) Then
                    If .Column <= m_lColumn And .Column + .Size >= m_lColumn Then
                        pvFindTokenAt = lIdx
                    End If
                End If
            End With
        Next
    Loop
End Function

'--- the declaration with its name in this token
Private Function pvFindDeclaration(ByVal lToken As Long) As Long
    Dim lNode           As Long
    Dim lSymbol         As Long

    For lNode = 1 To g_uTree.NodeCount
        If g_uTree.Nodes(lNode).Token = lToken And g_uTree.Nodes(lNode).NameId = g_uTree.Tokens(lToken).NameId Then
            Select Case g_uTree.Nodes(lNode).Kind
            Case ucsNodClass, ucsNodType, ucsNodEnum, ucsNodProcedure, ucsNodDeclare, ucsNodEvent, ucsNodVariable, ucsNodConstant, ucsNodField, ucsNodParameter
                pvFindDeclaration = lNode
                Exit For
            End Select
        End If
    Next
    If pvFindDeclaration <> 0 Then
        lSymbol = g_uTree.Nodes(pvFindDeclaration).Symbol
        If lSymbol > 0 And lSymbol <= g_lSymbols Then
            '--- those of locals are used again
            If g_aSymbols(lSymbol).Node = lNode Or g_aSymbols(lSymbol).LetNode = lNode Or g_aSymbols(lSymbol).SetNode = lNode Or g_uTree.Nodes(lNode).Kind = ucsNodClass Then
                pvFindDeclaration = pvGetKey(lSymbol)
            End If
        End If
    End If
End Function

Private Sub pvListUses(ByVal lKey As Long)
    Dim lSymbol         As Long
    Dim lPart           As Long
    Dim lIdx            As Long

    '--- the declarations are uses too
    m_aKeys(g_uTree.Nodes(lKey).Token) = lKey
    lSymbol = g_uTree.Nodes(lKey).Symbol
    If g_uTree.Nodes(lKey).Kind = ucsNodClass Then
        lPart = lKey
        Do While lPart <> 0
            m_aKeys(g_uTree.Nodes(lPart).Token) = lKey
            lPart = g_uTree.Nodes(lPart).Index
        Loop
    ElseIf g_uTree.Nodes(lKey).Kind = ucsNodProcedure And lSymbol > 0 Then
        m_aKeys(g_uTree.Nodes(g_aSymbols(lSymbol).LetNode).Token) = lKey
        m_aKeys(g_uTree.Nodes(g_aSymbols(lSymbol).SetNode).Token) = lKey
        m_aKeys(0) = 0
    End If
    pvNoteLoopNames lKey, 0
    '--- without the tokens of expressions that were compiled later
    For lIdx = 1 To m_lTokens
        If m_aKeys(lIdx) = lKey And lIdx <> g_uTree.Nodes(lKey).Token Then
            pvAddTokenPlace lIdx
        End If
    Next
    For lIdx = 1 To m_lParts
        If m_aParts(lIdx).Key = lKey Then
            With g_uTree.Tokens(m_aParts(lIdx).Token)
                pvAddPlace g_aUnits(GetTokenUnit(m_aParts(lIdx).Token)).FileName, .Line, .Column + m_aParts(lIdx).Offset, m_aParts(lIdx).Size
            End With
        End If
    Next
End Sub

'--- the variable after Next is not in the tree. Finds those of a declaration, or the declaration of the one at lName
Private Function pvNoteLoopNames(ByVal lKey As Long, ByVal lName As Long) As Long
    Dim lNode           As Long
    Dim lVariable       As Long
    Dim lToken          As Long

    For lNode = 1 To g_uTree.NodeCount
        If (g_uTree.Nodes(lNode).Kind = ucsNodFor Or g_uTree.Nodes(lNode).Kind = ucsNodForEach) And g_uTree.Nodes(lNode).EndToken < UBound(m_aKeys) Then
            lVariable = m_aKeys(g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).Token)
            lToken = g_uTree.Nodes(lNode).EndToken
            If g_uTree.Tokens(lToken).Kind = ucsTokKeyword And lToken < g_uTree.TokenCount Then
                lToken = lToken + 1
            End If
            If lName <> 0 And lToken = lName Then
                pvNoteLoopNames = lVariable
            ElseIf lName = 0 And lVariable = lKey And g_uTree.Tokens(lToken).Kind = ucsTokName Then
                If g_uTree.Tokens(lToken).NameId = g_uTree.Nodes(lKey).NameId Then
                    m_aKeys(lToken) = lKey
                End If
            End If
        End If
    Next
End Function

'--- without the character of the type
Private Sub pvAddTokenPlace(ByVal lToken As Long)
    Dim lUnit           As Long

    lUnit = GetTokenUnit(lToken)
    With g_uTree.Tokens(lToken)
        pvAddPlace g_aUnits(lUnit).FileName, .Line, .Column, IIf(.IsBracketed, .Size, Len(GetNameText(.NameId)))
    End With
    If m_lFresh <> 0 And lUnit = m_lFresh Then
        m_aPlaces(m_lPlaces).Line = m_aPlaces(m_lPlaces).Line + m_lSkipped
        m_aPlaces(m_lPlaces).IsFresh = True
    End If
End Sub

Private Sub pvAddPlace(sFile As String, ByVal lLine As Long, ByVal lColumn As Long, ByVal lSize As Long)
    m_lPlaces = m_lPlaces + 1
    If m_lPlaces > UBound(m_aPlaces) Then
        ReDim Preserve m_aPlaces(1 To 2 * m_lPlaces) As UcsPlace
    End If
    m_aPlaces(m_lPlaces).File = sFile
    m_aPlaces(m_lPlaces).Line = lLine
    m_aPlaces(m_lPlaces).Column = lColumn
    m_aPlaces(m_lPlaces).Size = lSize
    m_aPlaces(m_lPlaces).IsFresh = False
End Sub

'--- lines of a file from the text that was compiled to a newer one, 0 are those that are gone
Public Sub MovePlaces(sFile As String, aMap() As Long)
    Dim lIdx            As Long

    For lIdx = 1 To m_lPlaces
        If Not m_aPlaces(lIdx).IsFresh Then
            If StrComp(m_aPlaces(lIdx).File, sFile, vbTextCompare) = 0 Then
                If m_aPlaces(lIdx).Line <= UBound(aMap) Then
                    If aMap(m_aPlaces(lIdx).Line) <> 0 Then
                        m_aPlaces(lIdx).Line = aMap(m_aPlaces(lIdx).Line)
                    End If
                End If
            End If
        End If
    Next
End Sub

'--- what the user sees about a name

Private Function pvGetDescription(ByVal lKey As Long, aTexts() As String) As String
    Dim lSymbol         As Long

    If lKey < 0 Then
        pvGetDescription = pvGetSymbolText(-lKey)
        Exit Function
    End If
    Select Case g_uTree.Nodes(lKey).Kind
    Case ucsNodProcedure, ucsNodDeclare, ucsNodEvent, ucsNodClass, ucsNodType, ucsNodEnum
        pvGetDescription = pvGetStatementText(lKey, aTexts)
    Case ucsNodConstant
        pvGetDescription = "Const " & pvGetItemText(lKey, aTexts)
        lSymbol = g_uTree.Nodes(lKey).Symbol
        If InStr(pvGetDescription, "=") = 0 And lSymbol > 0 And lSymbol <= g_lSymbols Then
            '--- a member of an enum with the next number
            If g_aSymbols(lSymbol).Node = lKey And g_aSymbols(lSymbol).State = ucsStaDone Then
                pvGetDescription = pvGetDescription & " = " & g_aSymbols(lSymbol).Value
            End If
        End If
    Case Else
        pvGetDescription = pvGetItemText(lKey, aTexts)
    End Select
End Function

'--- the whole first line of the declaration
Private Function pvGetStatementText(ByVal lNode As Long, aTexts() As String) As String
    Dim lUnit           As Long
    Dim lFirst          As Long
    Dim lLast           As Long

    lFirst = g_uTree.Nodes(lNode).Token
    lLast = lFirst
    lUnit = GetTokenUnit(lFirst)
    Do While lFirst > 1
        If g_uTree.Tokens(lFirst - 1).Kind <= ucsTokColon Then
            Exit Do
        End If
        lFirst = lFirst - 1
    Loop
    Do While g_uTree.Tokens(lLast + 1).Kind > ucsTokColon
        lLast = lLast + 1
    Loop
    pvGetStatementText = pvGetTokensText(aTexts(lUnit), lFirst, lLast)
End Function

'--- only this variable, parameter or constant of the ones in the statement
Private Function pvGetItemText(ByVal lNode As Long, aTexts() As String) As String
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim lDepth          As Long

    lFirst = g_uTree.Nodes(lNode).Token
    lLast = lFirst
    Do While g_uTree.Tokens(lLast + 1).Kind > ucsTokColon
        Select Case g_uTree.Tokens(lLast + 1).Kind
        Case ucsTokOpenParen
            lDepth = lDepth + 1
        Case ucsTokCloseParen
            lDepth = lDepth - 1
        Case ucsTokComma
            If lDepth = 0 Then
                Exit Do
            End If
        End Select
        If lDepth < 0 Then
            Exit Do
        End If
        lLast = lLast + 1
    Loop
    pvGetItemText = pvGetTokensText(aTexts(GetTokenUnit(lFirst)), lFirst, lLast)
End Function

Private Function pvGetTokensText(sText As String, ByVal lFirst As Long, ByVal lLast As Long) As String
    Dim lPos            As Long

    lPos = g_uTree.Tokens(lFirst).Position
    pvGetTokensText = pvJoinLines(Mid$(sText, lPos, g_uTree.Tokens(lLast).Position + g_uTree.Tokens(lLast).Size - lPos))
    '--- spaces that put the types under each other
    Do While InStr(pvGetTokensText, "  ") > 0 And InStr(pvGetTokensText, """") = 0
        pvGetTokensText = Replace(pvGetTokensText, "  ", " ")
    Loop
End Function

'--- names without a declaration in a file
Private Function pvGetSymbolText(ByVal lSymbol As Long) As String
    Dim sName           As String

    sName = GetNameText(g_aSymbols(lSymbol).NameId)
    Select Case g_aSymbols(lSymbol).Kind
    Case ucsSymBuiltin
        pvGetSymbolText = GetBuiltinText(g_aSymbols(lSymbol).Index, sName)
    Case ucsSymConversion
        pvGetSymbolText = sName & "(Expression) As " & GetTypeText(g_aSymbols(lSymbol).DataType)
    Case ucsSymConstant
        If IsNull(g_aSymbols(lSymbol).Value) Or IsEmpty(g_aSymbols(lSymbol).Value) Then
            pvGetSymbolText = sName
        ElseIf VarType(g_aSymbols(lSymbol).Value) = vbString Then
            pvGetSymbolText = "Const " & sName & " As String"
        Else
            pvGetSymbolText = "Const " & sName & " = " & g_aSymbols(lSymbol).Value
        End If
    Case ucsSymUnit
        pvGetSymbolText = g_aUnits(g_aSymbols(lSymbol).Index).FileName
    Case ucsSymProcedure
        pvGetSymbolText = GetLibraryFunctionText(sName)
        If LenB(pvGetSymbolText) = 0 Then
            pvGetSymbolText = sName
        End If
    Case Else
        pvGetSymbolText = sName
    End Select
End Function

Public Function GetBuiltinText(ByVal eBuiltin As UcsBuiltinEnum, sName As String) As String
    Dim uBuiltin        As UcsBuiltinType
    Dim lIdx            As Long
    Dim sParam          As String

    GetBuiltin eBuiltin, uBuiltin
    GetBuiltinText = sName & "("
    For lIdx = 0 To uBuiltin.ParamCount - 1
        sParam = uBuiltin.Params(lIdx).Name
        If LenB(GetTypeText(uBuiltin.Params(lIdx).DataType)) <> 0 Then
            sParam = sParam & " As " & GetTypeText(uBuiltin.Params(lIdx).DataType)
        End If
        If uBuiltin.Params(lIdx).IsOptional Then
            sParam = "[" & sParam & "]"
        End If
        GetBuiltinText = GetBuiltinText & IIf(lIdx > 0, ", ", vbNullString) & sParam
    Next
    GetBuiltinText = GetBuiltinText & ")"
    If uBuiltin.DataType = LNG_TYPE_STRINGS Then
        GetBuiltinText = GetBuiltinText & " As String()"
    ElseIf LenB(GetTypeText(uBuiltin.DataType)) <> 0 Then
        GetBuiltinText = GetBuiltinText & " As " & GetTypeText(uBuiltin.DataType)
    End If
End Function

Private Function pvGetLibraryText(uMember As UcsLibraryMember) As String
    If uMember.Info Is Nothing Then
        pvGetLibraryText = uMember.Name
    Else
        pvGetLibraryText = GetMemberText(uMember.Info, uMember.Index)
    End If
End Function
