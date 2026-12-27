Attribute VB_Name = "mdParser"
'=========================================================================
'
' VeryBasic
'
' Builds the syntax tree. After an error it continues with the next line
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_PRIORITY_NOT          As Long = 6
Private Const LNG_PRIORITY_NEG          As Long = 13

Private m_uTree                     As UcsSyntaxTree
Private m_uDiags                    As UcsDiagnostics
Private m_lToken                    As Long
Private m_bFailed                   As Boolean
Private m_bNotClosed                As Boolean
Private m_bNextPending              As Boolean
Private m_lStartBlock               As Long

'=========================================================================
' Functions
'=========================================================================

Public Sub ParseSource(sText As String, uTree As UcsSyntaxTree, uDiags As UcsDiagnostics)
    Dim uEmpty          As UcsSyntaxTree

    m_uTree = uEmpty
    m_uDiags = uDiags
    ScanSource sText, m_uTree, m_uDiags
    ReDim m_uTree.Nodes(1 To 1024) As UcsNode
    m_lToken = 1
    m_bFailed = False
    m_bNotClosed = False
    m_bNextPending = False
    pvParseModule
    uTree = m_uTree
    uDiags = m_uDiags
    m_uTree = uEmpty
End Sub

'--- declarations

Private Sub pvParseModule()
    Dim lStart          As Long

    m_uTree.Root = pvAddNode(ucsNodModule, m_lToken)
    '--- the first child collects the code outside procedures
    lStart = pvAddNode(ucsNodProcedure, m_lToken)
    m_uTree.Nodes(lStart).DataType = ucsTypNone
    pvAddChild m_uTree.Root, lStart
    m_lStartBlock = pvAddNode(ucsNodBlock, m_lToken)
    pvAddChild lStart, m_lStartBlock
    Do While Not pvIsToken(ucsTokEndOfFile)
        If Not pvSkipSeparator() Then
            pvParseModuleStatement
            pvDropPendingNext
            pvFinishStatement
        End If
    Loop
    m_uTree.Nodes(lStart).EndToken = m_lToken
End Sub

Private Sub pvParseModuleStatement()
    If pvIsToken(ucsTokName) Then
        Select Case LCase$(GetNameText(m_uTree.Tokens(m_lToken).NameId))
        Case "attribute", "defobj"
            If m_uTree.Tokens(m_lToken + 1).Kind = ucsTokName Then
                pvSkipToEndOfLine
                Exit Sub
            End If
        End Select
    End If
    If Not pvIsToken(ucsTokKeyword) Then
        pvParseStatement m_lStartBlock
        Exit Sub
    End If
    Select Case m_uTree.Tokens(m_lToken).NameId
    Case ucsKwdOption
        m_lToken = m_lToken + 1
        If LCase$(GetNameText(m_uTree.Tokens(m_lToken).NameId)) = "explicit" Then
            m_lToken = m_lToken + 1
        Else
            pvFail ucsErrNotSupported, Param:="Option"
        End If
    Case ucsKwdPublic, ucsKwdPrivate
        m_lToken = m_lToken + 1
        If Not pvParseDeclaration(m_uTree.Root) Then
            pvParseVariables m_uTree.Root
        End If
    Case ucsKwdDim
        m_lToken = m_lToken + 1
        pvParseVariables m_uTree.Root
    Case Else
        If Not pvParseDeclaration(m_uTree.Root) Then
            pvParseStatement m_lStartBlock
        End If
    End Select
End Sub

Private Function pvParseDeclaration(ByVal lParent As Long) As Boolean
    pvParseDeclaration = True
    If pvAcceptKeyword(ucsKwdConst) Then
        pvParseConstants lParent
    ElseIf pvIsKeyword(ucsKwdSub) Or pvIsKeyword(ucsKwdFunction) Then
        pvParseProcedure lParent
    Else
        pvParseDeclaration = False
    End If
End Function

Private Sub pvParseVariables(ByVal lParent As Long)
    Dim lNode           As Long

    Do
        lNode = pvParseTypedName(ucsNodVariable)
        If lNode = 0 Then
            Exit Do
        End If
        pvAddChild lParent, lNode
        If m_uTree.Nodes(lNode).DataType = ucsTypNone And Not m_bFailed Then
            pvFail ucsErrMissingType, Param:=GetNameText(m_uTree.Nodes(lNode).NameId)
        End If
    Loop While pvAcceptToken(ucsTokComma)
End Sub

Private Sub pvParseConstants(ByVal lParent As Long)
    Dim lNode           As Long

    Do
        lNode = pvParseTypedName(ucsNodConstant)
        If lNode = 0 Then
            Exit Do
        End If
        If Not pvExpectToken(ucsTokEqual, "=") Then
            Exit Do
        End If
        pvAddChild lNode, pvParseExpression(1)
        pvAddChild lParent, lNode
    Loop While pvAcceptToken(ucsTokComma)
End Sub

Private Function pvParseTypedName(ByVal eKind As UcsNodeEnum) As Long
    Dim lNode           As Long
    Dim eType           As UcsDataTypeEnum

    If Not pvIsToken(ucsTokName) Then
        pvFail ucsErrExpected, Param:="name"
        Exit Function
    End If
    lNode = pvAddNode(eKind, m_lToken)
    m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
    eType = m_uTree.Tokens(m_lToken).DataType
    m_lToken = m_lToken + 1
    If pvIsToken(ucsTokOpenParen) Then
        pvFail ucsErrNotSupported, Param:="Array"
    ElseIf pvIsKeyword(ucsKwdAs) Then
        If eType <> ucsTypNone Then
            pvFail ucsErrUnexpected, Param:="As"
        Else
            m_lToken = m_lToken + 1
            eType = pvParseType()
        End If
    End If
    m_uTree.Nodes(lNode).DataType = eType
    pvParseTypedName = lNode
End Function

Private Function pvParseType() As UcsDataTypeEnum
    Dim eType           As UcsDataTypeEnum

    eType = ucsTypNone
    If pvIsToken(ucsTokKeyword) Then
        eType = GetKeywordType(m_uTree.Tokens(m_lToken).NameId)
        Select Case m_uTree.Tokens(m_lToken).NameId
        Case ucsKwdObject, ucsKwdVariant, ucsKwdLongPtr, ucsKwdNew
            pvFail ucsErrNotSupported, Param:=pvGetTokenText(m_lToken)
        End Select
    End If
    If eType <> ucsTypNone Then
        m_lToken = m_lToken + 1
    ElseIf pvIsToken(ucsTokName) Then
        pvFail ucsErrUnknownType, Param:=pvGetTokenText(m_lToken)
    Else
        pvFail ucsErrExpected, Param:="type"
    End If
    pvParseType = eType
End Function

Private Sub pvParseProcedure(ByVal lParent As Long)
    Dim lStart          As Long
    Dim eKeyword        As UcsKeywordEnum
    Dim lNode           As Long
    Dim lBlock          As Long

    lStart = m_lToken
    eKeyword = m_uTree.Tokens(m_lToken).NameId
    m_lToken = m_lToken + 1
    lNode = pvAddNode(ucsNodProcedure, lStart)
    m_uTree.Nodes(lNode).DataType = ucsTypNone
    pvAddChild lParent, lNode
    If pvIsToken(ucsTokName) Then
        m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
        m_uTree.Nodes(lNode).Token = m_lToken
        m_uTree.Nodes(lNode).DataType = m_uTree.Tokens(m_lToken).DataType
        m_lToken = m_lToken + 1
        If pvAcceptToken(ucsTokOpenParen) Then
            pvParseParameters lNode
        End If
        If eKeyword = ucsKwdFunction Then
            If pvAcceptKeyword(ucsKwdAs) Then
                m_uTree.Nodes(lNode).DataType = pvParseType()
            End If
            If m_uTree.Nodes(lNode).DataType = ucsTypNone Then
                pvFail ucsErrMissingType, Param:=GetNameText(m_uTree.Nodes(lNode).NameId)
            End If
        End If
    Else
        pvFail ucsErrExpected, Param:="name"
    End If
    pvFinishStatement
    lBlock = pvAddNode(ucsNodBlock, m_lToken)
    pvAddChild lNode, lBlock
    pvParseBlock lBlock
    Do While m_bNextPending
        pvDropPendingNext
        pvFinishStatement
        pvParseBlock lBlock
    Loop
    m_uTree.Nodes(lNode).EndToken = m_lToken
    pvExpectEnd eKeyword, lStart
End Sub

Private Sub pvParseParameters(ByVal lParent As Long)
    Dim bByVal          As Boolean
    Dim lNode           As Long

    If pvAcceptToken(ucsTokCloseParen) Then
        Exit Sub
    End If
    Do
        If pvIsKeyword(ucsKwdOptional) Or pvIsKeyword(ucsKwdParamArray) Then
            pvFail ucsErrNotSupported, Param:=pvGetTokenText(m_lToken)
            Exit Sub
        End If
        bByVal = pvAcceptKeyword(ucsKwdByVal)
        If Not bByVal Then
            pvAcceptKeyword ucsKwdByRef
        End If
        lNode = pvParseTypedName(ucsNodParameter)
        If lNode = 0 Then
            Exit Sub
        End If
        If bByVal Then
            m_uTree.Nodes(lNode).Flags = ucsFlgByVal
        End If
        pvAddChild lParent, lNode
        If m_uTree.Nodes(lNode).DataType = ucsTypNone Then
            pvFail ucsErrMissingType, Param:=GetNameText(m_uTree.Nodes(lNode).NameId)
        End If
    Loop While pvAcceptToken(ucsTokComma)
    pvExpectToken ucsTokCloseParen, ")"
End Sub

'--- statements

Private Sub pvParseBlock(ByVal lBlock As Long)
    Do While Not pvIsBlockEnd()
        If Not pvSkipSeparator() Then
            pvParseStatement lBlock
            pvFinishStatement
        End If
    Loop
End Sub

Private Function pvIsBlockEnd() As Boolean
    If pvIsToken(ucsTokEndOfFile) Or m_bNextPending Then
        pvIsBlockEnd = True
    ElseIf pvIsToken(ucsTokKeyword) Then
        Select Case m_uTree.Tokens(m_lToken).NameId
        Case ucsKwdElse, ucsKwdElseIf, ucsKwdNext, ucsKwdLoop, ucsKwdWend, ucsKwdSub, ucsKwdFunction, ucsKwdPublic, ucsKwdPrivate
            pvIsBlockEnd = True
        Case ucsKwdEnd
            pvIsBlockEnd = (m_uTree.Tokens(m_lToken + 1).Kind = ucsTokKeyword)
        End Select
    End If
End Function

Private Sub pvParseStatement(ByVal lBlock As Long)
    Dim lNode           As Long

    If pvIsToken(ucsTokName) Then
        pvParseAssignOrCall lBlock
        Exit Sub
    End If
    If Not pvIsToken(ucsTokKeyword) Then
        pvFailUnexpected
        Exit Sub
    End If
    Select Case m_uTree.Tokens(m_lToken).NameId
    Case ucsKwdDim
        m_lToken = m_lToken + 1
        pvParseVariables lBlock
    Case ucsKwdConst
        m_lToken = m_lToken + 1
        pvParseConstants lBlock
    Case ucsKwdLet
        m_lToken = m_lToken + 1
        pvParseAssignOrCall lBlock
    Case ucsKwdCall
        m_lToken = m_lToken + 1
        lNode = pvAddNode(ucsNodCallStatement, m_lToken)
        pvAddChild lNode, pvParsePrimary()
        pvAddChild lBlock, lNode
    Case ucsKwdIf
        pvParseIf lBlock
    Case ucsKwdFor
        pvParseFor lBlock
    Case ucsKwdDo
        pvParseDo lBlock
    Case ucsKwdWhile
        pvParseWhile lBlock
    Case ucsKwdExit
        pvParseExit lBlock
    Case ucsKwdEnd
        pvAddChild lBlock, pvAddNode(ucsNodEnd, m_lToken)
        m_lToken = m_lToken + 1
    Case ucsKwdElse, ucsKwdElseIf, ucsKwdNext, ucsKwdLoop, ucsKwdWend
        pvFailUnexpected
    Case Else
        pvFail ucsErrNotSupported, Param:=pvGetTokenText(m_lToken)
    End Select
End Sub

Private Sub pvParseAssignOrCall(ByVal lBlock As Long)
    Dim lStart          As Long
    Dim lTarget         As Long
    Dim lNode           As Long

    lStart = m_lToken
    If Not pvIsToken(ucsTokName) Then
        pvFail ucsErrExpected, Param:="name"
        Exit Sub
    End If
    lTarget = pvParseNamePath()
    If pvIsToken(ucsTokOpenParen) And pvIsIndexed(m_lToken) Then
        pvFail ucsErrNotSupported, Param:="Array"
        Exit Sub
    End If
    If pvAcceptToken(ucsTokEqual) Then
        lNode = pvAddNode(ucsNodAssign, lStart)
        pvAddChild lNode, lTarget
        pvAddChild lNode, pvParseExpression(1)
    Else
        lNode = pvAddNode(ucsNodCall, lStart)
        pvAddChild lNode, lTarget
        If Not pvIsStatementEnd() Then
            pvParseArguments lNode
        End If
        lTarget = lNode
        lNode = pvAddNode(ucsNodCallStatement, lStart)
        pvAddChild lNode, lTarget
    End If
    pvAddChild lBlock, lNode
End Sub

Private Function pvIsIndexed(ByVal lToken As Long) As Boolean
    Dim lDepth          As Long

    Do
        Select Case m_uTree.Tokens(lToken).Kind
        Case ucsTokOpenParen
            lDepth = lDepth + 1
        Case ucsTokCloseParen
            lDepth = lDepth - 1
        Case ucsTokEndOfLine, ucsTokEndOfFile
            Exit Function
        End Select
        lToken = lToken + 1
    Loop While lDepth > 0
    pvIsIndexed = (m_uTree.Tokens(lToken).Kind = ucsTokEqual)
End Function

Private Sub pvParseIf(ByVal lBlock As Long)
    Dim lStart          As Long
    Dim lNode           As Long
    Dim lBranch         As Long

    lStart = m_lToken
    lNode = pvAddNode(ucsNodIf, lStart)
    pvAddChild lBlock, lNode
    lBranch = pvParseBranch(lNode)
    If m_bFailed Then
        pvSkipToEndOfLine
    ElseIf Not pvIsToken(ucsTokEndOfLine) And Not pvIsToken(ucsTokEndOfFile) Then
        '--- everything is on one line
        pvParseInlineBlock lBranch
        If pvIsKeyword(ucsKwdElse) Then
            lBranch = pvAddNode(ucsNodBranch, m_lToken)
            pvAddChild lNode, lBranch
            m_lToken = m_lToken + 1
            pvParseInlineBlock lBranch
        End If
        Exit Sub
    End If
    Do
        pvFinishStatement
        pvParseBranchBlock lBranch
        If pvIsKeyword(ucsKwdElseIf) Then
            lBranch = pvParseBranch(lNode)
        ElseIf pvIsKeyword(ucsKwdElse) Then
            lBranch = pvAddNode(ucsNodBranch, m_lToken)
            pvAddChild lNode, lBranch
            m_lToken = m_lToken + 1
        Else
            Exit Do
        End If
    Loop
    m_uTree.Nodes(lNode).EndToken = m_lToken
    pvExpectEnd ucsKwdIf, lStart
End Sub

Private Function pvParseBranch(ByVal lParent As Long) As Long
    Dim lNode           As Long

    lNode = pvAddNode(ucsNodBranch, m_lToken)
    pvAddChild lParent, lNode
    m_lToken = m_lToken + 1
    pvAddChild lNode, pvParseExpression(1)
    pvExpectKeyword ucsKwdThen, "Then"
    pvParseBranch = lNode
End Function

Private Sub pvParseBranchBlock(ByVal lBranch As Long)
    Dim lBlock          As Long

    lBlock = pvAddNode(ucsNodBlock, m_lToken)
    pvAddChild lBranch, lBlock
    pvParseBlock lBlock
End Sub

Private Sub pvParseInlineBlock(ByVal lBranch As Long)
    Dim lBlock          As Long

    lBlock = pvAddNode(ucsNodBlock, m_lToken)
    pvAddChild lBranch, lBlock
    Do While Not m_bFailed
        If pvIsToken(ucsTokEndOfLine) Or pvIsToken(ucsTokEndOfFile) Or pvIsKeyword(ucsKwdElse) Then
            Exit Do
        End If
        If Not pvAcceptToken(ucsTokColon) Then
            pvParseStatement lBlock
            If Not pvIsStatementEnd() And Not pvIsKeyword(ucsKwdElse) Then
                pvFail ucsErrExpected, Param:="end of statement"
            End If
        End If
    Loop
End Sub

Private Sub pvParseFor(ByVal lBlock As Long)
    Dim lStart          As Long
    Dim lNode           As Long
    Dim lBody           As Long

    lStart = m_lToken
    lNode = pvAddNode(ucsNodFor, lStart)
    pvAddChild lBlock, lNode
    m_lToken = m_lToken + 1
    If pvIsToken(ucsTokName) Then
        '--- children are the variable, the block, start, end and optionally the step
        pvAddChild lNode, pvParseNamePath()
        lBody = pvAddNode(ucsNodBlock, m_lToken)
        pvAddChild lNode, lBody
        If pvExpectToken(ucsTokEqual, "=") Then
            pvAddChild lNode, pvParseExpression(1)
            If pvExpectKeyword(ucsKwdTo, "To") Then
                pvAddChild lNode, pvParseExpression(1)
                If pvAcceptKeyword(ucsKwdStep) Then
                    pvAddChild lNode, pvParseExpression(1)
                End If
            End If
        End If
    ElseIf pvIsKeyword(ucsKwdEach) Then
        pvFail ucsErrNotSupported, Param:="For Each"
    Else
        pvFail ucsErrExpected, Param:="name"
    End If
    If lBody = 0 Then
        lBody = pvAddNode(ucsNodBlock, m_lToken)
    End If
    pvFinishStatement
    pvParseBlock lBody
    m_uTree.Nodes(lNode).EndToken = m_lToken
    If Not m_bNextPending And Not pvAcceptKeyword(ucsKwdNext) Then
        pvFailNotClosed "Next", lStart
    ElseIf pvIsToken(ucsTokName) Then
        m_bNextPending = False
        If m_uTree.Tokens(m_lToken).NameId <> m_uTree.Nodes(m_uTree.Nodes(lNode).FirstChild).NameId Then
            pvFail ucsErrNextVariable, Param:=GetNameText(m_uTree.Nodes(m_uTree.Nodes(lNode).FirstChild).NameId)
        End If
        m_lToken = m_lToken + 1
        '--- Next with a list of variables ends the outer loops too
        If pvAcceptToken(ucsTokComma) Then
            m_bNextPending = pvIsToken(ucsTokName)
            If Not m_bNextPending Then
                pvFail ucsErrExpected, Param:="name"
            End If
        End If
    End If
End Sub

Private Sub pvParseDo(ByVal lBlock As Long)
    Dim lStart          As Long
    Dim lNode           As Long
    Dim lBody           As Long

    lStart = m_lToken
    lNode = pvAddNode(ucsNodDo, lStart)
    pvAddChild lBlock, lNode
    m_lToken = m_lToken + 1
    lBody = pvAddNode(ucsNodBlock, m_lToken)
    pvAddChild lNode, lBody
    pvParseLoopTest lNode, 0
    pvFinishStatement
    pvParseBlock lBody
    m_uTree.Nodes(lNode).EndToken = m_lToken
    If Not pvAcceptKeyword(ucsKwdLoop) Then
        pvFailNotClosed "Loop", lStart
    ElseIf lBody = m_uTree.Nodes(lNode).LastChild Then
        pvParseLoopTest lNode, ucsFlgTestAtEnd
    End If
End Sub

Private Sub pvParseLoopTest(ByVal lNode As Long, ByVal eFlags As UcsNodeFlagEnum)
    If pvAcceptKeyword(ucsKwdUntil) Then
        eFlags = eFlags Or ucsFlgUntil
    ElseIf Not pvAcceptKeyword(ucsKwdWhile) Then
        Exit Sub
    End If
    m_uTree.Nodes(lNode).Flags = eFlags
    pvAddChild lNode, pvParseExpression(1)
End Sub

Private Sub pvParseWhile(ByVal lBlock As Long)
    Dim lStart          As Long
    Dim lNode           As Long
    Dim lBody           As Long

    lStart = m_lToken
    '--- Exit Do does not apply to While, hence the separate name
    lNode = pvAddNode(ucsNodDo, lStart)
    m_uTree.Nodes(lNode).NameId = ucsKwdWhile
    pvAddChild lBlock, lNode
    m_lToken = m_lToken + 1
    lBody = pvAddNode(ucsNodBlock, m_lToken)
    pvAddChild lNode, lBody
    pvAddChild lNode, pvParseExpression(1)
    pvFinishStatement
    pvParseBlock lBody
    m_uTree.Nodes(lNode).EndToken = m_lToken
    If Not pvAcceptKeyword(ucsKwdWend) Then
        pvFailNotClosed "Wend", lStart
    End If
End Sub

Private Sub pvParseExit(ByVal lBlock As Long)
    Dim lNode           As Long

    lNode = pvAddNode(ucsNodExit, m_lToken)
    m_lToken = m_lToken + 1
    If pvIsToken(ucsTokKeyword) Then
        Select Case m_uTree.Tokens(m_lToken).NameId
        Case ucsKwdSub, ucsKwdFunction, ucsKwdFor, ucsKwdDo
            m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
            pvAddChild lBlock, lNode
            m_lToken = m_lToken + 1
            Exit Sub
        End Select
    End If
    pvFail ucsErrExpected, Param:="Do, For, Function or Sub"
End Sub

'--- expressions

Private Function pvParseExpression(ByVal lPriority As Long) As Long
    Dim lLeft           As Long
    Dim eOperator       As UcsOperatorEnum
    Dim lOperator       As Long
    Dim lNode           As Long

    If pvIsKeyword(ucsKwdNot) Then
        lLeft = pvParseUnary(ucsOprNot, LNG_PRIORITY_NOT)
    ElseIf pvIsToken(ucsTokMinus) Then
        lLeft = pvParseUnary(ucsOprNeg, LNG_PRIORITY_NEG)
    ElseIf pvAcceptToken(ucsTokPlus) Then
        lLeft = pvParseExpression(LNG_PRIORITY_NEG)
    Else
        lLeft = pvParsePrimary()
    End If
    Do While Not m_bFailed
        eOperator = pvGetOperator(lOperator)
        If eOperator = ucsOprNone Or lOperator < lPriority Then
            Exit Do
        End If
        lNode = pvAddNode(ucsNodBinary, m_lToken)
        m_uTree.Nodes(lNode).Operator = eOperator
        m_lToken = m_lToken + 1
        pvAddChild lNode, lLeft
        pvAddChild lNode, pvParseExpression(lOperator + 1)
        lLeft = lNode
    Loop
    pvParseExpression = lLeft
End Function

Private Function pvParseUnary(ByVal eOperator As UcsOperatorEnum, ByVal lPriority As Long) As Long
    pvParseUnary = pvAddNode(ucsNodUnary, m_lToken)
    m_uTree.Nodes(pvParseUnary).Operator = eOperator
    m_lToken = m_lToken + 1
    pvAddChild pvParseUnary, pvParseExpression(lPriority)
End Function

Private Function pvParsePrimary() As Long
    Dim lNode           As Long
    Dim lCall           As Long

    If pvIsToken(ucsTokLiteral) Then
        lNode = pvAddNode(ucsNodLiteral, m_lToken)
        m_uTree.Nodes(lNode).DataType = m_uTree.Tokens(m_lToken).DataType
        m_uTree.Nodes(lNode).Value = m_uTree.Tokens(m_lToken).Value
        m_lToken = m_lToken + 1
    ElseIf pvIsKeyword(ucsKwdTrue) Or pvIsKeyword(ucsKwdFalse) Then
        lNode = pvAddNode(ucsNodLiteral, m_lToken)
        m_uTree.Nodes(lNode).DataType = ucsTypBool
        m_uTree.Nodes(lNode).Value = pvIsKeyword(ucsKwdTrue)
        m_lToken = m_lToken + 1
    ElseIf pvIsToken(ucsTokOpenParen) Then
        lNode = pvAddNode(ucsNodParen, m_lToken)
        m_lToken = m_lToken + 1
        pvAddChild lNode, pvParseExpression(1)
        pvExpectToken ucsTokCloseParen, ")"
    ElseIf pvIsToken(ucsTokName) Then
        lNode = pvParseNamePath()
        If pvIsToken(ucsTokOpenParen) Then
            lCall = pvAddNode(ucsNodCall, m_uTree.Nodes(lNode).Token)
            pvAddChild lCall, lNode
            m_lToken = m_lToken + 1
            If Not pvAcceptToken(ucsTokCloseParen) Then
                pvParseArguments lCall
                pvExpectToken ucsTokCloseParen, ")"
            End If
            lNode = lCall
        End If
    ElseIf pvIsStatementEnd() Or pvIsToken(ucsTokKeyword) Then
        pvFail ucsErrExpected, Param:="expression"
    Else
        pvFailUnexpected
    End If
    pvParsePrimary = lNode
End Function

Private Function pvParseNamePath() As Long
    Dim lNode           As Long
    Dim lMember         As Long

    lNode = pvAddNode(ucsNodName, m_lToken)
    m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
    m_lToken = m_lToken + 1
    Do While pvAcceptToken(ucsTokDot)
        If Not pvIsToken(ucsTokName) And Not pvIsToken(ucsTokKeyword) Then
            pvFail ucsErrExpected, Param:="name"
            Exit Do
        End If
        lMember = pvAddNode(ucsNodMember, m_lToken)
        m_uTree.Nodes(lMember).NameId = m_uTree.Tokens(m_lToken).NameId
        pvAddChild lMember, lNode
        m_lToken = m_lToken + 1
        lNode = lMember
    Loop
    pvParseNamePath = lNode
End Function

Private Sub pvParseArguments(ByVal lCall As Long)
    Do
        pvAddChild lCall, pvParseExpression(1)
    Loop While pvAcceptToken(ucsTokComma)
End Sub

Private Function pvGetOperator(lPriority As Long) As UcsOperatorEnum
    lPriority = 7
    Select Case m_uTree.Tokens(m_lToken).Kind
    Case ucsTokEqual
        pvGetOperator = ucsOprEq
    Case ucsTokNotEqual
        pvGetOperator = ucsOprNe
    Case ucsTokLess
        pvGetOperator = ucsOprLt
    Case ucsTokLessEqual
        pvGetOperator = ucsOprLe
    Case ucsTokGreater
        pvGetOperator = ucsOprGt
    Case ucsTokGreaterEqual
        pvGetOperator = ucsOprGe
    Case ucsTokConcat
        lPriority = 8
        pvGetOperator = ucsOprConcat
    Case ucsTokPlus
        lPriority = 9
        pvGetOperator = ucsOprAdd
    Case ucsTokMinus
        lPriority = 9
        pvGetOperator = ucsOprSub
    Case ucsTokIntDivide
        lPriority = 11
        pvGetOperator = ucsOprIDiv
    Case ucsTokMultiply
        lPriority = 12
        pvGetOperator = ucsOprMul
    Case ucsTokDivide
        lPriority = 12
        pvGetOperator = ucsOprDiv
    Case ucsTokPower
        lPriority = 14
        pvGetOperator = ucsOprPow
    Case ucsTokKeyword
        Select Case m_uTree.Tokens(m_lToken).NameId
        Case ucsKwdImp
            lPriority = 1
            pvGetOperator = ucsOprImp
        Case ucsKwdEqv
            lPriority = 2
            pvGetOperator = ucsOprEqv
        Case ucsKwdXor
            lPriority = 3
            pvGetOperator = ucsOprXor
        Case ucsKwdOr
            lPriority = 4
            pvGetOperator = ucsOprOr
        Case ucsKwdAnd
            lPriority = 5
            pvGetOperator = ucsOprAnd
        Case ucsKwdMod
            lPriority = 10
            pvGetOperator = ucsOprMod
        End Select
    End Select
End Function

'--- tokens and nodes

Private Function pvIsToken(ByVal eKind As UcsTokenEnum) As Boolean
    pvIsToken = (m_uTree.Tokens(m_lToken).Kind = eKind)
End Function

Private Function pvIsKeyword(ByVal eKeyword As UcsKeywordEnum) As Boolean
    If m_uTree.Tokens(m_lToken).Kind = ucsTokKeyword Then
        pvIsKeyword = (m_uTree.Tokens(m_lToken).NameId = eKeyword)
    End If
End Function

Private Function pvIsStatementEnd() As Boolean
    pvIsStatementEnd = (m_uTree.Tokens(m_lToken).Kind <= ucsTokColon)
End Function

Private Function pvAcceptToken(ByVal eKind As UcsTokenEnum) As Boolean
    If m_uTree.Tokens(m_lToken).Kind = eKind And Not m_bFailed Then
        m_lToken = m_lToken + 1
        pvAcceptToken = True
    End If
End Function

Private Function pvAcceptKeyword(ByVal eKeyword As UcsKeywordEnum) As Boolean
    If pvIsKeyword(eKeyword) And Not m_bFailed Then
        m_lToken = m_lToken + 1
        pvAcceptKeyword = True
    End If
End Function

Private Function pvExpectToken(ByVal eKind As UcsTokenEnum, sText As String) As Boolean
    pvExpectToken = pvAcceptToken(eKind)
    If Not pvExpectToken Then
        pvFail ucsErrExpected, Param:=sText
    End If
End Function

Private Function pvExpectKeyword(ByVal eKeyword As UcsKeywordEnum, sText As String) As Boolean
    pvExpectKeyword = pvAcceptKeyword(eKeyword)
    If Not pvExpectKeyword Then
        pvFail ucsErrExpected, Param:=sText
    End If
End Function

Private Sub pvExpectEnd(ByVal eKeyword As UcsKeywordEnum, ByVal lStart As Long)
    If pvIsKeyword(ucsKwdEnd) And m_uTree.Tokens(m_lToken + 1).NameId = eKeyword Then
        m_lToken = m_lToken + 2
    Else
        pvFailNotClosed "End " & GetNameText(eKeyword), lStart
    End If
End Sub

Private Function pvSkipSeparator() As Boolean
    If pvIsToken(ucsTokEndOfLine) Or pvIsToken(ucsTokColon) Then
        m_lToken = m_lToken + 1
        pvSkipSeparator = True
    End If
End Function

Private Sub pvSkipToEndOfLine()
    Do While Not pvIsToken(ucsTokEndOfLine) And Not pvIsToken(ucsTokEndOfFile)
        m_lToken = m_lToken + 1
    Loop
End Sub

Private Sub pvDropPendingNext()
    If m_bNextPending Then
        m_bNextPending = False
        pvFailUnexpected
    End If
End Sub

Private Sub pvFinishStatement()
    '--- after a missing end of a block the current line belongs to an outer block
    If m_bNotClosed Or m_bNextPending Then
        m_bNotClosed = False
        Exit Sub
    End If
    If Not m_bFailed And Not pvIsStatementEnd() Then
        pvFail ucsErrExpected, Param:="end of statement"
    End If
    If m_bFailed Then
        pvSkipToEndOfLine
        m_bFailed = False
    End If
End Sub

Private Sub pvFail(ByVal eNumber As UcsErrorEnum, Optional Param As String)
    If Not m_bFailed Then
        m_bFailed = True
        '--- the scanner has already reported invalid characters
        If Not pvIsToken(ucsTokInvalid) Then
            AddDiagnostic m_uDiags, eNumber, m_uTree.Tokens(m_lToken).Line, m_uTree.Tokens(m_lToken).Column, Param:=Param
        End If
    End If
End Sub

Private Sub pvFailUnexpected()
    pvFail ucsErrUnexpected, Param:=pvGetTokenText(m_lToken)
End Sub

Private Sub pvFailNotClosed(sText As String, ByVal lStart As Long)
    If Not m_bFailed Then
        AddDiagnostic m_uDiags, ucsErrNotClosed, m_uTree.Tokens(lStart).Line, m_uTree.Tokens(lStart).Column, Param:=sText
    End If
    '--- continue with whatever is here instead of the missing line
    m_bFailed = False
    m_bNotClosed = True
End Sub

Private Function pvGetTokenText(ByVal lToken As Long) As String
    With m_uTree.Tokens(lToken)
        Select Case .Kind
        Case ucsTokName, ucsTokKeyword
            pvGetTokenText = GetNameText(.NameId)
        Case ucsTokLiteral
            pvGetTokenText = CStr(.Value)
        Case ucsTokOpenParen
            pvGetTokenText = "("
        Case ucsTokCloseParen
            pvGetTokenText = ")"
        Case ucsTokComma
            pvGetTokenText = ","
        Case ucsTokDot
            pvGetTokenText = "."
        Case ucsTokEndOfLine, ucsTokEndOfFile
            pvGetTokenText = "end of line"
        Case Else
            pvGetTokenText = "operator"
        End Select
    End With
End Function

Private Function pvAddNode(ByVal eKind As UcsNodeEnum, ByVal lToken As Long) As Long
    If m_uTree.NodeCount = UBound(m_uTree.Nodes) Then
        ReDim Preserve m_uTree.Nodes(1 To 2 * m_uTree.NodeCount) As UcsNode
    End If
    m_uTree.NodeCount = m_uTree.NodeCount + 1
    m_uTree.Nodes(m_uTree.NodeCount).Kind = eKind
    m_uTree.Nodes(m_uTree.NodeCount).Token = lToken
    pvAddNode = m_uTree.NodeCount
End Function

Private Sub pvAddChild(ByVal lParent As Long, ByVal lChild As Long)
    If lChild = 0 Then
        Exit Sub
    End If
    If m_uTree.Nodes(lParent).FirstChild = 0 Then
        m_uTree.Nodes(lParent).FirstChild = lChild
    Else
        m_uTree.Nodes(m_uTree.Nodes(lParent).LastChild).NextNode = lChild
    End If
    m_uTree.Nodes(lParent).LastChild = lChild
End Sub
