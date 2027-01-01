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
Private Const STR_POINTER_ENUM          As String = "LongPtr constants"

'--- source
Private m_uTree                     As UcsSyntaxTree
Private m_uDiags                    As UcsDiagnostics
Private m_lToken                    As Long
'--- statement
Private m_bFailed                   As Boolean
Private m_bNotClosed                As Boolean
Private m_bNextPending              As Boolean
Private m_bLabelAlone               As Boolean
Private m_lStartBlock               As Long

Private Enum UcsPathEnum
    ucsPthValue
    ucsPthTarget
    ucsPthReDim
    ucsPthName
End Enum

'=========================================================================
' Functions
'=========================================================================

Public Sub ParseSource(sText As String, uTree As UcsSyntaxTree, uDiags As UcsDiagnostics)
    Dim uEmpty          As UcsSyntaxTree
    Dim lFirst          As Long

    m_uTree = uEmpty
    m_uDiags = uDiags
    lFirst = m_uDiags.Count + 1
    ScanSource sText, m_uTree, m_uDiags
    ApplyConditions m_uTree, m_uDiags, lFirst
    ReDim m_uTree.Nodes(0 To 1024) As UcsNode
    m_lToken = 1
    m_bFailed = False
    m_bNotClosed = False
    m_bNextPending = False
    pvParseModule
    SwapTrees uTree, m_uTree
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
            pvParseModuleStatement m_uTree.Root
            pvDropPendingNext
            pvFinishStatement
        End If
    Loop
    m_uTree.Nodes(lStart).EndToken = m_lToken
End Sub

Private Sub pvParseModuleStatement(ByVal lParent As Long)
    Dim eFlags          As UcsNodeFlagEnum

    If pvParseAttribute(lParent) Then
        Exit Sub
    End If
    If pvIsKeyword(ucsKwdDim) Then
        m_lToken = m_lToken + 1
        pvParseVariables lParent, ucsFlgPrivate
        Exit Sub
    End If
    eFlags = pvParseModifiers()
    If pvIsToken(ucsTokKeyword) Then
        If pvParseDeclaration(lParent, eFlags) Then
            Exit Sub
        End If
    End If
    If eFlags <> 0 Then
        pvParseVariables lParent, eFlags
    ElseIf lParent = m_uTree.Root Then
        pvParseStatement m_lStartBlock
    Else
        pvFailUnexpected
    End If
End Sub

Private Function pvParseAttribute(ByVal lParent As Long) As Boolean
    Dim lNode           As Long
    Dim lPath           As Long

    If Not pvIsToken(ucsTokName) Or m_uTree.Tokens(m_lToken).IsBracketed Or m_uTree.Tokens(m_lToken + 1).Kind <> ucsTokName Then
        Exit Function
    End If
    Select Case LCase$(GetNameText(m_uTree.Tokens(m_lToken).NameId))
    Case "defobj", "defbool", "defbyte", "defint", "deflng", "defcur", "defsng", "defdbl", "defdate", "defstr", "defvar"
        pvSkipToEndOfLine
        pvParseAttribute = True
    Case "attribute"
        lNode = pvAddNode(ucsNodAttribute, m_lToken)
        m_lToken = m_lToken + 1
        lPath = pvParsePath(ucsPthValue)
        m_uTree.Nodes(lNode).NameId = m_uTree.Nodes(lPath).NameId
        If m_uTree.Nodes(lPath).Kind = ucsNodCall Then
            '--- Attribute Res.Icon(1) = "shop.ico"
            m_uTree.Nodes(lNode).NameId = m_uTree.Nodes(m_uTree.Nodes(lPath).FirstChild).NameId
        End If
        pvAddChild lNode, lPath
        If pvExpectToken(ucsTokEqual, "=") Then
            Do
                pvAddChild lNode, pvParseExpression(1)
            Loop While pvAcceptToken(ucsTokComma)
        End If
        pvAddChild lParent, lNode
        pvParseAttribute = True
    End Select
End Function

Private Function pvParseModifiers() As UcsNodeFlagEnum
    Do While pvIsToken(ucsTokKeyword) Or pvIsPartial()
        Select Case IIf(pvIsPartial(), 0, m_uTree.Tokens(m_lToken).NameId)
        Case 0
            pvParseModifiers = pvParseModifiers Or ucsFlgPartial
        Case ucsKwdPublic
            pvParseModifiers = pvParseModifiers Or ucsFlgPublic
        Case ucsKwdPrivate
            pvParseModifiers = pvParseModifiers Or ucsFlgPrivate
        Case ucsKwdFriend
            pvParseModifiers = pvParseModifiers Or ucsFlgFriend
        Case ucsKwdStatic
            pvParseModifiers = pvParseModifiers Or ucsFlgStatic
        Case Else
            Exit Do
        End Select
        m_lToken = m_lToken + 1
    Loop
End Function

'--- the word belongs to the language only in front of Class
Private Function pvIsPartial() As Boolean
    If pvIsWord("partial") Then
        pvIsPartial = (m_uTree.Tokens(m_lToken + 1).Kind = ucsTokKeyword And m_uTree.Tokens(m_lToken + 1).NameId = ucsKwdClass)
    End If
End Function

Private Function pvParseDeclaration(ByVal lParent As Long, ByVal eFlags As UcsNodeFlagEnum) As Boolean
    pvParseDeclaration = True
    Select Case m_uTree.Tokens(m_lToken).NameId
    Case ucsKwdConst
        m_lToken = m_lToken + 1
        pvParseConstants lParent, eFlags
    Case ucsKwdSub, ucsKwdFunction, ucsKwdProperty
        pvParseProcedure lParent, eFlags
    Case ucsKwdType
        pvParseMembers lParent, eFlags, ucsNodType, ucsKwdType
    Case ucsKwdEnum
        pvParseMembers lParent, eFlags, ucsNodEnum, ucsKwdEnum
    Case ucsKwdDeclare
        pvParseDeclare lParent, eFlags
    Case ucsKwdClass
        If lParent <> m_uTree.Root Then
            pvFailUnexpected
        Else
            pvParseClass lParent, eFlags
        End If
    Case ucsKwdEvent
        pvParseEvent lParent
    Case ucsKwdImplements
        pvParseImplements lParent
    Case ucsKwdImport
        pvParseImport lParent
    Case ucsKwdOption
        pvParseOption lParent
    Case Else
        pvParseDeclaration = False
    End Select
End Function

Private Sub pvParseVariables(ByVal lParent As Long, ByVal eFlags As UcsNodeFlagEnum)
    Dim bModule         As Boolean
    Dim lNode           As Long
    Dim lAssign         As Long
    Dim lTarget         As Long

    bModule = (lParent = m_uTree.Root)
    Do
        lNode = pvParseTypedName(ucsNodVariable, eFlags)
        If lNode = 0 Then
            Exit Do
        End If
        pvAddChild lParent, lNode
        If Not pvIsToken(ucsTokEqual) Or (bModule And (m_uTree.Nodes(lNode).Flags And (ucsFlgArray Or ucsFlgWithEvents)) <> 0) Then
            pvCheckHasType lNode
        End If
        If pvIsToken(ucsTokEqual) And m_uTree.Nodes(lParent).Kind <> ucsNodClass And (m_uTree.Nodes(lNode).Flags And ucsFlgStatic) = 0 Then
            m_lToken = m_lToken + 1
            If bModule Then
                '--- the start code assigns the initial values of module variables
                lAssign = pvAddNode(ucsNodAssign, m_uTree.Nodes(lNode).Token)
                m_uTree.Nodes(lAssign).Flags = ucsFlgPrivate
                m_uTree.Nodes(lAssign).DataType = ucsTypNone
                lTarget = pvAddNode(ucsNodName, m_uTree.Nodes(lNode).Token)
                m_uTree.Nodes(lTarget).NameId = m_uTree.Nodes(lNode).NameId
                pvAddChild lAssign, lTarget
                pvAddChild lAssign, pvParseExpression(1)
                pvAddChild m_lStartBlock, lAssign
            Else
                pvAddChild lNode, pvParseExpression(1)
            End If
        End If
    Loop While pvAcceptToken(ucsTokComma)
End Sub

Private Sub pvParseConstants(ByVal lParent As Long, ByVal eFlags As UcsNodeFlagEnum)
    Dim lNode           As Long

    Do
        lNode = pvParseTypedName(ucsNodConstant, eFlags)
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

Private Function pvParseTypedName(ByVal eKind As UcsNodeEnum, ByVal eFlags As UcsNodeFlagEnum) As Long
    Dim lNode           As Long

    If pvAcceptKeyword(ucsKwdWithEvents) Then
        eFlags = eFlags Or ucsFlgWithEvents
    End If
    '--- fields are always written after a dot, so they can be reserved words
    If Not pvIsToken(ucsTokName) And Not (eKind = ucsNodField And pvIsToken(ucsTokKeyword)) Then
        pvFail ucsErrExpected, Param:="name"
        Exit Function
    End If
    lNode = pvAddNode(eKind, m_lToken)
    m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
    m_uTree.Nodes(lNode).DataType = m_uTree.Tokens(m_lToken).DataType
    m_uTree.Nodes(lNode).Flags = eFlags
    m_lToken = m_lToken + 1
    If pvIsToken(ucsTokOpenParen) Then
        m_uTree.Nodes(lNode).Flags = eFlags Or ucsFlgArray
        m_uTree.Nodes(lNode).Bounds = pvParseBounds()
    End If
    pvParseAsType lNode
    pvParseTypedName = lNode
End Function

'--- the bounds of one dimension are the upper one, or the lower and the upper one
Private Function pvParseBounds() As Long
    Dim lNode           As Long
    Dim lItem           As Long

    lNode = pvAddNode(ucsNodBounds, m_lToken)
    m_lToken = m_lToken + 1
    If Not pvAcceptToken(ucsTokCloseParen) Then
        Do
            lItem = pvAddNode(ucsNodBound, m_lToken)
            pvAddChild lNode, lItem
            pvAddChild lItem, pvParseExpression(1)
            If pvAcceptKeyword(ucsKwdTo) Then
                pvAddChild lItem, pvParseExpression(1)
            End If
        Loop While pvAcceptToken(ucsTokComma)
        pvExpectToken ucsTokCloseParen, ")"
    End If
    pvParseBounds = lNode
End Function

Private Sub pvParseAsType(ByVal lNode As Long)
    Dim lType           As Long

    If Not pvIsKeyword(ucsKwdAs) Or m_bFailed Then
        Exit Sub
    End If
    If m_uTree.Nodes(lNode).DataType <> ucsTypNone Then
        pvFail ucsErrUnexpected, Param:="As"
        Exit Sub
    End If
    m_lToken = m_lToken + 1
    If pvAcceptKeyword(ucsKwdNew) Then
        m_uTree.Nodes(lNode).Flags = m_uTree.Nodes(lNode).Flags Or ucsFlgNew
    End If
    lType = pvParseTypeName()
    If lType <> 0 Then
        m_uTree.Nodes(lNode).TypeNode = lType
        m_uTree.Nodes(lNode).DataType = m_uTree.Nodes(lType).DataType
    End If
End Sub

'--- built-in types have DataType, others NameId, and fixed-length strings the length as a child
Private Function pvParseTypeName() As Long
    Dim lNode           As Long
    Dim eType           As UcsDataTypeEnum
    Dim lPath           As Long

    '--- no node after an error
    lNode = pvAddNode(ucsNodTypeName, m_lToken)
    eType = ucsTypNone
    If pvIsToken(ucsTokName) Then
        lPath = pvParsePath(ucsPthName)
        m_uTree.Nodes(lNode).NameId = m_uTree.Nodes(lPath).NameId
        pvAddChild lNode, lPath
    Else
        If pvIsToken(ucsTokKeyword) Then
            eType = GetKeywordType(m_uTree.Tokens(m_lToken).NameId)
        End If
        If eType = ucsTypNone Then
            pvFail ucsErrExpected, Param:="type"
            Exit Function
        End If
        m_lToken = m_lToken + 1
        If eType = ucsTypStr Then
            If pvAcceptToken(ucsTokMultiply) Then
                pvAddChild lNode, pvParsePrimary()
                eType = ucsTypNone
            End If
        End If
    End If
    m_uTree.Nodes(lNode).DataType = eType
    pvParseTypeName = lNode
End Function

Private Sub pvCheckHasType(ByVal lNode As Long)
    If m_uTree.Nodes(lNode).DataType = ucsTypNone And m_uTree.Nodes(lNode).TypeNode = 0 Then
        pvFail ucsErrMissingType, Param:=GetNameText(m_uTree.Nodes(lNode).NameId)
    End If
End Sub

Private Sub pvParseProcedure(ByVal lParent As Long, ByVal eFlags As UcsNodeFlagEnum)
    Dim lStart          As Long
    Dim eKeyword        As UcsKeywordEnum
    Dim lNode           As Long
    Dim lBlock          As Long

    lStart = m_lToken
    eKeyword = m_uTree.Tokens(m_lToken).NameId
    m_lToken = m_lToken + 1
    If eKeyword = ucsKwdProperty Then
        If pvAcceptKeyword(ucsKwdLet) Then
            eFlags = eFlags Or ucsFlgLet
        ElseIf pvAcceptKeyword(ucsKwdSet) Then
            eFlags = eFlags Or ucsFlgSet
        ElseIf pvAcceptWord("get") Then
            eFlags = eFlags Or ucsFlgGet
        Else
            pvFail ucsErrExpected, Param:="Get, Let or Set"
        End If
    End If
    lNode = pvAddNode(ucsNodProcedure, lStart)
    m_uTree.Nodes(lNode).DataType = ucsTypNone
    m_uTree.Nodes(lNode).Flags = eFlags
    pvAddChild lParent, lNode
    If pvIsMemberName(lParent) Then
        pvParseSignature lNode, eKeyword = ucsKwdFunction Or (eFlags And ucsFlgGet) <> 0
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

'--- members of a class can be reserved words, because outside of it they are written after a dot
Private Function pvIsMemberName(ByVal lParent As Long) As Boolean
    pvIsMemberName = pvIsToken(ucsTokName) Or (m_uTree.Nodes(lParent).Kind = ucsNodClass And pvIsToken(ucsTokKeyword))
End Function

Private Sub pvParseSignature(ByVal lNode As Long, ByVal bHasResult As Boolean)
    m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
    m_uTree.Nodes(lNode).Token = m_lToken
    m_uTree.Nodes(lNode).DataType = m_uTree.Tokens(m_lToken).DataType
    m_lToken = m_lToken + 1
    If pvAcceptWord("cdecl") Then
        m_uTree.Nodes(lNode).Flags = m_uTree.Nodes(lNode).Flags Or ucsFlgCDecl
    End If
    If m_uTree.Nodes(lNode).Kind = ucsNodDeclare Then
        If pvAcceptWord("lib") Then
            pvAddChild lNode, pvParseLibraryName()
        Else
            pvFail ucsErrExpected, Param:="Lib"
        End If
        If pvAcceptWord("alias") Then
            pvAddChild lNode, pvParseLibraryName()
        End If
    End If
    If pvAcceptToken(ucsTokOpenParen) Then
        pvParseParameters lNode
    End If
    If bHasResult Then
        pvParseAsType lNode
        If m_uTree.Nodes(lNode).TypeNode <> 0 And pvAcceptToken(ucsTokOpenParen) Then
            pvExpectToken ucsTokCloseParen, ")"
            m_uTree.Nodes(lNode).Flags = m_uTree.Nodes(lNode).Flags Or ucsFlgArray
        End If
        pvCheckHasType lNode
    End If
End Sub

Private Function pvParseLibraryName() As Long
    If pvIsToken(ucsTokName) Then
        pvParseLibraryName = pvParsePath(ucsPthName)
    ElseIf pvIsToken(ucsTokLiteral) Then
        pvParseLibraryName = pvParsePrimary()
    Else
        pvFail ucsErrExpected, Param:="name of a file"
    End If
End Function

Private Sub pvParseParameters(ByVal lParent As Long)
    Dim eFlags          As UcsNodeFlagEnum
    Dim lNode           As Long

    If pvAcceptToken(ucsTokCloseParen) Then
        Exit Sub
    End If
    Do
        eFlags = 0
        If pvAcceptKeyword(ucsKwdOptional) Then
            eFlags = ucsFlgOptional
        End If
        If pvAcceptKeyword(ucsKwdByVal) Then
            eFlags = eFlags Or ucsFlgByVal
        ElseIf Not pvAcceptKeyword(ucsKwdByRef) Then
            If pvAcceptKeyword(ucsKwdParamArray) Then
                eFlags = eFlags Or ucsFlgParamArray
            End If
        End If
        lNode = pvParseTypedName(ucsNodParameter, eFlags)
        If lNode = 0 Then
            Exit Sub
        End If
        pvAddChild lParent, lNode
        pvCheckHasType lNode
        If pvAcceptToken(ucsTokEqual) Then
            If (eFlags And ucsFlgOptional) = 0 Then
                pvFail ucsErrUnexpected, Param:="="
            End If
            pvAddChild lNode, pvParseExpression(1)
        End If
    Loop While pvAcceptToken(ucsTokComma)
    pvExpectToken ucsTokCloseParen, ")"
End Sub

'--- the children are the names of the library and of the function, then the parameters
Private Sub pvParseDeclare(ByVal lParent As Long, ByVal eFlags As UcsNodeFlagEnum)
    Dim lNode           As Long
    Dim bHasResult      As Boolean

    m_lToken = m_lToken + 1
    Do
        If pvAcceptWord("ansi") Then
            eFlags = eFlags Or ucsFlgAnsi
        ElseIf Not pvAcceptWord("ptrsafe") Then
            Exit Do
        End If
    Loop
    bHasResult = pvAcceptKeyword(ucsKwdFunction)
    If Not bHasResult Then
        pvExpectKeyword ucsKwdSub, "Function or Sub"
    End If
    If Not pvIsToken(ucsTokName) Then
        pvFail ucsErrExpected, Param:="name"
        Exit Sub
    End If
    lNode = pvAddNode(ucsNodDeclare, m_lToken)
    m_uTree.Nodes(lNode).Flags = eFlags
    pvAddChild lParent, lNode
    pvParseSignature lNode, bHasResult
    m_uTree.Nodes(lNode).EndToken = m_lToken - 1
End Sub

'--- Type and Enum
Private Sub pvParseMembers(ByVal lParent As Long, ByVal eFlags As UcsNodeFlagEnum, ByVal eKind As UcsNodeEnum, ByVal eKeyword As UcsKeywordEnum)
    Dim lStart          As Long
    Dim lNode           As Long
    Dim lMember         As Long
    Dim bIsPointer      As Boolean

    lStart = m_lToken
    m_lToken = m_lToken + 1
    lNode = pvAddNode(eKind, m_lToken)
    m_uTree.Nodes(lNode).Flags = eFlags
    If eKind = ucsNodEnum And pvIsKeyword(ucsKwdLongPtr) Then
        '--- programs for VB6 declare the type like this. Only its constants are used here
        bIsPointer = True
        m_uTree.Nodes(lNode).NameId = InternName(STR_POINTER_ENUM)
        m_lToken = m_lToken + 1
    Else
        pvAddChild lParent, lNode
        If pvIsToken(ucsTokName) Then
            m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
            m_lToken = m_lToken + 1
        Else
            pvFail ucsErrExpected, Param:="name"
        End If
    End If
    pvFinishStatement
    Do While Not pvIsToken(ucsTokEndOfFile)
        If Not pvSkipSeparator() Then
            If m_uTree.Tokens(m_lToken + 1).Kind = ucsTokKeyword And m_uTree.Tokens(m_lToken + 1).NameId = ucsKwdAs Then
                '--- a field can have any name
            ElseIf pvIsKeyword(ucsKwdEnd) Or pvIsKeyword(ucsKwdPublic) Or pvIsKeyword(ucsKwdPrivate) Or pvIsKeyword(ucsKwdSub) Or pvIsKeyword(ucsKwdFunction) Then
                Exit Do
            End If
            lMember = pvParseTypedName(IIf(eKind = ucsNodType, ucsNodField, ucsNodConstant), eFlags)
            If lMember <> 0 Then
                pvAddChild lNode, lMember
                If bIsPointer And Left$(GetNameText(m_uTree.Nodes(lMember).NameId), 1) <> "_" Then
                    pvAddChild lParent, lNode
                    bIsPointer = False
                End If
                If eKind = ucsNodType Then
                    pvCheckHasType lMember
                Else
                    m_uTree.Nodes(lMember).DataType = ucsTypLong
                    If pvAcceptToken(ucsTokEqual) Then
                        pvAddChild lMember, pvParseExpression(1)
                    End If
                End If
            End If
            pvFinishStatement
        End If
    Loop
    m_uTree.Nodes(lNode).EndToken = m_lToken
    pvExpectEnd eKeyword, lStart
End Sub

Private Sub pvParseClass(ByVal lParent As Long, ByVal eFlags As UcsNodeFlagEnum)
    Dim lStart          As Long
    Dim lNode           As Long

    lStart = m_lToken
    m_lToken = m_lToken + 1
    lNode = pvAddNode(ucsNodClass, m_lToken)
    m_uTree.Nodes(lNode).Flags = eFlags
    pvAddChild lParent, lNode
    If pvIsToken(ucsTokName) Then
        m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
        m_lToken = m_lToken + 1
    Else
        pvFail ucsErrExpected, Param:="name"
    End If
    pvFinishStatement
    Do While Not pvIsToken(ucsTokEndOfFile) And Not pvIsKeyword(ucsKwdClass)
        If pvIsKeyword(ucsKwdEnd) And m_uTree.Tokens(m_lToken + 1).NameId = ucsKwdClass Then
            Exit Do
        ElseIf Not pvSkipSeparator() Then
            pvParseModuleStatement lNode
            pvDropPendingNext
            pvFinishStatement
        End If
    Loop
    m_uTree.Nodes(lNode).EndToken = m_lToken
    pvExpectEnd ucsKwdClass, lStart
    If pvIsPredeclared(lNode) And (eFlags And ucsFlgPartial) = 0 Then
        pvAddPredeclared lParent, lNode
    End If
End Sub

'--- Attribute VB_PredeclaredId = True
Private Function pvIsPredeclared(ByVal lClass As Long) As Boolean
    Dim lNode           As Long
    Dim lValue          As Long

    lNode = m_uTree.Nodes(lClass).FirstChild
    Do While lNode <> 0
        If m_uTree.Nodes(lNode).Kind = ucsNodAttribute Then
            If LCase$(GetNameText(m_uTree.Nodes(lNode).NameId)) = "vb_predeclaredid" Then
                lValue = m_uTree.Nodes(lNode).LastChild
                If m_uTree.Nodes(lValue).Kind = ucsNodLiteral Then
                    pvIsPredeclared = CBool(m_uTree.Nodes(lValue).Value)
                End If
            End If
        End If
        lNode = m_uTree.Nodes(lNode).NextNode
    Loop
End Function

'--- the class name is also a variable, as if by Dim Name As New Name
Private Sub pvAddPredeclared(ByVal lParent As Long, ByVal lClass As Long)
    Dim lNode           As Long
    Dim lType           As Long
    Dim lPath           As Long

    lNode = pvAddNode(ucsNodVariable, m_uTree.Nodes(lClass).Token)
    m_uTree.Nodes(lNode).NameId = m_uTree.Nodes(lClass).NameId
    m_uTree.Nodes(lNode).Flags = ucsFlgNew Or IIf((m_uTree.Nodes(lClass).Flags And ucsFlgPrivate) <> 0, ucsFlgPrivate, ucsFlgPublic)
    m_uTree.Nodes(lNode).DataType = ucsTypNone
    m_uTree.Nodes(lNode).EndToken = m_uTree.Nodes(lClass).Token
    lType = pvAddNode(ucsNodTypeName, m_uTree.Nodes(lClass).Token)
    m_uTree.Nodes(lType).NameId = m_uTree.Nodes(lClass).NameId
    m_uTree.Nodes(lType).DataType = ucsTypNone
    lPath = pvAddNode(ucsNodName, m_uTree.Nodes(lClass).Token)
    m_uTree.Nodes(lPath).NameId = m_uTree.Nodes(lClass).NameId
    m_uTree.Nodes(lPath).DataType = ucsTypNone
    pvAddChild lType, lPath
    m_uTree.Nodes(lNode).TypeNode = lType
    pvAddChild lParent, lNode
End Sub

Private Sub pvParseEvent(ByVal lParent As Long)
    Dim lNode           As Long

    m_lToken = m_lToken + 1
    If Not pvIsMemberName(lParent) Then
        pvFail ucsErrExpected, Param:="name"
        Exit Sub
    End If
    lNode = pvAddNode(ucsNodEvent, m_lToken)
    pvAddChild lParent, lNode
    pvParseSignature lNode, False
End Sub

Private Sub pvParseImplements(ByVal lParent As Long)
    Dim lNode           As Long

    lNode = pvAddNode(ucsNodImplements, m_lToken)
    m_lToken = m_lToken + 1
    m_uTree.Nodes(lNode).TypeNode = pvParseTypeName()
    pvAddChild lParent, lNode
End Sub

Private Sub pvParseImport(ByVal lParent As Long)
    Dim lNode           As Long

    lNode = pvAddNode(ucsNodImport, m_lToken)
    m_lToken = m_lToken + 1
    If pvAcceptWord("library") Then
        m_uTree.Nodes(lNode).Flags = ucsFlgLibrary
    ElseIf pvAcceptWord("project") Then
        m_uTree.Nodes(lNode).Flags = ucsFlgProject
    End If
    If Not pvIsToken(ucsTokLiteral) Or m_uTree.Tokens(m_lToken).DataType <> ucsTypStr Then
        pvFail ucsErrExpected, Param:="name of a file"
        Exit Sub
    End If
    m_uTree.Nodes(lNode).Value = m_uTree.Tokens(m_lToken).Value
    m_lToken = m_lToken + 1
    If pvAcceptKeyword(ucsKwdAs) Then
        If pvIsToken(ucsTokName) Then
            m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
            m_lToken = m_lToken + 1
        Else
            pvFail ucsErrExpected, Param:="name"
        End If
    End If
    pvAddChild lParent, lNode
End Sub

Private Sub pvParseOption(ByVal lParent As Long)
    Dim lNode           As Long

    m_lToken = m_lToken + 1
    If pvAcceptWord("explicit") Then
        Exit Sub
    End If
    lNode = pvAddNode(ucsNodOption, m_lToken)
    m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
    If pvAcceptWord("base") Then
        m_uTree.Nodes(lNode).Value = 0
        If pvIsToken(ucsTokLiteral) Then
            m_uTree.Nodes(lNode).Value = m_uTree.Tokens(m_lToken).Value
        End If
        If Not pvIsToken(ucsTokLiteral) Or (m_uTree.Nodes(lNode).Value <> 0 And m_uTree.Nodes(lNode).Value <> 1) Then
            pvFail ucsErrExpected, Param:="0 or 1"
            Exit Sub
        End If
        m_lToken = m_lToken + 1
    ElseIf pvAcceptWord("compare") Then
        m_uTree.Nodes(lNode).Value = pvIsWord("text")
        If Not pvAcceptWord("text") And Not pvAcceptWord("binary") Then
            pvFail ucsErrExpected, Param:="Binary or Text"
        End If
    ElseIf pvAcceptKeyword(ucsKwdDeclare) Then
        If Not pvAcceptWord("ansi") Then
            pvFail ucsErrExpected, Param:="Ansi"
        End If
    ElseIf pvAcceptKeyword(ucsKwdPrivate) Then
        If Not pvAcceptWord("module") Then
            pvFail ucsErrExpected, Param:="Module"
        End If
    Else
        pvFail ucsErrExpected, Param:="Explicit, Base, Compare, Declare or Private"
    End If
    pvAddChild lParent, lNode
End Sub

'--- statements

Private Sub pvParseBlock(ByVal lBlock As Long)
    Do While Not pvIsBlockEnd()
        If Not pvSkipSeparator() Then
            m_bLabelAlone = False
            pvParseStatement lBlock
            If Not m_bLabelAlone Then
                pvFinishStatement
            End If
        End If
    Loop
End Sub

Private Function pvIsBlockEnd() As Boolean
    If pvIsToken(ucsTokEndOfFile) Or m_bNextPending Then
        pvIsBlockEnd = True
    ElseIf pvIsPropertyName() Then
        '--- a variable with this name
        m_uTree.Tokens(m_lToken).Kind = ucsTokName
    ElseIf pvIsToken(ucsTokKeyword) Then
        Select Case m_uTree.Tokens(m_lToken).NameId
        Case ucsKwdElse, ucsKwdElseIf, ucsKwdNext, ucsKwdLoop, ucsKwdWend, ucsKwdCase, ucsKwdSub, ucsKwdFunction, ucsKwdPublic, ucsKwdPrivate
            pvIsBlockEnd = True
        Case ucsKwdFriend, ucsKwdProperty, ucsKwdDeclare, ucsKwdType, ucsKwdEnum, ucsKwdClass, ucsKwdEvent, ucsKwdImplements, ucsKwdImport, ucsKwdOption
            pvIsBlockEnd = True
        Case ucsKwdEnd
            pvIsBlockEnd = (m_uTree.Tokens(m_lToken + 1).Kind = ucsTokKeyword)
        End Select
    End If
End Function

Private Function pvIsPropertyName() As Boolean
    If pvIsKeyword(ucsKwdProperty) Then
        Select Case m_uTree.Tokens(m_lToken + 1).NameId
        Case ucsKwdLet, ucsKwdSet
            pvIsPropertyName = (m_uTree.Tokens(m_lToken + 1).Kind <> ucsTokKeyword)
        Case Else
            pvIsPropertyName = (LCase$(GetNameText(m_uTree.Tokens(m_lToken + 1).NameId)) <> "get")
        End Select
    End If
End Function

Private Sub pvParseStatement(ByVal lBlock As Long)
    Dim lNode           As Long

    If pvParseLabel(lBlock) Or pvParseAttribute(lBlock) Then
        Exit Sub
    End If
    If pvIsPathStart() Then
        If Not pvParseWordStatement(lBlock) Then
            pvParseAssignOrCall lBlock, 0
        End If
        Exit Sub
    End If
    If Not pvIsToken(ucsTokKeyword) Then
        pvFailUnexpected
        Exit Sub
    End If
    Select Case m_uTree.Tokens(m_lToken).NameId
    Case ucsKwdDim
        m_lToken = m_lToken + 1
        pvParseVariables lBlock, 0
    Case ucsKwdStatic
        m_lToken = m_lToken + 1
        pvParseVariables lBlock, ucsFlgStatic
    Case ucsKwdConst
        m_lToken = m_lToken + 1
        pvParseConstants lBlock, 0
    Case ucsKwdLet
        m_lToken = m_lToken + 1
        pvParseAssignOrCall lBlock, ucsFlgLet
    Case ucsKwdSet
        m_lToken = m_lToken + 1
        pvParseAssignOrCall lBlock, ucsFlgSet
    Case ucsKwdCall, ucsKwdRaiseEvent
        lNode = pvAddNode(IIf(pvIsKeyword(ucsKwdCall), ucsNodCallStatement, ucsNodRaiseEvent), m_lToken + 1)
        m_lToken = m_lToken + 1
        pvAddChild lNode, pvParsePath(ucsPthValue)
        pvAddChild lBlock, lNode
    Case ucsKwdIf
        pvParseIf lBlock
    Case ucsKwdSelect
        pvParseSelect lBlock
    Case ucsKwdFor
        pvParseFor lBlock
    Case ucsKwdDo
        pvParseDo lBlock
    Case ucsKwdWhile
        pvParseWhile lBlock
    Case ucsKwdWith
        pvParseWith lBlock
    Case ucsKwdExit
        pvParseExit lBlock
    Case ucsKwdEnd
        pvAddChild lBlock, pvAddNode(ucsNodEnd, m_lToken)
        m_lToken = m_lToken + 1
    Case ucsKwdOn
        pvParseOnError lBlock
    Case ucsKwdResume, ucsKwdGoTo
        pvParseJump lBlock
    Case ucsKwdReDim
        pvParseReDim lBlock
    Case Else
        pvFailUnexpected
    End Select
End Sub

'--- a name with a colon or a number, only at the start of a line
Private Function pvParseLabel(ByVal lBlock As Long, Optional ByVal IsAfterNumber As Boolean) As Boolean
    Dim lNode           As Long
    Dim bNumber         As Boolean

    If m_lToken > 1 And Not IsAfterNumber Then
        If m_uTree.Tokens(m_lToken - 1).Kind <> ucsTokEndOfLine Then
            Exit Function
        End If
    End If
    If pvIsToken(ucsTokName) Then
        If m_uTree.Tokens(m_lToken + 1).Kind <> ucsTokColon Or pvIsWord("doevents") Or pvIsWord("randomize") Or pvIsWord("return") Then
            '--- statements in VB6 too
            Exit Function
        End If
    ElseIf IsAfterNumber Or Not pvIsLineNumber() Then
        Exit Function
    End If
    bNumber = pvIsLineNumber()
    lNode = pvAddNode(ucsNodLabel, m_lToken)
    m_uTree.Nodes(lNode).NameId = pvParseLabelName()
    pvAddChild lBlock, lNode
    If pvIsBlockEnd() Then
        '--- 10 Next
        m_bLabelAlone = True
    ElseIf Not pvIsStatementEnd() Then
        If bNumber Then
            '--- 10 Done: has two of them
            pvParseLabel = pvParseLabel(lBlock, IsAfterNumber:=True)
        End If
        If Not pvParseLabel Then
            pvParseStatement lBlock
        End If
    End If
    pvParseLabel = True
End Function

Private Function pvIsLineNumber() As Boolean
    If pvIsToken(ucsTokLiteral) Then
        Select Case m_uTree.Tokens(m_lToken).DataType
        Case ucsTypInt, ucsTypLong
            pvIsLineNumber = True
        End Select
    End If
End Function

Private Function pvParseLabelName() As Long
    If pvIsLineNumber() Then
        pvParseLabelName = InternName(CStr(m_uTree.Tokens(m_lToken).Value))
    ElseIf pvIsToken(ucsTokName) Then
        pvParseLabelName = m_uTree.Tokens(m_lToken).NameId
    Else
        pvFail ucsErrExpected, Param:="label"
        Exit Function
    End If
    m_lToken = m_lToken + 1
End Function

'--- statements that start with a word that is not reserved
Private Function pvParseWordStatement(ByVal lBlock As Long) As Boolean
    Dim lNode           As Long

    If Not pvIsToken(ucsTokName) Then
        Exit Function
    End If
    If pvIsWord("stop") And pvIsWordAlone() Then
        pvAddChild lBlock, pvAddNode(ucsNodStop, m_lToken)
        m_lToken = m_lToken + 1
        pvParseWordStatement = True
        Exit Function
    ElseIf pvIsWord("return") And m_uTree.Tokens(m_lToken + 1).Kind <> ucsTokEqual Then
        pvParseReturn lBlock
        pvParseWordStatement = True
        Exit Function
    ElseIf pvIsGoSub() Then
        pvAddChild lBlock, pvParseTarget(ucsNodGoSub)
        pvParseWordStatement = True
        Exit Function
    ElseIf pvParseFileStatement(lBlock) Then
        pvParseWordStatement = True
        Exit Function
    End If
    Select Case m_uTree.Tokens(m_lToken + 1).Kind
    Case ucsTokName, ucsTokKeyword
        pvParseWordStatement = True
    Case ucsTokDot, ucsTokBang
        pvParseWordStatement = Not pvIsAttached(m_lToken + 1)
    End Select
    If Not pvParseWordStatement Then
        Exit Function
    End If
    If pvIsWord("erase") Then
        lNode = pvAddNode(ucsNodErase, m_lToken)
        pvAddChild lBlock, lNode
        m_lToken = m_lToken + 1
        Do
            pvAddChild lNode, pvParsePath(ucsPthValue)
        Loop While pvAcceptToken(ucsTokComma)
    ElseIf pvAcceptWord("lset") Then
        pvParseAssignOrCall lBlock, ucsFlgLeft
    ElseIf pvAcceptWord("rset") Then
        pvParseAssignOrCall lBlock, ucsFlgRight
    Else
        pvParseWordStatement = False
    End If
End Function

Private Sub pvParseReturn(ByVal lBlock As Long)
    Dim lNode           As Long
    Dim bAlone          As Boolean

    lNode = pvAddNode(ucsNodReturn, m_lToken)
    pvAddChild lBlock, lNode
    bAlone = pvIsWordAlone()
    m_lToken = m_lToken + 1
    If Not bAlone Then
        pvAddChild lNode, pvParseExpression(1)
    End If
End Sub

'--- also in front of the Else of an If on one line
Private Function pvIsWordAlone() As Boolean
    pvIsWordAlone = (m_uTree.Tokens(m_lToken + 1).Kind <= ucsTokColon)
    If m_uTree.Tokens(m_lToken + 1).Kind = ucsTokKeyword Then
        pvIsWordAlone = (m_uTree.Tokens(m_lToken + 1).NameId = ucsKwdElse)
    End If
End Function

'--- Print, Write and Input need a # after them, Open and Name an As. The others are statements unless they are
'--- assigned to, have a member or stand alone
Private Function pvParseFileStatement(ByVal lBlock As Long) As Boolean
    Dim sWord           As String
    Dim lToken          As Long
    Dim lLast           As Long

    If m_uTree.Tokens(m_lToken).IsBracketed Then
        Exit Function
    End If
    sWord = LCase$(GetNameText(m_uTree.Tokens(m_lToken).NameId))
    Select Case sWord
    Case "print", "write", "input", "width"
        pvParseFileStatement = (m_uTree.Tokens(m_lToken + 1).Kind = ucsTokFileNumber)
    Case "line"
        If m_uTree.Tokens(m_lToken + 1).Kind = ucsTokName Then
            pvParseFileStatement = (m_uTree.Tokens(m_lToken + 2).Kind = ucsTokFileNumber)
        End If
    Case "open", "name"
        lToken = m_lToken + 1
        Do While m_uTree.Tokens(lToken).Kind > ucsTokColon And Not pvParseFileStatement
            If m_uTree.Tokens(lToken).Kind = ucsTokKeyword Then
                pvParseFileStatement = (m_uTree.Tokens(lToken).NameId = ucsKwdAs)
            End If
            lToken = lToken + 1
        Loop
    Case "close", "get", "put", "seek", "lock", "unlock"
        If pvIsWordAlone() Then
            pvParseFileStatement = (sWord = "close")
        Else
            pvParseFileStatement = pvHasOperand()
        End If
    End Select
    If pvParseFileStatement Then
        lLast = m_uTree.Nodes(lBlock).LastChild
        Select Case sWord
        Case "open"
            pvParseOpen lBlock
        Case "close"
            pvParseClose lBlock
        Case "get", "put"
            pvParseGetPut lBlock, sWord = "get"
        Case "print", "write"
            pvParsePrintFile lBlock, sWord = "print"
        Case "input"
            pvParseInput lBlock
        Case "line"
            pvParseLineInput lBlock
        Case Else
            pvParseFileAction lBlock, sWord
        End Select
        If m_bFailed Then
            '--- half of a statement would only give more errors
            m_uTree.Nodes(lBlock).LastChild = lLast
            m_uTree.Nodes(lLast).NextNode = 0
            If lLast = 0 Then
                m_uTree.Nodes(lBlock).FirstChild = 0
            End If
        End If
    End If
End Function

Private Function pvHasOperand() As Boolean
    Dim lToken          As Long

    lToken = m_lToken + 1
    pvHasOperand = True
    If m_uTree.Tokens(lToken).Kind = ucsTokOpenParen Then
        lToken = pvGetTokenAfterParens(lToken)
    End If
    Select Case m_uTree.Tokens(lToken).Kind
    Case ucsTokEqual
        pvHasOperand = False
    Case ucsTokDot, ucsTokBang
        pvHasOperand = Not pvIsAttached(lToken)
    End Select
End Function

'--- a call of a built-in function that has no name in the language
Private Function pvAddFileCall(ByVal lBlock As Long, sName As String) As Long
    Dim lNode           As Long

    pvAddFileCall = pvAddNode(ucsNodCall, m_lToken)
    m_uTree.Nodes(pvAddFileCall).DataType = ucsTypNone
    lNode = pvAddNode(ucsNodName, m_lToken)
    m_uTree.Nodes(lNode).NameId = InternName("File:" & sName)
    m_uTree.Nodes(lNode).DataType = ucsTypNone
    pvAddChild pvAddFileCall, lNode
    If lBlock <> 0 Then
        lNode = pvAddNode(ucsNodCallStatement, m_lToken)
        pvAddChild lNode, pvAddFileCall
        pvAddChild lBlock, lNode
    End If
End Function

Private Function pvAddNumber(ByVal lParent As Long, ByVal lValue As Long) As Long
    pvAddNumber = pvAddNode(ucsNodLiteral, m_lToken)
    m_uTree.Nodes(pvAddNumber).DataType = ucsTypLong
    m_uTree.Nodes(pvAddNumber).Value = lValue
    pvAddChild lParent, pvAddNumber
End Function

Private Sub pvAddFileNumber(ByVal lParent As Long)
    pvAcceptToken ucsTokFileNumber
    pvAddChild lParent, pvParseExpression(1)
End Sub

'--- the numbers of the modes are those of FileAttr
Private Sub pvParseOpen(ByVal lBlock As Long)
    Dim lCall           As Long
    Dim lMode           As Long
    Dim lAccess         As Long
    Dim lLock           As Long

    lCall = pvAddFileCall(lBlock, "Open")
    m_lToken = m_lToken + 1
    pvAddChild lCall, pvParseExpression(1)
    lMode = LNG_MODE_RANDOM
    If pvAcceptKeyword(ucsKwdFor) Then
        If pvAcceptWord("input") Then
            lMode = LNG_MODE_INPUT
        ElseIf pvAcceptWord("output") Then
            lMode = LNG_MODE_OUTPUT
        ElseIf pvAcceptWord("append") Then
            lMode = LNG_MODE_APPEND
        ElseIf pvAcceptWord("binary") Then
            lMode = LNG_MODE_BINARY
        ElseIf Not pvAcceptWord("random") Then
            pvFail ucsErrExpected, Param:="Input, Output, Append, Binary or Random"
        End If
    End If
    If pvAcceptWord("access") Then
        lAccess = pvParseReadWrite()
    End If
    If pvAcceptWord("lock") Then
        lLock = pvParseReadWrite()
    Else
        pvAcceptWord "shared"
    End If
    pvAddNumber lCall, lMode
    pvAddNumber lCall, lAccess
    pvAddNumber lCall, lLock
    If pvExpectKeyword(ucsKwdAs, "As") Then
        pvAddFileNumber lCall
        If pvAcceptWord("len") Then
            pvExpectToken ucsTokEqual, "="
            pvAddChild lCall, pvParseExpression(1)
        End If
    End If
End Sub

'--- 1 for Read, 2 for Write, 3 for both
Private Function pvParseReadWrite() As Long
    If pvAcceptWord("read") Then
        pvParseReadWrite = LNG_ACCESS_READ
    End If
    If pvAcceptWord("write") Then
        pvParseReadWrite = pvParseReadWrite + LNG_ACCESS_WRITE
    End If
    If pvParseReadWrite = 0 Then
        pvFail ucsErrExpected, Param:="Read or Write"
    End If
End Function

Private Sub pvParseClose(ByVal lBlock As Long)
    Dim lCall           As Long

    lCall = pvAddFileCall(lBlock, "Close")
    m_lToken = m_lToken + 1
    If Not pvIsStatementEnd() And Not pvIsKeyword(ucsKwdElse) Then
        Do
            pvAddFileNumber lCall
        Loop While pvAcceptToken(ucsTokComma)
    End If
End Sub

'--- the children are the file number, the record and the variable or the value
Private Sub pvParseGetPut(ByVal lBlock As Long, ByVal bGet As Boolean)
    Dim lNode           As Long

    lNode = pvAddNode(ucsNodFileData, m_lToken)
    m_uTree.Nodes(lNode).Flags = IIf(bGet, ucsFlgGet, ucsFlgLet)
    pvAddChild lBlock, lNode
    m_lToken = m_lToken + 1
    pvAddFileNumber lNode
    pvExpectToken ucsTokComma, ","
    If pvIsToken(ucsTokComma) Then
        pvAddChild lNode, pvAddNode(ucsNodOmitted, m_lToken)
    Else
        pvAddChild lNode, pvParseExpression(1)
    End If
    If pvExpectToken(ucsTokComma, ",") Then
        pvAddChild lNode, pvParseExpression(1)
    End If
End Sub

Private Sub pvParsePrintFile(ByVal lBlock As Long, ByVal bPrint As Boolean)
    Dim lCall           As Long
    Dim lNewLine        As Long
    Dim bNewLine        As Boolean

    lCall = pvAddFileCall(lBlock, IIf(bPrint, "Print", "Write"))
    m_lToken = m_lToken + 1
    pvAddFileNumber lCall
    lNewLine = pvAddNumber(lCall, 0)
    bNewLine = True
    If pvAcceptToken(ucsTokComma) Then
        If bPrint Then
            pvParsePrintItems lCall
            bNewLine = ((m_uTree.Nodes(lCall).Flags And ucsFlgNoNewLine) = 0)
            m_uTree.Nodes(lCall).Flags = 0
        Else
            Do While Not pvIsStatementEnd() And Not pvIsKeyword(ucsKwdElse) And Not m_bFailed
                pvAddChild lCall, pvParseExpression(1)
                bNewLine = Not (pvAcceptToken(ucsTokComma) Or pvAcceptToken(ucsTokSemicolon))
                If bNewLine Then
                    Exit Do
                End If
            Loop
        End If
    End If
    m_uTree.Nodes(lNewLine).DataType = ucsTypBool
    m_uTree.Nodes(lNewLine).Value = bNewLine
End Sub

'--- the first child is the file number
Private Sub pvParseInput(ByVal lBlock As Long)
    Dim lNode           As Long

    lNode = pvAddNode(ucsNodFileInput, m_lToken)
    pvAddChild lBlock, lNode
    m_lToken = m_lToken + 1
    pvAddFileNumber lNode
    pvExpectToken ucsTokComma, ","
    Do
        pvAddChild lNode, pvParsePath(ucsPthValue)
    Loop While pvAcceptToken(ucsTokComma)
End Sub

Private Sub pvParseLineInput(ByVal lBlock As Long)
    Dim lNode           As Long
    Dim lCall           As Long

    lNode = pvAddNode(ucsNodAssign, m_lToken)
    m_uTree.Nodes(lNode).Flags = ucsFlgLet
    lCall = pvAddFileCall(0, "LineInput")
    m_lToken = m_lToken + 1
    If Not pvAcceptWord("input") Then
        pvFail ucsErrExpected, Param:="Input"
    End If
    pvAddFileNumber lCall
    If pvExpectToken(ucsTokComma, ",") Then
        pvAddChild lNode, pvParsePath(ucsPthValue)
        pvAddChild lNode, lCall
        pvAddChild lBlock, lNode
    End If
End Sub

'--- Name, Seek, Lock and Unlock
Private Sub pvParseFileAction(ByVal lBlock As Long, sWord As String)
    Dim lCall           As Long

    Select Case sWord
    Case "name"
        lCall = pvAddFileCall(lBlock, "Rename")
        m_lToken = m_lToken + 1
        pvAddChild lCall, pvParseExpression(1)
        If pvExpectKeyword(ucsKwdAs, "As") Then
            pvAddChild lCall, pvParseExpression(1)
        End If
    Case "seek", "width"
        lCall = pvAddFileCall(lBlock, IIf(sWord = "seek", "Seek", "Width"))
        m_lToken = m_lToken + 1
        pvAddFileNumber lCall
        If pvExpectToken(ucsTokComma, ",") Then
            pvAddChild lCall, pvParseExpression(1)
        End If
    Case Else
        lCall = pvAddFileCall(lBlock, "Lock")
        m_lToken = m_lToken + 1
        pvAddFileNumber lCall
        m_uTree.Nodes(pvAddNumber(lCall, IIf(sWord = "lock", True, False))).DataType = ucsTypLong
        If pvAcceptToken(ucsTokComma) Then
            pvAddChild lCall, pvParseExpression(1)
            If pvAcceptKeyword(ucsKwdTo) Then
                pvAddChild lCall, pvParseExpression(1)
            End If
        End If
    End Select
End Sub

Private Sub pvParseAssignOrCall(ByVal lBlock As Long, ByVal eFlags As UcsNodeFlagEnum)
    Dim lStart          As Long
    Dim lTarget         As Long
    Dim lNode           As Long

    lStart = m_lToken
    lTarget = pvParsePath(ucsPthTarget)
    If lTarget = 0 Then
        Exit Sub
    End If
    If pvAcceptToken(ucsTokEqual) Then
        lNode = pvAddNode(ucsNodAssign, lStart)
        m_uTree.Nodes(lNode).Flags = eFlags
        pvAddChild lNode, lTarget
        pvAddChild lNode, pvParseExpression(1)
    ElseIf eFlags <> 0 Then
        pvFail ucsErrExpected, Param:="="
        Exit Sub
    Else
        lNode = lTarget
        If m_uTree.Nodes(lTarget).Kind <> ucsNodCall Or Not pvIsStatementEnd() Then
            lNode = pvAddNode(ucsNodCall, m_uTree.Nodes(lTarget).Token)
            pvAddChild lNode, lTarget
            If pvIsPrint(lTarget) Then
                pvParsePrintItems lNode
            ElseIf pvIsDrawing(lTarget) Then
                pvParseDrawing lNode, LCase$(GetNameText(m_uTree.Nodes(lTarget).NameId))
            ElseIf LCase$(GetNameText(m_uTree.Nodes(lTarget).NameId)) = "print" And pvHasSemicolon() Then
                pvParsePrintArguments lNode
            ElseIf Not pvIsStatementEnd() And Not pvIsKeyword(ucsKwdElse) Then
                pvParseArguments lNode
            End If
        End If
        lTarget = lNode
        lNode = pvAddNode(ucsNodCallStatement, lStart)
        pvAddChild lNode, lTarget
    End If
    pvAddChild lBlock, lNode
End Sub

Private Function pvIsPrint(ByVal lNode As Long) As Boolean
    If m_uTree.Nodes(lNode).Kind = ucsNodMember And LCase$(GetNameText(m_uTree.Nodes(lNode).NameId)) = "print" Then
        pvIsPrint = (LCase$(GetNameText(m_uTree.Nodes(m_uTree.Nodes(lNode).FirstChild).NameId)) = "debug")
    End If
End Function

'--- Line, PSet and Circle of a form have points in parentheses, which cannot be the arguments of a call
Private Function pvIsDrawing(ByVal lNode As Long) As Boolean
    Dim lToken          As Long
    Dim lDepth          As Long

    If m_uTree.Tokens(m_uTree.Nodes(lNode).Token).IsBracketed Then
        Exit Function
    End If
    Select Case LCase$(GetNameText(m_uTree.Nodes(lNode).NameId))
    Case "line", "pset", "circle", "scale"
        If pvIsWord("step") Then
            pvIsDrawing = (m_uTree.Tokens(m_lToken + 1).Kind = ucsTokOpenParen)
        ElseIf pvIsToken(ucsTokMinus) Then
            pvIsDrawing = (m_uTree.Tokens(m_lToken + 1).Kind = ucsTokOpenParen Or (m_uTree.Tokens(m_lToken + 1).Kind = ucsTokName And m_uTree.Tokens(m_lToken + 1).NameId = ucsKwdStep))
        ElseIf pvIsToken(ucsTokOpenParen) Then
            lToken = m_lToken
            Do While m_uTree.Tokens(lToken).Kind > ucsTokColon And Not pvIsDrawing
                Select Case m_uTree.Tokens(lToken).Kind
                Case ucsTokOpenParen
                    lDepth = lDepth + 1
                Case ucsTokCloseParen
                    lDepth = lDepth - 1
                    If lDepth = 0 Then
                        Exit Do
                    End If
                Case ucsTokComma
                    pvIsDrawing = (lDepth = 1)
                End Select
                lToken = lToken + 1
            Loop
        End If
    End Select
End Function

'--- an ordinary call with flags in front of the numbers, see DrawFlagsEnum in std\Forms.veb
Private Sub pvParseDrawing(ByVal lCall As Long, sWord As String)
    Const LNG_FLAG_STEP     As Long = 1
    Const LNG_FLAG_STEP_TO  As Long = 2
    Const LNG_FLAG_CURRENT  As Long = 4
    Const LNG_FLAG_BOX      As Long = 8
    Const LNG_FLAG_FILL     As Long = 16
    Dim lNode           As Long
    Dim lFlags          As Long

    If sWord = "scale" Then
        '--- without flags
        pvParsePoint lCall
        If pvExpectToken(ucsTokMinus, "-") Then
            pvParsePoint lCall
        End If
        Exit Sub
    End If
    lNode = pvAddLong(lCall, 0)
    If sWord = "line" And pvIsToken(ucsTokMinus) Then
        lFlags = LNG_FLAG_CURRENT
        pvAddLong lCall, 0
        pvAddLong lCall, 0
    ElseIf pvParsePoint(lCall) Then
        lFlags = LNG_FLAG_STEP
    End If
    If sWord = "line" Then
        If pvExpectToken(ucsTokMinus, "-") Then
            If pvParsePoint(lCall) Then
                lFlags = lFlags Or LNG_FLAG_STEP_TO
            End If
        End If
    ElseIf sWord = "circle" Then
        If pvExpectToken(ucsTokComma, ",") Then
            pvParseArguments lCall
        End If
    End If
    If sWord <> "circle" And pvAcceptToken(ucsTokComma) Then
        If pvIsToken(ucsTokComma) Then
            pvAddChild lCall, pvAddNode(ucsNodOmitted, m_lToken)
        Else
            pvAddChild lCall, pvParseExpression(1)
        End If
        If sWord = "line" And pvAcceptToken(ucsTokComma) Then
            If pvAcceptWord("b") Then
                lFlags = lFlags Or LNG_FLAG_BOX
            ElseIf pvAcceptWord("bf") Then
                lFlags = lFlags Or LNG_FLAG_BOX Or LNG_FLAG_FILL
            Else
                pvFail ucsErrExpected, Param:="B or BF"
            End If
        End If
    End If
    m_uTree.Nodes(lNode).Value = lFlags
End Sub

Private Function pvAddLong(ByVal lParent As Long, ByVal lValue As Long) As Long
    pvAddLong = pvAddNode(ucsNodLiteral, m_lToken)
    m_uTree.Nodes(pvAddLong).DataType = ucsTypLong
    m_uTree.Nodes(pvAddLong).Value = lValue
    pvAddChild lParent, pvAddLong
End Function

'--- True with Step in front
Private Function pvParsePoint(ByVal lCall As Long) As Boolean
    pvParsePoint = pvAcceptWord("step")
    If pvExpectToken(ucsTokOpenParen, "(") Then
        pvAddChild lCall, pvParseExpression(1)
        If pvExpectToken(ucsTokComma, ",") Then
            pvAddChild lCall, pvParseExpression(1)
            pvExpectToken ucsTokCloseParen, ")"
        End If
    End If
End Function

Private Function pvHasSemicolon() As Boolean
    Dim lToken          As Long

    lToken = m_lToken
    Do While m_uTree.Tokens(lToken).Kind > ucsTokColon And Not pvHasSemicolon
        pvHasSemicolon = (m_uTree.Tokens(lToken).Kind = ucsTokSemicolon)
        lToken = lToken + 1
    Loop
End Function

'--- an ordinary call, where CVErr(59) stands for a semicolon and an omitted argument for one more comma
Private Sub pvParsePrintArguments(ByVal lCall As Long)
    Dim bValue          As Boolean
    Dim lNode           As Long
    Dim lName           As Long

    Do While Not pvIsStatementEnd() And Not pvIsKeyword(ucsKwdElse) And Not m_bFailed
        If pvIsToken(ucsTokComma) Then
            If Not bValue Then
                pvAddChild lCall, pvAddNode(ucsNodOmitted, m_lToken)
            End If
            m_lToken = m_lToken + 1
            bValue = False
            Select Case True
            Case pvIsStatementEnd(), pvIsKeyword(ucsKwdElse)
                pvAddChild lCall, pvAddNode(ucsNodOmitted, m_lToken)
            End Select
        ElseIf pvIsToken(ucsTokSemicolon) Then
            lNode = pvAddNode(ucsNodCall, m_lToken)
            m_uTree.Nodes(lNode).DataType = ucsTypNone
            lName = pvAddNode(ucsNodName, m_lToken)
            m_uTree.Nodes(lName).NameId = InternName("CVErr")
            m_uTree.Nodes(lName).DataType = ucsTypNone
            pvAddChild lNode, lName
            pvAddLong lNode, Asc(";")
            pvAddChild lCall, lNode
            m_lToken = m_lToken + 1
            bValue = True
        Else
            pvAddChild lCall, pvParseExpression(1)
            bValue = True
        End If
    Loop
End Sub

'--- an omitted argument stands for a comma
Private Sub pvParsePrintItems(ByVal lCall As Long)
    Dim eFlags          As UcsNodeFlagEnum

    Do While Not pvIsStatementEnd() And Not pvIsKeyword(ucsKwdElse) And Not m_bFailed
        If pvIsToken(ucsTokComma) Then
            pvAddChild lCall, pvAddNode(ucsNodOmitted, m_lToken)
            m_lToken = m_lToken + 1
            eFlags = ucsFlgNoNewLine
        ElseIf pvAcceptToken(ucsTokSemicolon) Then
            eFlags = ucsFlgNoNewLine
        Else
            pvAddChild lCall, pvParseExpression(1)
            eFlags = 0
        End If
    Loop
    m_uTree.Nodes(lCall).Flags = eFlags Or ucsFlgPrint
End Sub

'--- finds what follows the closing parenthesis
Private Function pvGetTokenAfterParens(ByVal lToken As Long) As Long
    Dim lDepth          As Long

    Do
        Select Case m_uTree.Tokens(lToken).Kind
        Case ucsTokOpenParen
            lDepth = lDepth + 1
        Case ucsTokCloseParen
            lDepth = lDepth - 1
        Case ucsTokEndOfLine, ucsTokEndOfFile
            pvGetTokenAfterParens = lToken
            Exit Function
        End Select
        lToken = lToken + 1
    Loop While lDepth > 0
    pvGetTokenAfterParens = lToken
End Function

Private Sub pvParseSelect(ByVal lBlock As Long)
    Dim lStart          As Long
    Dim lNode           As Long
    Dim lCase           As Long
    Dim lBody           As Long

    lStart = m_lToken
    lNode = pvAddNode(ucsNodSelect, lStart)
    m_lToken = m_lToken + 1
    If pvExpectKeyword(ucsKwdCase, "Case") Then
        pvAddChild lNode, pvParseExpression(1)
    End If
    pvFinishStatement
    Do While Not pvIsToken(ucsTokEndOfFile) And Not m_bNextPending
        If pvIsKeyword(ucsKwdCase) Then
            '--- the children are the conditions, none for Case Else, and the block
            lCase = pvAddNode(ucsNodCase, m_lToken)
            pvAddChild lNode, lCase
            m_lToken = m_lToken + 1
            If Not pvAcceptKeyword(ucsKwdElse) Then
                Do
                    pvAddChild lCase, pvParseCaseItem()
                Loop While pvAcceptToken(ucsTokComma)
            End If
            pvFinishStatement
            lBody = pvAddNode(ucsNodBlock, m_lToken)
            pvAddChild lCase, lBody
            pvParseBlock lBody
        ElseIf pvIsBlockEnd() Then
            Exit Do
        ElseIf (pvIsKeyword(ucsKwdDim) Or pvIsKeyword(ucsKwdConst)) And m_uTree.Nodes(lNode).LastChild = m_uTree.Nodes(lNode).FirstChild Then
            '--- declarations before the first Case are as good as before the block
            pvParseStatement lBlock
            pvFinishStatement
        ElseIf Not pvSkipSeparator() Then
            pvFail ucsErrExpected, Param:="Case"
            pvFinishStatement
        End If
    Loop
    pvAddChild lBlock, lNode
    m_uTree.Nodes(lNode).EndToken = m_lToken
    pvExpectEnd ucsKwdSelect, lStart
End Sub

'--- the operator is Eq with one value or with the bounds of a range
Private Function pvParseCaseItem() As Long
    Dim lNode           As Long
    Dim eOperator       As UcsOperatorEnum
    Dim lPriority       As Long

    lNode = pvAddNode(ucsNodCaseItem, m_lToken)
    pvAcceptKeyword ucsKwdIs
    eOperator = pvGetOperator(lPriority)
    If eOperator >= ucsOprEq And eOperator <= ucsOprGe Then
        m_lToken = m_lToken + 1
        m_uTree.Nodes(lNode).Operator = eOperator
        pvAddChild lNode, pvParseExpression(1)
    Else
        m_uTree.Nodes(lNode).Operator = ucsOprEq
        pvAddChild lNode, pvParseExpression(1)
        If pvAcceptKeyword(ucsKwdTo) Then
            pvAddChild lNode, pvParseExpression(1)
        End If
    End If
    pvParseCaseItem = lNode
End Function

Private Sub pvParseWith(ByVal lBlock As Long)
    Dim lStart          As Long
    Dim lNode           As Long
    Dim lBody           As Long

    lStart = m_lToken
    lNode = pvAddNode(ucsNodWith, lStart)
    pvAddChild lBlock, lNode
    m_lToken = m_lToken + 1
    '--- the block comes first, because the expression can be missing after an error
    lBody = pvAddNode(ucsNodBlock, m_lToken)
    pvAddChild lNode, lBody
    pvAddChild lNode, pvParseExpression(1)
    pvFinishStatement
    pvParseBlock lBody
    m_uTree.Nodes(lNode).EndToken = m_lToken
    pvExpectEnd ucsKwdWith, lStart
End Sub

'--- without a label errors are not handled
Private Sub pvParseOnError(ByVal lBlock As Long)
    Dim lNode           As Long

    lNode = pvAddNode(ucsNodOnError, m_lToken)
    m_lToken = m_lToken + 1
    '--- On Local Error is the same
    If pvIsWord("local") Then
        If LCase$(GetNameText(m_uTree.Tokens(m_lToken + 1).NameId)) = "error" Then
            m_lToken = m_lToken + 1
        End If
    End If
    If Not pvAcceptWord("error") Then
        pvParseOnJump lBlock
        Exit Sub
    End If
    If pvAcceptKeyword(ucsKwdResume) Then
        pvExpectKeyword ucsKwdNext, "Next"
        m_uTree.Nodes(lNode).Flags = ucsFlgNext
    ElseIf pvExpectKeyword(ucsKwdGoTo, "GoTo or Resume Next") Then
        pvAcceptToken ucsTokMinus
        m_uTree.Nodes(lNode).NameId = pvParseLabelOrZero()
    End If
    pvAddChild lBlock, lNode
End Sub

'--- On lIdx GoTo and On lIdx GoSub with a list of labels
Private Sub pvParseOnJump(ByVal lBlock As Long)
    Dim lNode           As Long
    Dim eKind           As UcsNodeEnum

    lNode = pvAddNode(ucsNodOnJump, m_lToken - 1)
    pvAddChild lNode, pvParseExpression(1)
    If pvIsKeyword(ucsKwdGoTo) Then
        eKind = ucsNodGoTo
    ElseIf pvIsWord("gosub") Then
        eKind = ucsNodGoSub
    Else
        pvFail ucsErrExpected, Param:="Error, GoTo or GoSub"
        Exit Sub
    End If
    Do
        '--- first the word, then the commas
        pvAddChild lNode, pvParseTarget(eKind)
    Loop While pvIsToken(ucsTokComma)
    pvAddChild lBlock, lNode
End Sub

'--- GoSub is a name of the program unless a label follows
Private Function pvIsGoSub() As Boolean
    If pvIsWord("gosub") Then
        Select Case m_uTree.Tokens(m_lToken + 1).Kind
        Case ucsTokName
            pvIsGoSub = True
        Case ucsTokLiteral
            pvIsGoSub = (m_uTree.Tokens(m_lToken + 1).DataType = ucsTypInt Or m_uTree.Tokens(m_lToken + 1).DataType = ucsTypLong)
        End Select
    End If
End Function

Private Function pvParseTarget(ByVal eKind As UcsNodeEnum) As Long
    pvParseTarget = pvAddNode(eKind, m_lToken)
    m_lToken = m_lToken + 1
    m_uTree.Nodes(pvParseTarget).NameId = pvParseLabelName()
End Function

Private Function pvParseLabelOrZero() As Long
    If pvIsLineNumber() Then
        If m_uTree.Tokens(m_lToken).Value = 0 Or m_uTree.Tokens(m_lToken - 1).Kind = ucsTokMinus Then
            m_lToken = m_lToken + 1
            Exit Function
        End If
    End If
    pvParseLabelOrZero = pvParseLabelName()
End Function

'--- GoTo and Resume
Private Sub pvParseJump(ByVal lBlock As Long)
    Dim lNode           As Long

    If pvAcceptKeyword(ucsKwdGoTo) Then
        lNode = pvAddNode(ucsNodGoTo, m_lToken - 1)
        m_uTree.Nodes(lNode).NameId = pvParseLabelName()
    Else
        lNode = pvAddNode(ucsNodResume, m_lToken)
        m_lToken = m_lToken + 1
        If pvAcceptKeyword(ucsKwdNext) Then
            m_uTree.Nodes(lNode).Flags = ucsFlgNext
        ElseIf Not pvIsStatementEnd() And Not pvIsKeyword(ucsKwdElse) Then
            m_uTree.Nodes(lNode).NameId = pvParseLabelOrZero()
        End If
    End If
    pvAddChild lBlock, lNode
End Sub

Private Sub pvParseReDim(ByVal lBlock As Long)
    Dim lNode           As Long
    Dim lItem           As Long

    lNode = pvAddNode(ucsNodReDim, m_lToken)
    m_lToken = m_lToken + 1
    If pvAcceptKeyword(ucsKwdPreserve) Then
        m_uTree.Nodes(lNode).Flags = ucsFlgPreserve
    End If
    pvAddChild lBlock, lNode
    Do
        lItem = pvAddNode(ucsNodReDimItem, m_lToken)
        m_uTree.Nodes(lItem).DataType = ucsTypNone
        pvAddChild lNode, lItem
        pvAddChild lItem, pvParsePath(ucsPthReDim)
        If Not pvIsToken(ucsTokOpenParen) Then
            pvFail ucsErrExpected, Param:="("
            Exit Do
        End If
        m_uTree.Nodes(lItem).Bounds = pvParseBounds()
        pvParseAsType lItem
    Loop While pvAcceptToken(ucsTokComma)
End Sub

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
        If m_bFailed Or pvIsStatementEnd() Then
            pvFinishStatement
        End If
        '--- a statement can follow on the line of ElseIf or Else too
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
    Dim lNode           As Long

    lBlock = pvAddNode(ucsNodBlock, m_lToken)
    pvAddChild lBranch, lBlock
    Do While Not m_bFailed
        Select Case True
        Case pvIsToken(ucsTokEndOfLine), pvIsToken(ucsTokEndOfFile), pvIsKeyword(ucsKwdElse)
            Exit Do
        End Select
        If pvIsLineNumber() Then
            '--- a line number stands for GoTo
            lNode = pvAddNode(ucsNodGoTo, m_lToken)
            m_uTree.Nodes(lNode).NameId = pvParseLabelName()
            pvAddChild lBlock, lNode
        ElseIf Not pvAcceptToken(ucsTokColon) Then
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
    If pvIsToken(ucsTokName) Or pvIsToken(ucsTokDot) Then
        '--- children are the variable, the block, start, end and optionally the step
        pvAddChild lNode, pvParsePath(ucsPthValue)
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
    ElseIf pvAcceptKeyword(ucsKwdEach) Then
        '--- children are the variable, the block and the collection
        m_uTree.Nodes(lNode).Kind = ucsNodForEach
        If pvIsToken(ucsTokName) Then
            pvAddChild lNode, pvParsePath(ucsPthName)
        Else
            pvFail ucsErrExpected, Param:="name"
        End If
        lBody = pvAddNode(ucsNodBlock, m_lToken)
        pvAddChild lNode, lBody
        If pvExpectKeyword(ucsKwdIn, "In") Then
            pvAddChild lNode, pvParseExpression(1)
        End If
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
    ElseIf pvIsToken(ucsTokName) Or pvIsToken(ucsTokDot) Then
        m_bNextPending = False
        '--- the variable can be a field, only its own name is compared
        Do While pvIsToken(ucsTokDot) Or m_uTree.Tokens(m_lToken + 1).Kind = ucsTokDot
            m_lToken = m_lToken + 1
        Loop
        If m_uTree.Tokens(m_lToken).NameId <> pvGetPathName(m_uTree.Nodes(lNode).FirstChild) Then
            pvFail ucsErrNextVariable, Param:=GetNameText(pvGetPathName(m_uTree.Nodes(lNode).FirstChild))
        End If
        m_lToken = m_lToken + 1
        pvSkipIndexes
        '--- Next with a list of variables ends the outer loops too
        If pvAcceptToken(ucsTokComma) Then
            m_bNextPending = pvIsToken(ucsTokName)
            If Not m_bNextPending Then
                pvFail ucsErrExpected, Param:="name"
            End If
        End If
    End If
End Sub

'--- the name of the array for an element
Private Function pvGetPathName(ByVal lNode As Long) As Long
    Do While m_uTree.Nodes(lNode).Kind = ucsNodCall
        lNode = m_uTree.Nodes(lNode).FirstChild
    Loop
    pvGetPathName = m_uTree.Nodes(lNode).NameId
End Function

'--- those of an element after Next
Private Sub pvSkipIndexes()
    Dim lDepth          As Long

    Do While pvIsToken(ucsTokOpenParen) Or lDepth > 0
        If pvIsStatementEnd() Then
            pvFail ucsErrExpected, Param:=")"
            Exit Do
        ElseIf pvIsToken(ucsTokOpenParen) Then
            lDepth = lDepth + 1
        ElseIf pvIsToken(ucsTokCloseParen) Then
            lDepth = lDepth - 1
        End If
        m_lToken = m_lToken + 1
    Loop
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
        Case ucsKwdSub, ucsKwdFunction, ucsKwdProperty, ucsKwdFor, ucsKwdDo
            m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
            pvAddChild lBlock, lNode
            m_lToken = m_lToken + 1
            Exit Sub
        End Select
    End If
    pvFail ucsErrExpected, Param:="Do, For, Function, Property or Sub"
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

    If pvIsToken(ucsTokLiteral) Then
        lNode = pvAddNode(ucsNodLiteral, m_lToken)
        m_uTree.Nodes(lNode).DataType = m_uTree.Tokens(m_lToken).DataType
        m_uTree.Nodes(lNode).Value = m_uTree.Tokens(m_lToken).Value
        m_lToken = m_lToken + 1
    ElseIf pvIsPathStart() Then
        lNode = pvParsePath(ucsPthValue)
    ElseIf pvIsToken(ucsTokOpenParen) Then
        lNode = pvAddNode(ucsNodParen, m_lToken)
        m_lToken = m_lToken + 1
        pvAddChild lNode, pvParseExpression(1)
        pvExpectToken ucsTokCloseParen, ")"
    ElseIf pvIsToken(ucsTokKeyword) Then
        lNode = pvAddNode(ucsNodLiteral, m_lToken)
        m_uTree.Nodes(lNode).DataType = ucsTypNone
        m_lToken = m_lToken + 1
        Select Case m_uTree.Tokens(m_lToken - 1).NameId
        Case ucsKwdTrue, ucsKwdFalse
            m_uTree.Nodes(lNode).DataType = ucsTypBool
            m_uTree.Nodes(lNode).Value = (m_uTree.Tokens(m_lToken - 1).NameId = ucsKwdTrue)
        Case ucsKwdNothing
            m_uTree.Nodes(lNode).Kind = ucsNodNothing
        Case ucsKwdNew
            m_uTree.Nodes(lNode).Kind = ucsNodNew
            m_uTree.Nodes(lNode).TypeNode = pvParseTypeName()
        Case ucsKwdTypeOf
            m_uTree.Nodes(lNode).Kind = ucsNodTypeOf
            pvAddChild lNode, pvParsePath(ucsPthValue)
            If pvExpectKeyword(ucsKwdIs, "Is") Then
                m_uTree.Nodes(lNode).TypeNode = pvParseTypeName()
            End If
        Case ucsKwdAddressOf
            m_uTree.Nodes(lNode).Kind = ucsNodAddressOf
            pvAddChild lNode, pvParsePath(ucsPthName)
        Case Else
            m_lToken = m_lToken - 1
            pvFail ucsErrExpected, Param:="expression"
        End Select
    ElseIf pvIsStatementEnd() Then
        pvFail ucsErrExpected, Param:="expression"
    Else
        pvFailUnexpected
    End If
    pvParsePrimary = lNode
End Function

'--- Date and String are functions too, a dot or a ! alone belongs to With
Private Function pvIsPathStart() As Boolean
    Select Case m_uTree.Tokens(m_lToken).Kind
    Case ucsTokName, ucsTokDot, ucsTokBang
        pvIsPathStart = True
    Case ucsTokKeyword
        Select Case m_uTree.Tokens(m_lToken).NameId
        Case ucsKwdMe, ucsKwdDate, ucsKwdString
            pvIsPathStart = True
        End Select
    End Select
End Function

Private Function pvIsAttached(ByVal lToken As Long) As Boolean
    With m_uTree.Tokens(lToken - 1)
        pvIsAttached = (.Position + .Size = m_uTree.Tokens(lToken).Position Or .Line <> m_uTree.Tokens(lToken).Line)
    End With
End Function

'--- a name with everything attached to it: members, indexes and arguments in parentheses
Private Function pvParsePath(ByVal ePath As UcsPathEnum) As Long
    Dim lNode           As Long
    Dim lStart          As Long
    Dim lChild          As Long

    If Not pvIsPathStart() Then
        pvFail ucsErrExpected, Param:="name"
        Exit Function
    End If
    lStart = m_lToken
    Select Case True
    Case pvIsToken(ucsTokDot), pvIsToken(ucsTokBang)
        lNode = pvAddNode(ucsNodWithTarget, m_lToken)
        m_uTree.Nodes(lNode).DataType = ucsTypNone
    Case Else
        lNode = pvAddNode(IIf(pvIsKeyword(ucsKwdMe), ucsNodMe, ucsNodName), m_lToken)
        m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
        m_uTree.Nodes(lNode).DataType = ucsTypNone
        m_lToken = m_lToken + 1
    End Select
    Do While Not m_bFailed
        Select Case m_uTree.Tokens(m_lToken).Kind
        Case ucsTokDot, ucsTokBang
            If m_lToken > lStart Then
                If Not pvIsAttached(m_lToken) Then
                    Exit Do
                End If
            End If
            lChild = lNode
            m_lToken = m_lToken + 1
            If Not pvIsToken(ucsTokName) And Not pvIsToken(ucsTokKeyword) Then
                pvFail ucsErrExpected, Param:="name"
                Exit Do
            End If
            If m_uTree.Tokens(m_lToken - 1).Kind = ucsTokDot Then
                lNode = pvAddNode(ucsNodMember, m_lToken)
                m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
                pvAddChild lNode, lChild
            Else
                lNode = pvAddNode(ucsNodCall, m_lToken)
                m_uTree.Nodes(lNode).Flags = ucsFlgBang
                pvAddChild lNode, lChild
                lChild = pvAddNode(ucsNodLiteral, m_lToken)
                m_uTree.Nodes(lChild).DataType = ucsTypStr
                m_uTree.Nodes(lChild).Value = GetNameText(m_uTree.Tokens(m_lToken).NameId)
                pvAddChild lNode, lChild
            End If
            m_uTree.Nodes(lNode).DataType = ucsTypNone
            m_lToken = m_lToken + 1
        Case ucsTokOpenParen
            If Not pvIsPathIndex(ePath) Then
                Exit Do
            End If
            lChild = lNode
            lNode = pvAddNode(ucsNodCall, m_uTree.Nodes(lChild).Token)
            m_uTree.Nodes(lNode).DataType = ucsTypNone
            pvAddChild lNode, lChild
            m_lToken = m_lToken + 1
            If Not pvAcceptToken(ucsTokCloseParen) Then
                pvParseArguments lNode
                pvExpectToken ucsTokCloseParen, ")"
            End If
        Case Else
            Exit Do
        End Select
    Loop
    pvParsePath = lNode
End Function

'--- at the start of a statement parentheses can also surround the first argument
Private Function pvIsPathIndex(ByVal ePath As UcsPathEnum) As Boolean
    Dim lNext           As Long

    If ePath = ucsPthValue Then
        pvIsPathIndex = True
        Exit Function
    ElseIf ePath = ucsPthName Then
        Exit Function
    End If
    lNext = pvGetTokenAfterParens(m_lToken)
    Select Case m_uTree.Tokens(lNext).Kind
    Case ucsTokDot, ucsTokBang
        pvIsPathIndex = pvIsAttached(lNext)
    Case ucsTokOpenParen
        pvIsPathIndex = True
    Case ucsTokEqual
        pvIsPathIndex = (ePath = ucsPthTarget And Not pvIsAfterDebug())
    End Select
End Function

'--- Debug.Assert(lFlags And 1) = 1 compares, it is not an assignment
Private Function pvIsAfterDebug() As Boolean
    If m_lToken > 3 Then
        If m_uTree.Tokens(m_lToken - 2).Kind = ucsTokDot Then
            Select Case LCase$(GetNameText(m_uTree.Tokens(m_lToken - 1).NameId))
            Case "assert", "print"
                pvIsAfterDebug = (LCase$(GetNameText(m_uTree.Tokens(m_lToken - 3).NameId)) = "debug")
            End Select
        End If
    End If
End Function

Private Sub pvParseArguments(ByVal lCall As Long)
    Dim lNode           As Long

    Do
        '--- Input(5, #1), the scanner finds it only there
        pvAcceptToken ucsTokFileNumber
        If pvIsToken(ucsTokComma) Or pvIsToken(ucsTokCloseParen) Or pvIsStatementEnd() Then
            pvAddChild lCall, pvAddNode(ucsNodOmitted, m_lToken)
        ElseIf m_uTree.Tokens(m_lToken + 1).Kind = ucsTokAssign Then
            lNode = pvAddNode(ucsNodNamedArgument, m_lToken)
            m_uTree.Nodes(lNode).NameId = m_uTree.Tokens(m_lToken).NameId
            m_lToken = m_lToken + 2
            pvAddChild lNode, pvParseExpression(1)
            pvAddChild lCall, lNode
        ElseIf pvAcceptKeyword(ucsKwdByVal) Then
            lNode = pvAddNode(ucsNodByVal, m_lToken - 1)
            pvAddChild lNode, pvParseExpression(1)
            pvAddChild lCall, lNode
        Else
            pvAddChild lCall, pvParseExpression(1)
        End If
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
        Case ucsKwdLike
            pvGetOperator = ucsOprLike
        Case ucsKwdIs
            pvGetOperator = ucsOprIs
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

Private Function pvIsWord(sText As String) As Boolean
    If m_uTree.Tokens(m_lToken).Kind = ucsTokName And Not m_uTree.Tokens(m_lToken).IsBracketed Then
        pvIsWord = (LCase$(GetNameText(m_uTree.Tokens(m_lToken).NameId)) = sText)
    End If
End Function

Private Function pvAcceptWord(sText As String) As Boolean
    If pvIsWord(sText) And Not m_bFailed Then
        m_lToken = m_lToken + 1
        pvAcceptWord = True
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

'--- a property can end with End Sub or End Function too, as in VB6
Private Sub pvExpectEnd(ByVal eKeyword As UcsKeywordEnum, ByVal lStart As Long)
    Dim eFound          As UcsKeywordEnum

    If pvIsKeyword(ucsKwdEnd) Then
        eFound = m_uTree.Tokens(m_lToken + 1).NameId
        If eKeyword = ucsKwdProperty And (eFound = ucsKwdSub Or eFound = ucsKwdFunction) Then
            eFound = eKeyword
        End If
    End If
    If eFound = eKeyword Then
        m_lToken = m_lToken + 2
    Else
        pvFailNotClosed "End " & GetNameText(eKeyword), lStart
    End If
End Sub

Private Function pvSkipSeparator() As Boolean
    Select Case True
    Case pvIsToken(ucsTokEndOfLine), pvIsToken(ucsTokColon)
        m_lToken = m_lToken + 1
        pvSkipSeparator = True
    End Select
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
        Case ucsTokBang
            pvGetTokenText = "!"
        Case ucsTokHash, ucsTokFileNumber
            pvGetTokenText = "#"
        Case ucsTokSemicolon
            pvGetTokenText = ";"
        Case ucsTokAssign
            pvGetTokenText = ":="
        Case ucsTokEndOfLine, ucsTokEndOfFile
            pvGetTokenText = "end of line"
        Case Else
            pvGetTokenText = "operator"
        End Select
    End With
End Function

Private Function pvAddNode(ByVal eKind As UcsNodeEnum, ByVal lToken As Long) As Long
    If m_uTree.NodeCount = UBound(m_uTree.Nodes) Then
        ReDim Preserve m_uTree.Nodes(0 To 2 * m_uTree.NodeCount) As UcsNode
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
