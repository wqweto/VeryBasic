Attribute VB_Name = "mdConditions"
'=========================================================================
'
' VeryBasic
'
' Conditional compilation. Removes the tokens of #If branches that do not
' apply, together with the errors the scanner has found in them
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_uTree                     As UcsSyntaxTree
Private m_uDiags                    As UcsDiagnostics
Private m_aConstants()              As UcsConditionConstant
Private m_lConstants                As Long
Private m_lToken                    As Long
Private m_bFailed                   As Boolean

Private Type UcsConditionType
    Line                As Long
    IsActive            As Boolean
    IsOuterActive       As Boolean
    WasActive           As Boolean
    HasElse             As Boolean
End Type

Private Type UcsConditionConstant
    NameId              As Long
    Value               As Variant
End Type

'=========================================================================
' Functions
'=========================================================================

'--- the errors before lFirst are from other files
Public Sub ApplyConditions(uTree As UcsSyntaxTree, uDiags As UcsDiagnostics, ByVal lFirst As Long)
    Dim lIdx            As Long
    Dim uEmpty          As UcsSyntaxTree

    For lIdx = 1 To uTree.TokenCount
        If uTree.Tokens(lIdx).Kind = ucsTokHash Then
            Exit For
        End If
    Next
    If lIdx > uTree.TokenCount Then
        Exit Sub
    End If
    SwapTrees m_uTree, uTree
    m_uDiags = uDiags
    ReDim m_aConstants(1 To 16) As UcsConditionConstant
    m_lConstants = 0
    pvAddConstant InternName("Win32"), -1#
    pvAddConstant InternName("Win64"), CDbl(g_bX64)
    pvAddConstant InternName("VBA7"), -1#
    pvAddConstant InternName("VeryBasic"), -1#
    pvFilterTokens lFirst
    SwapTrees uTree, m_uTree
    uDiags = m_uDiags
    m_uTree = uEmpty
End Sub

Private Sub pvFilterTokens(ByVal lFirst As Long)
    Dim aStack()        As UcsConditionType
    Dim baHidden()      As Byte
    Dim bActive         As Boolean
    Dim lDepth          As Long
    Dim lCount          As Long

    ReDim aStack(0 To 16) As UcsConditionType
    ReDim baHidden(0 To m_uTree.Tokens(m_uTree.TokenCount).Line) As Byte
    bActive = True
    m_lToken = 1
    Do While m_lToken <= m_uTree.TokenCount
        If m_uTree.Tokens(m_lToken).Kind = ucsTokHash Then
            pvHandleDirective aStack, lDepth, bActive
        Else
            If bActive Or m_uTree.Tokens(m_lToken).Kind = ucsTokEndOfFile Then
                lCount = lCount + 1
                If lCount <> m_lToken Then
                    m_uTree.Tokens(lCount) = m_uTree.Tokens(m_lToken)
                End If
            ElseIf m_uTree.Tokens(m_lToken).Kind <> ucsTokEndOfLine Then
                baHidden(m_uTree.Tokens(m_lToken).Line) = 1
            End If
            m_lToken = m_lToken + 1
        End If
    Loop
    m_uTree.TokenCount = lCount
    If lDepth > 0 Then
        AddDiagnostic m_uDiags, ucsErrNotClosed, aStack(lDepth).Line, 1, Param:="#End If"
    End If
    pvRemoveHiddenErrors baHidden, lFirst
End Sub

'--- leaves the position at the end of the line, so that statements stay apart
Private Sub pvHandleDirective(aStack() As UcsConditionType, lDepth As Long, bActive As Boolean)
    Dim sName           As String
    Dim lName           As Long
    Dim lStart          As Long

    lStart = m_lToken
    m_lToken = m_lToken + 1
    sName = LCase$(GetNameText(m_uTree.Tokens(m_lToken).NameId))
    m_lToken = m_lToken + 1
    m_bFailed = False
    Select Case sName
    Case "const"
        lName = m_uTree.Tokens(m_lToken).NameId
        m_lToken = m_lToken + 1
        If bActive Then
            If lName = 0 Or m_uTree.Tokens(m_lToken).Kind <> ucsTokEqual Then
                pvFail ucsErrExpected, "#Const name = value"
            Else
                m_lToken = m_lToken + 1
                pvAddConstant lName, pvCalcExpression(1)
            End If
        End If
    Case "if"
        lDepth = lDepth + 1
        If lDepth > UBound(aStack) Then
            ReDim Preserve aStack(0 To 2 * lDepth) As UcsConditionType
        End If
        aStack(lDepth).Line = m_uTree.Tokens(lStart).Line
        aStack(lDepth).IsOuterActive = bActive
        aStack(lDepth).WasActive = False
        aStack(lDepth).HasElse = False
        bActive = pvCheckBranch(aStack(lDepth))
    Case "elseif", "else", "end"
        If lDepth = 0 Then
            pvFail ucsErrUnexpected, "#" & sName
        ElseIf sName = "end" Then
            bActive = aStack(lDepth).IsOuterActive
            lDepth = lDepth - 1
        ElseIf aStack(lDepth).HasElse Then
            pvFail ucsErrUnexpected, "#" & sName
        ElseIf sName = "elseif" Then
            bActive = pvCheckBranch(aStack(lDepth))
        Else
            aStack(lDepth).HasElse = True
            bActive = aStack(lDepth).IsOuterActive And Not aStack(lDepth).WasActive
        End If
    Case Else
        If bActive Then
            pvFail ucsErrUnexpected, "#"
        End If
    End Select
    Do While m_uTree.Tokens(m_lToken).Kind > ucsTokEndOfLine
        m_lToken = m_lToken + 1
    Loop
End Sub

Private Function pvCheckBranch(uCondition As UcsConditionType) As Boolean
    If Not uCondition.IsOuterActive Or uCondition.WasActive Then
        Exit Function
    End If
    pvCheckBranch = (pvGetNumber(pvCalcExpression(1)) <> 0)
    If m_uTree.Tokens(m_lToken).NameId <> ucsKwdThen Then
        pvFail ucsErrExpected, "Then"
    End If
    uCondition.WasActive = pvCheckBranch
End Function

Private Sub pvRemoveHiddenErrors(baHidden() As Byte, ByVal lFirst As Long)
    Dim lIdx            As Long
    Dim lCount          As Long

    lCount = lFirst - 1
    For lIdx = lFirst To m_uDiags.Count
        If baHidden(m_uDiags.Items(lIdx).Line) = 0 Then
            lCount = lCount + 1
            If lCount <> lIdx Then
                m_uDiags.Items(lCount) = m_uDiags.Items(lIdx)
            End If
        End If
    Next
    m_uDiags.Count = lCount
End Sub

Private Sub pvAddConstant(ByVal lName As Long, vValue As Variant)
    If m_lConstants = UBound(m_aConstants) Then
        ReDim Preserve m_aConstants(1 To 2 * m_lConstants) As UcsConditionConstant
    End If
    m_lConstants = m_lConstants + 1
    m_aConstants(m_lConstants).NameId = lName
    m_aConstants(m_lConstants).Value = vValue
End Sub

'--- the priorities are Or 1, And 2, Not 3, comparison 4, sum 5. A value is a Double or a String
Private Function pvCalcExpression(ByVal lPriority As Long) As Variant
    Dim vLeft           As Variant
    Dim eKind           As UcsTokenEnum
    Dim lName           As Long
    Dim lOperator       As Long
    Dim vRight          As Variant

    vLeft = pvCalcOperand()
    Do While Not m_bFailed
        eKind = m_uTree.Tokens(m_lToken).Kind
        lName = m_uTree.Tokens(m_lToken).NameId
        lOperator = 0
        Select Case eKind
        Case ucsTokEqual, ucsTokNotEqual, ucsTokLess, ucsTokLessEqual, ucsTokGreater, ucsTokGreaterEqual
            lOperator = 4
        Case ucsTokPlus, ucsTokMinus
            lOperator = 5
        Case ucsTokKeyword
            If lName = ucsKwdOr Then
                lOperator = 1
            ElseIf lName = ucsKwdAnd Then
                lOperator = 2
            End If
        End Select
        If lOperator = 0 Or lOperator < lPriority Then
            Exit Do
        End If
        m_lToken = m_lToken + 1
        vRight = pvCalcExpression(lOperator + 1)
        If lOperator = 4 Then
            vLeft = CDbl(pvCompareValues(eKind, vLeft, vRight))
        ElseIf eKind = ucsTokPlus And VarType(vLeft) = vbString And VarType(vRight) = vbString Then
            vLeft = vLeft & vRight
        ElseIf eKind = ucsTokPlus Then
            vLeft = pvGetNumber(vLeft) + pvGetNumber(vRight)
        ElseIf eKind = ucsTokMinus Then
            vLeft = pvGetNumber(vLeft) - pvGetNumber(vRight)
        ElseIf lName = ucsKwdOr Then
            vLeft = CDbl(pvGetNumber(vLeft) <> 0 Or pvGetNumber(vRight) <> 0)
        Else
            vLeft = CDbl(pvGetNumber(vLeft) <> 0 And pvGetNumber(vRight) <> 0)
        End If
    Loop
    pvCalcExpression = vLeft
End Function

Private Function pvCompareValues(ByVal eKind As UcsTokenEnum, vLeft As Variant, vRight As Variant) As Boolean
    Select Case eKind
    Case ucsTokEqual
        pvCompareValues = (vLeft = vRight)
    Case ucsTokNotEqual
        pvCompareValues = (vLeft <> vRight)
    Case ucsTokLess
        pvCompareValues = (vLeft < vRight)
    Case ucsTokLessEqual
        pvCompareValues = (vLeft <= vRight)
    Case ucsTokGreater
        pvCompareValues = (vLeft > vRight)
    Case ucsTokGreaterEqual
        pvCompareValues = (vLeft >= vRight)
    End Select
End Function

Private Function pvGetNumber(vValue As Variant) As Double
    If VarType(vValue) = vbString Then
        m_lToken = m_lToken - 1
        pvFail ucsErrExpected, "number"
    Else
        pvGetNumber = vValue
    End If
End Function

Private Function pvCalcOperand() As Variant
    Dim lIdx            As Long

    pvCalcOperand = 0#
    With m_uTree.Tokens(m_lToken)
        m_lToken = m_lToken + 1
        Select Case .Kind
        Case ucsTokLiteral
            If IsNumericType(.DataType) Then
                pvCalcOperand = CDbl(.Value)
                Exit Function
            ElseIf .DataType = ucsTypStr Then
                pvCalcOperand = CStr(.Value)
                Exit Function
            End If
        Case ucsTokMinus
            pvCalcOperand = -pvGetNumber(pvCalcOperand())
            Exit Function
        Case ucsTokOpenParen
            pvCalcOperand = pvCalcExpression(1)
            If m_uTree.Tokens(m_lToken).Kind = ucsTokCloseParen Then
                m_lToken = m_lToken + 1
                Exit Function
            End If
        Case ucsTokName
            '--- as in VB6, a name that is not defined is 0
            For lIdx = m_lConstants To 1 Step -1
                If m_aConstants(lIdx).NameId = .NameId Then
                    pvCalcOperand = m_aConstants(lIdx).Value
                    Exit For
                End If
            Next
            Exit Function
        Case ucsTokKeyword
            If .NameId = ucsKwdTrue Then
                pvCalcOperand = -1#
                Exit Function
            ElseIf .NameId = ucsKwdFalse Then
                Exit Function
            ElseIf .NameId = ucsKwdNot Then
                pvCalcOperand = CDbl(pvGetNumber(pvCalcExpression(4)) = 0)
                Exit Function
            End If
        End Select
    End With
    m_lToken = m_lToken - 1
    pvFail ucsErrExpected, "expression"
End Function

Private Sub pvFail(ByVal eNumber As UcsErrorEnum, sParam As String)
    If Not m_bFailed Then
        m_bFailed = True
        AddDiagnostic m_uDiags, eNumber, m_uTree.Tokens(m_lToken).Line, m_uTree.Tokens(m_lToken).Column, Param:=sParam
    End If
End Sub
