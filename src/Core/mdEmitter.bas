Attribute VB_Name = "mdEmitter"
'=========================================================================
'
' VeryBasic
'
' Writes the instructions of a procedure. Expressions have to be bound
' first, see mdBinder
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- VARTYPE
Private Const VT_I8                         As Long = 20

'=========================================================================
' Constants and member variables
'=========================================================================

'--- library
Private Const STR_CHECK_ELEMENT         As String = "CheckElement"
Private Const STR_FIND_OWNER            As String = "_FindOwner"
Private Const STR_IS_CONTROL            As String = "_IsControl"
Private Const STR_WAKE_FORM             As String = "_WakeForm"
Private Const STR_RELEASING             As String = "_Releasing"
'--- delayed arguments
Private Const LNG_DELAYED_VALUE         As Long = 0
Private Const LNG_DELAYED_PARAM         As Long = 1
Private Const LNG_DELAYED_VARIANT       As Long = 2
Private Const LNG_DELAYED_REFERENCE     As Long = 3
Private Const LNG_DELAYED_NULL          As Long = 4
'--- copies after a call
Private Const LNG_COPY_CAST             As Long = -1
Private Const LNG_COPY_ADDRESS          As Long = -2
'--- operands of PushSpecial
Private Const LNG_SPECIAL_MISSING       As Long = 2
'--- lines
Private Const LNG_NO_LINE               As Long = -1

'--- procedure
Public g_uProc                      As UcsProcedure
Public g_bDebug                     As Boolean
Public g_bTesting                   As Boolean
Private m_aKeys()                   As Long
Private m_lFirstKey                 As Long
Private m_lStack                    As Long
Private m_lPendingLine              As Long
Private m_bLocksArrays              As Boolean
'--- jumps
Private m_aLabels()                 As Long
Private m_lLabels                   As Long
Private m_aFixups()                 As UcsFixupType
Private m_lFixups                   As Long
'--- calls
Private m_aCopies()                 As UcsCopyType
Private m_lCopies                   As Long
Private m_aDelayed()                As UcsDelayedType
Private m_lDelayed                  As Long
Private m_aTemps()                  As Long
Private m_lTemps                    As Long
Private m_lReceiver                 As Long
Private m_aEarly()                  As UcsEarlyType
Private m_lEarly                    As Long
Private m_bInside                   As Boolean
'--- controls of a form
Private m_cFields                   As Collection
Private m_lReleaseLabel             As Long

Private Enum UcsEarlyEnum
    ucsErlBefore = 1
    ucsErlNeeded = 2
End Enum

Private Type UcsFixupType
    Position            As Long
    Label               As Long
End Type

'--- a value that goes back to the argument after the call
Private Type UcsCopyType
    Slot                As Long
    Node                As Long
    IsAnsi              As Boolean
    DataType            As UcsDataTypeEnum
    SourceType          As UcsDataTypeEnum
End Type

'--- a call in a calculation that is already in a local variable
Private Type UcsEarlyType
    Node                As Long
    Slot                As Long
End Type

'--- an argument that is calculated after the others. Position is its place on the stack
Private Type UcsDelayedType
    Node                As Long
    Kind                As Long
    Param               As Long
    Slot                As Long
    Position            As Long
End Type

'=========================================================================
' Functions
'=========================================================================

'--- procedures

Public Sub StartCode(sName As String)
    Dim uEmpty          As UcsProcedure

    g_uProc = uEmpty
    g_uProc.Name = sName
    g_uProc.ResultSlot = -1
    ReDim g_uProc.Code(0 To 255) As Long
    ReDim g_uProc.Statements(1 To 32) As UcsStatement
    ReDim g_uProc.Constants(0 To 15) As Variant
    ReDim g_uProc.Locals(0 To 15) As UcsVariable
    m_lFirstKey = 0
    ReDim m_aKeys(0 To 255) As Long
    m_lStack = 0
    m_lPendingLine = LNG_NO_LINE
    m_lLabels = 0
    m_lFixups = 0
    m_lCopies = 0
    m_lDelayed = 0
    m_lTemps = 0
    ReDim m_aLabels(1 To 64) As Long
    ReDim m_aFixups(1 To 64) As UcsFixupType
    ReDim m_aCopies(1 To 8) As UcsCopyType
    ReDim m_aDelayed(1 To 8) As UcsDelayedType
    ReDim m_aTemps(1 To 8) As Long
End Sub

Public Sub FinishCode()
    Dim lIdx            As Long

    For lIdx = 1 To m_lFixups
        g_uProc.Code(m_aFixups(lIdx).Position) = m_aLabels(m_aFixups(lIdx).Label)
    Next
    g_uProc.HasErrors = g_uProc.HasErrors Or g_bFailed
End Sub

'--- runs a constant expression, so constants follow the same rules as the program
Public Function EvaluateExpression(ByVal lExpr As Long, ByVal eType As UcsDataTypeEnum, vValue As Variant) As UcsErrorEnum
    Dim uSaved          As UcsProcedure
    Dim lStack          As Long
    Dim uProcedure      As UcsProcedure

    If m_lFirstKey + g_uProc.ConstantCount = 0 Then
        ReDim m_aKeys(0 To 255) As Long
    End If
    uSaved = g_uProc
    m_lFirstKey = m_lFirstKey + uSaved.ConstantCount
    lStack = m_lStack
    g_uProc = uProcedure
    g_uProc.ResultSlot = -1
    ReDim g_uProc.Code(0 To 63) As Long
    ReDim g_uProc.Statements(1 To 1) As UcsStatement
    ReDim g_uProc.Constants(0 To 15) As Variant
    ReDim g_uProc.Locals(0 To 15) As UcsVariable
    m_lStack = 0
    g_uProc.ResultSlot = AddLocal(vbNullString, eType)
    EmitExpression lExpr, eType
    Emit ucsOpcStoreLocalBool + eType, 0, -1
    Emit ucsOpcRet
    uProcedure = g_uProc
    g_uProc = uSaved
    m_lFirstKey = m_lFirstKey - uSaved.ConstantCount
    m_lStack = lStack
    EvaluateExpression = EvaluateProcedure(uProcedure, vValue)
End Function

Public Function AddLocal(sName As String, ByVal eType As UcsDataTypeEnum, Optional ByVal IsByRef As Boolean, Optional ByVal Role As Long) As Long
    If g_uProc.LocalCount > UBound(g_uProc.Locals) Then
        ReDim Preserve g_uProc.Locals(0 To 2 * g_uProc.LocalCount - 1) As UcsVariable
    End If
    g_uProc.Locals(g_uProc.LocalCount).Name = sName
    g_uProc.Locals(g_uProc.LocalCount).DataType = eType
    g_uProc.Locals(g_uProc.LocalCount).IsByRef = IsByRef
    g_uProc.Locals(g_uProc.LocalCount).Role = Role
    If Role <> 0 Then
        g_uProc.Locals(g_uProc.LocalCount).Statement = g_uProc.StatementCount
    End If
    AddLocal = g_uProc.LocalCount
    g_uProc.LocalCount = g_uProc.LocalCount + 1
End Function

'--- a variable for a value of this statement. Objects and similar are released when it ends
Private Function pvAddTemp(ByVal eType As UcsDataTypeEnum, Optional ByVal Release As Boolean = True) As Long
    Dim lIdx            As Long
    Dim lCount          As Long

    For lIdx = g_uProc.LocalCount - 1 To 0 Step -1
        If g_uProc.Locals(lIdx).Statement = g_uProc.StatementCount And g_uProc.Locals(lIdx).Role >= LNG_ROLE_TEMP Then
            lCount = lCount + 1
        End If
    Next
    pvAddTemp = AddLocal(vbNullString, eType, Role:=LNG_ROLE_TEMP + lCount)
    If Release And eType <> ucsTypStr And IsOwnedType(g_uOutput.Types, eType) Then
        If m_lTemps = UBound(m_aTemps) Then
            ReDim Preserve m_aTemps(1 To 2 * m_lTemps) As Long
        End If
        m_lTemps = m_lTemps + 1
        m_aTemps(m_lTemps) = pvAddTemp
    End If
End Function

'--- to be called where the values of a statement are no longer needed, before it jumps
Public Sub ClearTemps()
    Dim lIdx            As Long

    For lIdx = 1 To m_lTemps
        Emit ucsOpcClearLocal, m_aTemps(lIdx)
    Next
    m_lTemps = 0
End Sub

'--- statements, jumps and instructions

Public Sub StartStatement(ByVal lToken As Long)
    m_lTemps = 0
    g_uProc.StatementCount = g_uProc.StatementCount + 1
    If g_uProc.StatementCount > UBound(g_uProc.Statements) Then
        ReDim Preserve g_uProc.Statements(1 To 2 * g_uProc.StatementCount) As UcsStatement
    End If
    With g_uProc.Statements(g_uProc.StatementCount)
        .Position = g_uProc.CodeSize
        .Line = g_uTree.Tokens(lToken).Line
        .Column = g_uTree.Tokens(lToken).Column
        .WithSlot = -1
        If g_lWithName <> 0 Then
            .WithName = GetNameText(g_lWithName)
        ElseIf g_lWithSymbol <> 0 Then
            If g_aSymbols(g_lWithSymbol).DataType <> ucsTypNone Then
                .WithSlot = g_aSymbols(g_lWithSymbol).Index
            End If
        End If
    End With
    Emit ucsOpcStmt
    If m_lPendingLine <> LNG_NO_LINE Then
        Emit ucsOpcSetLine, m_lPendingLine
        m_lPendingLine = LNG_NO_LINE
    End If
End Sub

'--- the next statement has a line number
Public Sub SetPendingLine(ByVal lLine As Long)
    m_lPendingLine = lLine
End Sub

Public Sub Emit(ByVal eOpcode As UcsOpcodeEnum, Optional ByVal Operand As Long, Optional ByVal StackChange As Long)
    If g_uProc.CodeSize + 2 > UBound(g_uProc.Code) Then
        ReDim Preserve g_uProc.Code(0 To 2 * UBound(g_uProc.Code) + 1) As Long
    End If
    g_uProc.Code(g_uProc.CodeSize) = eOpcode
    g_uProc.CodeSize = g_uProc.CodeSize + 1
    If GetOpcodeOperand(eOpcode) <> ucsOpdNone Then
        g_uProc.Code(g_uProc.CodeSize) = Operand
        g_uProc.CodeSize = g_uProc.CodeSize + 1
    End If
    m_lStack = m_lStack + StackChange
    If m_lStack > g_uProc.MaxStack Then
        g_uProc.MaxStack = m_lStack
    End If
End Sub

Public Sub EmitJump(ByVal eOpcode As UcsOpcodeEnum, ByVal lLabel As Long, Optional ByVal StackChange As Long)
    Emit eOpcode, , StackChange
    m_lFixups = m_lFixups + 1
    If m_lFixups > UBound(m_aFixups) Then
        ReDim Preserve m_aFixups(1 To 2 * m_lFixups) As UcsFixupType
    End If
    m_aFixups(m_lFixups).Position = g_uProc.CodeSize - 1
    m_aFixups(m_lFixups).Label = lLabel
End Sub

Public Function AddLabel() As Long
    m_lLabels = m_lLabels + 1
    If m_lLabels > UBound(m_aLabels) Then
        ReDim Preserve m_aLabels(1 To 2 * m_lLabels) As Long
    End If
    AddLabel = m_lLabels
End Function

Public Sub PlaceLabel(ByVal lLabel As Long)
    m_aLabels(lLabel) = g_uProc.CodeSize
End Sub

'--- conditions

Public Sub EmitCondition(ByVal lExpr As Long, ByVal lLabel As Long, ByVal JumpIfTrue As Boolean)
    If BindValue(lExpr) Then
        If CheckConversion(lExpr, ucsTypBool) Then
            If g_uTree.Nodes(lExpr).DataType = ucsTypVar Then
                EmitExpression lExpr, ucsTypVar
                EmitTest ucsTypVar
            Else
                EmitExpression lExpr, ucsTypBool
            End If
            EmitConditionJump lLabel, JumpIfTrue
        End If
    End If
End Sub

Public Sub EmitConditionJump(ByVal lLabel As Long, ByVal JumpIfTrue As Boolean)
    ClearTemps
    If JumpIfTrue Then
        EmitJump ucsOpcJumpIf, lLabel, -1
    Else
        EmitJump ucsOpcJumpIfNot, lLabel, -1
    End If
End Sub

'--- a comparison of Variants can be Null, which counts as False
Public Sub EmitTest(ByVal eType As UcsDataTypeEnum)
    If eType = ucsTypVar Then
        Emit ucsOpcTestVar
    End If
End Sub

'--- Select Case compares a variable without a name with an expression, which gets the type of the variable first
Public Sub EmitSlotCompare(ByVal lSlot As Long, ByVal eType As UcsDataTypeEnum, ByVal eOperator As UcsOperatorEnum, ByVal lExpr As Long)
    Dim eCalc           As UcsDataTypeEnum
    Dim eResult         As UcsDataTypeEnum

    If eType = ucsTypByte And GetValueType(lExpr) = ucsTypBool Then
        '--- True is less than 0 there
        eCalc = ucsTypInt
        eResult = ucsTypBool
    ElseIf eType <> ucsTypVar Then
        '--- Case 1 is the text "1" after a text and True after a Boolean
        eCalc = eType
        eResult = ucsTypBool
    Else
        GetBinaryTypes eOperator, eType, GetValueType(lExpr), eCalc, eResult
    End If
    Emit ucsOpcLoadLocalBool + eType, lSlot, 1
    EmitConversion eType, eCalc
    EmitExpression lExpr, eCalc
    If eCalc = ucsTypVar Then
        pvEmitCompare eOperator, eType, GetValueType(lExpr)
    Else
        EmitOperator eOperator, eCalc
    End If
    EmitTest eResult
End Sub

'--- Variants. As in VB6 a value that has a type decides how it is compared with a Variant
Private Sub pvEmitCompare(ByVal eOperator As UcsOperatorEnum, ByVal eLeft As UcsDataTypeEnum, ByVal eRight As UcsDataTypeEnum)
    Dim lMode           As Long

    If GetSlot(eLeft) < ucsTypObj Then
        lMode = LNG_COMPARE_LEFT
    ElseIf GetSlot(eRight) < ucsTypObj Then
        lMode = LNG_COMPARE_RIGHT
    End If
    If g_aUnits(g_lUnit).IsTextCompare Then
        lMode = lMode Or LNG_COMPARE_TEXT
    End If
    If lMode <> 0 Then
        Emit ucsOpcCompareTyped, lMode Or (eOperator - ucsOprEq), -1
    Else
        EmitOperator eOperator, ucsTypVar
    End If
End Sub

'--- values

'--- leaves the value on the stack. The value of a UDT is its address
Public Sub EmitExpression(ByVal lNode As Long, ByVal eTarget As UcsDataTypeEnum)
    Dim eType           As UcsDataTypeEnum
    Dim lLeft           As Long
    Dim lSlot           As Long
    Dim bInside         As Boolean

    eType = g_uTree.Nodes(lNode).DataType
    lLeft = g_uTree.Nodes(lNode).FirstChild
    If eTarget = ucsTypVar And eType >= LNG_TYPE_FIRST Then
        If GetKind(eType) = ucsKndRecord Then
            pvEmitRecord lNode
            Emit ucsOpcRecordToVar, eType
            Exit Sub
        End If
    ElseIf eType = ucsTypVar And eTarget >= LNG_TYPE_FIRST Then
        If GetKind(eTarget) = ucsKndRecord Then
            '--- the Variant stays until the end of the statement
            EmitExpression lNode, ucsTypVar
            lSlot = pvAddTemp(ucsTypVar)
            Emit ucsOpcStoreLocalVar, lSlot, -1
            Emit ucsOpcPushLocalRef, lSlot, 1
            Emit ucsOpcVarRecord, eTarget
            Exit Sub
        End If
    End If
    If (g_uTree.Nodes(lNode).Flags And ucsFlgConstant) <> 0 Then
        If CheckDigits(lNode) Then
            EmitConstant g_uTree.Nodes(lNode).Value, eType, eTarget
        End If
        Exit Sub
    ElseIf (g_uTree.Nodes(lNode).Flags And ucsFlgCast) <> 0 Then
        If pvEmitCast(lNode, lLeft) Then
            EmitConversion eType, eTarget
            Exit Sub
        End If
    ElseIf eType = ucsTypSng Then
        If pvEmitWide(lNode, eTarget) Then
            Exit Sub
        End If
    End If
    Select Case g_uTree.Nodes(lNode).Kind
    Case ucsNodParen
        If g_uTree.Nodes(lLeft).DataType = ucsTypVar And eType <> ucsTypVar And eType <> ucsTypNone Then
            '--- a Variant for a parameter of a library that has another type
            EmitExpression lLeft, eType
        Else
            EmitExpression lLeft, eTarget
            Exit Sub
        End If
    Case ucsNodUnary
        If GetSlot(g_uTree.Nodes(lLeft).DataType) = ucsTypArr Then
            EmitAddress lLeft
            pvEmitAddressCode ucsOpcLoadIndPtr
        Else
            EmitExpression lLeft, eType
        End If
        If g_uTree.Nodes(lNode).Operator = ucsOprNot Then
            Emit ucsOpcNotBool + eType
        ElseIf eType = ucsTypDate Then
            Emit ucsOpcConvDbl, ucsTypDate
            Emit ucsOpcNegDbl
            Emit ucsOpcConvDate, ucsTypDbl
        Else
            Emit ucsOpcNegInt - ucsTypInt + eType
        End If
    Case ucsNodBinary
        pvEmitBinary lNode, lLeft, g_uTree.Nodes(lLeft).NextNode
    Case ucsNodNothing
        Emit ucsOpcPushNothing, , 1
        If GetSlot(eTarget) = ucsTypObj Then
            eType = eTarget
        End If
    Case ucsNodNew
        Emit ucsOpcNewObject, eType, 1
    Case ucsNodTypeOf
        If pvIsExtenderCheck(lNode) Then
            EmitExpression lLeft, ucsTypObj
            Emit ucsOpcCall, g_aSymbols(pvFindLibraryProcedure(STR_IS_CONTROL)).Index
        ElseIf GetValueType(lLeft) = ucsTypVar Then
            EmitExpression lLeft, ucsTypVar
            Emit ucsOpcTypeOfVar, g_uTree.Nodes(g_uTree.Nodes(lNode).TypeNode).DataType
        Else
            pvEmitObject lLeft
            Emit ucsOpcTypeOf, g_uTree.Nodes(g_uTree.Nodes(lNode).TypeNode).DataType
        End If
    Case ucsNodAddressOf
        pvEmitProcedureAddress lNode, lLeft
    Case ucsNodOmitted
        Emit ucsOpcPushSpecial, LNG_SPECIAL_MISSING, 1
        eType = ucsTypVar
    Case Else
        bInside = m_bInside
        m_bInside = False
        If pvIsEarly(lNode, lSlot) Then
            Emit ucsOpcLoadLocalBool + GetSlot(eType), lSlot, 1
        ElseIf HasAddress(lNode) Or IsConstantArray(lNode) Then
            EmitLoad lNode
            eType = GetValueType(lNode)
        ElseIf g_uTree.Nodes(lNode).Access = ucsAccArray Then
            pvEmitArray lNode
        ElseIf KeepsNull(lNode) And GetSlot(eTarget) <> ucsTypVar Then
            '--- Null is an error there
            pvEmitCall lNode, SkipNull:=True
            eType = GetBuiltinType(g_uTree.Nodes(lNode).Index)
        Else
            pvEmitCall lNode
            If GetSlot(eType) = ucsTypRec And GetSlot(eTarget) = ucsTypRec Then
                pvEmitRecordResult eType
            End If
        End If
        m_bInside = bInside
    End Select
    If eType = ucsTypPtr Then
        pvCheckPointer lNode, eTarget
    End If
    EmitConversion eType, eTarget
End Sub

'--- VB6 makes the calls of a calculation with floating point numbers before the calculation itself, all but one that it starts
'--- with. Nothing is done when the order cannot be seen
Private Sub pvEmitEarly(ByVal lNode As Long)
    Dim aCalls()        As Long
    Dim lCount          As Long
    Dim eState          As UcsEarlyEnum
    Dim lIdx            As Long
    Dim lSlot           As Long

    ReDim aCalls(0 To 7) As Long
    pvFindEarly lNode, True, aCalls, lCount, eState
    If (eState And ucsErlNeeded) <> 0 Then
        For lIdx = 0 To lCount - 1
            EmitExpression aCalls(lIdx), g_uTree.Nodes(aCalls(lIdx)).DataType
            lSlot = pvAddTemp(g_uTree.Nodes(aCalls(lIdx)).DataType)
            Emit ucsOpcStoreLocalBool + GetSlot(g_uTree.Nodes(aCalls(lIdx)).DataType), lSlot, -1
            If m_lEarly = 0 Then
                ReDim m_aEarly(1 To 16) As UcsEarlyType
            ElseIf m_lEarly = UBound(m_aEarly) Then
                ReDim Preserve m_aEarly(1 To 2 * m_lEarly) As UcsEarlyType
            End If
            m_lEarly = m_lEarly + 1
            m_aEarly(m_lEarly).Node = aCalls(lIdx)
            m_aEarly(m_lEarly).Slot = lSlot
        Next
    End If
End Sub

Private Function pvIsEarly(ByVal lNode As Long, lSlot As Long) As Boolean
    Dim lIdx            As Long

    For lIdx = m_lEarly To 1 Step -1
        If m_aEarly(lIdx).Node = lNode Then
            lSlot = m_aEarly(lIdx).Slot
            pvIsEarly = True
            Exit For
        End If
    Next
End Function

'--- bFirst is for what the calculation starts with
Private Sub pvFindEarly(ByVal lNode As Long, ByVal bFirst As Boolean, aCalls() As Long, lCount As Long, eState As UcsEarlyEnum)
    Dim lChild          As Long

    If (g_uTree.Nodes(lNode).Flags And ucsFlgConstant) <> 0 Then
        Exit Sub
    End If
    lChild = g_uTree.Nodes(lNode).FirstChild
    Select Case g_uTree.Nodes(lNode).Kind
    Case ucsNodParen, ucsNodUnary
        pvFindEarly lChild, bFirst, aCalls, lCount, eState
    Case ucsNodBinary
        pvFindEarly lChild, bFirst, aCalls, lCount, eState
        pvFindEarly g_uTree.Nodes(lChild).NextNode, False, aCalls, lCount, eState
    Case Else
        If pvIsInline(lNode) Then
            pvFindEarly g_uTree.Nodes(lChild).NextNode, bFirst, aCalls, lCount, eState
        ElseIf HasAddress(lNode) Or IsConstantArray(lNode) Then
            If Not pvIsOwnLocal(lNode) Then
                eState = eState Or ucsErlBefore
            End If
        ElseIf pvHasState(lNode) Then
            If bFirst Then
                eState = eState Or ucsErlBefore
            Else
                If (eState And ucsErlBefore) <> 0 Then
                    eState = eState Or ucsErlNeeded
                End If
                If lCount > UBound(aCalls) Then
                    ReDim Preserve aCalls(0 To 2 * lCount) As Long
                End If
                aCalls(lCount) = lNode
                lCount = lCount + 1
            End If
        End If
    End Select
End Sub

'--- a variable that a call cannot change
Private Function pvIsOwnLocal(ByVal lNode As Long) As Boolean
    If g_uTree.Nodes(lNode).Access = ucsAccVariable Then
        With g_aSymbols(g_uTree.Nodes(lNode).Symbol)
            pvIsOwnLocal = (.Kind = ucsSymLocal And Not .IsByRef)
        End With
    End If
End Function

'--- a function of a number that the processor calculates
Private Function pvIsInline(ByVal lNode As Long) As Boolean
    If g_uTree.Nodes(lNode).Access = ucsAccConversion Then
        pvIsInline = (GetSlot(GetValueType(g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode)) < ucsTypStr)
    ElseIf g_uTree.Nodes(lNode).Access = ucsAccBuiltin Then
        Select Case g_uTree.Nodes(lNode).Index
        Case ucsBltAbs, ucsBltAtn, ucsBltCos, ucsBltExp, ucsBltFix, ucsBltInt, ucsBltLog, ucsBltSgn, ucsBltSin, ucsBltSqr, ucsBltTan
            pvIsInline = True
        End Select
    End If
End Function

'--- what it gives depends on when it is called, or something in its arguments does
Private Function pvHasState(ByVal lNode As Long) As Boolean
    Dim lChild          As Long

    If (g_uTree.Nodes(lNode).Flags And ucsFlgConstant) <> 0 Then
        Exit Function
    End If
    Select Case g_uTree.Nodes(lNode).Access
    Case ucsAccProcedure, ucsAccMethod, ucsAccLate, ucsAccLateIndex
        pvHasState = True
    Case ucsAccBuiltin
        pvHasState = (g_uTree.Nodes(lNode).Index = ucsBltRnd)
    End Select
    lChild = g_uTree.Nodes(lNode).FirstChild
    Do While lChild <> 0 And Not pvHasState
        pvHasState = pvHasState(lChild)
        lChild = g_uTree.Nodes(lChild).NextNode
    Loop
End Function

'--- as in VB6 only the end of a calculation with Single is rounded, and not even that when another number is needed. False when
'--- there is nothing between, a single step gives the same as one with Double
Private Function pvEmitWide(ByVal lNode As Long, ByVal eTarget As UcsDataTypeEnum) As Boolean
    Dim bIsNumber       As Boolean
    Dim lLeft           As Long
    Dim lEarly          As Long
    Dim bInside         As Boolean

    If Not pvIsWide(lNode) Then
        Exit Function
    End If
    Select Case eTarget
    Case ucsTypBool, ucsTypByte, ucsTypInt, ucsTypLong, ucsTypPtr, ucsTypDbl, ucsTypCur, ucsTypDate
        bIsNumber = True
        pvEmitWide = True
    Case Else
        Do While g_uTree.Nodes(lNode).Kind = ucsNodParen
            lNode = g_uTree.Nodes(lNode).FirstChild
        Loop
        lLeft = g_uTree.Nodes(lNode).FirstChild
        pvEmitWide = pvIsWide(lLeft)
        If Not pvEmitWide And g_uTree.Nodes(lNode).Kind = ucsNodBinary Then
            pvEmitWide = pvIsWide(g_uTree.Nodes(lLeft).NextNode)
        End If
    End Select
    If pvEmitWide Then
        lEarly = m_lEarly
        bInside = m_bInside
        If Not m_bInside Then
            pvEmitEarly lNode
            m_bInside = True
        End If
        pvEmitDouble lNode
        m_lEarly = lEarly
        m_bInside = bInside
        If Not bIsNumber Then
            EmitConversion ucsTypDbl, ucsTypSng
        End If
        EmitConversion IIf(bIsNumber, ucsTypDbl, ucsTypSng), eTarget
    End If
End Function

Private Function pvIsWide(ByVal lNode As Long) As Boolean
    Do While g_uTree.Nodes(lNode).Kind = ucsNodParen
        lNode = g_uTree.Nodes(lNode).FirstChild
    Loop
    If g_uTree.Nodes(lNode).DataType = ucsTypSng And (g_uTree.Nodes(lNode).Flags And (ucsFlgConstant Or ucsFlgCast)) = 0 Then
        Select Case g_uTree.Nodes(lNode).Kind
        Case ucsNodUnary
            pvIsWide = pvIsWide(g_uTree.Nodes(lNode).FirstChild)
        Case ucsNodBinary
            Select Case g_uTree.Nodes(lNode).Operator
            Case ucsOprAdd, ucsOprSub, ucsOprMul, ucsOprDiv
                pvIsWide = True
            End Select
        End Select
    End If
End Function

Private Sub pvEmitDouble(ByVal lNode As Long)
    Dim lLeft           As Long

    If Not pvIsWide(lNode) Then
        EmitExpression lNode, ucsTypDbl
        Exit Sub
    End If
    Do While g_uTree.Nodes(lNode).Kind = ucsNodParen
        lNode = g_uTree.Nodes(lNode).FirstChild
    Loop
    lLeft = g_uTree.Nodes(lNode).FirstChild
    pvEmitDouble lLeft
    If g_uTree.Nodes(lNode).Kind = ucsNodUnary Then
        Emit ucsOpcNegDbl
    Else
        pvEmitDouble g_uTree.Nodes(lLeft).NextNode
        EmitOperator g_uTree.Nodes(lNode).Operator, ucsTypDbl
    End If
End Sub

'--- Array() with elements that are known only when the program runs
Private Sub pvEmitArray(ByVal lNode As Long)
    Dim eArray          As UcsDataTypeEnum
    Dim lSlot           As Long
    Dim lIndex          As Long
    Dim eElement        As UcsDataTypeEnum
    Dim lArg            As Long

    eArray = g_uTree.Nodes(lNode).DataType
    lSlot = pvAddTemp(eArray)
    lIndex = g_aUnits(g_lUnit).BaseIndex
    Emit ucsOpcPushLocalRef, lSlot, 1
    Emit ucsOpcPushLong, lIndex, 1
    Emit ucsOpcPushLong, lIndex + g_uTree.Nodes(lNode).Index - 1, 1
    Emit ucsOpcPushLong, 1, 1
    Emit ucsOpcReDim, eArray, -4
    eElement = GetElement(eArray)
    lArg = g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode
    Do While lArg <> 0
        EmitExpression lArg, IIf(GetKind(eElement) = ucsKndFixedString, ucsTypStr, eElement)
        Emit ucsOpcPushLocalRef, lSlot, 1
        Emit ucsOpcPushLong, lIndex, 1
        Emit ucsOpcElementRef, 1, -1
        If GetKind(eElement) = ucsKndFixedString Then
            Emit ucsOpcStoreFixed, eElement, -2
        Else
            Emit ucsOpcStoreIndBool + GetSlot(eElement), , -2
        End If
        lIndex = lIndex + 1
        lArg = g_uTree.Nodes(lArg).NextNode
    Loop
    Emit ucsOpcLoadLocalArr, lSlot, 1
End Sub

'--- the UDT returned by a function goes to a variable, whose address stays on the stack
Private Sub pvEmitRecordResult(ByVal eType As UcsDataTypeEnum)
    Dim lSlot           As Long

    lSlot = pvAddTemp(eType)
    Emit ucsOpcStoreRecord, lSlot, -1
    Emit ucsOpcPushParamRef, lSlot, 1
End Sub

Private Sub pvEmitBinary(ByVal lNode As Long, ByVal lLeft As Long, ByVal lRight As Long)
    Dim eOperator       As UcsOperatorEnum
    Dim eCalc           As UcsDataTypeEnum
    Dim eResult         As UcsDataTypeEnum
    Dim lSlot           As Long
    Dim lOther          As Long
    Dim lEarly          As Long
    Dim bInside         As Boolean

    eOperator = g_uTree.Nodes(lNode).Operator
    If eOperator = ucsOprIs Then
        pvEmitObject lLeft
        pvEmitObject lRight
        Emit ucsOpcIsSame, , -1
        Exit Sub
    ElseIf eOperator = ucsOprLike Then
        lSlot = pvEmitNullable(lLeft, ucsTypStr)
        lOther = pvEmitNullable(lRight, ucsTypStr)
        Emit IIf(g_aUnits(g_lUnit).IsTextCompare, ucsOpcLikeText, ucsOpcLike), , -1
        pvEmitKeepNull ucsTypBool, lSlot, lOther
        Exit Sub
    End If
    GetBinaryTypes eOperator, GetValueType(lLeft), GetValueType(lRight), eCalc, eResult
    lEarly = m_lEarly
    bInside = m_bInside
    If Not m_bInside And (eCalc = ucsTypSng Or eCalc = ucsTypDbl) Then
        pvEmitEarly lNode
        m_bInside = True
    End If
    EmitExpression lLeft, eCalc
    EmitExpression lRight, eCalc
    m_lEarly = lEarly
    m_bInside = bInside
    If eCalc = ucsTypVar And eOperator >= ucsOprEq And eOperator <= ucsOprGe Then
        pvEmitCompare eOperator, GetValueType(lLeft), GetValueType(lRight)
    Else
        EmitOperator eOperator, eCalc
    End If
    If eResult = ucsTypDate Then
        EmitConversion eCalc, eResult
    End If
End Sub

Public Sub EmitOperator(ByVal eOperator As UcsOperatorEnum, ByVal eCalc As UcsDataTypeEnum)
    If eCalc = ucsTypStr And eOperator >= ucsOprEq And eOperator <= ucsOprGe Then
        If g_aUnits(g_lUnit).IsTextCompare Then
            Emit ucsOpcCompareText, , -1
            Emit ucsOpcPushLong, 0, 1
            eCalc = ucsTypLong
        End If
    End If
    Select Case eOperator
    Case ucsOprAdd
        If eCalc = ucsTypStr Then
            Emit ucsOpcConcat, , -1
        Else
            Emit ucsOpcAddByte - ucsTypByte + eCalc, , -1
        End If
    Case ucsOprSub
        Emit ucsOpcSubByte - ucsTypByte + eCalc, , -1
    Case ucsOprMul
        Emit ucsOpcMulByte - ucsTypByte + eCalc, , -1
    Case ucsOprDiv
        Emit ucsOpcDivSng - ucsTypSng + eCalc, , -1
    Case ucsOprIDiv
        Emit ucsOpcIDivByte - ucsTypByte + eCalc, , -1
    Case ucsOprMod
        Emit ucsOpcModByte - ucsTypByte + eCalc, , -1
    Case ucsOprPow
        Emit ucsOpcPowDbl - ucsTypDbl + eCalc, , -1
    Case ucsOprConcat
        If eCalc = ucsTypVar Then
            Emit ucsOpcConcatVar, , -1
        Else
            Emit ucsOpcConcat, , -1
        End If
    Case ucsOprEq
        Emit ucsOpcEqBool + eCalc, , -1
    Case ucsOprNe
        Emit ucsOpcNeBool + eCalc, , -1
    Case ucsOprLt
        Emit ucsOpcLtBool + eCalc, , -1
    Case ucsOprLe
        Emit ucsOpcLeBool + eCalc, , -1
    Case ucsOprGt
        Emit ucsOpcGtBool + eCalc, , -1
    Case ucsOprGe
        Emit ucsOpcGeBool + eCalc, , -1
    Case ucsOprAnd
        Emit ucsOpcAndBool + eCalc, , -1
    Case ucsOprOr
        Emit ucsOpcOrBool + eCalc, , -1
    Case ucsOprXor
        Emit ucsOpcXorBool + eCalc, , -1
    Case ucsOprEqv
        Emit ucsOpcEqvBool + eCalc, , -1
    Case ucsOprImp
        Emit ucsOpcImpBool + eCalc, , -1
    End Select
End Sub

Private Sub pvEmitProcedureAddress(ByVal lNode As Long, ByVal lPath As Long)
    Dim lBase           As Long

    If g_aSymbols(g_uTree.Nodes(g_uTree.Nodes(lNode).Symbol).Symbol).Owner = ucsTypNone Then
        Emit ucsOpcProcAddress, g_uTree.Nodes(lNode).Index, 1
        Exit Sub
    ElseIf g_uTree.Nodes(lPath).Kind = ucsNodMember Then
        lBase = g_uTree.Nodes(lPath).FirstChild
        EmitExpression lBase, g_uTree.Nodes(lBase).DataType
    Else
        Emit ucsOpcLoadLocalObj, 0, 1
    End If
    Emit ucsOpcMethodAddress, g_uTree.Nodes(lNode).Index
End Sub

'--- an object with any of its interfaces
Private Sub pvEmitObject(ByVal lNode As Long)
    If g_uTree.Nodes(lNode).DataType = ucsTypVar Then
        '--- see ConvertOperand
        EmitExpression lNode, ucsTypVar
        Emit ucsOpcConvObj, ucsTypObj
    Else
        EmitExpression lNode, IIf(IsDirectType(g_uOutput.Types, g_uTree.Nodes(lNode).DataType), g_uTree.Nodes(lNode).DataType, ucsTypObj)
    End If
End Sub

'--- the value of a Set to a Variant, an error if it is not an object
Public Sub EmitObjectVariant(ByVal lNode As Long)
    Dim eType           As UcsDataTypeEnum

    eType = g_uTree.Nodes(lNode).DataType
    If eType = ucsTypVar Then
        EmitExpression lNode, ucsTypVar
        Emit ucsOpcConvVar, ucsTypVar
    Else
        pvEmitObject lNode
        EmitConversion IIf(IsDirectType(g_uOutput.Types, eType), eType, ucsTypObj), ucsTypVar
    End If
End Sub

Public Sub EmitConversion(ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum)
    Dim eFromSlot       As UcsDataTypeEnum
    Dim eToSlot         As UcsDataTypeEnum

    eFromSlot = GetSlot(eFrom)
    eToSlot = GetSlot(eTo)
    If eFrom = eTo Or eToSlot = ucsTypRec Then
        Exit Sub
    ElseIf eFromSlot = ucsTypVar And IsDirectType(g_uOutput.Types, eTo) Then
        '--- see ConvertOperand
        Emit ucsOpcConvObj, eTo
        Exit Sub
    ElseIf eFromSlot <> eToSlot Then
        '--- the operand tells the elements of an array
        Emit ucsOpcConvBool + eToSlot, IIf(eFromSlot = ucsTypArr Or IsDirectType(g_uOutput.Types, eFrom), eFrom, eFromSlot)
    End If
    If FindExtenderClass(eTo) <> 0 Then
        '--- any object
    ElseIf eToSlot = ucsTypObj And (eTo >= LNG_TYPE_FIRST Or IsDirectType(g_uOutput.Types, eFrom) Or IsPartType(eFrom)) Then
        Emit ucsOpcCastObject, eTo
    ElseIf eToSlot = ucsTypArr And eFromSlot = ucsTypVar Then
        Emit ucsOpcCastArray, eTo
    End If
End Sub

Private Function pvGetConstantType(vValue As Variant) As UcsDataTypeEnum
    pvGetConstantType = ucsTypPtr
    If VarType(vValue) <> VT_I8 Then
        pvGetConstantType = GetVariantType(VarType(vValue))
    End If
End Function

'--- the address of an object, which has the size of a Long in a program for x86
Private Sub pvEmitAddressCode(ByVal eOpcode As UcsOpcodeEnum, Optional ByVal Operand As Long, Optional ByVal StackChange As Long)
    Emit (eOpcode And LNG_OPCODE_FAMILY) + GetPointerType(), Operand, StackChange
End Sub

Public Sub EmitConstant(vValue As Variant, ByVal eType As UcsDataTypeEnum, ByVal eTarget As UcsDataTypeEnum)
    Dim vTyped          As Variant

    vTyped = vValue
    If eType <> eTarget Then
        If ConvertConstant(vTyped, eType, eTarget) Then
            eType = eTarget
        End If
    End If
    Select Case eType
    Case ucsTypBool, ucsTypByte, ucsTypInt, ucsTypLong
        Emit ucsOpcPushBool + eType, CLng(vTyped), 1
    Case ucsTypPtr
        If VarType(vTyped) = VT_I8 Then
            Emit ucsOpcPushWide, pvAddConstant(vTyped), 1
        Else
            Emit ucsOpcPushPtr, CLng(vTyped), 1
        End If
    Case ucsTypVar
        Emit ucsOpcPushSpecial, Abs(IsNull(vTyped)), 1
    Case Else
        Emit ucsOpcPushBool + eType, pvAddConstant(vTyped), 1
    End Select
    EmitConversion eType, eTarget
End Sub

'--- converts whole numbers and floating point literals that fit, the rest is left for run time
Public Function ConvertConstant(vValue As Variant, ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum) As Boolean
    Dim vWide           As Variant

    Select Case eFrom
    Case ucsTypByte, ucsTypInt, ucsTypLong
        ConvertConstant = True
        Select Case eTo
        Case ucsTypPtr
            vValue = CLng(vValue)
        Case ucsTypByte
            ConvertConstant = (vValue >= 0 And vValue <= 255)
            If ConvertConstant Then
                vValue = CByte(vValue)
            End If
        Case ucsTypInt
            ConvertConstant = (vValue >= -32768 And vValue <= 32767)
            If ConvertConstant Then
                vValue = CInt(vValue)
            End If
        Case ucsTypLong
            vValue = CLng(vValue)
        Case ucsTypSng
            vValue = CSng(vValue)
        Case ucsTypDbl
            vValue = CDbl(vValue)
        Case ucsTypCur
            vValue = CCur(vValue)
        Case Else
            ConvertConstant = False
        End Select
    Case ucsTypDbl
        If eTo = ucsTypSng Then
            ConvertConstant = (Abs(vValue) < 3E+38)
            If ConvertConstant Then
                vValue = CSng(vValue)
            End If
        ElseIf eTo = ucsTypCur Then
            ConvertConstant = (Abs(vValue) < 900000000000000#)
            If ConvertConstant Then
                vValue = CCur(vValue)
            End If
        ElseIf eTo = ucsTypPtr Then
            ConvertConstant = (ConvertToWide(vValue, vWide) = 0)
            If ConvertConstant Then
                ShrinkWide vWide, vValue
            End If
        End If
    End Select
End Function

'--- m_aKeys has a number for each constant, so that few of them are compared
Private Function pvAddConstant(vValue As Variant) As Long
    Dim lIdx            As Long
    Dim lKey            As Long

    If IsNullText(vValue) Then
        '--- not the same as an empty text for an API function
        pvAddConstant = pvAddConstant(Null)
        Exit Function
    End If
    lKey = VarType(vValue)
    If lKey = vbString Then
        lKey = LenB(vValue)
        If lKey <> 0 Then
            lKey = (lKey And &H7FFF&) * &H10000 Or (AscW(vValue) And &HFF&) * &H100 Or (AscW(Right$(vValue, 1)) And &HFF&)
        End If
    End If
    For lIdx = 0 To g_uProc.ConstantCount - 1
        If m_aKeys(m_lFirstKey + lIdx) = lKey Then
            If IsSameConstant(g_uProc.Constants(lIdx), vValue) Then
                pvAddConstant = lIdx
                Exit Function
            End If
        End If
    Next
    If m_lFirstKey + g_uProc.ConstantCount > UBound(m_aKeys) Then
        ReDim Preserve m_aKeys(0 To 2 * UBound(m_aKeys) + 1) As Long
    End If
    m_aKeys(m_lFirstKey + g_uProc.ConstantCount) = lKey
    If g_uProc.ConstantCount > UBound(g_uProc.Constants) Then
        ReDim Preserve g_uProc.Constants(0 To 2 * g_uProc.ConstantCount - 1) As Variant
    End If
    g_uProc.Constants(g_uProc.ConstantCount) = vValue
    pvAddConstant = g_uProc.ConstantCount
    g_uProc.ConstantCount = g_uProc.ConstantCount + 1
End Function

'--- variables, fields and elements

'--- the address of the variable. Ensure is False when a new object is about to be stored
Public Sub EmitAddress(ByVal lNode As Long, Optional ByVal Ensure As Boolean = True)
    Dim lSymbol         As Long
    Dim lBase           As Long
    Dim eType           As UcsDataTypeEnum

    eType = g_uTree.Nodes(lNode).DataType
    lSymbol = g_uTree.Nodes(lNode).Symbol
    lBase = g_uTree.Nodes(lNode).FirstChild
    Select Case g_uTree.Nodes(lNode).Access
    Case ucsAccVariable
        If g_aSymbols(lSymbol).Kind = ucsSymGlobal Then
            Emit ucsOpcPushGlobalRef, g_aSymbols(lSymbol).Index, 1
        ElseIf g_aSymbols(lSymbol).IsByRef Or GetSlot(eType) = ucsTypRec Then
            Emit ucsOpcPushParamRef, g_aSymbols(lSymbol).Index, 1
            If g_bDebug And lSymbol = g_lWithSymbol Then
                '--- after an edit the program can be inside the block without its start
                Emit ucsOpcCheckRef
            End If
        Else
            Emit ucsOpcPushLocalRef, g_aSymbols(lSymbol).Index, 1
        End If
    Case ucsAccOwnField
        If pvHasWake(lNode) Then
            Emit ucsOpcLoadLocalObj, 0, 1
            pvEmitWake
            Emit ucsOpcPopObj, , -1
        End If
        Emit ucsOpcMeFieldRef, g_uTree.Nodes(lNode).Index, 1
    Case ucsAccField
        pvEmitRecord lBase
        Emit ucsOpcFieldRef, g_uTree.Nodes(lNode).Index
    Case ucsAccMember
        If pvHasWake(lNode) Then
            pvEmitWakeOwner lBase
        Else
            pvEmitPointer lBase
        End If
        Emit ucsOpcObjectFieldRef, g_uTree.Nodes(lNode).Index
    Case ucsAccElement, ucsAccConstantElement
        pvEmitElement lNode, lBase
    Case ucsAccConstant
        If lSymbol <> 0 Then
            Emit ucsOpcPushConstRef, pvAddConstant(g_aSymbols(lSymbol).Value), 1
        Else
            Emit ucsOpcPushConstRef, pvAddConstant(g_uTree.Nodes(lNode).Value), 1
        End If
    End Select
    If Ensure And (g_uTree.Nodes(lNode).Flags And ucsFlgNew) <> 0 And GetSlot(eType) = ucsTypObj Then
        Emit ucsOpcEnsureObject, eType
    End If
End Sub

'--- a form that is unloaded has no controls until the program uses one of them, which loads it again. A jump cannot be inside an
'--- expression, so the library checks whether there is such a form
Private Function pvHasWake(ByVal lNode As Long) As Boolean
    If m_cFields Is Nothing And Not g_aUnits(g_lUnit).IsLibrary Then
        If pvIsFormControl(g_uTree.Nodes(lNode).Index) Then
            pvHasWake = (pvFindLibraryProcedure(STR_WAKE_FORM) <> 0)
        End If
    End If
End Function

'--- the form is on the stack and stays there
Private Sub pvEmitWake()
    Emit ucsOpcCall, g_aSymbols(pvFindLibraryProcedure(STR_WAKE_FORM)).Index
End Sub

'--- the same as pvEmitPointer
Private Sub pvEmitWakeOwner(ByVal lNode As Long)
    Dim lSlot           As Long

    If g_uTree.Nodes(lNode).Access = ucsAccVariable Then
        EmitExpression lNode, g_uTree.Nodes(lNode).DataType
        pvEmitWake
        Emit ucsOpcPopObj, , -1
        pvEmitPointer lNode
    Else
        lSlot = pvAddTemp(g_uTree.Nodes(lNode).DataType)
        EmitExpression lNode, g_uTree.Nodes(lNode).DataType
        pvEmitWake
        Emit ucsOpcStoreLocalObj, lSlot, -1
        pvEmitAddressCode ucsOpcLoadLocalPtr, lSlot, 1
    End If
End Sub

Private Function pvIsFormControl(ByVal lField As Long) As Boolean
    Dim eOwner          As UcsDataTypeEnum
    Dim eType           As UcsDataTypeEnum
    Dim lBase           As Long

    eOwner = lField \ LNG_TYPE_FACTOR
    lBase = FindBaseField(eOwner)
    If lBase <> 0 Then
        If g_aSymbols(lBase).Index = lField Mod LNG_TYPE_FACTOR Then
            Exit Function
        End If
        If IsLibraryClass(g_aSymbols(lBase).DataType, "Form") Then
            eType = g_uOutput.Types(eOwner).Fields(lField Mod LNG_TYPE_FACTOR).DataType
            If GetKind(eType) = ucsKndArray Then
                eType = g_uOutput.Types(eType).ElementType
            End If
            If GetKind(eType) = ucsKndSink Then
                pvIsFormControl = (FindBaseField(g_uOutput.Types(eType).ElementType) <> 0)
            End If
        End If
    End If
End Function

'--- the procedure that makes the controls of a form also takes them away when the form is unloaded
Public Sub EmitControlsStart()
    Dim lFlag           As Long

    Set m_cFields = Nothing
    lFlag = pvFindLibraryProcedure(STR_RELEASING)
    If lFlag <> 0 Then
        Set m_cFields = New Collection
        m_lReleaseLabel = AddLabel()
        Emit ucsOpcLoadGlobalLong, g_aSymbols(lFlag).Index, 1
        EmitJump ucsOpcJumpIf, m_lReleaseLabel, -1
    End If
End Sub

Public Sub EmitControlsEnd()
    Dim vElem           As Variant
    Dim eType           As UcsDataTypeEnum

    If m_cFields Is Nothing Then
        Exit Sub
    End If
    PlaceLabel m_lReleaseLabel
    Emit ucsOpcPushLong, 0, 1
    Emit ucsOpcStoreGlobalLong, g_aSymbols(pvFindLibraryProcedure(STR_RELEASING)).Index, -1
    For Each vElem In m_cFields
        eType = g_uOutput.Types(vElem \ LNG_TYPE_FACTOR).Fields(vElem Mod LNG_TYPE_FACTOR).DataType
        If GetKind(eType) = ucsKndArray Then
            Emit ucsOpcMeFieldRef, CLng(vElem), 1
            Emit ucsOpcErase, eType, -1
        Else
            Emit ucsOpcPushNothing, , 1
            pvEmitAddressCode ucsOpcLoadLocalPtr, 0, 1
            Emit ucsOpcMeFieldRef, CLng(vElem), 1
            Emit ucsOpcStoreSink, eType, -3
        End If
    Next
    Emit ucsOpcRet
    Set m_cFields = Nothing
End Sub

Private Sub pvKeepField(ByVal lNode As Long)
    Dim vElem           As Variant

    If m_cFields Is Nothing Then
        Exit Sub
    ElseIf g_uTree.Nodes(lNode).Access <> ucsAccOwnField Then
        Exit Sub
    End If
    For Each vElem In m_cFields
        If vElem = g_uTree.Nodes(lNode).Index Then
            Exit Sub
        End If
    Next
    m_cFields.Add g_uTree.Nodes(lNode).Index
End Sub

Private Sub pvEmitElement(ByVal lNode As Long, ByVal lArray As Long)
    Dim eArray          As UcsDataTypeEnum
    Dim lSlot           As Long
    Dim lIndex          As Long
    Dim bInPlace        As Boolean

    eArray = g_uTree.Nodes(lArray).DataType
    bInPlace = pvIsInPlace(lArray)
    Select Case True
    Case HasAddress(lArray), IsConstantArray(lArray)
        EmitAddress lArray
    Case Else
        lSlot = pvAddTemp(eArray)
        EmitExpression lArray, eArray
        Emit ucsOpcStoreLocalArr, lSlot, -1
        Emit ucsOpcPushLocalRef, lSlot, 1
    End Select
    lIndex = g_uTree.Nodes(lArray).NextNode
    Do While lIndex <> 0
        If g_uTree.Nodes(lIndex).DataType = ucsTypPtr Then
            '--- no warning, because it can be an address in the runtime
            EmitExpression lIndex, ucsTypPtr
            EmitConversion ucsTypPtr, ucsTypLong
        Else
            EmitExpression lIndex, ucsTypLong
        End If
        lIndex = g_uTree.Nodes(lIndex).NextNode
    Loop
    If bInPlace Then
        Emit ucsOpcFixedRef, eArray, -g_uTree.Nodes(lNode).Index
    Else
        Emit ucsOpcElementRef, g_uTree.Nodes(lNode).Index, -g_uTree.Nodes(lNode).Index
    End If
End Sub

'--- an array with a fixed size inside a UDT has no descriptor
Private Function pvIsInPlace(ByVal lNode As Long) As Boolean
    If g_uTree.Nodes(lNode).Access = ucsAccField And GetKind(g_uTree.Nodes(lNode).DataType) = ucsKndArray Then
        pvIsInPlace = (g_uOutput.Types(g_uTree.Nodes(lNode).DataType).DimCount > 0)
    End If
End Function

'--- the address of a UDT, which can be the result of a function
Private Sub pvEmitRecord(ByVal lNode As Long)
    If HasAddress(lNode) Then
        EmitAddress lNode
    Else
        EmitExpression lNode, g_uTree.Nodes(lNode).DataType
    End If
End Sub

'--- an object without a reference, for access to its fields
Private Sub pvEmitPointer(ByVal lNode As Long)
    Dim lSymbol         As Long
    Dim lSlot           As Long

    If g_uTree.Nodes(lNode).Access = ucsAccVariable And (g_uTree.Nodes(lNode).Flags And ucsFlgNew) = 0 Then
        lSymbol = g_uTree.Nodes(lNode).Symbol
        If g_aSymbols(lSymbol).Kind = ucsSymGlobal Then
            pvEmitAddressCode ucsOpcLoadGlobalPtr, g_aSymbols(lSymbol).Index, 1
        ElseIf g_aSymbols(lSymbol).IsByRef Then
            pvEmitAddressCode ucsOpcLoadRefPtr, g_aSymbols(lSymbol).Index, 1
        Else
            pvEmitAddressCode ucsOpcLoadLocalPtr, g_aSymbols(lSymbol).Index, 1
        End If
    ElseIf pvIsControl(lNode) Then
        pvEmitAddressCode ucsOpcLoadLocalPtr, pvEmitControl(lNode), 1
    ElseIf HasAddress(lNode) Then
        EmitAddress lNode
        pvEmitAddressCode ucsOpcLoadIndPtr
    Else
        lSlot = pvAddTemp(g_uTree.Nodes(lNode).DataType)
        EmitExpression lNode, g_uTree.Nodes(lNode).DataType
        Emit ucsOpcStoreLocalObj, lSlot, -1
        pvEmitAddressCode ucsOpcLoadLocalPtr, lSlot, 1
    End If
End Sub

'--- the value of something that has an address
Public Sub EmitLoad(ByVal lNode As Long)
    Dim eType           As UcsDataTypeEnum
    Dim eSlot           As UcsDataTypeEnum
    Dim lSymbol         As Long

    eType = g_uTree.Nodes(lNode).DataType
    eSlot = GetSlot(eType)
    lSymbol = g_uTree.Nodes(lNode).Symbol
    If GetKind(eType) = ucsKndFixedString Then
        EmitAddress lNode
        Emit ucsOpcLoadFixed, eType
    ElseIf eSlot = ucsTypRec Then
        EmitAddress lNode
    ElseIf pvIsControl(lNode) Then
        Emit ucsOpcLoadLocalObj, pvEmitControl(lNode), 1
    ElseIf pvIsInPlace(lNode) Then
        Emit ucsOpcLoadLocalArr, pvEmitView(lNode), 1
    ElseIf g_uTree.Nodes(lNode).Access <> ucsAccVariable Or (g_uTree.Nodes(lNode).Flags And ucsFlgNew) <> 0 Then
        EmitAddress lNode
        Emit ucsOpcLoadIndBool + eSlot
    ElseIf g_aSymbols(lSymbol).Kind = ucsSymGlobal Then
        Emit ucsOpcLoadGlobalBool + eSlot, g_aSymbols(lSymbol).Index, 1
    ElseIf g_aSymbols(lSymbol).IsByRef Then
        Emit ucsOpcLoadRefBool + eSlot, g_aSymbols(lSymbol).Index, 1
    Else
        Emit ucsOpcLoadLocalBool + eSlot, g_aSymbols(lSymbol).Index, 1
    End If
End Sub

Private Function pvIsControl(ByVal lNode As Long) As Boolean
    If g_uTree.Nodes(lNode).Access = ucsAccElement And g_uTree.Nodes(lNode).Index = 1 Then
        If GetSinkType(lNode) <> 0 Then
            If FindBaseField(g_uTree.Nodes(lNode).DataType) <> 0 Then
                pvIsControl = (pvFindCheck() <> 0)
            End If
        End If
    End If
End Function

'--- the base of an object, or the object that has this one as its base, where the object can be Nothing. False if the
'--- library with the forms does not have what this needs
Private Function pvEmitCast(ByVal lNode As Long, ByVal lObject As Long) As Boolean
    Dim lSymbol         As Long

    If g_uTree.Nodes(lNode).Access = ucsAccMember And g_uTree.Nodes(lNode).DataType = g_uTree.Nodes(lObject).DataType And HasAddress(lObject) Then
        '--- see cCompiler.pvCheckCopied
        pvEmitAddressCast lObject
        EmitLoad lObject
        pvEmitCast = True
    ElseIf g_uTree.Nodes(lNode).Access = ucsAccMember Then
        EmitExpression lObject, g_uTree.Nodes(lObject).DataType
        Emit ucsOpcCastObject, g_uTree.Nodes(lNode).DataType
        pvEmitCast = True
    Else
        lSymbol = pvFindLibraryProcedure(STR_FIND_OWNER)
        If lSymbol <> 0 Then
            If g_uTree.Nodes(lNode).Kind = ucsNodCall Then
                lObject = g_uTree.Nodes(lObject).FirstChild
            End If
            EmitExpression lObject, g_uTree.Nodes(lObject).DataType
            Emit ucsOpcCall, g_aSymbols(lSymbol).Index
            pvEmitCast = True
        End If
    End If
End Function

'--- VBControlExtender of a program is the class that forms have too, but a form is not one
Private Function pvIsExtenderCheck(ByVal lNode As Long) As Boolean
    If Not g_aUnits(g_lUnit).IsLibrary Then
        If IsLibraryClass(g_uTree.Nodes(g_uTree.Nodes(lNode).TypeNode).DataType, "ControlBase") Then
            pvIsExtenderCheck = (pvFindLibraryProcedure(STR_IS_CONTROL) <> 0)
        End If
    End If
End Function

Private Function pvFindCheck() As Long
    pvFindCheck = pvFindLibraryProcedure(STR_CHECK_ELEMENT)
End Function

'--- a procedure of the library with the forms
Private Function pvFindLibraryProcedure(sName As String) As Long
    Dim lSymbol         As Long

    lSymbol = FindSymbol(InternName(sName), 0)
    If lSymbol <> 0 Then
        If g_aUnits(g_aSymbols(lSymbol).Unit).IsLibrary Then
            pvFindLibraryProcedure = lSymbol
        End If
    End If
End Function

'--- an element of a control array, returns its slot. As in VB6 there is an object for one that is not loaded, whose members give
'--- error 340
Private Function pvEmitControl(ByVal lNode As Long) As Long
    Dim lSlot           As Long

    lSlot = pvFixIndex(lNode)
    pvEmitControl = pvAddTemp(g_uTree.Nodes(lNode).DataType)
    EmitAddress g_uTree.Nodes(lNode).FirstChild
    Emit ucsOpcLoadLocalLong, lSlot, 1
    Emit ucsOpcCallBuiltin, ucsBltArrayElementVar, -1
    Emit ucsOpcStoreLocalObj, pvEmitControl, -1
    Emit ucsOpcPushLocalRef, pvEmitControl, 1
    Emit ucsOpcEnsureObject, g_uTree.Nodes(lNode).DataType
    Emit ucsOpcLoadIndObj
    Emit ucsOpcLoadLocalLong, lSlot, 1
    Emit ucsOpcCall, g_aSymbols(pvFindCheck()).Index, -2
End Function

'--- Load and Unload of an element of a control array, lProcedure is the one in the library
Public Sub EmitElementLoad(ByVal lNode As Long, ByVal lProcedure As Long)
    Dim lArray          As Long
    Dim lSlot           As Long

    lArray = g_uTree.Nodes(lNode).FirstChild
    lSlot = pvFixIndex(lNode)
    pvEmitResize lArray, lSlot, ucsBltArrayLastVar
    EmitAddress lArray
    Emit ucsOpcCallBuiltin, ucsBltArrayItemVar
    Emit ucsOpcNewObject, g_uTree.Nodes(lNode).DataType, 1
    EmitStore lNode
    EmitAddress lNode
    Emit ucsOpcLoadIndObj
    Emit ucsOpcLoadLocalLong, lSlot, 1
    Emit ucsOpcCall, lProcedure, -3
End Sub

Public Sub EmitElementUnload(ByVal lNode As Long, ByVal lProcedure As Long)
    Dim lSlot           As Long

    lSlot = pvFixIndex(lNode)
    EmitAddress lNode
    Emit ucsOpcLoadIndObj
    Emit ucsOpcCall, lProcedure, -1
    Emit ucsOpcPushNothing, , 1
    EmitStore lNode
    pvEmitResize g_uTree.Nodes(lNode).FirstChild, lSlot, ucsBltArrayTrimVar
End Sub

'--- the index can depend on the size of the array, so it is calculated once. Returns the slot with it
Private Function pvFixIndex(ByVal lNode As Long) As Long
    Dim lIndex          As Long
    Dim lSymbol         As Long

    lIndex = g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode
    pvFixIndex = pvAddTemp(ucsTypLong)
    EmitExpression lIndex, ucsTypLong
    Emit ucsOpcStoreLocalLong, pvFixIndex, -1
    lSymbol = AddSymbol(ucsSymLocal, 0, 0)
    g_aSymbols(lSymbol).DataType = ucsTypLong
    g_aSymbols(lSymbol).Index = pvFixIndex
    With g_uTree.Nodes(lIndex)
        .Kind = ucsNodName
        .FirstChild = 0
        .Flags = 0
        .Symbol = lSymbol
        .DataType = ucsTypLong
        .Access = ucsAccVariable
    End With
End Function

Private Sub pvEmitResize(ByVal lArray As Long, ByVal lSlot As Long, ByVal eLast As UcsBuiltinEnum)
    EmitAddress lArray
    EmitAddress lArray
    Emit ucsOpcLoadLocalLong, lSlot, 1
    Emit ucsOpcCallBuiltin, ucsBltArrayFirstVar, -1
    EmitAddress lArray
    Emit ucsOpcLoadLocalLong, lSlot, 1
    Emit ucsOpcCallBuiltin, eLast, -1
    Emit ucsOpcPushLong, 1, 1
    Emit ucsOpcReDimPreserve, GetSinkType(lArray), -4
End Sub

'--- describes an array inside a UDT, returns the slot with the description
Private Function pvEmitView(ByVal lNode As Long) As Long
    pvEmitView = pvAddTemp(GetDynamicArray(GetElement(g_uTree.Nodes(lNode).DataType)))
    EmitAddress lNode
    Emit ucsOpcArrayView, g_uTree.Nodes(lNode).DataType
    Emit ucsOpcStoreLocalArr, pvEmitView, -1
End Function

'--- stores the value on the stack, which has the type of the node
Public Sub EmitStore(ByVal lNode As Long)
    Dim eType           As UcsDataTypeEnum
    Dim eSlot           As UcsDataTypeEnum
    Dim lSymbol         As Long
    Dim eSink           As UcsDataTypeEnum

    eType = g_uTree.Nodes(lNode).DataType
    eSlot = GetSlot(eType)
    lSymbol = g_uTree.Nodes(lNode).Symbol
    eSink = GetSinkType(lNode)
    If eSink <> 0 And g_uTree.Nodes(lNode).Access = ucsAccElement Then
        pvKeepField g_uTree.Nodes(lNode).FirstChild
        pvEmitSink g_uTree.Nodes(lNode).FirstChild
        EmitExpression g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode, ucsTypLong
        Emit ucsOpcStoreSinkElement, eSink, -4
    ElseIf eSink <> 0 Then
        pvKeepField lNode
        pvEmitSink lNode
        Emit ucsOpcStoreSink, eSink, -3
    ElseIf GetKind(eType) = ucsKndFixedString Then
        EmitAddress lNode
        Emit ucsOpcStoreFixed, eType, -2
    ElseIf eSlot = ucsTypRec Then
        EmitAddress lNode
        Emit ucsOpcCopyRecord, eType, -2
    ElseIf g_uTree.Nodes(lNode).Access <> ucsAccVariable Then
        EmitAddress lNode, Ensure:=False
        Emit ucsOpcStoreIndBool + eSlot, , -2
    ElseIf g_aSymbols(lSymbol).Kind = ucsSymGlobal Then
        Emit ucsOpcStoreGlobalBool + eSlot, g_aSymbols(lSymbol).Index, -1
    ElseIf g_aSymbols(lSymbol).IsByRef Then
        Emit ucsOpcStoreRefBool + eSlot, g_aSymbols(lSymbol).Index, -1
    Else
        Emit ucsOpcStoreLocalBool + eSlot, g_aSymbols(lSymbol).Index, -1
    End If
End Sub

'--- the object with the WithEvents variable, without a reference, and the address of the variable
Private Sub pvEmitSink(ByVal lNode As Long)
    Dim lBase           As Long
    Dim lSlot           As Long

    Select Case g_uTree.Nodes(lNode).Access
    Case ucsAccOwnField
        pvEmitAddressCode ucsOpcLoadLocalPtr, 0, 1
        EmitAddress lNode
    Case ucsAccMember
        lBase = g_uTree.Nodes(lNode).FirstChild
        lSlot = pvAddTemp(g_uTree.Nodes(lBase).DataType)
        EmitExpression lBase, g_uTree.Nodes(lBase).DataType
        Emit ucsOpcStoreLocalObj, lSlot, -1
        pvEmitAddressCode ucsOpcLoadLocalPtr, lSlot, 1
        pvEmitAddressCode ucsOpcLoadLocalPtr, lSlot, 1
        Emit ucsOpcObjectFieldRef, g_uTree.Nodes(lNode).Index
    Case Else
        Emit ucsOpcPushNothing, , 1
        EmitAddress lNode
    End Select
End Sub

'--- the target is bound for Let or Set and the value can be converted to its type
Public Sub EmitAssign(ByVal lTarget As Long, ByVal lExpr As Long, ByVal eKind As UcsMemberEnum)
    Dim lCopies         As Long
    Dim lParams         As Long

    If HasAddress(lTarget) Then
        If GetKind(g_uTree.Nodes(lTarget).DataType) = ucsKndFixedString Then
            EmitExpression lExpr, ucsTypStr
        ElseIf pvIsAppend(lTarget, lExpr) Then
            pvEmitAppended lExpr
            EmitAddress lTarget
            Emit ucsOpcAppend, , -2
            Exit Sub
        Else
            EmitExpression lExpr, g_uTree.Nodes(lTarget).DataType
            If eKind = ucsMbrLet And g_uTree.Nodes(lTarget).DataType = ucsTypVar And g_uTree.Nodes(lExpr).DataType = ucsTypVar Then
                Select Case g_uTree.Nodes(lExpr).Kind
                Case ucsNodName, ucsNodMember, ucsNodCall
                    Emit ucsOpcValueVar
                End Select
            End If
        End If
        EmitStore lTarget
        Exit Sub
    End If
    lCopies = m_lCopies
    Select Case g_uTree.Nodes(lTarget).Access
    Case ucsAccLate, ucsAccLateIndex
        lParams = pvEmitLateArguments(lTarget)
        If eKind = ucsMbrSet Then
            EmitObjectVariant lExpr
        ElseIf g_uTree.Nodes(lExpr).DataType = ucsTypVar And g_uTree.Nodes(lTarget).Index <> ucsTypVar Then
            '--- a property of a library that has another type
            EmitExpression lExpr, g_uTree.Nodes(lTarget).Index
            EmitConversion g_uTree.Nodes(lTarget).Index, ucsTypVar
        Else
            EmitExpression lExpr, ucsTypVar
        End If
        Emit ucsOpcLateStore, pvAddLateCall(lTarget, eKind, lParams + 1), -lParams - 2
    Case ucsAccBuiltin
        lParams = pvEmitBuiltinArguments(lTarget, False, 0, 0)
        EmitExpression lExpr, g_uTree.Nodes(lTarget).DataType
        Emit ucsOpcCallBuiltin, g_uTree.Nodes(lTarget).Index, -lParams - 1
    Case ucsAccProcedure, ucsAccMethod
        lParams = pvEmitArguments(lTarget)
        pvEmitValueArgument lExpr, GetValueParameter(g_uTree.Nodes(lTarget).Symbol)
        pvEmitCallOpcode lTarget, -lParams - 1
    End Select
    pvEmitCopies lCopies
End Sub

'--- text = text & something, where nothing else can change the variable in the meantime
Private Function pvIsAppend(ByVal lTarget As Long, ByVal lExpr As Long) As Boolean
    Dim lLeft           As Long

    If g_uTree.Nodes(lTarget).Kind <> ucsNodName Or g_uTree.Nodes(lTarget).DataType <> ucsTypStr Then
        Exit Function
    ElseIf g_uTree.Nodes(lTarget).Access <> ucsAccVariable And g_uTree.Nodes(lTarget).Access <> ucsAccOwnField Then
        Exit Function
    ElseIf g_uTree.Nodes(lExpr).Kind <> ucsNodBinary Then
        Exit Function
    End If
    lLeft = lExpr
    Do While g_uTree.Nodes(lLeft).Kind = ucsNodBinary
        If g_uTree.Nodes(lLeft).Operator <> ucsOprConcat Or g_uTree.Nodes(lLeft).DataType <> ucsTypStr Then
            Exit Function
        End If
        lLeft = g_uTree.Nodes(lLeft).FirstChild
        If Not pvHasOnlyValues(g_uTree.Nodes(lLeft).NextNode) Then
            Exit Function
        End If
    Loop
    If g_uTree.Nodes(lLeft).Kind = ucsNodName And g_uTree.Nodes(lLeft).NameId = g_uTree.Nodes(lTarget).NameId Then
        pvIsAppend = (g_uTree.Nodes(lLeft).Access = g_uTree.Nodes(lTarget).Access And g_uTree.Nodes(lLeft).Symbol = g_uTree.Nodes(lTarget).Symbol)
    End If
End Function

'--- True if no procedure runs and no object ends while the expression is calculated
Private Function pvHasOnlyValues(ByVal lNode As Long) As Boolean
    Dim lChild          As Long

    If g_uTree.Nodes(lNode).DataType >= ucsTypObj Then
        Exit Function
    End If
    Select Case g_uTree.Nodes(lNode).Kind
    Case ucsNodLiteral
        pvHasOnlyValues = True
        Exit Function
    Case ucsNodName
        pvHasOnlyValues = (g_uTree.Nodes(lNode).Access <= ucsAccOwnField Or g_uTree.Nodes(lNode).Access = ucsAccBuiltin)
        Exit Function
    Case ucsNodCall
        If g_uTree.Nodes(lNode).Access <> ucsAccBuiltin And g_uTree.Nodes(lNode).Access <> ucsAccConversion Then
            Exit Function
        End If
        lChild = g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode
    Case ucsNodParen, ucsNodUnary, ucsNodBinary
        lChild = g_uTree.Nodes(lNode).FirstChild
    Case Else
        Exit Function
    End Select
    Do While lChild <> 0
        If Not pvHasOnlyValues(lChild) Then
            Exit Function
        End If
        lChild = g_uTree.Nodes(lChild).NextNode
    Loop
    pvHasOnlyValues = True
End Function

'--- everything after the variable, joined
Private Sub pvEmitAppended(ByVal lNode As Long)
    Dim lLeft           As Long

    lLeft = g_uTree.Nodes(lNode).FirstChild
    If g_uTree.Nodes(lLeft).Kind = ucsNodBinary Then
        pvEmitAppended lLeft
        EmitExpression g_uTree.Nodes(lLeft).NextNode, ucsTypStr
        Emit ucsOpcConcat, , -1
    Else
        EmitExpression g_uTree.Nodes(lLeft).NextNode, ucsTypStr
    End If
End Sub

Public Sub EmitErase(ByVal lNode As Long)
    Dim lSlot           As Long

    If pvIsInPlace(lNode) Then
        lSlot = pvEmitView(lNode)
        Emit ucsOpcPushLocalRef, lSlot, 1
    Else
        EmitAddress lNode
    End If
    Emit ucsOpcErase, IIf(GetSinkType(lNode) <> 0, GetSinkType(lNode), g_uTree.Nodes(lNode).DataType), -1
End Sub

'--- Get and Put, under the address are the file number and the record. The value of a Put can have no address
Public Sub EmitFileData(ByVal lNode As Long, ByVal bGet As Boolean)
    Dim eType           As UcsDataTypeEnum

    eType = GetValueType(lNode)
    If HasAddress(lNode) Then
        eType = g_uTree.Nodes(lNode).DataType
    End If
    pvEmitReference lNode, ucsBltNone
    Emit IIf(bGet, ucsOpcFileGet, ucsOpcFilePut), eType, -3
End Sub

'--- LSet and RSet
Public Sub EmitAlign(ByVal lTarget As Long, ByVal lExpr As Long, ByVal eBuiltin As UcsBuiltinEnum)
    Dim lCopies         As Long

    lCopies = m_lCopies
    pvEmitReference lTarget, eBuiltin
    EmitExpression lExpr, ucsTypStr
    Emit ucsOpcCallBuiltin, eBuiltin, -2
    pvEmitCopies lCopies
End Sub

'--- LSet of UDTs with different types
Public Sub EmitCopyBytes(ByVal lTarget As Long, ByVal lExpr As Long, ByVal lSize As Long)
    pvEmitRecord lTarget
    pvEmitRecord lExpr
    EmitConstant lSize, ucsTypLong, ucsTypLong
    Emit ucsOpcCallBuiltin, ucsBltLetBytes, -3
End Sub

'--- calls

'--- the type is needed, but an argument with Null has to be the result. Then a variable without a name keeps it, whose slot
'--- is returned, otherwise -1
Private Function pvEmitNullable(ByVal lArg As Long, ByVal eType As UcsDataTypeEnum) As Long
    pvEmitNullable = -1
    If MayBeNull(lArg) Then
        pvEmitNullable = pvAddTemp(ucsTypVar)
        pvEmitNullArgument lArg, eType, pvEmitNullable
    Else
        EmitExpression lArg, eType
    End If
End Function

Private Sub pvEmitNullArgument(ByVal lArg As Long, ByVal eType As UcsDataTypeEnum, ByVal lSlot As Long)
    EmitExpression lArg, ucsTypVar
    Emit ucsOpcStoreLocalVar, lSlot, -1
    Emit ucsOpcLoadLocalVar, lSlot, 1
    Emit ucsOpcCallBuiltin, ucsBltSkipNullVar
    EmitConversion ucsTypVar, eType
End Sub

Private Sub pvEmitKeepNull(ByVal eType As UcsDataTypeEnum, ByVal lFirst As Long, ByVal lSecond As Long)
    If lFirst < 0 Then
        lFirst = lSecond
    ElseIf lSecond < 0 Then
        lSecond = lFirst
    End If
    If lFirst >= 0 Then
        EmitConversion eType, ucsTypVar
        Emit ucsOpcPushLocalRef, lFirst, 1
        Emit ucsOpcPushLocalRef, lSecond, 1
        Emit ucsOpcCallBuiltin, ucsBltKeepNullVar, -2
    End If
End Sub

'--- the result, if there is one, is dropped
Public Sub EmitCallStatement(ByVal lNode As Long)
    Dim eType           As UcsDataTypeEnum
    Dim eSlot           As UcsDataTypeEnum

    eType = g_uTree.Nodes(lNode).DataType
    If HasAddress(lNode) Then
        EmitExpression lNode, eType
    Else
        pvEmitCall lNode
    End If
    eSlot = GetSlot(eType)
    If eSlot = ucsTypRec Then
        Emit ucsOpcStoreRecord, pvAddTemp(eType), -1
    ElseIf eSlot <> ucsTypNone Then
        Emit ucsOpcPopBool + eSlot, , -1
    End If
End Sub

Private Sub pvEmitCall(ByVal lNode As Long, Optional ByVal SkipNull As Boolean)
    Dim lCopies         As Long
    Dim lResult         As Long
    Dim lCount          As Long
    Dim lSlot           As Long
    Dim lOther          As Long

    lSlot = -1
    lOther = -1
    If g_uTree.Nodes(lNode).DataType <> ucsTypNone Then
        lResult = 1
    End If
    lCopies = m_lCopies
    Select Case g_uTree.Nodes(lNode).Access
    Case ucsAccConversion
        pvEmitConversion g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode, g_uTree.Nodes(lNode).DataType
    Case ucsAccBuiltin
        If pvFindFixedBound(lNode, lCount) Then
            Emit ucsOpcPushLong, lCount, 1
            Exit Sub
        End If
        lCount = pvEmitBuiltinArguments(lNode, KeepsNull(lNode) And Not SkipNull, lSlot, lOther)
        Emit ucsOpcCallBuiltin, g_uTree.Nodes(lNode).Index, lResult - lCount
        If GetBuiltinType(g_uTree.Nodes(lNode).Index) = LNG_TYPE_SAME Then
            EmitConversion ucsTypVar, g_uTree.Nodes(lNode).DataType
        End If
        If lSlot >= 0 Or lOther >= 0 Then
            pvEmitKeepNull GetBuiltinType(g_uTree.Nodes(lNode).Index), lSlot, lOther
        ElseIf KeepsNull(lNode) And Not SkipNull Then
            EmitConversion GetBuiltinType(g_uTree.Nodes(lNode).Index), ucsTypVar
        End If
    Case ucsAccLate, ucsAccLateIndex
        lCount = pvEmitLateArguments(lNode)
        Emit IIf(g_uTree.Nodes(lNode).Access = ucsAccLate, ucsOpcCallLate, ucsOpcLateIndex), pvAddLateCall(lNode, IIf(g_bOnlyReads, ucsMbrGet, ucsMbrMethod), lCount), -lCount
        EmitConversion ucsTypVar, g_uTree.Nodes(lNode).DataType
    Case Else
        lCount = pvEmitArguments(lNode)
        pvEmitCallOpcode lNode, lResult - lCount
    End Select
    pvEmitCopies lCopies
End Sub

'--- CLng and the others accept an error in a Variant
Private Sub pvEmitConversion(ByVal lArg As Long, ByVal eType As UcsDataTypeEnum)
    If g_uTree.Nodes(lArg).DataType = ucsTypVar And eType <> ucsTypVar And (g_uTree.Nodes(lArg).Flags And ucsFlgConstant) = 0 Then
        EmitExpression lArg, ucsTypVar
        Emit ucsOpcErrorValue, Abs(eType = ucsTypStr)
        EmitConversion ucsTypVar, eType
    ElseIf g_uTree.Nodes(lArg).DataType = ucsTypPtr Then
        '--- no warning when it is written
        EmitExpression lArg, ucsTypPtr
        EmitConversion ucsTypPtr, eType
    Else
        EmitExpression lArg, eType
    End If
End Sub

Private Sub pvCheckPointer(ByVal lNode As Long, ByVal eTarget As UcsDataTypeEnum)
    Select Case eTarget
    Case ucsTypByte, ucsTypInt, ucsTypLong, ucsTypSng
        ReportWarning ucsWrnPointer, lNode, Param:=GetTypeText(eTarget)
    End Select
End Sub

Private Sub pvEmitCallOpcode(ByVal lNode As Long, ByVal lStackChange As Long)
    If g_uTree.Nodes(lNode).Access = ucsAccMethod Then
        If pvCanBeForeign(lNode) Then
            NeedForeign g_uTree.Nodes(lNode).Index \ LNG_TYPE_FACTOR, g_uTree.Nodes(lNode).Index Mod LNG_TYPE_FACTOR, g_uTree.Nodes(lNode).Symbol
        End If
        With g_uOutput.Types(g_uTree.Nodes(lNode).Index \ LNG_TYPE_FACTOR)
            Emit IIf(IsInterface(g_uTree.Nodes(lNode).Index \ LNG_TYPE_FACTOR), ucsOpcCallVirtual, ucsOpcCallMethod), .Methods(g_uTree.Nodes(lNode).Index Mod LNG_TYPE_FACTOR).Procedure, lStackChange
        End With
    Else
        Emit ucsOpcCall, g_uTree.Nodes(lNode).Index, lStackChange
    End If
End Sub

'--- a variable of a class can have an object that machine code of the program has made
Private Function pvCanBeForeign(ByVal lNode As Long) As Boolean
    Dim lCallee         As Long

    If g_uOutput.Types(g_uTree.Nodes(lNode).Index \ LNG_TYPE_FACTOR).SlotCount > 0 And Not g_aUnits(g_lUnit).IsLibrary Then
        lCallee = g_uTree.Nodes(lNode).FirstChild
        If g_uTree.Nodes(lCallee).Kind = ucsNodMember Then
            pvCanBeForeign = (g_uTree.Nodes(g_uTree.Nodes(lCallee).FirstChild).Kind <> ucsNodMe)
        End If
    End If
End Function

'--- returns the number of values on the stack. The first one for a method is its object
Private Function pvEmitArguments(ByVal lNode As Long) As Long
    Dim lCallee         As Long
    Dim lArg            As Long
    Dim lParam          As Long
    Dim lCount          As Long
    Dim lDelayed        As Long
    Dim bLocks          As Boolean
    Dim lSlot           As Long

    lDelayed = m_lDelayed
    bLocks = m_bLocksArrays
    lCallee = g_uTree.Nodes(lNode).FirstChild
    If g_uTree.Nodes(lNode).Access = ucsAccMethod Then
        If g_uTree.Nodes(lCallee).Kind = ucsNodMember Then
            EmitExpression g_uTree.Nodes(lCallee).FirstChild, g_uTree.Nodes(g_uTree.Nodes(lCallee).FirstChild).DataType
        Else
            Emit ucsOpcLoadLocalObj, 0, 1
        End If
        pvEmitArguments = 1
    End If
    lArg = g_uTree.Nodes(lCallee).NextNode
    lParam = g_uTree.Nodes(g_uTree.Nodes(lNode).Symbol).FirstChild
    Do While g_uTree.Nodes(lParam).Kind = ucsNodParameter
        If (g_uTree.Nodes(lParam).Flags And ucsFlgParamArray) <> 0 Then
            Do While lArg <> 0
                If Not pvDelayArgument(lArg, LNG_DELAYED_VARIANT) Then
                    pvEmitVariantRef lArg
                End If
                lCount = lCount + 1
                lArg = g_uTree.Nodes(lArg).NextNode
            Loop
            pvEmitDelayed lDelayed
            lSlot = pvAddTemp(g_uTree.Nodes(lParam).DataType)
            Emit ucsOpcMakeArray, lCount, 1 - lCount
            Emit ucsOpcStoreLocalArr, lSlot, -1
            Emit ucsOpcPushLocalRef, lSlot, 1
            pvEmitArguments = pvEmitArguments + 1
        ElseIf lArg <> 0 Then
            If Not pvDelayArgument(lArg, LNG_DELAYED_PARAM, Param:=lParam) Then
                m_bLocksArrays = (g_uTree.Nodes(g_uTree.Nodes(lNode).Symbol).Kind <> ucsNodDeclare)
                pvEmitArgument lArg, lParam
            End If
            If g_uTree.Nodes(g_uTree.Nodes(lNode).Symbol).Kind = ucsNodDeclare Then
                pvAddCast lArg, lParam
            End If
            lArg = g_uTree.Nodes(lArg).NextNode
            pvEmitArguments = pvEmitArguments + 1
        End If
        lParam = g_uTree.Nodes(lParam).NextNode
    Loop
    m_bLocksArrays = (g_uTree.Nodes(g_uTree.Nodes(lNode).Symbol).Kind <> ucsNodDeclare)
    pvEmitDelayed lDelayed
    m_bLocksArrays = bLocks
End Function

'--- in VB6 the arguments with calls come first, after them the others see what the calls have changed
Private Function pvDelayArgument(ByVal lArg As Long, ByVal lKind As Long, Optional ByVal Param As Long, Optional ByVal Slot As Long) As Boolean
    Dim lNext           As Long

    If g_uTree.Nodes(lArg).Kind = ucsNodOmitted Or IsConstantExpression(lArg) Then
        Exit Function
    End If
    lNext = g_uTree.Nodes(lArg).NextNode
    Do While lNext <> 0
        If pvHasCall(lNext) Then
            Exit Do
        End If
        lNext = g_uTree.Nodes(lNext).NextNode
    Loop
    If lNext = 0 Then
        Exit Function
    ElseIf pvHasCall(lArg) Then
        Exit Function
    End If
    Emit ucsOpcPushNothing, , 1
    m_lDelayed = m_lDelayed + 1
    If m_lDelayed > UBound(m_aDelayed) Then
        ReDim Preserve m_aDelayed(1 To 2 * m_lDelayed) As UcsDelayedType
    End If
    With m_aDelayed(m_lDelayed)
        .Node = lArg
        .Kind = lKind
        .Param = Param
        .Slot = Slot
        .Position = m_lStack
    End With
    pvDelayArgument = True
End Function

'--- LBound and UBound of a variable or a field that always has the same bounds
Private Function pvFindFixedBound(ByVal lNode As Long, lResult As Long) As Boolean
    Dim lArray          As Long
    Dim lDim            As Long
    Dim lPath           As Long

    If g_uTree.Nodes(lNode).Index <> ucsBltLBound And g_uTree.Nodes(lNode).Index <> ucsBltUBound Then
        Exit Function
    End If
    lArray = g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode
    If GetKind(g_uTree.Nodes(lArray).DataType) <> ucsKndArray Or GetSinkType(lArray) <> 0 Then
        Exit Function
    End If
    lDim = g_uTree.Nodes(lArray).NextNode
    If lDim = 0 Then
        lDim = 1
    ElseIf g_uTree.Nodes(lDim).Kind = ucsNodOmitted Then
        lDim = 1
    ElseIf (g_uTree.Nodes(lDim).Flags And ucsFlgConstant) <> 0 And IsNumeric(g_uTree.Nodes(lDim).Value) Then
        lDim = g_uTree.Nodes(lDim).Value
    Else
        Exit Function
    End If
    lPath = lArray
    Do While g_uTree.Nodes(lPath).Kind = ucsNodMember And g_uTree.Nodes(lPath).Access = ucsAccField
        lPath = g_uTree.Nodes(lPath).FirstChild
    Loop
    If g_uTree.Nodes(lPath).Kind = ucsNodWithTarget Or g_uTree.Nodes(lPath).Access = ucsAccVariable Or g_uTree.Nodes(lPath).Access = ucsAccOwnField Then
        With g_uOutput.Types(g_uTree.Nodes(lArray).DataType)
            If lDim >= 1 And lDim <= .DimCount Then
                lResult = .Bounds(2 * lDim - 2 - (g_uTree.Nodes(lNode).Index = ucsBltUBound))
                pvFindFixedBound = True
            End If
        End With
    End If
End Function

Private Function pvHasCall(ByVal lNode As Long) As Boolean
    Dim lChild          As Long

    Select Case g_uTree.Nodes(lNode).Access
    Case ucsAccProcedure, ucsAccMethod, ucsAccLate
        pvHasCall = True
        Exit Function
    End Select
    lChild = g_uTree.Nodes(lNode).FirstChild
    Do While lChild <> 0 And Not pvHasCall
        pvHasCall = pvHasCall(lChild)
        lChild = g_uTree.Nodes(lChild).NextNode
    Loop
End Function

'--- the arguments that wait since lFirst
Private Sub pvEmitDelayed(ByVal lFirst As Long)
    Dim lIdx            As Long
    Dim uDelayed        As UcsDelayedType

    For lIdx = lFirst + 1 To m_lDelayed
        uDelayed = m_aDelayed(lIdx)
        Select Case uDelayed.Kind
        Case LNG_DELAYED_PARAM
            pvEmitArgument uDelayed.Node, uDelayed.Param
        Case LNG_DELAYED_VARIANT
            pvEmitVariantRef uDelayed.Node
            pvAddObjectCast uDelayed.Node
        Case LNG_DELAYED_REFERENCE
            pvEmitReference uDelayed.Node, uDelayed.Param
        Case LNG_DELAYED_NULL
            pvEmitNullArgument uDelayed.Node, uDelayed.Param, uDelayed.Slot
        Case Else
            EmitExpression uDelayed.Node, uDelayed.Param
        End Select
        Emit ucsOpcMoveDown, m_lStack - uDelayed.Position, -1
    Next
    m_lDelayed = lFirst
End Sub

'--- a method writes over an [out] parameter without a look at its value, so VB6 releases the value of the variable before
Private Sub pvEmitEmpty(ByVal lNode As Long)
    Select Case GetSlot(g_uTree.Nodes(lNode).DataType)
    Case ucsTypVar
        Emit ucsOpcPushSpecial, 0, 1
    Case ucsTypObj
        Emit ucsOpcPushNothing, , 1
    Case ucsTypStr
        EmitConstant vbNullString, ucsTypStr, ucsTypStr
    Case Else
        Exit Sub
    End Select
    EmitStore lNode
End Sub

Private Sub pvEmitArgument(ByVal lArg As Long, ByVal lParam As Long)
    Dim eType           As UcsDataTypeEnum
    Dim eArg            As UcsDataTypeEnum
    Dim lSlot           As Long

    eType = g_uTree.Nodes(lParam).DataType
    eArg = g_uTree.Nodes(lArg).DataType
    If g_uTree.Nodes(lArg).Kind = ucsNodOmitted Then
        pvEmitDefault lParam
        If GetSlot(eType) = ucsTypRec Then
            '--- a method of a type library gets no address
            Exit Sub
        End If
    ElseIf (g_uTree.Nodes(lParam).Flags And ucsFlgAny) <> 0 Then
        pvEmitAnyArgument lArg, (g_uTree.Nodes(lParam).Flags And ucsFlgAnsi) <> 0
        Exit Sub
    ElseIf (g_uTree.Nodes(lParam).Flags And ucsFlgByVal) <> 0 Then
        EmitExpression lArg, eType
        Exit Sub
    ElseIf g_uTree.Nodes(lArg).Kind = ucsNodByVal Then
        EmitExpression g_uTree.Nodes(lArg).FirstChild, GetPointerType()
        Exit Sub
    ElseIf GetSlot(eType) = ucsTypRec And eArg = ucsTypVar Then
        EmitExpression lArg, eType
        Exit Sub
    ElseIf GetSlot(eType) = ucsTypRec Then
        pvEmitRecord lArg
        pvLockArgument lArg
        Exit Sub
    ElseIf pvIsInPlace(lArg) And eType <> ucsTypVar Then
        Emit ucsOpcPushLocalRef, pvEmitView(lArg), 1
        Exit Sub
    ElseIf IsPassedByRef(lArg) And eType = ucsTypVar And eArg <> ucsTypVar And GetSlot(eArg) <> ucsTypRec And Not pvIsInPlace(lArg) And Not IsDirectType(g_uOutput.Types, eArg) Then
        EmitAddress lArg
        Emit ucsOpcRefToVar, eArg
        lSlot = pvAddTemp(eType, Release:=False)
        '--- a Variant that still refers to a variable would pass the new value on to it
        Emit ucsOpcClearLocal, lSlot
        Emit ucsOpcStoreLocalVar, lSlot, -1
        Emit ucsOpcPushLocalRef, lSlot, 1
        pvAddObjectCast lArg
        Exit Sub
    ElseIf eType = ucsTypVar And g_uTree.Nodes(lArg).Access = ucsAccLateIndex Then
        pvEmitElementRef lArg
        Exit Sub
    ElseIf IsPassedByRef(lArg) And (eArg = eType Or GetSlot(eArg) = ucsTypArr) And Not pvIsInPlace(lArg) Then
        If (g_uTree.Nodes(lParam).Flags And ucsFlgOutput) <> 0 And g_uTree.Nodes(lArg).Kind = ucsNodName Then
            pvEmitEmpty lArg
        End If
        EmitAddress lArg
        pvLockArgument lArg
        Exit Sub
    Else
        EmitExpression lArg, eType
    End If
    If (g_uTree.Nodes(lParam).Flags And ucsFlgByVal) <> 0 Then
        Exit Sub
    End If
    '--- only a variable is passed itself, the value of anything else goes to a temporary one
    lSlot = pvAddTemp(eType)
    Emit ucsOpcStoreLocalBool + GetSlot(eType), lSlot, -1
    Emit ucsOpcPushLocalRef, lSlot, 1
    If GetKind(eArg) = ucsKndFixedString And IsPassedByRef(lArg) And eType = ucsTypStr Then
        pvAddCopy lSlot, lArg
    ElseIf GetSlot(eArg) = ucsTypObj And GetSlot(eType) = ucsTypObj And IsPassedByRef(lArg) Then
        pvAddCopy lSlot, lArg
        If IsDirectType(g_uOutput.Types, eType) Then
            m_aCopies(m_lCopies).SourceType = eType
        End If
    ElseIf eArg = ucsTypVar And eType <> ucsTypVar And (g_uTree.Nodes(lParam).Flags And ucsFlgBuffer) = 0 And IsPassedByRef(lArg) Then
        pvAddCopy lSlot, lArg
        m_aCopies(m_lCopies).DataType = eType
    End If
End Sub

'--- the value of a property is always a copy, also for a ByRef parameter
Private Sub pvEmitValueArgument(ByVal lArg As Long, ByVal lParam As Long)
    Dim eType           As UcsDataTypeEnum
    Dim lSlot           As Long

    eType = g_uTree.Nodes(lParam).DataType
    If (g_uTree.Nodes(lParam).Flags And ucsFlgByVal) <> 0 Or GetSlot(eType) = ucsTypRec Or GetSlot(eType) = ucsTypArr Or Not IsPassedByRef(lArg) Then
        pvEmitArgument lArg, lParam
    Else
        EmitExpression lArg, eType
        lSlot = pvAddTemp(eType)
        Emit ucsOpcStoreLocalBool + GetSlot(eType), lSlot, -1
        Emit ucsOpcPushLocalRef, lSlot, 1
    End If
End Sub

Private Sub pvLockArgument(ByVal lArg As Long)
    If m_bLocksArrays And HasAddress(lArg) Then
        pvEmitLocks lArg, Nothing
    End If
End Sub

'--- the arrays with an element whose address is in use must not move. The slots go to the list, without one they are
'--- released after the statement
Private Sub pvEmitLocks(ByVal lNode As Long, cSlots As Collection)
    Dim lArray          As Long
    Dim eType           As UcsDataTypeEnum
    Dim lSlot           As Long

    Do
        lArray = g_uTree.Nodes(lNode).FirstChild
        Select Case g_uTree.Nodes(lNode).Access
        Case ucsAccElement
            eType = g_uTree.Nodes(lArray).DataType
            If GetKind(eType) = ucsKndArray And HasAddress(lArray) And Not pvIsCalculated(lArray) Then
                If g_uOutput.Types(eType).DimCount = 0 And GetSinkType(lArray) = 0 Then
                    eType = GetDynamicArray(ucsTypByte)
                    If cSlots Is Nothing Then
                        lSlot = pvAddTemp(eType)
                    Else
                        lSlot = AddLocal(vbNullString, eType, Role:=LNG_ROLE_LOCK)
                        cSlots.Add lSlot
                    End If
                    EmitAddress lArray
                    Emit ucsOpcArrayLock, g_uTree.Nodes(lArray).DataType
                    Emit ucsOpcStoreLocalArr, lSlot, -1
                End If
            End If
            lNode = lArray
        Case ucsAccField
            lNode = lArray
        Case Else
            Exit Do
        End Select
    Loop
End Sub

'--- True if the path has a call, which cannot run twice
Private Function pvIsCalculated(ByVal lNode As Long) As Boolean
    Dim lChild          As Long

    Select Case g_uTree.Nodes(lNode).Access
    Case ucsAccProcedure, ucsAccMethod, ucsAccLate, ucsAccLateIndex, ucsAccBuiltin
        pvIsCalculated = True
    End Select
    lChild = g_uTree.Nodes(lNode).FirstChild
    Do While lChild <> 0 And Not pvIsCalculated
        pvIsCalculated = pvIsCalculated(lChild)
        lChild = g_uTree.Nodes(lChild).NextNode
    Loop
End Function

'--- leaves an address on the stack, or with ByVal the value in 4 bytes
Private Sub pvEmitAnyArgument(ByVal lArg As Long, ByVal bAnsi As Boolean)
    Dim bByVal          As Boolean
    Dim eType           As UcsDataTypeEnum
    Dim lSlot           As Long

    bByVal = (g_uTree.Nodes(lArg).Kind = ucsNodByVal)
    If bByVal Then
        lArg = g_uTree.Nodes(lArg).FirstChild
    End If
    eType = GetValueType(lArg)
    If bByVal And GetSlot(eType) <> ucsTypStr And GetSlot(eType) <> ucsTypObj Then
        EmitExpression lArg, IIf(eType = ucsTypPtr, ucsTypPtr, ucsTypLong)
        Exit Sub
    ElseIf GetSlot(eType) = ucsTypRec And bAnsi And HasText(eType) Then
        pvEmitRecord lArg
        Emit ucsOpcRecordToAnsi, eType
        lSlot = pvAddTemp(ucsTypStr)
        Emit ucsOpcStoreLocalStr, lSlot, -1
        pvEmitAddressCode ucsOpcLoadLocalPtr, lSlot, 1
        pvAddCopy lSlot, lArg
    ElseIf GetSlot(eType) = ucsTypRec Then
        pvEmitRecord lArg
    ElseIf pvIsInPlace(lArg) Then
        Emit ucsOpcPushLocalRef, pvEmitView(lArg), 1
    ElseIf (IsPassedByRef(lArg) Or IsConstantArray(lArg)) And g_uTree.Nodes(lArg).DataType = eType And Not (bAnsi And eType = ucsTypStr) Then
        EmitAddress lArg
    Else
        EmitExpression lArg, eType
        If bAnsi And eType = ucsTypStr Then
            pvEmitAnsi vbFromUnicode
        End If
        lSlot = pvAddTemp(eType)
        Emit ucsOpcStoreLocalBool + GetSlot(eType), lSlot, -1
        Emit ucsOpcPushLocalRef, lSlot, 1
        If eType = ucsTypStr And IsPassedByRef(lArg) Then
            pvAddCopy lSlot, lArg
            m_aCopies(m_lCopies).IsAnsi = bAnsi
        End If
    End If
    If bByVal Then
        pvEmitAddressCode ucsOpcLoadIndPtr
    End If
End Sub

'--- converts the text on the stack
Private Sub pvEmitAnsi(ByVal lConversion As Long)
    EmitConstant lConversion, ucsTypLong, ucsTypLong
    EmitConstant 0&, ucsTypLong, ucsTypLong
    Emit ucsOpcCallBuiltin, ucsBltStrConv, -2
End Sub

'--- the address of an element of an array in a Variant
Private Sub pvEmitElementRef(ByVal lNode As Long)
    Dim lSlot           As Long

    pvEmitVariantRef lNode
    lSlot = pvAddTemp(ucsTypVar)
    '--- it can still refer to the element of the last time
    Emit ucsOpcClearLocal, lSlot
    Emit ucsOpcStoreLocalVar, lSlot, -1
    Emit ucsOpcVarAddress, lSlot, 1
End Sub

Private Sub pvEmitDefault(ByVal lParam As Long)
    Dim eType           As UcsDataTypeEnum

    eType = g_uTree.Nodes(lParam).DataType
    If Not IsEmpty(g_uTree.Nodes(lParam).Value) Then
        EmitConstant g_uTree.Nodes(lParam).Value, pvGetConstantType(g_uTree.Nodes(lParam).Value), eType
    Else
        Select Case GetSlot(eType)
        Case ucsTypVar
            If g_uTree.Nodes(g_uTree.Nodes(lParam).FirstChild).Kind = ucsNodNothing And g_uTree.Nodes(lParam).FirstChild <> 0 Then
                Emit ucsOpcPushNothing, , 1
                EmitConversion ucsTypObj, ucsTypVar
            Else
                Emit ucsOpcPushSpecial, LNG_SPECIAL_MISSING, 1
            End If
        Case ucsTypObj
            Emit ucsOpcPushNothing, , 1
        Case ucsTypStr
            EmitConstant vbNullString, ucsTypStr, eType
        Case Else
            EmitConstant 0&, ucsTypLong, eType
        End Select
    End If
End Sub

Private Sub pvAddCopy(ByVal lSlot As Long, ByVal lNode As Long)
    If m_lCopies = UBound(m_aCopies) Then
        ReDim Preserve m_aCopies(1 To 2 * m_lCopies) As UcsCopyType
    End If
    m_lCopies = m_lCopies + 1
    m_aCopies(m_lCopies).Slot = lSlot
    m_aCopies(m_lCopies).Node = lNode
    m_aCopies(m_lCopies).IsAnsi = False
    m_aCopies(m_lCopies).DataType = ucsTypNone
    m_aCopies(m_lCopies).SourceType = ucsTypObj
End Sub

'--- a function of a DLL can put an object in the variable, and gives another of its interfaces. As IUnknown every one is right,
'--- and the program can need it as it is for the next call
Private Sub pvAddCast(ByVal lArg As Long, ByVal lParam As Long)
    If g_uTree.Nodes(lArg).Kind = ucsNodOmitted Then
        Exit Sub
    ElseIf GetKind(g_uTree.Nodes(lArg).DataType) <> ucsKndExternal And Not pvIsLibraryClass(g_uTree.Nodes(lArg).DataType) Then
        Exit Sub
    ElseIf (g_uTree.Nodes(lParam).Flags And ucsFlgBuffer) <> 0 Or (g_uTree.Nodes(lParam).Flags And (ucsFlgByVal Or ucsFlgAny)) = ucsFlgByVal Then
        Exit Sub
    ElseIf g_uOutput.Types(g_uTree.Nodes(lArg).DataType).Name = STR_IUNKNOWN Then
        Exit Sub
    End If
    If IsPassedByRef(lArg) Then
        pvAddCopy IIf(GetKind(g_uTree.Nodes(lArg).DataType) = ucsKndClass, LNG_COPY_ADDRESS, LNG_COPY_CAST), lArg
    End If
End Sub

Private Function pvIsLibraryClass(ByVal eType As UcsDataTypeEnum) As Boolean
    Dim lSymbol         As Long

    If GetKind(eType) = ucsKndClass Then
        lSymbol = g_uTree.Nodes(GetTypeNode(eType)).Symbol
        If lSymbol <> 0 Then
            pvIsLibraryClass = g_aUnits(g_aSymbols(lSymbol).Unit).IsLibrary
        End If
    End If
End Function

'--- the address of a user control in a variable for UserControl, without a reference. The one of the part that it stands for
'--- comes in its place, another object stays as it is without an error, because the program still has to take its address back
Private Sub pvEmitAddressCast(ByVal lArg As Long)
    Dim lLabel          As Long
    Dim lSlot           As Long

    lLabel = AddLabel()
    EmitLoad lArg
    Emit ucsOpcPushNothing, , 1
    Emit ucsOpcIsSame, , -1
    EmitJump ucsOpcJumpIf, lLabel, -1
    EmitLoad lArg
    Emit ucsOpcTypeOf, g_uTree.Nodes(lArg).DataType
    EmitJump ucsOpcJumpIfNot, lLabel, -1
    EmitLoad lArg
    EmitConversion ucsTypObj, g_uTree.Nodes(lArg).DataType
    lSlot = pvAddTemp(ucsTypObj)
    Emit ucsOpcStoreLocalObj, lSlot, -1
    EmitAddress lArg
    Emit ucsOpcPushLocalRef, lSlot, 1
    EmitConstant GetPointerSize(), ucsTypLong, ucsTypLong
    Emit ucsOpcCallBuiltin, ucsBltLetBytes, -3
    PlaceLabel lLabel
End Sub

'--- a Variant that refers to the variable can get any object
Private Sub pvAddObjectCast(ByVal lArg As Long)
    Dim eType           As UcsDataTypeEnum

    eType = g_uTree.Nodes(lArg).DataType
    If GetSlot(eType) = ucsTypObj And eType >= LNG_TYPE_FIRST And Not IsDirectType(g_uOutput.Types, eType) And IsPassedByRef(lArg) Then
        If Not pvIsInPlace(lArg) And FindExtenderClass(eType) = 0 Then
            pvAddCopy LNG_COPY_CAST, lArg
        End If
    End If
End Sub

Private Sub pvEmitCopies(ByVal lFirst As Long)
    Dim lCopy           As UcsCopyType

    Do While m_lCopies > lFirst
        lCopy = m_aCopies(m_lCopies)
        m_lCopies = m_lCopies - 1
        If lCopy.Slot = LNG_COPY_ADDRESS Then
            pvEmitAddressCast lCopy.Node
        ElseIf lCopy.DataType <> ucsTypNone Then
            Emit ucsOpcLoadLocalBool + GetSlot(lCopy.DataType), lCopy.Slot, 1
        ElseIf lCopy.Slot = LNG_COPY_CAST Then
            EmitLoad lCopy.Node
        Else
            Emit IIf(GetSlot(GetValueType(lCopy.Node)) = ucsTypObj, ucsOpcLoadLocalObj, ucsOpcLoadLocalStr), lCopy.Slot, 1
        End If
        If lCopy.Slot = LNG_COPY_ADDRESS Then
            '--- done
        ElseIf lCopy.DataType <> ucsTypNone Then
            EmitConversion lCopy.DataType, ucsTypVar
            EmitStore lCopy.Node
        ElseIf GetSlot(GetValueType(lCopy.Node)) = ucsTypObj Then
            EmitConversion lCopy.SourceType, GetValueType(lCopy.Node)
            EmitStore lCopy.Node
        ElseIf GetSlot(GetValueType(lCopy.Node)) = ucsTypRec Then
            pvEmitRecord lCopy.Node
            Emit ucsOpcAnsiToRecord, GetValueType(lCopy.Node), -2
        Else
            If lCopy.IsAnsi Then
                pvEmitAnsi vbUnicode
            End If
            EmitConversion ucsTypStr, GetValueType(lCopy.Node)
            EmitStore lCopy.Node
        End If
    Loop
End Sub

'--- built-in functions

'--- with bKeepsNull the variables that keep the Variants which can be Null are returned too, -1 for none
Private Function pvEmitBuiltinArguments(ByVal lNode As Long, ByVal bKeepsNull As Boolean, lFirstNull As Long, lSecondNull As Long) As Long
    Dim eBuiltin        As UcsBuiltinEnum
    Dim uBuiltin        As UcsBuiltinType
    Dim lArg            As Long
    Dim lFirst          As Long
    Dim lDelayed        As Long
    Dim lIdx            As Long
    Dim lCount          As Long

    eBuiltin = g_uTree.Nodes(lNode).Index
    GetBuiltin eBuiltin, uBuiltin
    lArg = g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode
    lFirst = GetFirstParam(eBuiltin, lArg)
    If lFirst > 0 Then
        EmitConstant 1, ucsTypInt, ucsTypLong
        pvEmitBuiltinArguments = 1
    End If
    lDelayed = m_lDelayed
    For lIdx = lFirst To uBuiltin.ParamCount - 1
        If lIdx = uBuiltin.ParamCount - 1 And Left$(uBuiltin.Name, 4) = "Let:" Then
            '--- the value of the assignment
            Exit For
        ElseIf uBuiltin.Params(lIdx).DataType = LNG_TYPE_ARGUMENTS Then
            lCount = 0
            Do While lArg <> 0
                If Not pvDelayArgument(lArg, LNG_DELAYED_VALUE, Param:=ucsTypVar) Then
                    EmitExpression lArg, ucsTypVar
                End If
                lCount = lCount + 1
                lArg = g_uTree.Nodes(lArg).NextNode
            Loop
            pvEmitDelayed lDelayed
            Emit ucsOpcMakeArray, lCount, 1 - lCount
        ElseIf g_uTree.Nodes(lArg).Kind = 0 Or g_uTree.Nodes(lArg).Kind = ucsNodOmitted Then
            If uBuiltin.Params(lIdx).IsMissing Then
                Emit ucsOpcPushSpecial, LNG_SPECIAL_MISSING, 1
            ElseIf g_aUnits(g_lUnit).IsTextCompare And lIdx = uBuiltin.ParamCount - 1 And pvHasCompare(eBuiltin) Then
                EmitConstant vbTextCompare, ucsTypInt, ucsTypLong
            Else
                EmitConstant uBuiltin.Params(lIdx).Value, uBuiltin.Params(lIdx).DataType, uBuiltin.Params(lIdx).DataType
            End If
        ElseIf uBuiltin.Params(lIdx).DataType = LNG_TYPE_REF Then
            If Not pvDelayArgument(lArg, LNG_DELAYED_REFERENCE, Param:=eBuiltin) Then
                pvEmitReference lArg, eBuiltin
            End If
        ElseIf eBuiltin = ucsBltObjPtr Then
            pvEmitObject lArg
            If pvNeedsView(lArg) Then
                Emit ucsOpcPushLong, g_uTree.Nodes(lArg).DataType, 1
                Emit ucsOpcCallBuiltin, ucsBltClassViewVar, -1
            End If
        ElseIf eBuiltin = ucsBltIIf And lIdx = 0 And MayBeNull(lArg) Then
            EmitExpression lArg, ucsTypVar
            EmitTest ucsTypVar
        ElseIf bKeepsNull And uBuiltin.Params(lIdx).KeepsNull And MayBeNull(lArg) Then
            lSecondNull = lFirstNull
            lFirstNull = pvAddTemp(ucsTypVar)
            If Not pvDelayArgument(lArg, LNG_DELAYED_NULL, Param:=uBuiltin.Params(lIdx).DataType, Slot:=lFirstNull) Then
                pvEmitNullArgument lArg, uBuiltin.Params(lIdx).DataType, lFirstNull
            End If
        ElseIf Not pvDelayArgument(lArg, LNG_DELAYED_VALUE, Param:=uBuiltin.Params(lIdx).DataType) Then
            EmitExpression lArg, uBuiltin.Params(lIdx).DataType
        End If
        If lArg <> 0 Then
            lArg = g_uTree.Nodes(lArg).NextNode
        End If
        pvEmitBuiltinArguments = pvEmitBuiltinArguments + 1
    Next
    pvEmitDelayed lDelayed
End Function

'--- the address of an object in a variable of a class that it implements is another one than that of the object
Private Function pvNeedsView(ByVal lArg As Long) As Boolean
    If GetKind(g_uTree.Nodes(lArg).DataType) = ucsKndClass Then
        If g_uOutput.Types(g_uTree.Nodes(lArg).DataType).SlotCount > 0 And Not g_aUnits(g_lUnit).IsLibrary Then
            pvNeedsView = IsInterface(g_uTree.Nodes(lArg).DataType)
        End If
    End If
End Function

'--- the last parameter is the way to compare, which depends on Option Compare
Private Function pvHasCompare(ByVal eBuiltin As UcsBuiltinEnum) As Boolean
    Select Case eBuiltin
    Case ucsBltFilter, ucsBltInStr, ucsBltInStrB, ucsBltInStrRev, ucsBltReplace, ucsBltSplit, ucsBltStrComp
        pvHasCompare = True
    End Select
End Function

'--- the address of a variable, or of a temporary one with the value of anything else
Private Sub pvEmitReference(ByVal lArg As Long, ByVal eBuiltin As UcsBuiltinEnum)
    Dim eType           As UcsDataTypeEnum
    Dim bText           As Boolean
    Dim lSlot           As Long

    eType = GetValueType(lArg)
    '--- these work with a String only
    bText = (eBuiltin = ucsBltStrPtr Or eBuiltin = ucsBltLetMid Or eBuiltin = ucsBltLetMidB Or eBuiltin = ucsBltLetLSet Or eBuiltin = ucsBltLetRSet)
    If pvIsInPlace(lArg) Then
        Emit ucsOpcPushLocalRef, pvEmitView(lArg), 1
    ElseIf GetKind(eType) = ucsKndRecord Then
        pvEmitRecord lArg
    ElseIf g_uTree.Nodes(lArg).Access = ucsAccLateIndex And Not bText Then
        pvEmitElementRef lArg
    ElseIf (HasAddress(lArg) Or IsConstantArray(lArg)) And (Not bText Or g_uTree.Nodes(lArg).DataType = ucsTypStr) Then
        EmitAddress lArg
    Else
        If bText Then
            eType = ucsTypStr
        End If
        EmitExpression lArg, eType
        lSlot = pvAddTemp(eType)
        Emit ucsOpcStoreLocalBool + GetSlot(eType), lSlot, -1
        Emit ucsOpcPushLocalRef, lSlot, 1
        If HasAddress(lArg) And bText And eBuiltin <> ucsBltStrPtr Then
            pvAddCopy lSlot, lArg
        End If
    End If
End Sub

'--- members that are found when the program runs

'--- a Variant that refers to the variable, or has the value of anything else
Private Sub pvEmitVariantRef(ByVal lNode As Long)
    Dim lCount          As Long

    If IsPassedByRef(lNode) And GetSlot(g_uTree.Nodes(lNode).DataType) <> ucsTypRec And Not pvIsInPlace(lNode) And Not IsDirectType(g_uOutput.Types, g_uTree.Nodes(lNode).DataType) Then
        EmitAddress lNode
        Emit ucsOpcRefToVar, g_uTree.Nodes(lNode).DataType
    ElseIf g_uTree.Nodes(lNode).Access = ucsAccLateIndex Then
        lCount = pvEmitLateArguments(lNode)
        Emit ucsOpcLateRef, pvAddLateCall(lNode, IIf(g_bOnlyReads, ucsMbrGet, ucsMbrMethod), lCount), -lCount
    Else
        EmitExpression lNode, ucsTypVar
    End If
End Sub

'--- returns the number of arguments, the object is under them
Private Function pvEmitLateArguments(ByVal lNode As Long) As Long
    Dim lCallee         As Long
    Dim lArg            As Long
    Dim bKeep           As Boolean
    Dim lSlot           As Long
    Dim lDelayed        As Long
    Dim lValue          As Long

    '--- an object that the result is a part of has to live until the end of the statement, as the recordset of rs.Clone!ID.Value
    bKeep = (m_lReceiver = lNode Or GetSlot(g_uTree.Nodes(lNode).DataType) = ucsTypObj)
    lCallee = g_uTree.Nodes(lNode).FirstChild
    lArg = g_uTree.Nodes(lCallee).NextNode
    If g_uTree.Nodes(lNode).Access = ucsAccLate Then
        lCallee = g_uTree.Nodes(lCallee).FirstChild
    End If
    If HasAddress(lCallee) And GetSlot(g_uTree.Nodes(lCallee).DataType) <> ucsTypRec Then
        EmitAddress lCallee
        Emit ucsOpcRefToVar, g_uTree.Nodes(lCallee).DataType
    ElseIf g_uTree.Nodes(lCallee).Access = ucsAccLateIndex And GetSlot(g_uTree.Nodes(lCallee).DataType) <> ucsTypObj Then
        m_lReceiver = lCallee
        pvEmitVariantRef lCallee
    Else
        m_lReceiver = lCallee
        EmitExpression lCallee, ucsTypVar
        If bKeep Then
            lSlot = pvAddTemp(ucsTypVar)
            Emit ucsOpcStoreLocalBool + ucsTypVar, lSlot, -1
            Emit ucsOpcPushLocalRef, lSlot, 1
            Emit ucsOpcRefToVar, ucsTypVar
        End If
    End If
    m_lReceiver = 0
    lDelayed = m_lDelayed
    Do While lArg <> 0
        lValue = lArg
        If g_uTree.Nodes(lArg).Kind = ucsNodNamedArgument Then
            lValue = g_uTree.Nodes(lArg).FirstChild
        End If
        If Not pvDelayArgument(lValue, LNG_DELAYED_VARIANT) Then
            pvEmitVariantRef lValue
            pvAddObjectCast lValue
        End If
        pvEmitLateArguments = pvEmitLateArguments + 1
        lArg = g_uTree.Nodes(lArg).NextNode
    Loop
    pvEmitDelayed lDelayed
End Function

'--- the text is explained in mdNative
Public Sub EmitNativeCall(sText As String)
    Emit ucsOpcCallNative, pvAddConstant(sText)
End Sub

'--- the constant that describes the call, see UcsLateCallType
Private Function pvAddLateCall(ByVal lNode As Long, ByVal eKind As UcsMemberEnum, ByVal lCount As Long) As Long
    Dim lCallee         As Long
    Dim sText           As String
    Dim lArg            As Long

    lCallee = g_uTree.Nodes(lNode).FirstChild
    sText = eKind & "," & lCount & ","
    If g_uTree.Nodes(lNode).Access = ucsAccLate Then
        sText = sText & GetNodeName(lCallee)
    End If
    lArg = g_uTree.Nodes(lCallee).NextNode
    Do While lArg <> 0
        If g_uTree.Nodes(lArg).Kind = ucsNodNamedArgument Then
            sText = sText & "," & GetNodeName(lArg)
        End If
        lArg = g_uTree.Nodes(lArg).NextNode
    Loop
    pvAddLateCall = pvAddConstant(sText)
End Function

'--- the array or the collection of For Each
Public Sub EmitCollection(ByVal lNode As Long)
    pvEmitVariantRef lNode
End Sub

'--- With keeps the address of a UDT, but the object itself
Public Sub EmitWithTarget(ByVal lNode As Long, ByVal lSlot As Long, cLocks As Collection)
    Dim eType           As UcsDataTypeEnum

    eType = g_uTree.Nodes(lNode).DataType
    If GetSlot(eType) = ucsTypRec Then
        pvEmitRecord lNode
        '--- the UDT returned by a function has to stay
        m_lTemps = 0
        pvEmitAddressCode ucsOpcStoreLocalPtr, lSlot, -1
        If HasAddress(lNode) Then
            pvEmitLocks lNode, cLocks
        End If
    Else
        EmitExpression lNode, eType
        Emit ucsOpcStoreLocalBool + GetSlot(eType), lSlot, -1
    End If
End Sub

'--- a parameter goes to a field of the UDT in lBlock, and its address there to lPointer. For a ByRef one, without lPointer, the
'--- field gets the address
Public Sub EmitArgumentCopy(ByVal lSlot As Long, ByVal lBlock As Long, ByVal eBlock As UcsDataTypeEnum, ByVal lField As Long, ByVal lPointer As Long)
    If lPointer < 0 Then
        Emit ucsOpcPushParamRef, lSlot, 1
        Emit ucsOpcCallBuiltin, ucsBltVarPtr
    Else
        Emit ucsOpcLoadLocalBool + GetSlot(g_uProc.Locals(lSlot).DataType), lSlot, 1
    End If
    Emit ucsOpcPushParamRef, lBlock, 1
    Emit ucsOpcFieldRef, eBlock * LNG_TYPE_FACTOR + lField
    Emit ucsOpcStoreIndBool + GetSlot(g_uOutput.Types(eBlock).Fields(lField).DataType), , -2
    If lPointer >= 0 Then
        Emit ucsOpcPushParamRef, lBlock, 1
        Emit ucsOpcFieldRef, eBlock * LNG_TYPE_FACTOR + lField
        pvEmitAddressCode ucsOpcStoreLocalPtr, lPointer, -1
    End If
End Sub

'--- the condition of Debug.Assert, only when debugging and in tests
Public Sub EmitAssert(ByVal lExpr As Long)
    Dim lLabel          As Long

    lLabel = AddLabel()
    EmitCondition lExpr, lLabel, JumpIfTrue:=True
    If g_bDebug Then
        Emit ucsOpcStop
    Else
        Emit ucsOpcFail
    End If
    PlaceLabel lLabel
End Sub
