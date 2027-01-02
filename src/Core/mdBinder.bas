Attribute VB_Name = "mdBinder"
'=========================================================================
'
' VeryBasic
'
' Finds what the names in an expression stand for and the types of all its
' parts. The nodes are changed to a form that is simple to emit
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

'--- what the result of an expression is for
Public Enum UcsBindEnum
    ucsBndValue = 0
    ucsBndCall
    ucsBndLet
    ucsBndSet
End Enum

'--- how a node is reached, the first five have an address. An array that is a constant and its elements can only be
'--- read. Always a Call node from Procedure on
Public Enum UcsAccessEnum
    ucsAccNone = 0
    ucsAccVariable
    ucsAccOwnField
    ucsAccField
    ucsAccElement
    ucsAccMember
    ucsAccConstant
    ucsAccConstantElement
    ucsAccArray
    ucsAccProcedure
    ucsAccMethod
    ucsAccBuiltin
    ucsAccConversion
    ucsAccLate
    ucsAccLateIndex
End Enum

'=========================================================================
' API
'=========================================================================

'--- VARTYPE
Private Const VT_I8                         As Integer = 20
'--- for VarCmp
Private Const LCID_ENGLISH                  As Long = &H409
Private Const VARCMP_LT                     As Long = 0
Private Const VARCMP_EQ                     As Long = 1
Private Const VARCMP_GT                     As Long = 2

Private Declare Function VariantChangeType Lib "oleaut32" (pvargDest As Variant, pvarSrc As Variant, ByVal wFlags As Integer, ByVal vt As Integer) As Long
Private Declare Function VarCmp Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, ByVal lcid As Long, ByVal dwFlags As Long) As Long
Private Declare Function VarAdd Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarAnd Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarCat Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarDiv Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarEqv Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarIdiv Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarImp Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarMod Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarMul Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarOr Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarPow Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarSub Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarXor Lib "oleaut32" (pvarLeft As Variant, pvarRight As Variant, pvarResult As Variant) As Long
Private Declare Function VarNeg Lib "oleaut32" (pvarIn As Variant, pvarResult As Variant) As Long
Private Declare Function VarNot Lib "oleaut32" (pvarIn As Variant, pvarResult As Variant) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

'--- names
Private Const STR_RUNTIME_MODULES       As String = " constants conversion datetime filesystem financial information interaction math strings "
Private Const STR_HIDDEN_METHODS        As String = " additem clear removeitem "
Private Const STR_EXTENDER_MEMBERS      As String = " Align Cancel CausesValidation Container Default Drag DragIcon DragMode Height HelpContextID Index Left Move Name Object Parent SetFocus ShowWhatsThis TabIndex TabStop Tag ToolTipText Top Visible WhatsThisHelpID Width ZOrder "
Private Const STR_NOT_IN_FORMS          As String = " Align Cancel CausesValidation Container Default Drag DragIcon DragMode Index Object Parent ShowWhatsThis TabIndex TabStop ToolTipText WhatsThisHelpID "
Private Const STR_OWNER                 As String = "_Owner"
Private Const STR_USER_CONTROL          As String = "UserControl"
Private Const STR_FORM                  As String = "Form"
Private Const STR_ERR_OBJECT            As String = "ErrObject"
Private Const STR_CONTROL_ARRAY         As String = "GetControlArray"
Private Const STR_ADDRESS               As String = "VarPtr"
'--- limits
Private Const LNG_MAX_DEFAULTS          As Long = 5

Public g_lProcSymbol                As Long
Public g_lResultSymbol              As Long
Public g_lMeSymbol                  As Long
Public g_lWithSymbol                As Long
Public g_lWithName                  As Long
Public g_eAddressType               As UcsDataTypeEnum
Public g_bOnlyReads                 As Boolean
Public g_bHasCalls                  As Boolean

Private m_lEnum                     As Long

'=========================================================================
' Functions
'=========================================================================

'--- constants

Public Function EvaluateConstant(ByVal lSymbol As Long) As Boolean
    Dim lUnit           As Long
    Dim eClass          As UcsDataTypeEnum
    Dim bScope          As Boolean
    Dim lEnum           As Long
    Dim lExpr           As Long
    Dim eType           As UcsDataTypeEnum
    Dim vValue          As Variant

    Select Case g_aSymbols(lSymbol).State
    Case ucsStaDone
        EvaluateConstant = True
        Exit Function
    Case ucsStaFailed
        g_bFailed = True
        Exit Function
    Case ucsStaBusy
        ReportError ucsErrNotConstant, g_aSymbols(lSymbol).Node
        Exit Function
    End Select
    g_aSymbols(lSymbol).State = ucsStaBusy
    lUnit = g_lUnit
    eClass = g_eClass
    bScope = g_bModuleScope
    lEnum = m_lEnum
    m_lEnum = g_aSymbols(lSymbol).EnumNode
    g_lUnit = g_aSymbols(lSymbol).Unit
    g_eClass = g_aSymbols(lSymbol).Scope
    '--- a constant of the module does not see the names of the procedure that uses it
    g_bModuleScope = (FindLocal(g_aSymbols(lSymbol).NameId) <> lSymbol)
    lExpr = g_uTree.Nodes(g_aSymbols(lSymbol).Node).FirstChild
    eType = g_aSymbols(lSymbol).DataType
    If lExpr <> 0 And GetSlot(eType) = ucsTypArr Then
        EvaluateConstant = pvEvaluateConstantArray(lExpr, eType, vValue)
    ElseIf lExpr <> 0 Then
        EvaluateConstant = EvaluateNode(lExpr, eType, vValue)
        If EvaluateConstant And eType = ucsTypStr And g_uTree.Nodes(g_aSymbols(lSymbol).Node).TypeNode <> 0 Then
            eType = ResolveDeclared(g_aSymbols(lSymbol).Node)
            If GetKind(eType) = ucsKndFixedString Then
                vValue = Left$(vValue & Space$(g_uOutput.Types(eType).Length), g_uOutput.Types(eType).Length)
            End If
            eType = ucsTypStr
        End If
    ElseIf g_uTree.Nodes(g_aSymbols(lSymbol).Node).Kind = ucsNodConstant And eType = ucsTypLong Then
        '--- a member of an enum, Index is the one before it
        vValue = 0&
        EvaluateConstant = True
        If g_aSymbols(lSymbol).Index <> 0 Then
            EvaluateConstant = EvaluateConstant(g_aSymbols(lSymbol).Index)
            If EvaluateConstant Then
                vValue = CLng(g_aSymbols(g_aSymbols(lSymbol).Index).Value) + 1
            End If
        End If
    End If
    If EvaluateConstant Then
        If (eType = ucsTypNone Or eType = ucsTypVar) And lExpr <> 0 Then
            If g_uTree.Nodes(lExpr).DataType = ucsTypPtr Then
                eType = ucsTypPtr
            End If
        End If
        If eType = ucsTypNone Or eType = ucsTypVar Then
            eType = GetVariantType(VarType(vValue))
        End If
        g_aSymbols(lSymbol).DataType = eType
        g_aSymbols(lSymbol).Value = vValue
        g_aSymbols(lSymbol).State = ucsStaDone
    Else
        g_aSymbols(lSymbol).State = ucsStaFailed
    End If
    m_lEnum = lEnum
    g_lUnit = lUnit
    g_eClass = eClass
    g_bModuleScope = bScope
End Function

'--- Array() with constants, or another constant
Private Function pvEvaluateConstantArray(ByVal lExpr As Long, ByVal eType As UcsDataTypeEnum, vValue As Variant) As Boolean
    If BindExpression(lExpr) Then
        If Not CheckConversion(lExpr, eType) Then
            '--- reported
        ElseIf g_uTree.Nodes(lExpr).Access <> ucsAccConstant Then
            ReportError ucsErrNotConstant, lExpr
        ElseIf g_uTree.Nodes(lExpr).Symbol <> 0 Then
            vValue = g_aSymbols(g_uTree.Nodes(lExpr).Symbol).Value
            pvEvaluateConstantArray = True
        Else
            vValue = g_uTree.Nodes(lExpr).Value
            pvEvaluateConstantArray = True
        End If
    End If
End Function

'--- the value of a constant expression, with ucsTypNone it keeps its own type
Public Function EvaluateNode(ByVal lExpr As Long, ByVal eType As UcsDataTypeEnum, vValue As Variant) As Boolean
    Dim eError          As UcsErrorEnum
    Dim vWide           As Variant

    If lExpr = 0 Then
        Exit Function
    ElseIf Not BindValue(lExpr) Then
        Exit Function
    ElseIf Not IsConstantExpression(lExpr) Then
        ReportError ucsErrNotConstant, lExpr
        Exit Function
    End If
    If eType = ucsTypNone Then
        eType = g_uTree.Nodes(lExpr).DataType
    End If
    If eType >= LNG_TYPE_FIRST Then
        '--- the VM has no types of the program now
        ReportError ucsErrNotConstant, lExpr
        Exit Function
    End If
    If (g_uTree.Nodes(lExpr).Flags And ucsFlgConstant) <> 0 Then
        '--- a number or a text needs no program
        vValue = g_uTree.Nodes(lExpr).Value
        If g_uTree.Nodes(lExpr).DataType <> eType Then
            If Not ConvertConstant(vValue, g_uTree.Nodes(lExpr).DataType, eType) Then
                vValue = Empty
            End If
        End If
        Select Case eType
        Case ucsTypBool, ucsTypByte, ucsTypInt, ucsTypLong, ucsTypSng, ucsTypDbl, ucsTypCur
            EvaluateNode = (VarType(vValue) = GetVariantKind(eType))
        Case ucsTypStr
            If VarType(vValue) = vbString Then
                EvaluateNode = (LenB(vValue) <> 0)
            End If
        End Select
        If EvaluateNode Then
            Exit Function
        End If
    End If
    If eType = ucsTypPtr Or pvHasWide(lExpr) Then
        eError = pvEvaluateWide(lExpr, eType, vValue)
        If eError = ucsErrNone And VarType(vValue) = VT_I8 Then
            vWide = vValue
            ShrinkWide vWide, vValue
        End If
    Else
        eError = EvaluateExpression(lExpr, eType, vValue)
    End If
    If eError = ucsErrNone Then
        EvaluateNode = True
    Else
        ReportError ucsErrConstantFailed, lExpr, Param:=GetErrorText(eError)
    End If
End Function

Private Function pvHasWide(ByVal lNode As Long) As Boolean
    Dim lChild          As Long

    pvHasWide = (g_uTree.Nodes(lNode).DataType = ucsTypPtr)
    lChild = g_uTree.Nodes(lNode).FirstChild
    Do While lChild <> 0 And Not pvHasWide And (g_uTree.Nodes(lNode).Flags And ucsFlgConstant) = 0
        pvHasWide = pvHasWide(lChild)
        lChild = g_uTree.Nodes(lChild).NextNode
    Loop
End Function

'--- the VM of a 32-bit compiler has no numbers of 64 bits, so Windows calculates with them
Private Function pvEvaluateWide(ByVal lExpr As Long, ByVal eType As UcsDataTypeEnum, vValue As Variant) As UcsErrorEnum
    Dim lChild          As Long
    Dim eCalc           As UcsDataTypeEnum
    Dim eResult         As UcsDataTypeEnum
    Dim vLeft           As Variant
    Dim vRight          As Variant
    Dim vResult         As Variant

    lChild = g_uTree.Nodes(lExpr).FirstChild
    If (g_uTree.Nodes(lExpr).Flags And ucsFlgConstant) <> 0 Then
        vResult = g_uTree.Nodes(lExpr).Value
    ElseIf Not pvHasWide(lExpr) Then
        pvEvaluateWide = EvaluateExpression(lExpr, g_uTree.Nodes(lExpr).DataType, vResult)
    ElseIf g_uTree.Nodes(lExpr).Kind = ucsNodParen Then
        pvEvaluateWide = pvEvaluateWide(lChild, g_uTree.Nodes(lChild).DataType, vResult)
    ElseIf g_uTree.Nodes(lExpr).Kind = ucsNodUnary Then
        pvEvaluateWide = pvEvaluateWide(lChild, g_uTree.Nodes(lExpr).DataType, vLeft)
        If pvEvaluateWide = ucsErrNone Then
            pvEvaluateWide = pvCalculateWide(g_uTree.Nodes(lExpr).Operator, vLeft, vRight, vResult)
        End If
    Else
        GetBinaryTypes g_uTree.Nodes(lExpr).Operator, g_uTree.Nodes(lChild).DataType, g_uTree.Nodes(g_uTree.Nodes(lChild).NextNode).DataType, eCalc, eResult
        pvEvaluateWide = pvEvaluateWide(lChild, eCalc, vLeft)
        If pvEvaluateWide = ucsErrNone Then
            pvEvaluateWide = pvEvaluateWide(g_uTree.Nodes(lChild).NextNode, eCalc, vRight)
        End If
        If pvEvaluateWide = ucsErrNone Then
            pvEvaluateWide = pvCalculateWide(g_uTree.Nodes(lExpr).Operator, vLeft, vRight, vResult)
        End If
    End If
    If pvEvaluateWide = ucsErrNone Then
        pvEvaluateWide = pvConvertWide(vResult, eType, vValue)
    End If
End Function

Private Function pvCalculateWide(ByVal eOperator As UcsOperatorEnum, vLeft As Variant, vRight As Variant, vResult As Variant) As UcsErrorEnum
    Dim hResult         As Long
    Dim lOrder          As Long

    Select Case eOperator
    Case ucsOprAdd
        hResult = VarAdd(vLeft, vRight, vResult)
    Case ucsOprSub
        hResult = VarSub(vLeft, vRight, vResult)
    Case ucsOprMul
        hResult = VarMul(vLeft, vRight, vResult)
    Case ucsOprDiv
        hResult = VarDiv(vLeft, vRight, vResult)
    Case ucsOprIDiv
        hResult = VarIdiv(vLeft, vRight, vResult)
    Case ucsOprMod
        hResult = VarMod(vLeft, vRight, vResult)
    Case ucsOprPow
        hResult = VarPow(vLeft, vRight, vResult)
    Case ucsOprConcat
        hResult = VarCat(vLeft, vRight, vResult)
    Case ucsOprAnd
        hResult = VarAnd(vLeft, vRight, vResult)
    Case ucsOprOr
        hResult = VarOr(vLeft, vRight, vResult)
    Case ucsOprXor
        hResult = VarXor(vLeft, vRight, vResult)
    Case ucsOprEqv
        hResult = VarEqv(vLeft, vRight, vResult)
    Case ucsOprImp
        hResult = VarImp(vLeft, vRight, vResult)
    Case ucsOprNot
        hResult = VarNot(vLeft, vResult)
    Case ucsOprNeg
        hResult = VarNeg(vLeft, vResult)
    Case Else
        lOrder = VarCmp(vLeft, vRight, LCID_ENGLISH, 0)
        vResult = Choose(eOperator - ucsOprEq + 1, lOrder = VARCMP_EQ, lOrder <> VARCMP_EQ, lOrder = VARCMP_LT, lOrder <= VARCMP_EQ, lOrder = VARCMP_GT, lOrder >= VARCMP_EQ)
    End Select
    If hResult < 0 Then
        pvCalculateWide = GetAutomationError(hResult)
    End If
End Function

'--- operands of 64 bits stay so, only the value of the whole expression can become a Long
Private Function pvConvertWide(vValue As Variant, ByVal eType As UcsDataTypeEnum, vResult As Variant) As UcsErrorEnum
    Dim hResult         As Long

    If eType = ucsTypPtr Then
        hResult = ConvertToWide(vValue, vResult)
    ElseIf VarType(vValue) = GetVariantKind(eType) Or eType = ucsTypVar Then
        vResult = vValue
    Else
        hResult = VariantChangeType(vResult, vValue, 0, GetVariantKind(eType))
    End If
    If hResult < 0 Then
        pvConvertWide = GetAutomationError(hResult)
    End If
End Function

Public Function IsConstantExpression(ByVal lNode As Long) As Boolean
    Dim lChild          As Long

    If (g_uTree.Nodes(lNode).Flags And ucsFlgConstant) <> 0 Then
        IsConstantExpression = True
        Exit Function
    End If
    Select Case g_uTree.Nodes(lNode).Kind
    Case ucsNodParen, ucsNodUnary, ucsNodBinary
        lChild = g_uTree.Nodes(lNode).FirstChild
        Do While lChild <> 0
            If Not IsConstantExpression(lChild) Then
                Exit Function
            End If
            lChild = g_uTree.Nodes(lChild).NextNode
        Loop
        IsConstantExpression = True
    End Select
End Function

'--- expressions

'--- objects stay objects, see BindValue
Public Function BindExpression(ByVal lNode As Long, Optional ByVal Mode As UcsBindEnum) As Boolean
    Dim lChild          As Long

    If lNode = 0 Then
        Exit Function
    End If
    lChild = g_uTree.Nodes(lNode).FirstChild
    Select Case g_uTree.Nodes(lNode).Kind
    Case ucsNodLiteral
        g_uTree.Nodes(lNode).Flags = ucsFlgConstant
        BindExpression = CheckDigits(lNode)
    Case ucsNodParen
        BindExpression = BindValue(lChild)
        If BindExpression Then
            g_uTree.Nodes(lNode).DataType = g_uTree.Nodes(lChild).DataType
        End If
    Case ucsNodUnary
        If pvBindScalar(lChild, TakesArray:=(g_uTree.Nodes(lNode).Operator = ucsOprNot)) Then
            pvBindUnary lNode, lChild
            BindExpression = True
        End If
    Case ucsNodBinary
        BindExpression = pvBindBinary(lNode, lChild)
    Case ucsNodName, ucsNodCall, ucsNodMember, ucsNodWithTarget, ucsNodMe
        BindExpression = pvBindPath(lNode, Mode)
    Case ucsNodNothing
        g_uTree.Nodes(lNode).DataType = ucsTypObj
        BindExpression = True
    Case ucsNodNew
        g_uTree.Nodes(lNode).DataType = ResolveType(g_uTree.Nodes(lNode).TypeNode)
        BindExpression = CheckCreatable(g_uTree.Nodes(lNode).DataType, g_uTree.Nodes(lNode).TypeNode)
    Case ucsNodTypeOf
        If BindExpression(lChild) Then
            If GetSlot(g_uTree.Nodes(lChild).DataType) <> ucsTypObj And g_uTree.Nodes(lChild).DataType <> ucsTypVar Then
                ReportError ucsErrWrongType, lChild, Param:=GetTypeText(ucsTypObj)
            ElseIf ResolveType(g_uTree.Nodes(lNode).TypeNode) <> ucsTypNone Then
                g_uTree.Nodes(lNode).DataType = ucsTypBool
                BindExpression = CheckClass(g_uTree.Nodes(g_uTree.Nodes(lNode).TypeNode).DataType, g_uTree.Nodes(lNode).TypeNode)
            End If
        End If
    Case ucsNodAddressOf
        BindExpression = pvBindAddress(lNode, lChild)
    Case Else
        ReportError ucsErrExpected, lNode, Param:="expression"
    End Select
End Function

'--- only a procedure outside of classes has an address, and a Declare is not one of them
Private Function pvBindAddress(ByVal lNode As Long, ByVal lPath As Long) As Boolean
    Dim lBase           As Long
    Dim lSymbol         As Long
    Dim lUnit           As Long
    Dim lProcedure      As Long
    Dim eType           As UcsDataTypeEnum
    Dim lParam          As Long

    If lPath = 0 Then
        Exit Function
    ElseIf g_uTree.Nodes(lPath).Kind = ucsNodMember Then
        lBase = g_uTree.Nodes(lPath).FirstChild
        If g_uTree.Nodes(lBase).Kind = ucsNodName Then
            lSymbol = FindSymbol(g_uTree.Nodes(lBase).NameId, lBase)
            If lSymbol = 0 Then
                Exit Function
            ElseIf g_aSymbols(lSymbol).Kind = ucsSymUnit Then
                lUnit = g_aSymbols(lSymbol).Index
            End If
        End If
        If lUnit <> 0 Then
            lSymbol = FindUnitName(g_uTree.Nodes(lPath).NameId, lUnit)
            If lSymbol <> 0 And lUnit <> g_lUnit Then
                If Not g_aSymbols(lSymbol).IsPublic Then
                    lSymbol = 0
                End If
            End If
        Else
            lSymbol = pvBindMethodOwner(lPath, lBase)
            If lSymbol = 0 Then
                Exit Function
            End If
        End If
    Else
        lSymbol = FindSymbol(g_uTree.Nodes(lPath).NameId, lPath)
        If lSymbol = 0 Then
            Exit Function
        ElseIf g_aSymbols(lSymbol).Owner <> ucsTypNone And g_lMeSymbol = 0 Then
            ReportError ucsErrOutsideClass, lPath, Param:="Me"
            Exit Function
        End If
    End If
    If lSymbol <> 0 Then
        NoteName lPath, lSymbol
        If g_aSymbols(lSymbol).Kind = ucsSymProcedure And Not g_aSymbols(lSymbol).IsEvent Then
            lProcedure = g_aSymbols(lSymbol).Node
        End If
    End If
    If lProcedure <> 0 Then
        If g_uTree.Nodes(lProcedure).Kind <> ucsNodProcedure Then
            lProcedure = 0
        End If
    End If
    If lProcedure = 0 Then
        ReportError ucsErrNotProcedure, lPath, Param:=GetNodeName(lPath)
        Exit Function
    End If
    eType = g_uTree.Nodes(lProcedure).DataType
    g_uTree.Nodes(lNode).Index = g_uTree.Nodes(lProcedure).Index
    g_uTree.Nodes(lNode).DataType = GetPointerType()
    g_uTree.Nodes(lNode).Symbol = lProcedure
    lParam = g_uTree.Nodes(lProcedure).FirstChild
    Do While g_uTree.Nodes(lParam).Kind = ucsNodParameter
        If g_uTree.Nodes(lParam).DataType = ucsTypStr Then
            ReportWarning ucsWrnCallbackText, lPath, Param:=GetNodeName(lPath)
            Exit Do
        End If
        lParam = g_uTree.Nodes(lParam).NextNode
    Loop
    pvBindAddress = True
End Function

'--- the method in AddressOf oItem.Method, 0 after an error. Private ones have addresses only inside their class
Private Function pvBindMethodOwner(ByVal lPath As Long, ByVal lBase As Long) As Long
    Dim eType           As UcsDataTypeEnum
    Dim lSymbol         As Long

    If Not BindExpression(lBase) Then
        Exit Function
    End If
    eType = g_uTree.Nodes(lBase).DataType
    If GetKind(eType) <> ucsKndClass Then
        ReportError ucsErrWrongType, lBase, Param:="class"
        Exit Function
    End If
    lSymbol = FindDeclared(g_uTree.Nodes(lPath).NameId, 0, eType)
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).IsPublic Or eType = g_eClass Then
            pvBindMethodOwner = lSymbol
        End If
    End If
    If pvBindMethodOwner = 0 Then
        ReportError ucsErrNoField, lPath, Param:=GetNodeName(lPath)
    End If
End Function

'--- AddressOf among the arguments of a Declare. Its Symbol is the procedure
Private Sub pvCheckConventions(ByVal lCallee As Long, ByVal lDeclare As Long)
    Dim lArg            As Long

    lArg = g_uTree.Nodes(lCallee).NextNode
    Do While lArg <> 0
        If g_uTree.Nodes(lArg).Kind = ucsNodAddressOf Then
            If ((g_uTree.Nodes(g_uTree.Nodes(lArg).Symbol).Flags Xor g_uTree.Nodes(lDeclare).Flags) And ucsFlgCDecl) <> 0 Then
                ReportWarning ucsWrnConvention, g_uTree.Nodes(lArg).FirstChild, Param:=GetNodeName(g_uTree.Nodes(lArg).FirstChild)
            End If
        End If
        lArg = g_uTree.Nodes(lArg).NextNode
    Loop
End Sub

'--- an object is replaced by its default member
Public Function BindValue(ByVal lNode As Long) As Boolean
    If BindExpression(lNode) Then
        BindValue = pvTakeValue(lNode)
    End If
End Function

'--- the node of an object becomes its default member
Private Function pvTakeValue(ByVal lNode As Long) As Boolean
    Dim lIdx            As Long

    pvTakeValue = True
    Do While pvTakeValue And lIdx < LNG_MAX_DEFAULTS
        If GetSlot(g_uTree.Nodes(lNode).DataType) <> ucsTypObj Then
            Exit Do
        End If
        pvTakeValue = pvBindDefault(lNode, ucsBndValue)
        lIdx = lIdx + 1
    Loop
End Function

'--- where an object is needed. Err and a control array are something else in other places
Public Function BindObject(ByVal lNode As Long) As Boolean
    pvReplaceErr lNode
    BindObject = BindExpression(lNode)
    If BindObject And GetKind(g_uTree.Nodes(lNode).DataType) = ucsKndArray Then
        If GetSinkType(lNode) <> 0 Then
            BindObject = pvBindControlArray(lNode)
        End If
    End If
End Function

'--- a mistake that VB6 finds only when it runs: a warning, and the node raises the error there
Public Sub BindFailure(ByVal lNode As Long, ByVal eError As UcsErrorEnum)
    Dim lArg            As Long

    ReportWarning ucsWrnFails, lNode, Param:=GetErrorText(eError)
    g_uTree.Nodes(lNode).Kind = ucsNodCall
    g_uTree.Nodes(lNode).FirstChild = 0
    pvAddFunction lNode, GetBuiltinName(ucsBltFailVar)
    lArg = AddNode(ucsNodLiteral, lNode)
    g_uTree.Nodes(lArg).DataType = ucsTypLong
    g_uTree.Nodes(lArg).Value = CLng(eError)
    g_uTree.Nodes(lArg).Flags = ucsFlgConstant
    g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode = lArg
    g_uTree.Nodes(lNode).LastChild = lArg
    g_uTree.Nodes(lNode).Flags = 0
    BindExpression lNode
End Sub

'--- functions such as Mid without the $ give a Variant in VB6, which matters only where an object is needed
Private Function pvIsMixedText(ByVal lNode As Long) As Boolean
    If g_uTree.Nodes(lNode).Access = ucsAccBuiltin And g_uTree.Nodes(lNode).DataType = ucsTypStr Then
        pvIsMixedText = (g_uTree.Tokens(g_uTree.Nodes(lNode).Token).DataType <> ucsTypStr)
    End If
End Function

Private Sub pvWrapVariant(ByVal lNode As Long)
    WrapNode lNode, ucsNodCall
    pvAddFunction lNode, "CVar"
    g_uTree.Nodes(lNode).Access = ucsAccConversion
    g_uTree.Nodes(lNode).DataType = ucsTypVar
End Sub

'--- Err becomes New ErrObject if the program has this type, and App New AppObject
Private Sub pvReplaceErr(ByVal lNode As Long)
    Dim lSymbol         As Long
    Dim lType           As Long
    Dim lName           As Long

    If g_uTree.Nodes(lNode).Kind = ucsNodMember Then
        If Not pvIsRuntimeObject(g_uTree.Nodes(lNode).FirstChild, g_uTree.Nodes(lNode).NameId) Then
            Exit Sub
        End If
    ElseIf g_uTree.Nodes(lNode).Kind <> ucsNodName Then
        Exit Sub
    End If
    lSymbol = FindSymbol(g_uTree.Nodes(lNode).NameId, 0)
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).Kind = ucsSymModule Or pvIsApp(lNode, lSymbol) Then
            lName = InternName(IIf(pvIsApp(lNode, lSymbol), STR_APP_OBJECT, STR_ERR_OBJECT))
            lSymbol = FindTypeSymbol(lName)
            If lSymbol <> 0 Then
                lType = AddNode(ucsNodTypeName, lNode)
                g_uTree.Nodes(lType).NameId = lName
                g_uTree.Nodes(lType).DataType = g_aSymbols(lSymbol).DataType
                g_uTree.Nodes(lNode).Kind = ucsNodNew
                g_uTree.Nodes(lNode).FirstChild = 0
                g_uTree.Nodes(lNode).TypeNode = lType
            End If
        End If
    End If
End Sub

'--- the file App of the standard library
Private Function pvIsApp(ByVal lNode As Long, ByVal lSymbol As Long) As Boolean
    If LCase$(GetNodeName(lNode)) = "app" And g_aSymbols(lSymbol).Kind = ucsSymUnit Then
        pvIsApp = g_aUnits(g_aSymbols(lSymbol).Index).IsLibrary
    End If
End Function

'--- GetControlArray(VarPtr(cmdItem), Me) of the library with the forms, without it the array stays what it is
Private Function pvBindControlArray(ByVal lNode As Long) As Boolean
    Dim lSymbol         As Long
    Dim lArray          As Long
    Dim lOwner          As Long

    pvBindControlArray = True
    lSymbol = FindSymbol(InternName(STR_CONTROL_ARRAY), 0)
    If lSymbol = 0 Then
        Exit Function
    ElseIf Not g_aUnits(g_aSymbols(lSymbol).Unit).IsLibrary Then
        Exit Function
    End If
    If g_uTree.Nodes(lNode).Kind = ucsNodMember Then
        lOwner = pvCopyNode(g_uTree.Nodes(lNode).FirstChild)
    Else
        lOwner = AddNode(IIf(g_uTree.Nodes(lNode).Access = ucsAccOwnField, ucsNodMe, ucsNodNothing), lNode)
    End If
    lArray = WrapNode(lNode, ucsNodCall)
    pvAddFunction lNode, STR_CONTROL_ARRAY
    WrapNode lArray, ucsNodCall
    pvAddFunction lArray, STR_ADDRESS
    g_uTree.Nodes(lArray).NextNode = lOwner
    g_uTree.Nodes(lNode).LastChild = lOwner
    pvBindControlArray = BindExpression(lNode)
End Function

'--- for a function that takes ANSI and Unicode texts in the same call
Private Sub pvConvertToAnsi(ByVal lArg As Long)
    Dim lConstant       As Long

    WrapNode lArg, ucsNodCall
    lConstant = AddNode(ucsNodName, lArg)
    g_uTree.Nodes(lConstant).NameId = InternName("vbFromUnicode")
    g_uTree.Nodes(g_uTree.Nodes(lArg).FirstChild).NextNode = lConstant
    pvAddFunction lArg, "StrConv"
End Sub

'--- the name of the function comes before the only argument of a call
Private Sub pvAddFunction(ByVal lCall As Long, sName As String)
    Dim lFunction       As Long

    lFunction = AddNode(ucsNodName, lCall)
    g_uTree.Nodes(lFunction).NameId = InternName(sName)
    g_uTree.Nodes(lFunction).NextNode = g_uTree.Nodes(lCall).FirstChild
    g_uTree.Nodes(lCall).FirstChild = lFunction
End Sub

'--- with everything inside
Private Function pvCopyNode(ByVal lNode As Long) As Long
    Dim lChild          As Long
    Dim lCopy           As Long
    Dim lLast           As Long

    pvCopyNode = AddNode(g_uTree.Nodes(lNode).Kind, lNode)
    g_uTree.Nodes(pvCopyNode) = g_uTree.Nodes(lNode)
    g_uTree.Nodes(pvCopyNode).NextNode = 0
    lChild = g_uTree.Nodes(lNode).FirstChild
    Do While lChild <> 0
        lCopy = pvCopyNode(lChild)
        If lLast = 0 Then
            g_uTree.Nodes(pvCopyNode).FirstChild = lCopy
        Else
            g_uTree.Nodes(lLast).NextNode = lCopy
        End If
        g_uTree.Nodes(pvCopyNode).LastChild = lCopy
        lLast = lCopy
        lChild = g_uTree.Nodes(lChild).NextNode
    Loop
End Function

'--- for operands: no arrays and UDTs
Private Function pvBindScalar(ByVal lNode As Long, Optional ByVal TakesArray As Boolean) As Boolean
    If BindValue(lNode) Then
        Select Case GetSlot(g_uTree.Nodes(lNode).DataType)
        Case ucsTypRec, ucsTypArr
            If GetKind(g_uTree.Nodes(lNode).DataType) = ucsKndFixedString Then
                pvBindScalar = True
            ElseIf TakesArray And GetSlot(g_uTree.Nodes(lNode).DataType) = ucsTypArr And HasAddress(lNode) Then
                pvBindScalar = True
            Else
                ReportError ucsErrWrongType, lNode, Param:=GetTypeText(ucsTypVar)
            End If
        Case Else
            pvBindScalar = True
        End Select
    End If
End Function

Public Function CheckClass(ByVal eType As UcsDataTypeEnum, ByVal lNode As Long) As Boolean
    If eType <> ucsTypNone Then
        CheckClass = (GetSlot(eType) = ucsTypObj)
        If Not CheckClass Then
            ReportError ucsErrWrongType, lNode, Param:=GetTypeText(ucsTypObj)
        End If
    End If
End Function

Public Function CheckCreatable(ByVal eType As UcsDataTypeEnum, ByVal lNode As Long) As Boolean
    If CheckClass(eType, lNode) Then
        CheckCreatable = (eType <> ucsTypObj)
        If FindTypeByName(g_uOutput.Types(eType).Name) <> 0 Then
            CheckCreatable = (LenB(g_uOutput.Types(eType).ClassId) <> 0)
        End If
        If Not CheckCreatable Then
            ReportError ucsErrWrongType, lNode, Param:="class"
        End If
    End If
End Function

Private Function pvBindBinary(ByVal lNode As Long, ByVal lLeft As Long) As Boolean
    Dim lRight          As Long
    Dim eOperator       As UcsOperatorEnum
    Dim eCalc           As UcsDataTypeEnum
    Dim eResult         As UcsDataTypeEnum
    Dim bResult         As Boolean

    If lLeft <> 0 Then
        lRight = g_uTree.Nodes(lLeft).NextNode
    End If
    If lRight = 0 Then
        Exit Function
    End If
    eOperator = g_uTree.Nodes(lNode).Operator
    If eOperator = ucsOprIs Then
        bResult = pvBindObject(lLeft)
        bResult = pvBindObject(lRight) And bResult
        g_uTree.Nodes(lNode).DataType = ucsTypBool
    Else
        bResult = pvBindScalar(lLeft)
        bResult = pvBindScalar(lRight) And bResult
        If eOperator = ucsOprLike Then
            g_uTree.Nodes(lNode).DataType = IIf(MayBeNull(lLeft) Or MayBeNull(lRight), ucsTypVar, ucsTypBool)
        ElseIf bResult Then
            If eOperator = ucsOprAnd Or eOperator = ucsOprOr Then
                pvKeepVariant lLeft
                pvKeepVariant lRight
            End If
            GetBinaryTypes eOperator, GetValueType(lLeft), GetValueType(lRight), eCalc, eResult
            g_uTree.Nodes(lNode).DataType = eResult
        End If
    End If
    pvBindBinary = bResult
End Function

'--- And and Or accept the text "True" in a Variant only, and Trim gives a Variant where Trim$ gives a String
Private Sub pvKeepVariant(ByVal lNode As Long)
    Dim lCallee         As Long
    Dim uBuiltin        As UcsBuiltinType

    lCallee = g_uTree.Nodes(lNode).FirstChild
    If g_uTree.Nodes(lNode).Access = ucsAccBuiltin And g_uTree.Nodes(lNode).DataType = ucsTypStr And lCallee <> 0 Then
        If g_uTree.Tokens(g_uTree.Nodes(lCallee).Token).DataType <> ucsTypStr Then
            GetBuiltin g_uTree.Nodes(lNode).Index, uBuiltin
            If uBuiltin.ParamCount > 0 Then
                If uBuiltin.Params(0).KeepsNull Then
                    g_uTree.Nodes(lNode).DataType = ucsTypVar
                End If
            End If
        End If
    End If
End Sub

Private Function pvBindObject(ByVal lNode As Long) As Boolean
    If BindExpression(lNode) Then
        pvBindObject = CheckConversion(lNode, ucsTypObj)
    End If
End Function

'--- the type a value has on the stack
Public Function GetValueType(ByVal lNode As Long) As UcsDataTypeEnum
    GetValueType = g_uTree.Nodes(lNode).DataType
    If GetKind(GetValueType) = ucsKndFixedString Then
        GetValueType = ucsTypStr
    End If
End Function

Private Sub pvBindUnary(ByVal lNode As Long, ByVal lOperand As Long)
    Dim eType           As UcsDataTypeEnum

    eType = GetUnaryType(g_uTree.Nodes(lNode).Operator, GetValueType(lOperand))
    If GetSlot(g_uTree.Nodes(lOperand).DataType) = ucsTypArr Then
        '--- Not Items is Not of the address of the array, and Not of 0 if it has no elements
        eType = GetPointerType()
    End If
    g_uTree.Nodes(lNode).DataType = eType
    If g_uTree.Nodes(lNode).Operator <> ucsOprNeg Or (g_uTree.Nodes(lOperand).Flags And ucsFlgConstant) = 0 Then
        Exit Sub
    End If
    '--- the lowest whole numbers have no positive counterpart
    Select Case eType
    Case ucsTypInt
        If g_uTree.Nodes(lOperand).Value = -32768 Or g_uTree.Nodes(lOperand).DataType <> ucsTypInt Then
            Exit Sub
        End If
    Case ucsTypLong
        If g_uTree.Nodes(lOperand).Value = &H80000000 Then
            Exit Sub
        End If
    Case ucsTypSng, ucsTypDbl
        If g_uTree.Nodes(lOperand).DataType = ucsTypStr Then
            Exit Sub
        End If
    Case Else
        Exit Sub
    End Select
    g_uTree.Nodes(lNode).Value = -g_uTree.Nodes(lOperand).Value
    g_uTree.Nodes(lNode).Flags = ucsFlgConstant
End Sub

'--- False with an error if a value of the node can never have the type. Nothing stays Nothing between a class and its base,
'--- only for a member of it that is an error
Public Function CheckConversion(ByVal lNode As Long, ByVal eTo As UcsDataTypeEnum) As Boolean
    Dim bIsMe           As Boolean

    If g_lMeSymbol <> 0 Then
        bIsMe = (g_uTree.Nodes(lNode).Symbol = g_lMeSymbol)
    End If
    Do While HasBaseType(g_uTree.Nodes(lNode).DataType, eTo)
        pvWrapBase lNode
        If Not bIsMe Then
            g_uTree.Nodes(lNode).Flags = g_uTree.Nodes(lNode).Flags Or ucsFlgCast
        End If
    Loop
    If HasBaseType(eTo, g_uTree.Nodes(lNode).DataType) And g_uTree.Nodes(lNode).Kind <> ucsNodNothing Then
        '--- a variable As Form can have a form of this class
        If pvWrapOwner(lNode) Then
            g_uTree.Nodes(lNode).Flags = g_uTree.Nodes(lNode).Flags Or ucsFlgCast
        End If
    End If
    If pvIsTypedArray(lNode, eTo) Then
        CheckConversion = pvBindTypedArray(lNode, GetElement(eTo))
        Exit Function
    ElseIf eTo = ucsTypVar And GetKind(g_uTree.Nodes(lNode).DataType) = ucsKndArray Then
        If GetSinkType(lNode) <> 0 Then
            pvBindControlArray lNode
        End If
    ElseIf eTo = ucsTypBool And GetKind(g_uTree.Nodes(lNode).DataType) = ucsKndArray And HasAddress(lNode) Then
        '--- the address of the array, so it is True unless there are no elements yet
        WrapNode lNode, ucsNodCall
        pvAddFunction lNode, GetBuiltinName(ucsBltStrPtr)
        g_uTree.Nodes(lNode).Access = ucsAccBuiltin
        g_uTree.Nodes(lNode).Index = ucsBltStrPtr
        g_uTree.Nodes(lNode).DataType = GetPointerType()
    ElseIf GetSlot(eTo) = ucsTypObj And pvIsMixedText(lNode) Then
        pvWrapVariant lNode
    End If
    CheckConversion = CanConvert(g_uTree.Nodes(lNode).DataType, eTo, lNode)
    If Not CheckConversion And GetKind(g_uTree.Nodes(lNode).DataType) = ucsKndClass And GetKind(eTo) = ucsKndClass Then
        ReportWarning ucsWrnFails, lNode, Param:=GetErrorText(ucsErrTypeMismatch) & " (" & GetTypeTitle(eTo) & ")"
        CheckConversion = True
    End If
    If Not CheckConversion Then
        ReportError ucsErrWrongType, lNode, Param:=GetTypeTitle(eTo)
    End If
End Function

'--- Array() takes the type of what it goes to, only for Variants it stays a function
Private Function pvIsTypedArray(ByVal lNode As Long, ByVal eTo As UcsDataTypeEnum) As Boolean
    If g_uTree.Nodes(lNode).Access = ucsAccBuiltin And GetSlot(eTo) = ucsTypArr Then
        If g_uTree.Nodes(lNode).Index = ucsBltArray Or g_uTree.Nodes(lNode).Index = ucsBltArrayFrom1Var Then
            pvIsTypedArray = (GetElement(eTo) <> ucsTypVar)
        End If
    End If
End Function

'--- among bytes a hexadecimal number with more than two digits is a row of bytes in the order of its digits
Private Function pvBindTypedArray(ByVal lNode As Long, ByVal eElement As UcsDataTypeEnum) As Boolean
    Dim lArg            As Long
    Dim bConstant       As Boolean
    Dim lDigits         As Long
    Dim lCount          As Long

    lArg = g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode
    If lArg = 0 Then
        ReportError ucsErrArgumentCount, lNode, Param:=GetNodeName(lNode)
        Exit Function
    End If
    pvBindTypedArray = True
    bConstant = (eElement < ucsTypObj)
    Do While lArg <> 0
        lDigits = pvGetDigits(lArg, eElement)
        If lDigits > 0 Then
            If lDigits Mod 2 <> 0 Then
                ReportError ucsErrInvalidNumber, lArg, Param:="&H" & pvGetDigitText(lArg)
                pvBindTypedArray = False
            End If
            lCount = lCount + lDigits \ 2 - 1
        ElseIf Not CheckDigits(lArg) Then
            pvBindTypedArray = False
        ElseIf Not CheckConversion(lArg, eElement) Then
            pvBindTypedArray = False
        ElseIf Not IsConstantExpression(lArg) Then
            bConstant = False
        End If
        lCount = lCount + 1
        lArg = g_uTree.Nodes(lArg).NextNode
    Loop
    If pvBindTypedArray And Not bConstant And eElement = ucsTypByte Then
        pvSplitDigits lNode
    End If
    g_uTree.Nodes(lNode).Access = ucsAccArray
    g_uTree.Nodes(lNode).Index = lCount
    g_uTree.Nodes(lNode).DataType = GetDynamicArray(eElement)
    If pvBindTypedArray And bConstant And eElement <> ucsTypPtr Then
        pvBindTypedArray = pvEvaluateArray(lNode, eElement, lCount)
    End If
End Function

'--- 0 if the element is a single value
Private Function pvGetDigits(ByVal lArg As Long, ByVal eElement As UcsDataTypeEnum) As Long
    If eElement = ucsTypByte And g_uTree.Nodes(lArg).Kind = ucsNodLiteral Then
        pvGetDigits = g_uTree.Tokens(g_uTree.Nodes(lArg).Token).Digits
        If pvGetDigits <= 2 Then
            pvGetDigits = 0
        End If
    End If
End Function

'--- with the zeros in front
Private Function pvGetDigitText(ByVal lArg As Long) As String
    Dim lDigits         As Long

    If HasLongDigits(lArg) Then
        pvGetDigitText = g_uTree.Nodes(lArg).Value
    Else
        lDigits = g_uTree.Tokens(g_uTree.Nodes(lArg).Token).Digits
        pvGetDigitText = Right$(String$(lDigits, "0") & Hex$(g_uTree.Nodes(lArg).Value), lDigits)
    End If
End Function

'--- the value of a hexadecimal digit
Private Function pvGetDigit(ByVal lChar As Long) As Long
    If lChar <= ucsChr9 Then
        pvGetDigit = lChar - ucsChr0
    Else
        pvGetDigit = (lChar And &HDF&) - ucsChrUpperA + 10
    End If
End Function

'--- each byte becomes an element of its own, for an array with elements that are not constant
Private Sub pvSplitDigits(ByVal lNode As Long)
    Dim lArg            As Long
    Dim lNext           As Long
    Dim sDigits         As String
    Dim lPos            As Long
    Dim lByte           As Long

    lArg = g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode
    Do While lArg <> 0
        lNext = g_uTree.Nodes(lArg).NextNode
        If pvGetDigits(lArg, ucsTypByte) > 0 Then
            sDigits = pvGetDigitText(lArg)
            For lPos = 1 To Len(sDigits) Step 2
                If lPos > 1 Then
                    lByte = AddNode(ucsNodLiteral, lArg)
                    g_uTree.Nodes(lArg).NextNode = lByte
                    lArg = lByte
                End If
                g_uTree.Nodes(lArg).DataType = ucsTypByte
                g_uTree.Nodes(lArg).Flags = ucsFlgConstant
                g_uTree.Nodes(lArg).Value = CByte("&H" & Mid$(sDigits, lPos, 2))
            Next
            g_uTree.Nodes(lArg).NextNode = lNext
            If lNext = 0 Then
                g_uTree.Nodes(lNode).LastChild = lArg
            End If
        End If
        lArg = lNext
    Loop
End Sub

'--- all elements are known, so the array is a constant
Private Function pvEvaluateArray(ByVal lNode As Long, ByVal eElement As UcsDataTypeEnum, ByVal lCount As Long) As Boolean
    Dim lIdx            As Long
    Dim vArray          As Variant
    Dim lArg            As Long
    Dim vValue          As Variant
    Dim bFound          As Boolean
    Dim baDigits()      As Byte
    Dim lPos            As Long

    pvEvaluateArray = True
    lIdx = g_aUnits(g_lUnit).BaseIndex
    vArray = CreateConstantArray(GetVariantKind(eElement), lIdx, lCount)
    lArg = g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode
    Do While lArg <> 0
        bFound = False
        If pvGetDigits(lArg, eElement) > 0 Then
            '--- two bytes of the text for each digit
            baDigits = pvGetDigitText(lArg)
            For lPos = 0 To UBound(baDigits) - 7 Step 4
                vArray(lIdx) = CByte(16 * pvGetDigit(baDigits(lPos)) + pvGetDigit(baDigits(lPos + 2)))
                lIdx = lIdx + 1
            Next
            vValue = CByte(16 * pvGetDigit(baDigits(lPos)) + pvGetDigit(baDigits(lPos + 2)))
            bFound = True
        ElseIf (g_uTree.Nodes(lArg).Flags And ucsFlgConstant) <> 0 Then
            vValue = g_uTree.Nodes(lArg).Value
            bFound = (g_uTree.Nodes(lArg).DataType = eElement)
            If Not bFound Then
                bFound = ConvertConstant(vValue, g_uTree.Nodes(lArg).DataType, eElement)
            End If
        End If
        If Not bFound Then
            bFound = EvaluateNode(lArg, eElement, vValue)
        End If
        If bFound Then
            vArray(lIdx) = vValue
        Else
            pvEvaluateArray = False
        End If
        lIdx = lIdx + 1
        lArg = g_uTree.Nodes(lArg).NextNode
    Loop
    g_uTree.Nodes(lNode).Value = vArray
    g_uTree.Nodes(lNode).Symbol = 0
    g_uTree.Nodes(lNode).Access = ucsAccConstant
End Function

'--- the node becomes the field of its object that Attribute VB_Base names
Private Sub pvWrapBase(ByVal lNode As Long)
    Dim lSymbol         As Long

    lSymbol = FindBaseField(g_uTree.Nodes(lNode).DataType)
    WrapNode lNode, ucsNodMember
    g_uTree.Nodes(lNode).NameId = g_aSymbols(lSymbol).NameId
    pvSetField lNode, ucsAccMember, g_aSymbols(lSymbol).Owner, g_aSymbols(lSymbol).Index
End Sub

'--- the same for the object from a type library
Private Sub pvWrapObject(ByVal lNode As Long)
    Dim lSymbol         As Long

    lSymbol = FindObjectField(g_uTree.Nodes(lNode).DataType)
    WrapNode lNode, ucsNodMember
    g_uTree.Nodes(lNode).NameId = g_aSymbols(lSymbol).NameId
    pvSetField lNode, ucsAccMember, g_aSymbols(lSymbol).Owner, g_aSymbols(lSymbol).Index
End Sub

'--- the node becomes the object that has the form in it, False if there is none
Private Function pvWrapOwner(ByVal lNode As Long) As Boolean
    Dim lSymbol         As Long

    lSymbol = FindDeclared(InternName(STR_OWNER), 0, g_uTree.Nodes(lNode).DataType)
    If lSymbol <> 0 Then
        WrapNode lNode, ucsNodMember
        g_uTree.Nodes(lNode).NameId = InternName(STR_OWNER)
        pvWrapOwner = pvBindClassMember(lNode, lNode, lSymbol, ucsBndValue)
    End If
End Function

'--- form1.Show shows the form also if it has a menu with the name Show
Private Function pvHidesMethod(ByVal eType As UcsDataTypeEnum, ByVal lName As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim lSymbol         As Long

    lSymbol = FindDeclared(lName, 0, eType)
    If eMode = ucsBndCall And lSymbol <> 0 Then
        If g_aSymbols(lSymbol).Kind = ucsSymField Then
            If FindBaseMember(eType, lName) <> 0 Then
                pvHidesMethod = (g_aSymbols(FindBaseMember(eType, lName)).Kind = ucsSymProcedure)
            End If
        End If
    End If
End Function

'--- a control of a form shows the members of its container first. A variable with the same control shows its own
Private Function pvIsFromExtender(ByVal lBase As Long, ByVal lName As Long) As Boolean
    Select Case LCase$(GetNameText(lName))
    Case "align", "cancel", "default"
        '--- only some controls have these
    Case Else
        If InStr(1, STR_EXTENDER_MEMBERS, " " & GetNameText(lName) & " ", vbTextCompare) <> 0 Then
            pvIsFromExtender = IsFormControl(lBase)
        End If
    End Select
End Function

Public Function IsFormControl(ByVal lNode As Long) As Boolean
    Dim lBase           As Long

    lBase = FindBaseField(g_uTree.Nodes(lNode).DataType)
    If lBase = 0 Then
        Exit Function
    ElseIf g_uOutput.Types(g_aSymbols(lBase).DataType).Name <> STR_USER_CONTROL Then
        Exit Function
    ElseIf g_uTree.Nodes(lNode).Kind = ucsNodWithTarget Then
        IsFormControl = g_aSymbols(g_lWithSymbol).IsControl
    ElseIf GetSinkType(lNode) <> 0 Then
        If g_uTree.Nodes(lNode).Access = ucsAccElement Then
            lNode = g_uTree.Nodes(lNode).FirstChild
        End If
        If g_uTree.Nodes(lNode).Access <> ucsAccVariable Then
            IsFormControl = (FindBaseField(g_uTree.Nodes(lNode).Index \ LNG_TYPE_FACTOR) <> 0)
        End If
    End If
End Function

'--- a name alone that stands for a member of this field. One with a type character, as Left$, is a function
Private Function pvIsBaseMember(ByVal lNode As Long) As Boolean
    Dim lName           As Long
    Dim lSymbol         As Long
    Dim uMember         As UcsLibraryMember

    If g_uTree.Nodes(lNode).Kind <> ucsNodName Or g_eClass = ucsTypNone Then
        Exit Function
    ElseIf g_uTree.Tokens(g_uTree.Nodes(lNode).Token).DataType <> ucsTypNone Then
        Exit Function
    End If
    lName = g_uTree.Nodes(lNode).NameId
    lSymbol = FindDeclared(lName, 0, g_eClass)
    If Not g_bModuleScope And FindLocal(lName) <> 0 Then
        Exit Function
    ElseIf lSymbol <> 0 Then
        If Not g_aSymbols(lSymbol).IsEvent Then
            Exit Function
        End If
    End If
    lSymbol = FindBaseField(g_eClass)
    If lSymbol <> 0 And InStr(1, STR_NOT_IN_FORMS, " " & GetNameText(lName) & " ", vbTextCompare) <> 0 Then
        If g_uOutput.Types(g_aSymbols(lSymbol).DataType).Name = STR_FORM Then
            '--- only controls have it, so a program can have a variable with this name
            Exit Function
        End If
    End If
    pvIsBaseMember = (FindBaseMember(g_eClass, lName) <> 0)
    If Not pvIsBaseMember Then
        lSymbol = FindObjectField(g_eClass)
        If lSymbol <> 0 Then
            If pvFindLibraryType(g_aSymbols(lSymbol).DataType) <> 0 Then
                pvIsBaseMember = FindLibraryMember(pvFindLibraryType(g_aSymbols(lSymbol).DataType), GetNameText(lName), ucsMbrMethod Or ucsMbrGet Or ucsMbrLet Or ucsMbrSet, uMember)
            End If
        End If
    End If
End Function

'--- Left(Text, 1) in a form is the function, because its property Left has no arguments
Private Function pvIsFunctionCall(ByVal lNode As Long, ByVal lCallee As Long) As Boolean
    Dim lSymbol         As Long
    Dim uBuiltin        As UcsBuiltinType

    If g_eClass = ucsTypNone Then
        Exit Function
    ElseIf lNode = lCallee Or g_uTree.Nodes(lCallee).NextNode = 0 Or g_uTree.Nodes(lCallee).Kind <> ucsNodName Then
        Exit Function
    End If
    lSymbol = FindDeclared(g_uTree.Nodes(lCallee).NameId, 0, ucsTypNone)
    If lSymbol = 0 Then
        Exit Function
    ElseIf g_aSymbols(lSymbol).Kind <> ucsSymBuiltin Then
        Exit Function
    End If
    GetBuiltin g_aSymbols(lSymbol).Index, uBuiltin
    lSymbol = FindDeclared(g_uTree.Nodes(lCallee).NameId, 0, g_eClass)
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).Kind = ucsSymProcedure And g_aSymbols(lSymbol).Node <> 0 Then
            If (g_uTree.Nodes(g_aSymbols(lSymbol).Node).Flags And ucsFlgGet) = 0 Then
                Exit Function
            End If
        End If
    Else
        lSymbol = FindBaseMember(g_eClass, g_uTree.Nodes(lCallee).NameId)
    End If
    If lSymbol = 0 Or uBuiltin.ParamCount = 0 Then
        Exit Function
    End If
    If g_aSymbols(lSymbol).Kind = ucsSymProcedure And g_aSymbols(lSymbol).Node <> 0 Then
        If GetSlot(g_uTree.Nodes(g_aSymbols(lSymbol).Node).DataType) < ucsTypObj And g_uTree.Nodes(g_aSymbols(lSymbol).Node).DataType <> ucsTypNone Then
            pvIsFunctionCall = Not pvHasParameters(g_aSymbols(lSymbol).Node, ucsBndValue)
        End If
    End If
End Function

Public Function CanConvert(ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum, ByVal lNode As Long) As Boolean
    Dim eFromSlot       As UcsDataTypeEnum
    Dim eToSlot         As UcsDataTypeEnum

    If GetKind(eFrom) = ucsKndFixedString Then
        eFrom = ucsTypStr
    End If
    If GetKind(eTo) = ucsKndFixedString Then
        eTo = ucsTypStr
    End If
    eFromSlot = GetSlot(eFrom)
    eToSlot = GetSlot(eTo)
    If eFrom = eTo Then
        CanConvert = True
    ElseIf GetKind(eFrom) = ucsKndRecord And GetKind(eTo) = ucsKndRecord Then
        CanConvert = pvIsSameRecord(eFrom, eTo)
    ElseIf eFromSlot = ucsTypRec And eTo = ucsTypVar Then
        CanConvert = (GetKind(eFrom) = ucsKndRecord)
    ElseIf eFrom = ucsTypVar And eToSlot = ucsTypRec Then
        CanConvert = (GetKind(eTo) = ucsKndRecord)
    ElseIf eFromSlot = ucsTypRec Or eToSlot = ucsTypRec Then
        CanConvert = False
    ElseIf eFromSlot = ucsTypVar Or eToSlot = ucsTypVar Then
        CanConvert = pvHasVariant(eFrom) And pvHasVariant(eTo)
    ElseIf eFromSlot = ucsTypObj And eToSlot = ucsTypObj Then
        '--- two classes of the program have nothing in common
        CanConvert = True
        If GetKind(eFrom) = ucsKndClass And GetKind(eTo) = ucsKndClass Then
            CanConvert = (g_uTree.Nodes(lNode).Kind = ucsNodNothing Or IsInterface(eFrom) Or IsInterface(eTo))
        End If
    ElseIf eFromSlot = ucsTypArr And eToSlot = ucsTypArr Then
        CanConvert = (GetElement(eFrom) = GetElement(eTo))
    ElseIf eFromSlot = ucsTypArr Then
        CanConvert = (GetElement(eFrom) = ucsTypByte And eTo = ucsTypStr)
    ElseIf eToSlot = ucsTypArr Then
        CanConvert = (GetElement(eTo) = ucsTypByte And eFrom = ucsTypStr)
    Else
        CanConvert = (eFromSlot <> ucsTypObj And eToSlot <> ucsTypObj)
    End If
End Function

'--- two files can have the same private UDT
Private Function pvIsSameRecord(ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum) As Boolean
    Dim lIdx            As Long
    Dim eField          As UcsDataTypeEnum
    Dim eOther          As UcsDataTypeEnum

    If StrComp(g_uOutput.Types(eFrom).Name, g_uOutput.Types(eTo).Name, vbTextCompare) <> 0 Then
        Exit Function
    ElseIf g_uOutput.Types(eFrom).FieldCount <> g_uOutput.Types(eTo).FieldCount Then
        Exit Function
    End If
    pvIsSameRecord = True
    For lIdx = 1 To g_uOutput.Types(eFrom).FieldCount
        eField = g_uOutput.Types(eFrom).Fields(lIdx).DataType
        eOther = g_uOutput.Types(eTo).Fields(lIdx).DataType
        If eField <> eOther And pvIsSameRecord Then
            pvIsSameRecord = False
            If GetKind(eField) = ucsKndRecord And GetKind(eOther) = ucsKndRecord Then
                pvIsSameRecord = pvIsSameRecord(eField, eOther)
            End If
        End If
    Next
End Function

'--- arrays of UDTs and of fixed-length strings do not fit in a Variant
Private Function pvHasVariant(ByVal eType As UcsDataTypeEnum) As Boolean
    pvHasVariant = True
    If GetSlot(eType) = ucsTypArr Then
        pvHasVariant = (GetSlot(GetElement(eType)) <> ucsTypRec)
    End If
End Function

Public Function HasAddress(ByVal lNode As Long) As Boolean
    HasAddress = (g_uTree.Nodes(lNode).Access >= ucsAccVariable And g_uTree.Nodes(lNode).Access <= ucsAccMember)
End Function

Public Function IsConstantArray(ByVal lNode As Long) As Boolean
    IsConstantArray = (g_uTree.Nodes(lNode).Access = ucsAccConstant Or g_uTree.Nodes(lNode).Access = ucsAccConstantElement)
End Function

'--- fields of other objects are not passed themselves, as in VB6
Public Function IsPassedByRef(ByVal lNode As Long) As Boolean
    IsPassedByRef = (g_uTree.Nodes(lNode).Access >= ucsAccVariable And g_uTree.Nodes(lNode).Access <= ucsAccElement)
    If IsPassedByRef Then
        IsPassedByRef = (GetSinkType(lNode) = 0)
    End If
    If IsPassedByRef And g_lMeSymbol <> 0 Then
        IsPassedByRef = (g_uTree.Nodes(lNode).Symbol <> g_lMeSymbol)
    End If
End Function

'--- the type with the procedures for the events of a WithEvents variable, 0 for anything else
Public Function GetSinkType(ByVal lNode As Long) As UcsDataTypeEnum
    Dim lIndex          As Long

    Select Case g_uTree.Nodes(lNode).Access
    Case ucsAccVariable
        GetSinkType = g_aSymbols(g_uTree.Nodes(lNode).Symbol).SinkType
    Case ucsAccOwnField, ucsAccMember
        lIndex = g_uTree.Nodes(lNode).Index
        GetSinkType = g_uOutput.Types(lIndex \ LNG_TYPE_FACTOR).Fields(lIndex Mod LNG_TYPE_FACTOR).DataType
        If GetKind(GetSinkType) = ucsKndArray Then
            If GetKind(g_uOutput.Types(GetSinkType).ElementType) <> ucsKndSink Then
                GetSinkType = 0
            End If
        ElseIf GetKind(GetSinkType) <> ucsKndSink Then
            GetSinkType = 0
        End If
    Case ucsAccElement
        GetSinkType = GetSinkType(g_uTree.Nodes(lNode).FirstChild)
        If GetSinkType <> 0 Then
            GetSinkType = g_uOutput.Types(GetSinkType).ElementType
        End If
    End Select
End Function

'--- names, members and calls

'--- for RaiseEvent, only an event of the current class can be raised
Public Function BindEvent(ByVal lNode As Long) As Boolean
    Dim lCallee         As Long
    Dim lSymbol         As Long

    lCallee = lNode
    If g_uTree.Nodes(lNode).Kind = ucsNodCall Then
        lCallee = g_uTree.Nodes(lNode).FirstChild
    End If
    If g_uTree.Nodes(lCallee).Kind = ucsNodName And g_eClass <> ucsTypNone Then
        lSymbol = FindDeclared(g_uTree.Nodes(lCallee).NameId, g_lUnit, g_eClass, IsEvent:=True)
    End If
    If lSymbol <> 0 Then
        If Not g_aSymbols(lSymbol).IsEvent Then
            lSymbol = 0
        End If
    End If
    If lSymbol = 0 Then
        ReportError ucsErrNoEvent, lCallee, Param:=GetNodeName(lCallee)
    Else
        NoteName lCallee, lSymbol
        BindEvent = pvBindInvoke(lNode, lCallee, lSymbol, ucsBndCall)
    End If
End Function

'--- the node is the name, or a Call with the name first and the arguments behind it
Private Function pvBindPath(ByVal lNode As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim lCallee         As Long
    Dim lSymbol         As Long

    lCallee = lNode
    If g_uTree.Nodes(lNode).Kind = ucsNodCall Then
        lCallee = g_uTree.Nodes(lNode).FirstChild
    End If
    If pvIsBaseMember(lCallee) And Not pvIsFunctionCall(lNode, lCallee) Then
        '--- as if it was written after Me and a dot
        lSymbol = WrapNode(lCallee, ucsNodMember)
        g_uTree.Nodes(lCallee).NameId = g_uTree.Nodes(lSymbol).NameId
        g_uTree.Nodes(lSymbol).Kind = ucsNodMe
    End If
    Select Case g_uTree.Nodes(lCallee).Kind
    Case ucsNodName
        If pvWrapAppObject(lCallee) Then
            pvBindPath = pvBindPath(lNode, eMode)
            Exit Function
        End If
        lSymbol = pvFindOwnMember(g_uTree.Nodes(lCallee).NameId)
        If lSymbol <> 0 Then
            pvBindPath = pvBindSymbol(lNode, lCallee, lSymbol, eMode)
            Exit Function
        End If
        lSymbol = FindSymbol(g_uTree.Nodes(lCallee).NameId, lCallee)
        If lSymbol <> 0 And eMode = ucsBndValue Then
            If pvIsFunctionCall(lNode, lCallee) And (g_bModuleScope Or FindLocal(g_uTree.Nodes(lCallee).NameId) = 0) Then
                lSymbol = FindDeclared(g_uTree.Nodes(lCallee).NameId, 0, ucsTypNone)
            End If
        End If
        If lSymbol = 0 Then
            '--- reported
        ElseIf g_aSymbols(lSymbol).IsAmbiguous Then
            ReportError ucsErrAmbiguousName, lCallee, Param:=GetNodeName(lCallee)
        Else
            pvBindPath = pvBindSymbol(lNode, lCallee, pvFindTextFunction(lCallee, lSymbol), eMode)
        End If
    Case ucsNodMember
        pvBindPath = pvBindMember(lNode, lCallee, eMode)
    Case ucsNodMe
        If g_lMeSymbol = 0 Then
            ReportError ucsErrOutsideClass, lCallee, Param:="Me"
        Else
            pvBindPath = pvBindSymbol(lNode, lCallee, g_lMeSymbol, eMode)
        End If
    Case ucsNodWithTarget
        If g_lWithSymbol = 0 Then
            ReportError ucsErrOutsideWith, lCallee
        ElseIf g_aSymbols(g_lWithSymbol).DataType = ucsTypNone Then
            g_bFailed = True
        Else
            pvBindPath = pvBindSymbol(lNode, lCallee, g_lWithSymbol, eMode)
        End If
    Case Else
        If BindExpression(lCallee) Then
            pvBindPath = pvFinishPath(lNode, lCallee, eMode)
        End If
    End Select
End Function

'--- in the value of a constant of an enum the names of this enum come first, others can have the same ones
Private Function pvFindOwnMember(ByVal lName As Long) As Long
    Dim lNode           As Long

    If m_lEnum <> 0 Then
        lNode = g_uTree.Nodes(m_lEnum).FirstChild
        Do While lNode <> 0 And pvFindOwnMember = 0
            If g_uTree.Nodes(lNode).NameId = lName Then
                pvFindOwnMember = g_uTree.Nodes(lNode).Symbol
            End If
            lNode = g_uTree.Nodes(lNode).NextNode
        Loop
    End If
End Function

'--- OpenDatabase is DBEngine.OpenDatabase, a library or another project can have objects whose members are used without them
Private Function pvWrapAppObject(ByVal lNode As Long) As Boolean
    Dim lVariable       As Long
    Dim lType           As Long
    Dim uType           As UcsLibraryType
    Dim lBase           As Long

    If g_aUnits(g_lUnit).IsLibrary Or g_uTree.Nodes(lNode).FirstChild <> 0 Then
        Exit Function
    ElseIf Not HasAppObjects() And Not HasGlobalClasses() Then
        Exit Function
    ElseIf FindSymbol(g_uTree.Nodes(lNode).NameId, 0) <> 0 Then
        Exit Function
    End If
    lVariable = FindGlobalObject(g_uTree.Nodes(lNode).NameId)
    If lVariable = 0 Then
        lType = FindAppObject(GetNodeName(lNode), IsMember:=True)
    End If
    If lVariable <> 0 Then
        lBase = WrapNode(lNode, ucsNodMember)
        g_uTree.Nodes(lNode).NameId = g_uTree.Nodes(lBase).NameId
        g_uTree.Nodes(lBase).NameId = g_aSymbols(lVariable).NameId
        pvWrapAppObject = True
    ElseIf lType <> 0 Then
        GetLibraryType lType, uType
        lBase = WrapNode(lNode, ucsNodMember)
        g_uTree.Nodes(lNode).NameId = g_uTree.Nodes(lBase).NameId
        '--- with its library, because the program can have a class with the same name
        g_uTree.Nodes(lBase).NameId = InternName(uType.Name)
        pvWrapAppObject = True
    End If
End Function

'--- Left$ is the function of VB6 when what the program calls Left is not a String
Private Function pvFindTextFunction(ByVal lNode As Long, ByVal lSymbol As Long) As Long
    Dim eType           As UcsDataTypeEnum
    Dim lFound          As Long

    pvFindTextFunction = lSymbol
    If g_uTree.Tokens(g_uTree.Nodes(lNode).Token).DataType <> ucsTypStr Then
        Exit Function
    End If
    Select Case g_aSymbols(lSymbol).Kind
    Case ucsSymLocal, ucsSymGlobal, ucsSymField
        eType = g_aSymbols(lSymbol).DataType
    Case ucsSymProcedure
        eType = g_uTree.Nodes(g_aSymbols(lSymbol).Node).DataType
    Case Else
        Exit Function
    End Select
    If eType <> ucsTypStr Then
        lFound = FindDeclared(g_uTree.Nodes(lNode).NameId, 0, ucsTypNone)
        If lFound <> 0 Then
            If g_aSymbols(lFound).Kind = ucsSymBuiltin Then
                pvFindTextFunction = lFound
            End If
        End If
    End If
End Function

Private Function pvBindSymbol(ByVal lNode As Long, ByVal lCallee As Long, ByVal lSymbol As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim eBuiltin        As UcsBuiltinEnum
    Dim sPrefix         As String

    NoteName lCallee, lSymbol
    If lSymbol = g_lProcSymbol And g_lResultSymbol <> 0 And eMode <> ucsBndCall And (lNode = lCallee Or eMode = ucsBndLet Or (g_uTree.Nodes(lNode).Flags And ucsFlgBang) <> 0) Then
        lSymbol = g_lResultSymbol
    End If
    Select Case g_aSymbols(lSymbol).Kind
    Case ucsSymLocal, ucsSymGlobal, ucsSymField
        If g_aSymbols(lSymbol).DataType = ucsTypNone Then
            g_bFailed = True
            Exit Function
        End If
        g_uTree.Nodes(lCallee).Symbol = lSymbol
        g_uTree.Nodes(lCallee).DataType = g_aSymbols(lSymbol).DataType
        g_uTree.Nodes(lCallee).Access = ucsAccVariable
        If g_aSymbols(lSymbol).Kind = ucsSymField Then
            g_uTree.Nodes(lCallee).Access = ucsAccOwnField
            g_uTree.Nodes(lCallee).Index = g_aSymbols(lSymbol).Owner * LNG_TYPE_FACTOR + g_aSymbols(lSymbol).Index
        End If
        If g_aSymbols(lSymbol).IsNew Then
            g_uTree.Nodes(lCallee).Flags = g_uTree.Nodes(lCallee).Flags Or ucsFlgNew
        End If
        If (lSymbol = g_lMeSymbol Or lSymbol = g_lWithSymbol) And lNode = lCallee And eMode = ucsBndSet Then
            ReportError ucsErrReadOnly, lCallee, Param:=GetNodeName(lCallee)
        Else
            pvBindSymbol = pvFinishPath(lNode, lCallee, eMode)
        End If
    Case ucsSymConstant
        If lNode = lCallee And eMode >= ucsBndLet Then
            ReportError ucsErrNotVariable, lCallee, Param:=GetNodeName(lCallee)
        ElseIf EvaluateConstant(lSymbol) Then
            g_uTree.Nodes(lCallee).DataType = g_aSymbols(lSymbol).DataType
            If GetSlot(g_aSymbols(lSymbol).DataType) = ucsTypArr Then
                g_uTree.Nodes(lCallee).Access = ucsAccConstant
                g_uTree.Nodes(lCallee).Symbol = lSymbol
            Else
                g_uTree.Nodes(lCallee).Value = g_aSymbols(lSymbol).Value
                g_uTree.Nodes(lCallee).Flags = ucsFlgConstant
            End If
            pvBindSymbol = pvFinishPath(lNode, lCallee, eMode)
        End If
    Case ucsSymProcedure
        If g_aSymbols(lSymbol).IsEvent Then
            ReportError ucsErrNotProcedure, lCallee, Param:=GetNodeName(lCallee)
        Else
            pvBindSymbol = pvBindInvoke(lNode, lCallee, lSymbol, eMode)
        End If
    Case ucsSymBuiltin
        If eMode >= ucsBndLet Then
            '--- the Mid statement, or a new date or time of the computer
            eBuiltin = FindBuiltin("Let:" & GetNodeName(lCallee))
            If lNode = lCallee And eBuiltin <> ucsBltLetDate And eBuiltin <> ucsBltLetTime Then
                eBuiltin = ucsBltNone
            End If
        Else
            eBuiltin = g_aSymbols(lSymbol).Index
        End If
        If eMode = ucsBndLet And eBuiltin = ucsBltNone And lNode <> lCallee And g_uTree.Tokens(g_uTree.Nodes(lCallee).Token).DataType <> ucsTypStr Then
            '--- Environ("PATH") = sText gives the text to the default member of the result, which is no object
            If pvBindBuiltin(lNode, lCallee, g_aSymbols(lSymbol).Index, ucsBndValue) Then
                ReportWarning ucsWrnFails, lNode, Param:=GetErrorText(ucsErrObjectRequired)
                If g_uTree.Nodes(lNode).DataType <> ucsTypVar Then
                    pvWrapVariant lNode
                End If
                pvBindSymbol = pvBindDefault(lNode, eMode)
            End If
            Exit Function
        End If
        pvBindSymbol = pvBindBuiltin(lNode, lCallee, eBuiltin, eMode)
    Case ucsSymModule
        '--- Err alone is its number
        If eMode >= ucsBndLet Then
            sPrefix = "Let:"
        End If
        eBuiltin = FindBuiltin(sPrefix & GetNodeName(lCallee) & ".Number")
        pvBindSymbol = pvBindBuiltin(lNode, lCallee, eBuiltin, eMode)
    Case ucsSymConversion
        pvBindSymbol = pvBindConversion(lNode, lCallee, lSymbol, eMode)
    Case Else
        If lNode = lCallee And eMode = ucsBndValue And pvIsApp(lCallee, lSymbol) Then
            pvReplaceErr lNode
            If g_uTree.Nodes(lNode).Kind = ucsNodNew Then
                pvBindSymbol = BindExpression(lNode)
                Exit Function
            End If
        End If
        ReportError ucsErrNotVariable, lCallee, Param:=GetNodeName(lCallee)
    End Select
End Function

Private Function pvBindConversion(ByVal lNode As Long, ByVal lCallee As Long, ByVal lSymbol As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim lArg            As Long

    If lNode <> lCallee Then
        lArg = g_uTree.Nodes(lCallee).NextNode
    End If
    If eMode >= ucsBndLet Then
        ReportError ucsErrNotVariable, lCallee, Param:=GetNodeName(lCallee)
    ElseIf lArg = 0 Then
        ReportError ucsErrArgumentCount, lCallee, Param:=GetNodeName(lCallee)
    ElseIf g_uTree.Nodes(lArg).NextNode <> 0 Then
        ReportError ucsErrArgumentCount, lCallee, Param:=GetNodeName(lCallee)
    ElseIf pvBindConverted(lArg, g_aSymbols(lSymbol).DataType) Then
        g_uTree.Nodes(lNode).Access = ucsAccConversion
        g_uTree.Nodes(lNode).DataType = g_aSymbols(lSymbol).DataType
        pvBindConversion = CheckConversion(lArg, g_aSymbols(lSymbol).DataType)
    End If
End Function

'--- CVar keeps an object, all others take its value
Private Function pvBindConverted(ByVal lArg As Long, ByVal eType As UcsDataTypeEnum) As Boolean
    If eType = ucsTypVar Then
        pvBindConverted = BindExpression(lArg)
    Else
        pvBindConverted = BindValue(lArg)
    End If
End Function

'--- a value is known. Without a Call it is all there is, otherwise the arguments are its indexes
Private Function pvFinishPath(ByVal lNode As Long, ByVal lCallee As Long, ByVal eMode As UcsBindEnum) As Boolean
    If lNode <> lCallee Then
        pvFinishPath = pvBindIndex(lNode, lCallee, eMode)
    ElseIf eMode = ucsBndLet And GetSlot(g_uTree.Nodes(lNode).DataType) = ucsTypObj Then
        pvFinishPath = pvBindDefault(lNode, eMode)
    ElseIf eMode = ucsBndCall Then
        If g_uTree.Nodes(lNode).Access <= ucsAccConstantElement Then
            ReportError ucsErrNotProcedure, lNode, Param:=GetNodeName(lNode)
        Else
            pvFinishPath = True
        End If
    ElseIf eMode >= ucsBndLet And g_uTree.Nodes(lNode).Access = ucsAccNone Then
        ReportError ucsErrNotVariable, lNode, Param:=GetNodeName(lNode)
    Else
        pvFinishPath = True
    End If
End Function

Private Function pvBindIndex(ByVal lNode As Long, ByVal lCallee As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim eType           As UcsDataTypeEnum
    Dim lArg            As Long
    Dim lCount          As Long
    Dim lSymbol         As Long

    eType = g_uTree.Nodes(lCallee).DataType
    lArg = g_uTree.Nodes(lCallee).NextNode
    '--- from here on the key is an ordinary argument
    g_uTree.Nodes(lNode).Flags = g_uTree.Nodes(lNode).Flags And Not ucsFlgBang
    If lArg = 0 And eMode <> ucsBndCall And GetSlot(eType) = ucsTypObj Then
        '--- empty parentheses do nothing
        UnwrapNode lNode
        pvBindIndex = pvFinishPath(lNode, lNode, eMode)
        Exit Function
    ElseIf eMode = ucsBndCall And (lArg = 0 Or (GetSlot(eType) <> ucsTypObj And eType <> ucsTypVar)) Then
        ReportError IIf(GetSlot(eType) = ucsTypArr, ucsErrNotProcedure, IIf(eType = ucsTypVar, ucsErrNotProcedure, ucsErrNotArray)), lCallee, Param:=GetNodeName(lCallee)
        Exit Function
    End If
    Select Case GetSlot(eType)
    Case ucsTypArr
        If lArg = 0 Then
            '--- empty parentheses stand for the whole array
            UnwrapNode lNode
            pvBindIndex = True
            Exit Function
        End If
        pvBindIndex = True
        Do While lArg <> 0
            If Not BindValue(lArg) Then
                pvBindIndex = False
            ElseIf Not CheckConversion(lArg, ucsTypLong) Then
                pvBindIndex = False
            End If
            lCount = lCount + 1
            lArg = g_uTree.Nodes(lArg).NextNode
        Loop
        If g_uOutput.Types(eType).DimCount > 0 And g_uOutput.Types(eType).DimCount <> lCount Then
            ReportError ucsErrArgumentCount, lCallee, Param:=GetNodeName(lCallee)
            pvBindIndex = False
        End If
        g_uTree.Nodes(lNode).Access = ucsAccElement
        g_uTree.Nodes(lNode).Index = lCount
        g_uTree.Nodes(lNode).DataType = GetElement(eType)
        g_uTree.Nodes(lNode).NameId = g_uTree.Nodes(lCallee).NameId
        g_uTree.Nodes(lNode).Flags = g_uTree.Nodes(lNode).Flags Or (g_uTree.Nodes(lCallee).Flags And ucsFlgNew)
        If g_uTree.Nodes(lCallee).Access = ucsAccConstant Then
            g_uTree.Nodes(lNode).Access = ucsAccConstantElement
            If eMode >= ucsBndLet Then
                ReportError ucsErrReadOnly, lCallee, Param:=GetNodeName(lCallee)
                pvBindIndex = False
            End If
        End If
        If pvBindIndex And eMode = ucsBndLet And GetSlot(GetElement(eType)) = ucsTypObj Then
            pvBindIndex = pvBindDefault(lNode, eMode)
        End If
    Case ucsTypVar
        If lArg = 0 Then
            UnwrapNode lNode
            pvBindIndex = True
        Else
            pvBindIndex = pvBindLate(lNode, lCallee, ucsAccLateIndex)
        End If
    Case ucsTypObj
        If GetKind(eType) = ucsKndClass Then
            lSymbol = pvFindDefault(lCallee)
            If lSymbol = 0 And FindObjectField(eType) <> 0 Then
                pvWrapObject lCallee
                pvBindIndex = pvBindIndex(lNode, lCallee, eMode)
            ElseIf lSymbol = 0 Then
                ReportWarning ucsWrnFails, lCallee, Param:=GetErrorText(ucsErrNoMember)
                pvBindIndex = pvBindLate(lNode, lCallee, ucsAccLateIndex)
            Else
                lCallee = pvWrapDefault(lCallee, lSymbol)
                pvBindIndex = pvBindClassMember(lNode, g_uTree.Nodes(lNode).FirstChild, lSymbol, eMode)
            End If
        ElseIf pvFindLibraryType(eType) <> 0 Then
            pvBindIndex = pvBindLibraryMember(lNode, lCallee, pvFindLibraryType(eType), vbNullString, eMode)
        Else
            pvBindIndex = pvBindLate(lNode, lCallee, ucsAccLateIndex)
        End If
    Case Else
        ReportError ucsErrNotArray, lCallee, Param:=GetNodeName(lCallee)
    End Select
End Function

'--- the default member can be in the class that VB_Base names, the node becomes the object with it
Private Function pvFindDefault(ByVal lNode As Long) As Long
    Dim eType           As UcsDataTypeEnum

    eType = g_uTree.Nodes(lNode).DataType
    pvFindDefault = FindDefaultMember(eType)
    Do While pvFindDefault = 0 And FindBaseField(eType) <> 0
        eType = g_aSymbols(FindBaseField(eType)).DataType
        pvFindDefault = FindDefaultMember(eType)
    Loop
    If pvFindDefault <> 0 Then
        Do While g_uTree.Nodes(lNode).DataType <> eType
            pvWrapBase lNode
        Loop
    End If
End Function

'--- not for a list of objects, such as the controls of a form
Private Function pvIsValueDefault(ByVal lSymbol As Long) As Boolean
    Dim lNode           As Long
    Dim lNext           As Long

    If lSymbol <> 0 Then
        pvIsValueDefault = True
        lNode = g_aSymbols(lSymbol).Node
        If lNode <> 0 And g_aSymbols(lSymbol).Kind = ucsSymProcedure Then
            If GetKind(g_uTree.Nodes(lNode).DataType) = ucsKndClass Then
                lNext = FindDefaultMember(g_uTree.Nodes(lNode).DataType)
                If lNext <> 0 Then
                    lNode = g_uTree.Nodes(g_aSymbols(lNext).Node).FirstChild
                    pvIsValueDefault = (g_uTree.Nodes(lNode).Kind <> ucsNodParameter)
                Else
                    pvIsValueDefault = False
                End If
            End If
        End If
    End If
End Function

'--- the node becomes the default member of what it was
Private Function pvWrapDefault(ByVal lNode As Long, ByVal lSymbol As Long) As Long
    pvWrapDefault = WrapNode(lNode, ucsNodMember)
    g_uTree.Nodes(lNode).NameId = g_aSymbols(lSymbol).NameId
End Function

Private Function pvIsSubroutine(ByVal lSymbol As Long) As Boolean
    If g_aSymbols(lSymbol).Kind = ucsSymProcedure And g_aSymbols(lSymbol).Node <> 0 Then
        pvIsSubroutine = (g_uTree.Nodes(g_aSymbols(lSymbol).Node).DataType = ucsTypNone And g_uTree.Nodes(g_aSymbols(lSymbol).Node).TypeNode = 0)
    End If
End Function

Private Function pvBindDefault(ByVal lNode As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim eType           As UcsDataTypeEnum
    Dim lSymbol         As Long

    eType = g_uTree.Nodes(lNode).DataType
    If g_uTree.Nodes(lNode).Kind = ucsNodNothing Then
        ReportError ucsErrWrongType, lNode, Param:=GetTypeText(ucsTypVar)
    ElseIf GetKind(eType) = ucsKndClass Then
        lSymbol = pvFindDefault(lNode)
        If lSymbol = 0 And FindObjectField(eType) <> 0 Then
            pvWrapObject lNode
            pvBindDefault = pvBindDefault(lNode, eMode)
        ElseIf Not pvIsValueDefault(lSymbol) And IsEvaluating() Then
            '--- the debugger shows the object
            ReportError ucsErrWrongType, lNode, Param:=GetTypeText(ucsTypVar)
        ElseIf Not pvIsValueDefault(lSymbol) Then
            '--- VB6 finds this only at run time
            ReportWarning ucsWrnNoDefault, lNode, Param:=FormatTypeName(g_uOutput.Types, eType)
            pvBindDefault = pvBindLate(lNode, WrapNode(lNode, ucsNodCall), ucsAccLateIndex)
        ElseIf eMode = ucsBndValue And pvIsSubroutine(lSymbol) Then
            '--- it is called and the value is Empty
            pvBindDefault = pvBindLate(lNode, WrapNode(lNode, ucsNodCall), ucsAccLateIndex)
        Else
            pvWrapDefault lNode, lSymbol
            pvBindDefault = pvBindClassMember(lNode, lNode, lSymbol, eMode)
        End If
    ElseIf pvFindLibraryType(eType) <> 0 Then
        pvBindDefault = pvBindLibraryMember(lNode, WrapNode(lNode, ucsNodCall), pvFindLibraryType(eType), vbNullString, eMode)
    Else
        pvBindDefault = pvBindLate(lNode, WrapNode(lNode, ucsNodCall), ucsAccLateIndex)
    End If
End Function

'--- Nothing without Set is for the default property in VB6, and an error when the program runs
Public Function IsObjectVariable(ByVal lNode As Long) As Boolean
    Dim lSymbol         As Long

    If g_uTree.Nodes(lNode).Kind = ucsNodName Then
        lSymbol = FindSymbol(g_uTree.Nodes(lNode).NameId, 0)
        If lSymbol <> 0 Then
            Select Case g_aSymbols(lSymbol).Kind
            Case ucsSymGlobal, ucsSymLocal, ucsSymField
                IsObjectVariable = (GetKind(g_aSymbols(lSymbol).DataType) = ucsKndExternal)
            End Select
        End If
    End If
End Function

'--- Image1 without Set is its picture when a property takes a picture
Public Function BindAssignedObject(ByVal lExpr As Long, ByVal eTarget As UcsDataTypeEnum) As Boolean
    BindAssignedObject = BindExpression(lExpr)
    If BindAssignedObject And g_uTree.Nodes(lExpr).Kind <> ucsNodNothing Then
        If pvFindLibraryType(eTarget) <> 0 Then
            If GetKind(g_uTree.Nodes(lExpr).DataType) = ucsKndClass Then
                If pvIsValueDefault(pvFindDefault(lExpr)) Then
                    BindAssignedObject = pvBindDefault(lExpr, ucsBndValue)
                End If
            End If
        End If
    End If
End Function

'--- Set of a picture to a control is for its default property, a variable of its type cannot have a picture
Public Function BindPictureTarget(ByVal lTarget As Long, ByVal lExpr As Long) As Boolean
    Dim lSymbol         As Long
    Dim eType           As UcsDataTypeEnum

    BindPictureTarget = True
    If GetKind(g_uTree.Nodes(lTarget).DataType) = ucsKndClass Then
        lSymbol = FindDefaultMember(g_uTree.Nodes(lTarget).DataType)
    End If
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).SetNode <> 0 And g_aSymbols(lSymbol).Node <> 0 Then
            eType = g_uTree.Nodes(g_aSymbols(lSymbol).Node).DataType
            If GetKind(eType) = ucsKndExternal And (g_uTree.Nodes(lExpr).DataType = eType Or pvIsPictureCall(lExpr)) Then
                BindPictureTarget = pvBindDefault(lTarget, ucsBndSet)
            End If
        End If
    End If
End Function

'--- a control with a picture is this picture where one is needed, as in PaintPicture Image1, 0, 0
Public Function BindPictureValue(ByVal lExpr As Long, ByVal eTarget As UcsDataTypeEnum) As Boolean
    Dim lSymbol         As Long

    BindPictureValue = True
    If GetKind(eTarget) = ucsKndExternal And GetKind(g_uTree.Nodes(lExpr).DataType) = ucsKndClass Then
        lSymbol = FindDefaultMember(g_uTree.Nodes(lExpr).DataType)
        If lSymbol <> 0 And IsPictureType(eTarget) Then
            If g_aSymbols(lSymbol).Node <> 0 Then
                If IsPictureType(g_uTree.Nodes(g_aSymbols(lSymbol).Node).DataType) Then
                    BindPictureValue = pvBindDefault(lExpr, ucsBndValue)
                End If
            End If
        End If
    End If
End Function

Public Function IsPictureType(ByVal eType As UcsDataTypeEnum) As Boolean
    If GetKind(eType) = ucsKndExternal Then
        IsPictureType = (InStr("|stdole.StdPicture|stdole.Picture|stdole.IPicture|", "|" & FormatTypeName(g_uOutput.Types, eType) & "|") <> 0)
    End If
End Function

Private Function pvIsPictureCall(ByVal lNode As Long) As Boolean
    If g_uTree.Nodes(lNode).Access = ucsAccBuiltin Then
        pvIsPictureCall = (InStr("|LoadPicture|LoadResPicture|", "|" & GetBuiltinName(g_uTree.Nodes(lNode).Index) & "|") <> 0)
    End If
End Function

'--- a member that is found when the program runs
'--- IsKnown is for a member that was found in a type, any other one can be a function
Private Function pvBindLate(ByVal lNode As Long, ByVal lCallee As Long, ByVal eAccess As UcsAccessEnum, Optional ByVal IsKnown As Boolean) As Boolean
    Dim lArg            As Long
    Dim lValue          As Long
    Dim bNamed          As Boolean

    If eAccess = ucsAccLate And lNode <> lCallee And (g_uTree.Nodes(lNode).Flags And ucsFlgBang) <> 0 Then
        '--- the key after ! is for the result
        g_uTree.Nodes(lNode).Flags = g_uTree.Nodes(lNode).Flags And Not ucsFlgBang
        If pvBindLate(lCallee, WrapNode(lCallee, ucsNodCall), eAccess, IsKnown:=IsKnown) Then
            pvBindLate = pvBindLate(lNode, lCallee, ucsAccLateIndex)
        End If
        Exit Function
    End If
    g_bHasCalls = True
    If eAccess = ucsAccLate And Not IsKnown Then
        If Not pvCheckOnlyReads(lCallee, False) Then
            Exit Function
        End If
    End If
    pvBindLate = True
    If lNode = lCallee Then
        lCallee = WrapNode(lNode, ucsNodCall)
    End If
    lArg = g_uTree.Nodes(lCallee).NextNode
    Do While lArg <> 0
        lValue = lArg
        If g_uTree.Nodes(lArg).Kind = ucsNodByVal Then
            g_uTree.Nodes(lArg).Kind = ucsNodParen
        ElseIf g_uTree.Nodes(lArg).Kind = ucsNodNamedArgument Then
            lValue = g_uTree.Nodes(lArg).FirstChild
            bNamed = True
        ElseIf bNamed Then
            ReportError ucsErrExpected, lArg, Param:="named argument"
            pvBindLate = False
        End If
        If g_uTree.Nodes(lValue).Kind <> ucsNodOmitted Then
            If Not BindExpression(lValue) Then
                pvBindLate = False
            ElseIf Not CheckConversion(lValue, ucsTypVar) Then
                pvBindLate = False
            End If
        End If
        lArg = g_uTree.Nodes(lArg).NextNode
    Loop
    NoteCollectionMember lCallee
    g_uTree.Nodes(lNode).Access = eAccess
    g_uTree.Nodes(lNode).DataType = ucsTypVar
    g_uTree.Nodes(lNode).NameId = g_uTree.Nodes(lCallee).NameId
    g_uTree.Nodes(lNode).Index = ucsTypVar
End Function

'--- the number of a type from a type library, 0 for any other
Private Function pvFindLibraryType(ByVal eType As UcsDataTypeEnum) As Long
    If GetKind(eType) = ucsKndExternal Then
        pvFindLibraryType = FindTypeByName(g_uOutput.Types(eType).Name)
    End If
End Function

'--- like a late call, but the member is checked and the type of the result is known. An empty name is for the
'--- default member
Private Function pvBindLibraryMember(ByVal lNode As Long, ByVal lCallee As Long, ByVal lType As Long, sName As String, ByVal eMode As UcsBindEnum) As Boolean
    Dim eAccess         As UcsAccessEnum
    Dim eChosen         As UcsBindEnum
    Dim bFound          As Boolean
    Dim uMember         As UcsLibraryMember
    Dim uType           As UcsLibraryType
    Dim bInner          As Boolean

    eAccess = IIf(LenB(sName) = 0, ucsAccLateIndex, ucsAccLate)
    eChosen = eMode
    If eMode = ucsBndSet Then
        bFound = FindLibraryMember(lType, sName, ucsMbrSet, uMember)
    End If
    If eMode >= ucsBndLet And Not bFound Then
        bFound = FindLibraryMember(lType, sName, ucsMbrLet, uMember)
    End If
    If Not bFound Then
        If eMode >= ucsBndLet Then
            eChosen = ucsBndValue
        End If
        bFound = FindLibraryMember(lType, sName, ucsMbrMethod Or ucsMbrGet, uMember)
    End If
    If Not bFound Then
        GetLibraryType lType, uType
        If uType.IsOpen Then
            pvBindLibraryMember = pvBindLate(lNode, lCallee, eAccess)
        Else
            ReportError ucsErrNoField, lCallee, Param:=IIf(LenB(sName) = 0, "Item", sName)
        End If
        Exit Function
    End If
    NoteLibraryMember lCallee, lType, uMember
    bInner = (uMember.ParamCount = 0 And Not uMember.HasParamArray) Or (g_uTree.Nodes(lNode).Flags And ucsFlgBang) <> 0
    If lNode <> lCallee And eChosen < ucsBndLet And bInner And (uMember.DataType = ucsTypObj Or uMember.DataType = ucsTypVar) Then
        If g_uTree.Nodes(lCallee).NextNode <> 0 Then
            '--- the arguments are the indexes of the result
            If pvFinishLibraryMember(lCallee, WrapNode(lCallee, ucsNodCall), eAccess, uMember, ucsBndValue) Then
                pvBindLibraryMember = pvBindIndex(lNode, lCallee, eMode)
            End If
            Exit Function
        End If
    End If
    pvBindLibraryMember = pvFinishLibraryMember(lNode, lCallee, eAccess, uMember, eChosen)
    If eChosen = ucsBndLet And Not uMember.IsDirect Then
        '--- see mdEmitter.EmitAssign
        g_uTree.Nodes(lNode).Index = uMember.ValueType
    End If
    If pvBindLibraryMember And eMode >= ucsBndLet And eChosen = ucsBndValue Then
        If eMode = ucsBndLet And GetSlot(g_uTree.Nodes(lNode).DataType) = ucsTypObj Then
            pvBindLibraryMember = pvBindDefault(lNode, eMode)
        Else
            ReportError ucsErrReadOnly, lNode, Param:=uMember.Name
            pvBindLibraryMember = False
        End If
    End If
End Function

Private Function pvFinishLibraryMember(ByVal lNode As Long, ByVal lCallee As Long, ByVal eAccess As UcsAccessEnum, uMember As UcsLibraryMember, ByVal eMode As UcsBindEnum) As Boolean
    Dim lArg            As Long
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim bNamed          As Boolean

    If uMember.IsDirect Then
        pvFinishLibraryMember = pvFinishDirectMember(lNode, lCallee, eAccess, uMember, eMode)
        Exit Function
    ElseIf Not pvBindLate(lNode, lCallee, eAccess, IsKnown:=True) Then
        Exit Function
    End If
    pvFinishLibraryMember = pvCheckOnlyReads(lCallee, (uMember.Kind And ucsMbrGet) <> 0 Or GetCollectionMember(ucsMbrGet & "," & uMember.ParamCount & "," & uMember.Name, lCount) <> ucsColNone)
    lCount = 0
    lArg = g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode
    Do While lArg <> 0
        lIdx = lCount
        If g_uTree.Nodes(lArg).Kind = ucsNodNamedArgument Then
            bNamed = True
            For lIdx = 0 To uMember.ParamCount - 1
                If StrComp(uMember.ParamNames(lIdx), GetNodeName(lArg), vbTextCompare) = 0 Then
                    Exit For
                End If
            Next
            If lIdx = uMember.ParamCount Then
                ReportError ucsErrNoSuchArgument, lArg, Param:=GetNodeName(lArg)
                pvFinishLibraryMember = False
            End If
        ElseIf g_uTree.Nodes(lArg).Kind <> ucsNodOmitted And lIdx < uMember.ParamCount And Not uMember.HasParamArray Then
            If Not uMember.ParamIsByRef(lIdx) And HasAddress(lArg) And GetSlot(g_uTree.Nodes(lArg).DataType) <> ucsTypObj Then
                '--- the value is enough, so it can have another type
                pvWrapValue lArg
            End If
            If g_uTree.Nodes(lArg).DataType = ucsTypVar And uMember.ParamTypes(lIdx) <> ucsTypVar And Not uMember.ParamIsByRef(lIdx) Then
                WrapNode lArg, ucsNodParen
                g_uTree.Nodes(lArg).DataType = uMember.ParamTypes(lIdx)
            End If
        End If
        lCount = lCount + 1
        lArg = g_uTree.Nodes(lArg).NextNode
    Loop
    If (lCount > uMember.ParamCount And Not uMember.HasParamArray) Or (lCount < uMember.RequiredCount And Not bNamed) Then
        ReportError ucsErrArgumentCount, lNode, Param:=uMember.Name
        pvFinishLibraryMember = False
    End If
    If eMode = ucsBndValue Then
        If uMember.DataType = ucsTypNone Then
            ReportError ucsErrNoValue, lNode, Param:=uMember.Name
            pvFinishLibraryMember = False
        ElseIf LenB(uMember.TypeName) <> 0 Then
            g_uTree.Nodes(lNode).DataType = GetExternalType(uMember.TypeName)
        Else
            g_uTree.Nodes(lNode).DataType = uMember.DataType
        End If
    End If
End Function

'--- a call like that of a Declare, with the object before the arguments
Private Function pvFinishDirectMember(ByVal lNode As Long, ByVal lCallee As Long, ByVal eAccess As UcsAccessEnum, uMember As UcsLibraryMember, ByVal eMode As UcsBindEnum) As Boolean
    Dim lMethod         As Long
    Dim lBase           As Long

    If lNode = lCallee Then
        lCallee = WrapNode(lNode, ucsNodCall)
    End If
    lBase = lCallee
    If eAccess = ucsAccLateIndex Then
        '--- the default member of the object
        lBase = WrapNode(lCallee, ucsNodMember)
    Else
        lBase = g_uTree.Nodes(lCallee).FirstChild
    End If
    lMethod = GetLibraryMethod(g_uTree.Nodes(lBase).DataType, uMember)
    If Not pvCheckOnlyReads(lCallee, (uMember.Kind And ucsMbrGet) <> 0) Then
        Exit Function
    ElseIf lMethod = 0 Then
        ReportError ucsErrNotSupported, lCallee, Param:=uMember.Name
        Exit Function
    End If
    g_uTree.Nodes(lCallee).Kind = ucsNodName
    g_uTree.Nodes(lCallee).NameId = InternName(uMember.Name)
    g_uTree.Nodes(lCallee).FirstChild = 0
    pvFinishDirectMember = pvBindArguments(lCallee, g_uTree.Nodes(g_uTree.Nodes(lMethod).FirstChild).NextNode, eMode >= ucsBndLet, True)
    g_uTree.Nodes(lBase).NextNode = g_uTree.Nodes(lCallee).NextNode
    g_uTree.Nodes(lCallee).NextNode = lBase
    g_uTree.Nodes(lNode).NameId = g_uTree.Nodes(lCallee).NameId
    g_uTree.Nodes(lNode).Symbol = lMethod
    g_uTree.Nodes(lNode).DataType = g_uTree.Nodes(lMethod).DataType
    g_uTree.Nodes(lNode).Access = ucsAccProcedure
    g_uTree.Nodes(lNode).Index = g_uTree.Nodes(lMethod).Index
    If eMode >= ucsBndLet Then
        g_uTree.Nodes(lNode).DataType = g_uTree.Nodes(GetValueParameter(lMethod)).DataType
    ElseIf eMode = ucsBndValue And uMember.DataType = ucsTypNone Then
        ReportError ucsErrNoValue, lNode, Param:=uMember.Name
        pvFinishDirectMember = False
    End If
End Function

Private Sub pvWrapValue(ByVal lNode As Long)
    Dim eType           As UcsDataTypeEnum

    eType = g_uTree.Nodes(lNode).DataType
    WrapNode lNode, ucsNodParen
    g_uTree.Nodes(lNode).DataType = eType
End Sub

Private Function pvBindMember(ByVal lNode As Long, ByVal lCallee As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim lBase           As Long
    Dim lName           As Long
    Dim lLibrary        As Long
    Dim eType           As UcsDataTypeEnum
    Dim lSymbol         As Long
    Dim lUnit           As Long

    lBase = g_uTree.Nodes(lCallee).FirstChild
    lName = g_uTree.Nodes(lCallee).NameId
    If g_uTree.Nodes(lBase).Kind = ucsNodWithTarget And g_lWithName <> 0 Then
        '--- With Err or With App
        g_uTree.Nodes(lBase).Kind = ucsNodName
        g_uTree.Nodes(lBase).NameId = g_lWithName
    End If
    If g_eQuery = ucsQryNames And lName = g_lQueryName Then
        pvListMembers lBase
        Exit Function
    End If
    If g_uTree.Nodes(lBase).Kind = ucsNodMember And g_uTree.Nodes(g_uTree.Nodes(lBase).FirstChild).Kind = ucsNodName Then
        If pvIsRuntimeObject(g_uTree.Nodes(lBase).FirstChild, g_uTree.Nodes(lBase).NameId) Then
            '--- VBA.Err or VB.App
            g_uTree.Nodes(lBase).Kind = ucsNodName
            g_uTree.Nodes(lBase).FirstChild = 0
        ElseIf pvIsRuntimeModule(g_uTree.Nodes(lBase).FirstChild, GetNodeName(lBase)) Then
            pvBindMember = pvBindQualified(lNode, lCallee, g_uTree.Nodes(lBase).FirstChild, eMode)
            Exit Function
        End If
        If g_uTree.Nodes(lBase).FirstChild <> 0 Then
            lSymbol = pvFindUnitEnum(g_uTree.Nodes(lBase).FirstChild, g_uTree.Nodes(lBase).NameId, lName)
            If lSymbol <> 0 Then
                '--- the name alone is enough from here on
                g_uTree.Nodes(lCallee).Kind = ucsNodName
                g_uTree.Nodes(lCallee).FirstChild = 0
                pvBindMember = pvBindSymbol(lNode, lCallee, lSymbol, eMode)
                Exit Function
            End If
            lLibrary = FindTypeLibrary(GetNodeName(g_uTree.Nodes(lBase).FirstChild))
        End If
        If lLibrary <> 0 Then
            If pvIsLibraryValue(lBase) Then
                '--- DAO.Workspaces.Count, the property of an object that needs no variable comes first
                lLibrary = 0
            ElseIf pvIsOnlyLibrary(g_uTree.Nodes(lBase).FirstChild, g_uTree.Nodes(lBase).NameId) Then
                pvBindMember = pvBindLibraryName(lNode, lCallee, lLibrary, GetNodeName(lBase), eMode)
                Exit Function
            End If
        End If
    End If
    If g_uTree.Nodes(lBase).Kind = ucsNodName Then
        If pvIsEnumMember(lBase, lName) Then
            pvBindMember = pvBindQualified(lNode, lCallee, lBase, eMode)
            Exit Function
        End If
    End If
    If g_uTree.Nodes(lBase).Kind = ucsNodName And Not pvIsBaseMember(lBase) Then
        lSymbol = FindSymbol(g_uTree.Nodes(lBase).NameId, 0)
        If lSymbol <> 0 Then
            If g_aSymbols(lSymbol).Kind = ucsSymProcedure And g_aSymbols(lSymbol).Owner = ucsTypNone Then
                If FindUnit(g_uTree.Nodes(lBase).NameId) <> 0 Then
                    '--- a file can have a procedure with its own name
                    lUnit = g_aSymbols(FindUnit(g_uTree.Nodes(lBase).NameId)).Index
                    If FindUnitName(lName, lUnit) <> 0 Then
                        pvBindMember = pvBindUnitMember(lNode, lCallee, lUnit, eMode)
                        Exit Function
                    End If
                End If
            End If
        End If
        If lSymbol = 0 Then
            If Not pvWrapAppObject(lBase) Then
                pvBindMember = pvBindQualified(lNode, lCallee, lBase, eMode)
                Exit Function
            End If
        ElseIf g_aSymbols(lSymbol).Kind = ucsSymModule Then
            If LCase$(GetNodeName(lBase)) = "err" And eMode < ucsBndLet And FindBuiltin("Err." & GetNameText(lName)) = ucsBltNone Then
                BindFailure lNode, ucsErrNoMember
                pvBindMember = True
                Exit Function
            End If
            pvBindMember = pvBindBuiltin(lNode, lCallee, FindBuiltin(IIf(eMode >= ucsBndLet, "Let:", vbNullString) & GetNodeName(lBase) & "." & GetNameText(lName)), eMode)
            Exit Function
        ElseIf g_aSymbols(lSymbol).Kind = ucsSymUnit Then
            pvBindMember = pvBindUnitMember(lNode, lCallee, g_aSymbols(lSymbol).Index, eMode)
            Exit Function
        End If
    End If
    If Not BindExpression(lBase) Then
        Exit Function
    ElseIf LCase$(GetNameText(lName)) = "_default" And GetSlot(g_uTree.Nodes(lBase).DataType) = ucsTypObj And GetKind(g_uTree.Nodes(lBase).DataType) = ucsKndClass Then
        '--- the object itself, its default member is found as usual
        UnwrapNode lCallee
        pvBindMember = pvFinishPath(lNode, lCallee, eMode)
        Exit Function
    ElseIf pvIsMixedText(lBase) Then
        pvWrapVariant lBase
    End If
    eType = FindExtenderClass(g_uTree.Nodes(lBase).DataType)
    If eType <> 0 And InStr(1, STR_EXTENDER_MEMBERS, " " & GetNameText(lName) & " ", vbTextCompare) <> 0 Then
        '--- also when the control has a member with the same name
        WrapNode lBase, ucsNodParen
        g_uTree.Nodes(lBase).DataType = eType
    End If
    eType = g_uTree.Nodes(lBase).DataType
    If HasObjectMember(eType, lName) Then
        pvWrapObject lBase
    ElseIf (Not IsPublicMember(FindDeclared(lName, 0, eType)) Or pvHidesMethod(eType, lName, eMode) Or pvIsFromExtender(lBase, lName)) And FindBaseMember(eType, lName) <> 0 Then
        Do
            pvWrapBase lBase
        Loop Until IsBaseMember(FindDeclared(lName, 0, g_uTree.Nodes(lBase).DataType), eType)
    End If
    eType = g_uTree.Nodes(lBase).DataType
    Select Case GetKind(eType)
    Case ucsKndRecord
        lSymbol = FindTypeField(eType, lName)
        If lSymbol <> 0 Then
            NoteField lCallee, eType, lName
            pvSetField lCallee, ucsAccField, eType, lSymbol
            If g_uTree.Nodes(lCallee).DataType = ucsTypNone Then
                g_bFailed = True
            Else
                pvBindMember = pvFinishPath(lNode, lCallee, eMode)
            End If
            Exit Function
        End If
    Case ucsKndClass
        lSymbol = FindDeclared(lName, 0, eType)
        If lSymbol <> 0 Then
            If (g_aSymbols(lSymbol).IsPublic Or IsEvaluating() Or pvIsOwnControl(lBase, lSymbol)) And (g_aSymbols(lSymbol).Kind = ucsSymField Or g_aSymbols(lSymbol).Kind = ucsSymProcedure) Then
                pvBindMember = pvBindClassMember(lNode, lCallee, lSymbol, eMode)
                Exit Function
            End If
        ElseIf pvIsOwnBase(lBase) Then
            '--- UserControl.Label1 is Me.Label1
            lSymbol = FindDeclared(lName, 0, g_eClass)
            If lSymbol <> 0 Then
                g_uTree.Nodes(lBase).Kind = ucsNodMe
                If BindExpression(lBase) Then
                    pvBindMember = pvBindClassMember(lNode, lCallee, lSymbol, eMode)
                End If
                Exit Function
            End If
        ElseIf FindObjectField(eType) <> 0 Then
            If g_aSymbols(FindObjectField(eType)).DataType = ucsTypObj Then
                pvBindMember = pvBindLate(lNode, lCallee, ucsAccLate)
                Exit Function
            End If
        ElseIf IsOpenClass(eType) Then
            pvBindMember = pvBindLate(lNode, lCallee, ucsAccLate)
            Exit Function
        ElseIf FindDeclared(InternName(STR_OWNER), 0, eType) <> 0 Then
            '--- a variable As Form can have a form with more members, they are found at run time
            If pvWrapOwner(lBase) Then
                pvBindMember = pvBindLate(lNode, lCallee, ucsAccLate)
            End If
            Exit Function
        End If
    Case ucsKndArray
        If GetSinkType(lBase) <> 0 Then
            pvBindMember = pvBindArrayMember(lNode, lCallee, lBase, eMode)
            Exit Function
        End If
    Case Else
        If pvFindLibraryType(eType) <> 0 Then
            pvBindMember = pvBindLibraryMember(lNode, lCallee, pvFindLibraryType(eType), GetNameText(lName), eMode)
            Exit Function
        ElseIf GetSlot(eType) = ucsTypObj Or eType = ucsTypVar Then
            pvBindMember = pvBindLate(lNode, lCallee, ucsAccLate, IsKnown:=pvIsCollectionValue(eType, GetNameText(lName)))
            Exit Function
        End If
    End Select
    If InStr(STR_HIDDEN_METHODS, " " & LCase$(GetNameText(lName)) & " ") <> 0 Then
        If pvGetBaseName(eType) = "ControlBase" Then
            If g_uOutput.Types(eType).Name <> "PictureBox" Then
                '--- VB6 has these methods in all controls
                BindFailure lNode, ucsErrNoMember
                pvBindMember = True
                Exit Function
            End If
        End If
    End If
    ReportError ucsErrNoField, lCallee, Param:=GetNameText(lName)
End Function

'--- Me has also the controls of a user control, which are private
Private Function pvIsOwnControl(ByVal lBase As Long, ByVal lSymbol As Long) As Boolean
    If g_uTree.Nodes(lBase).Kind = ucsNodMe Then
        pvIsOwnControl = (g_aSymbols(lSymbol).Kind = ucsSymField And g_aSymbols(lSymbol).SinkType <> ucsTypNone)
    End If
End Function

'--- the class whose members this one has
Private Function pvGetBaseName(ByVal eType As UcsDataTypeEnum) As String
    Dim lSymbol         As Long

    lSymbol = FindBaseField(eType)
    If lSymbol <> 0 Then
        pvGetBaseName = g_uOutput.Types(g_aSymbols(lSymbol).DataType).Name
    End If
End Function

'--- a call to a control of the program is late in VB6, so a wrong type is an error when the program runs
Private Function pvIsControlCall(ByVal lCallee As Long) As Boolean
    Dim eType           As UcsDataTypeEnum

    If g_uTree.Nodes(lCallee).Kind = ucsNodMember Then
        eType = g_uTree.Nodes(g_uTree.Nodes(lCallee).FirstChild).DataType
        If eType <> g_eClass Then
            pvIsControlCall = (pvGetBaseName(eType) = "UserControl")
        End If
    End If
End Function

Private Function pvIsCollectionValue(ByVal eType As UcsDataTypeEnum, sName As String) As Boolean
    If GetKind(eType) = ucsKndExternal Then
        If LCase$(g_uOutput.Types(eType).Name) = "collection" Then
            pvIsCollectionValue = (LCase$(sName) = "count" Or LCase$(sName) = "item")
        End If
    End If
End Function

'--- an expression of the debugger, which can use private members too
Public Function IsEvaluating() As Boolean
    IsEvaluating = (Right$(g_uProc.Name, Len(STR_EVALUATE)) = STR_EVALUATE)
End Function

'--- With UserControl, whose members can be those of the control
Public Function IsOwnBaseName(ByVal lNode As Long) As Boolean
    Dim lSymbol         As Long

    If g_uTree.Nodes(lNode).Kind = ucsNodName And g_eClass <> ucsTypNone Then
        lSymbol = FindBaseField(g_eClass)
        If lSymbol <> 0 Then
            IsOwnBaseName = (g_aSymbols(lSymbol).NameId = g_uTree.Nodes(lNode).NameId And FindLocal(g_uTree.Nodes(lNode).NameId) = 0)
        End If
    End If
End Function

'--- the names that can follow the dot are asked for. lBase is what is in front of it
Private Sub pvListMembers(ByVal lBase As Long)
    Dim lName           As Long
    Dim lSymbol         As Long
    Dim lType           As Long

    If g_uTree.Nodes(lBase).Kind = ucsNodName And Not pvIsBaseMember(lBase) Then
        lName = g_uTree.Nodes(lBase).NameId
        lSymbol = FindSymbol(lName, 0)
        lType = FindTypeSymbol(lName)
        If lType <> 0 Then
            If FindLocal(lName) = 0 Then
                If g_aSymbols(lType).Kind = ucsSymEnum Then
                    ListEnumMembers lType
                End If
            End If
        End If
        If lSymbol = 0 Then
            If LCase$(GetNameText(lName)) = "debug" Then
                ListWords "procedure", "Assert Print"
            ElseIf InStr(STR_RUNTIME_LIBRARIES, " " & LCase$(GetNameText(lName)) & " ") <> 0 Then
                ListUnitNames 0
            End If
            Exit Sub
        End If
        Select Case g_aSymbols(lSymbol).Kind
        Case ucsSymModule
            ListBuiltinMembers GetNameText(lName)
            Exit Sub
        Case ucsSymUnit
            ListUnitNames g_aSymbols(lSymbol).Index
            Exit Sub
        Case ucsSymProcedure
            If g_aSymbols(lSymbol).Owner = ucsTypNone Then
                If FindUnit(lName) <> 0 Then
                    ListUnitNames g_aSymbols(FindUnit(lName)).Index
                End If
            End If
        End Select
    End If
    If BindExpression(lBase) Then
        If GetKind(g_uTree.Nodes(lBase).DataType) <> ucsKndArray Or GetSinkType(lBase) <> 0 Then
            ListTypeMembers g_uTree.Nodes(lBase).DataType
        End If
    End If
End Sub

'--- the name of the field with the object that Attribute VB_Base of this class names
Private Function pvIsOwnBase(ByVal lNode As Long) As Boolean
    If g_uTree.Nodes(lNode).Kind = ucsNodName And g_uTree.Nodes(lNode).Access = ucsAccOwnField Then
        pvIsOwnBase = (g_uTree.Nodes(lNode).Symbol = FindBaseField(g_eClass))
    End If
End Function

'--- what an array of controls has in VB6
Private Function pvBindArrayMember(ByVal lNode As Long, ByVal lCallee As Long, ByVal lBase As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim sName           As String
    Dim eBuiltin        As UcsBuiltinEnum
    Dim lFunction       As Long

    sName = GetNodeName(lCallee)
    Select Case LCase$(sName)
    Case "item"
        If lNode <> lCallee Then
            UnwrapNode lCallee
            '--- as a statement it only finds the control
            pvBindArrayMember = pvBindIndex(lNode, lCallee, IIf(eMode = ucsBndCall, ucsBndValue, eMode))
        Else
            ReportError ucsErrArgumentCount, lCallee, Param:=sName
        End If
        Exit Function
    Case "count"
        eBuiltin = ucsBltArrayCountVar
    Case "lbound"
        eBuiltin = ucsBltLBound
    Case "ubound"
        eBuiltin = ucsBltUBound
    Case Else
        ReportError ucsErrNoField, lCallee, Param:=sName
        Exit Function
    End Select
    If eMode >= ucsBndLet Then
        ReportError ucsErrReadOnly, lCallee, Param:=sName
        Exit Function
    End If
    If lNode <> lCallee And g_uTree.Nodes(lCallee).NextNode = 0 Then
        UnwrapNode lNode
        lCallee = lNode
    End If
    '--- the call of a function with the array as its argument
    lFunction = AddNode(ucsNodName, lCallee)
    g_uTree.Nodes(lFunction).NameId = g_uTree.Nodes(lCallee).NameId
    g_uTree.Nodes(lFunction).NextNode = lBase
    g_uTree.Nodes(lCallee).Kind = ucsNodCall
    g_uTree.Nodes(lCallee).FirstChild = lFunction
    If pvBindBuiltin(lCallee, lFunction, eBuiltin, ucsBndValue) Then
        pvBindArrayMember = pvFinishPath(lNode, lCallee, eMode)
    End If
End Function

Private Sub pvSetField(ByVal lNode As Long, ByVal eAccess As UcsAccessEnum, ByVal eType As UcsDataTypeEnum, ByVal lField As Long)
    Dim eField          As UcsDataTypeEnum
    Dim aBounds()       As Long

    eField = g_uOutput.Types(eType).Fields(lField).DataType
    g_uTree.Nodes(lNode).Access = eAccess
    g_uTree.Nodes(lNode).Index = eType * LNG_TYPE_FACTOR + lField
    If GetKind(eField) = ucsKndSink Then
        eField = g_uOutput.Types(eField).ElementType
    ElseIf GetSinkType(lNode) <> 0 Then
        '--- the same array of what the variable was declared
        aBounds = g_uOutput.Types(eField).Bounds
        eField = GetArrayType(g_uOutput.Types(g_uOutput.Types(eField).ElementType).ElementType, aBounds, g_uOutput.Types(eField).DimCount)
    End If
    g_uTree.Nodes(lNode).DataType = eField
    If g_uOutput.Types(eType).Fields(lField).IsNew Then
        g_uTree.Nodes(lNode).Flags = g_uTree.Nodes(lNode).Flags Or ucsFlgNew
    End If
End Sub

Private Function pvBindClassMember(ByVal lNode As Long, ByVal lCallee As Long, ByVal lSymbol As Long, ByVal eMode As UcsBindEnum) As Boolean
    NoteName lCallee, lSymbol
    If g_aSymbols(lSymbol).Kind = ucsSymField And IsInterface(g_aSymbols(lSymbol).Owner) And g_uTree.Nodes(g_uTree.Nodes(lCallee).FirstChild).Kind <> ucsNodMe Then
        pvBindClassMember = pvBindInterfaceField(lNode, lCallee, lSymbol, eMode)
    ElseIf g_aSymbols(lSymbol).Kind = ucsSymField Then
        pvSetField lCallee, ucsAccMember, g_aSymbols(lSymbol).Owner, g_aSymbols(lSymbol).Index
        pvBindClassMember = pvFinishPath(lNode, lCallee, eMode)
    Else
        pvBindClassMember = pvBindInvoke(lNode, lCallee, lSymbol, eMode)
    End If
End Function

'--- the object can have a property in place of the field, so this is a late call with the name of the class in front
Private Function pvBindInterfaceField(ByVal lNode As Long, ByVal lCallee As Long, ByVal lSymbol As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim lMember         As Long
    Dim lName           As Long

    If GetSlot(g_aSymbols(lSymbol).DataType) = ucsTypRec Then
        ReportError ucsErrNotSupported, lCallee, Param:=GetNodeName(lCallee)
        Exit Function
    End If
    lName = g_uTree.Nodes(lCallee).NameId
    lMember = WrapNode(lCallee, ucsNodCall)
    g_uTree.Nodes(lMember).NameId = InternName(g_uOutput.Types(g_aSymbols(lSymbol).Owner).Name & "." & GetNameText(lName))
    If pvBindLate(lCallee, lMember, ucsAccLate, IsKnown:=True) Then
        g_uTree.Nodes(lCallee).NameId = lName
        g_uTree.Nodes(lCallee).DataType = g_aSymbols(lSymbol).DataType
        pvBindInterfaceField = pvFinishPath(lNode, lCallee, eMode)
    End If
End Function

'--- the parts of VBA, as in VBA.Strings.Len
Private Function pvIsRuntimeModule(ByVal lBase As Long, sName As String) As Boolean
    If LCase$(GetNodeName(lBase)) = "vbrun" And LCase$(Right$(sName, 9)) = "constants" Then
        '--- an enum of the library, its name is not needed
        pvIsRuntimeModule = (FindSymbol(g_uTree.Nodes(lBase).NameId, 0) = 0)
    ElseIf LCase$(GetNodeName(lBase)) = "vba" Then
        If InStr(STR_RUNTIME_MODULES, " " & LCase$(sName) & " ") <> 0 Then
            pvIsRuntimeModule = (FindSymbol(g_uTree.Nodes(lBase).NameId, 0) = 0)
        End If
    End If
End Function

Private Function pvIsRuntimeObject(ByVal lBase As Long, ByVal lName As Long) As Boolean
    Dim lSymbol         As Long

    If InStr(STR_RUNTIME_LIBRARIES, " " & LCase$(GetNodeName(lBase)) & " ") <> 0 Then
        lSymbol = FindSymbol(g_uTree.Nodes(lBase).NameId, 0)
        If lSymbol <> 0 Then
            If g_aSymbols(lSymbol).Kind <> ucsSymUnit Then
                Exit Function
            End If
        End If
        lSymbol = FindSymbol(lName, 0)
        If lSymbol <> 0 Then
            pvIsRuntimeObject = (g_aSymbols(lSymbol).Kind = ucsSymModule Or g_aSymbols(lSymbol).Kind = ucsSymUnit)
        End If
    End If
End Function

'--- a name of VB6, built in or from the libraries. One of a library is first, as DoEvents of the forms
Private Function pvFindRuntimeName(ByVal lName As Long) As Long
    Dim lSymbol         As Long

    lSymbol = FindSymbol(lName, 0)
    If lSymbol <> 0 Then
        '--- what is built in has no file
        If g_aSymbols(lSymbol).Unit <> 0 And g_aSymbols(lSymbol).Owner = ucsTypNone Then
            If g_aUnits(g_aSymbols(lSymbol).Unit).IsLibrary Then
                pvFindRuntimeName = lSymbol
            End If
        End If
    End If
    If pvFindRuntimeName = 0 Then
        pvFindRuntimeName = FindDeclared(lName, 0, ucsTypNone)
    End If
End Function

'--- the name before the dot is not a variable: an enum, or VBA or VB in front of a built-in name
Private Function pvBindQualified(ByVal lNode As Long, ByVal lCallee As Long, ByVal lBase As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim lType           As Long
    Dim lSymbol         As Long

    If FindTypeLibrary(GetNodeName(lBase)) <> 0 Then
        pvBindQualified = pvBindLibraryName(lNode, lCallee, FindTypeLibrary(GetNodeName(lBase)), vbNullString, eMode)
        Exit Function
    End If
    lType = FindTypeSymbol(g_uTree.Nodes(lBase).NameId)
    If lType = 0 And Not pvIsRuntimeName(lBase, lCallee) Then
        If FindLibraryType(0, GetNodeName(lBase)) <> 0 Then
            pvBindQualified = pvBindLibraryName(lNode, lCallee, 0, GetNodeName(lBase), eMode)
            Exit Function
        End If
    End If
    If lType <> 0 Then
        NoteName lBase, lType
        If g_aSymbols(lType).Kind = ucsSymEnum Then
            lSymbol = FindEnumMember(lType, g_uTree.Nodes(lCallee).NameId)
        End If
    ElseIf InStr(STR_RUNTIME_LIBRARIES & STR_RUNTIME_MODULES & STR_RUNTIME_ENUMS, " " & LCase$(GetNodeName(lBase)) & " ") <> 0 Then
        lSymbol = pvFindRuntimeName(g_uTree.Nodes(lCallee).NameId)
        If lSymbol <> 0 Then
            '--- the name alone is enough from here on
            g_uTree.Nodes(lCallee).Kind = ucsNodName
            g_uTree.Nodes(lCallee).FirstChild = 0
        End If
    Else
        ReportError ucsErrNotDeclared, lBase, Param:=GetNodeName(lBase)
        Exit Function
    End If
    If lSymbol = 0 Then
        ReportError ucsErrNoField, lCallee, Param:=GetNodeName(lCallee)
    Else
        pvBindQualified = pvBindSymbol(lNode, lCallee, lSymbol, eMode)
    End If
End Function

'--- a library can have a type with the name of one of the modules of VBA, as in Strings.Left
Private Function pvIsRuntimeName(ByVal lBase As Long, ByVal lCallee As Long) As Boolean
    If InStr(STR_RUNTIME_MODULES, " " & LCase$(GetNodeName(lBase)) & " ") <> 0 Then
        pvIsRuntimeName = (pvFindRuntimeName(g_uTree.Nodes(lCallee).NameId) <> 0)
    End If
End Function

'--- the name of an enum in front of one of its constants, a property can have the same name
Private Function pvIsEnumMember(ByVal lBase As Long, ByVal lName As Long) As Boolean
    Dim lType           As Long

    lType = FindTypeSymbol(g_uTree.Nodes(lBase).NameId)
    If lType <> 0 Then
        If FindLocal(g_uTree.Nodes(lBase).NameId) = 0 Then
            pvIsEnumMember = (FindEnumMember(lType, lName) <> 0)
        End If
    End If
End Function

'--- a constant behind the names of a file or project and of its enum, as in Shop.OrderState.Closed
Private Function pvFindUnitEnum(ByVal lBase As Long, ByVal lEnum As Long, ByVal lName As Long) As Long
    Dim lSymbol         As Long
    Dim lType           As Long

    lSymbol = FindSymbol(g_uTree.Nodes(lBase).NameId, 0)
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).Kind = ucsSymUnit Then
            lType = FindTypeSymbol(lEnum, Unit:=g_aSymbols(lSymbol).Index)
        End If
    End If
    If lType <> 0 Then
        pvFindUnitEnum = FindEnumMember(lType, lName)
    End If
    If pvFindUnitEnum <> 0 Then
        NoteName lBase, lSymbol
    End If
End Function

'--- a constant or a function behind the name of a type library, of an enum or of a module
Private Function pvBindLibraryName(ByVal lNode As Long, ByVal lCallee As Long, ByVal lLibrary As Long, sEnum As String, ByVal eMode As UcsBindEnum) As Boolean
    Dim vValue          As Variant
    Dim lSymbol         As Long
    Dim uType           As UcsLibraryType

    If FindLibraryConstant(lLibrary, sEnum, GetNodeName(lCallee), vValue) Then
        lSymbol = AddLibraryConstant(g_uTree.Nodes(lCallee).NameId, vValue)
    Else
        lSymbol = AddLibraryFunction(g_uTree.Nodes(lCallee).NameId, lLibrary, sEnum)
        If lSymbol <> 0 Then
            '--- the name alone is enough from here on
            g_uTree.Nodes(lCallee).Kind = ucsNodName
            g_uTree.Nodes(lCallee).FirstChild = 0
        End If
    End If
    If lSymbol <> 0 Then
        pvBindLibraryName = pvBindSymbol(lNode, lCallee, lSymbol, eMode)
    ElseIf LenB(sEnum) = 0 And FindAppObject(GetNodeName(lCallee), IsMember:=True) <> 0 Then
        '--- DAO.OpenDatabase is DBEngine.OpenDatabase
        GetLibraryType FindAppObject(GetNodeName(lCallee), IsMember:=True), uType
        g_uTree.Nodes(g_uTree.Nodes(lCallee).FirstChild).NameId = InternName(uType.Name)
        pvBindLibraryName = pvBindPath(lNode, eMode)
    ElseIf LenB(sEnum) = 0 And FindAppObject(GetNodeName(lCallee)) <> 0 Then
        GetLibraryType FindAppObject(GetNodeName(lCallee)), uType
        g_uTree.Nodes(lCallee).NameId = InternName(uType.Name)
        g_uTree.Nodes(lCallee).Kind = ucsNodName
        g_uTree.Nodes(lCallee).FirstChild = 0
        pvBindLibraryName = pvBindPath(lNode, eMode)
    ElseIf LenB(sEnum) <> 0 And FindAppObject(sEnum) <> 0 Then
        GetLibraryType FindAppObject(sEnum), uType
        g_uTree.Nodes(g_uTree.Nodes(lCallee).FirstChild).NameId = InternName(uType.Name)
        g_uTree.Nodes(g_uTree.Nodes(lCallee).FirstChild).Kind = ucsNodName
        g_uTree.Nodes(g_uTree.Nodes(lCallee).FirstChild).FirstChild = 0
        pvBindLibraryName = pvBindPath(lNode, eMode)
    Else
        ReportError ucsErrNoField, lCallee, Param:=GetNodeName(lCallee)
    End If
End Function

'--- DAO.Workspaces, a member of an object that needs no variable and not the name of a type
Private Function pvIsLibraryValue(ByVal lNode As Long) As Boolean
    If FindAppObject(GetNodeName(lNode), IsMember:=True) <> 0 Then
        pvIsLibraryValue = (FindTypeByName(GetNodeName(g_uTree.Nodes(lNode).FirstChild) & "." & GetNodeName(lNode)) = 0)
    End If
End Function

'--- the name of a library in front of one of its types or modules, and not of a file that has it
Private Function pvIsOnlyLibrary(ByVal lBase As Long, ByVal lName As Long) As Boolean
    Dim lSymbol         As Long

    lSymbol = FindSymbol(g_uTree.Nodes(lBase).NameId, 0)
    pvIsOnlyLibrary = (lSymbol = 0)
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).Kind = ucsSymUnit Then
            pvIsOnlyLibrary = (FindUnitName(lName, g_aSymbols(lSymbol).Index) = 0 And FindTypeSymbol(lName, Unit:=g_aSymbols(lSymbol).Index) = 0)
        End If
    End If
End Function

'--- the name of a file in front of one of its public names
Private Function pvBindUnitMember(ByVal lNode As Long, ByVal lCallee As Long, ByVal lUnit As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim lSymbol         As Long

    lSymbol = FindUnitName(g_uTree.Nodes(lCallee).NameId, lUnit)
    If lSymbol <> 0 Then
        If Not g_aSymbols(lSymbol).IsPublic And lUnit <> g_lUnit And Not IsEvaluating() Then
            lSymbol = 0
        End If
    End If
    If lSymbol = 0 Then
        If LCase$(GetNodeName(g_uTree.Nodes(lCallee).FirstChild)) = "vb" Then
            '--- VB.LoadPicture is built in, the other names of VB are in the library
            lSymbol = pvFindRuntimeName(g_uTree.Nodes(lCallee).NameId)
        End If
    End If
    If lSymbol = 0 And g_aUnits(lUnit).IsProject Then
        lSymbol = FindGlobalObject(g_uTree.Nodes(lCallee).NameId, Unit:=lUnit)
        If lSymbol <> 0 Then
            '--- the object takes the place of the project
            g_uTree.Nodes(g_uTree.Nodes(lCallee).FirstChild).NameId = g_aSymbols(lSymbol).NameId
            pvBindUnitMember = pvBindPath(lNode, eMode)
            Exit Function
        End If
    End If
    If lSymbol = 0 And FindTypeLibrary(GetNodeName(g_uTree.Nodes(lCallee).FirstChild)) <> 0 Then
        '--- a file with the classes of controls has the name of their library
        pvBindUnitMember = pvBindLibraryName(lNode, lCallee, FindTypeLibrary(GetNodeName(g_uTree.Nodes(lCallee).FirstChild)), vbNullString, eMode)
    ElseIf lSymbol = 0 Then
        ReportError ucsErrNoField, lCallee, Param:=GetNodeName(lCallee)
    Else
        If FindUnit(g_uTree.Nodes(g_uTree.Nodes(lCallee).FirstChild).NameId) <> 0 Then
            NoteName g_uTree.Nodes(lCallee).FirstChild, FindUnit(g_uTree.Nodes(g_uTree.Nodes(lCallee).FirstChild).NameId)
        End If
        '--- the name alone is enough from here on
        g_uTree.Nodes(lCallee).Kind = ucsNodName
        g_uTree.Nodes(lCallee).FirstChild = 0
        pvBindUnitMember = pvBindSymbol(lNode, lCallee, lSymbol, eMode)
    End If
End Function

'--- calls

'--- chooses one of the procedures of a property. The arguments are its own if it has parameters, otherwise
'--- they are the indexes of its result
Private Function pvBindInvoke(ByVal lNode As Long, ByVal lCallee As Long, ByVal lSymbol As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim eChosen         As UcsBindEnum
    Dim lProcedure      As Long
    Dim lIndex          As Long
    Dim bBang           As Boolean
    Dim bInner          As Boolean

    eChosen = eMode
    '--- the key after ! is always for the result
    bBang = ((g_uTree.Nodes(lNode).Flags And ucsFlgBang) <> 0)
    If bBang And eMode >= ucsBndLet And g_aSymbols(lSymbol).Node <> 0 Then
        eChosen = ucsBndValue
        lProcedure = g_aSymbols(lSymbol).Node
        lIndex = g_aSymbols(lSymbol).Index
    ElseIf eMode = ucsBndSet And g_aSymbols(lSymbol).SetNode <> 0 Then
        lProcedure = g_aSymbols(lSymbol).SetNode
        lIndex = g_aSymbols(lSymbol).SetIndex
    ElseIf eMode = ucsBndLet And g_aSymbols(lSymbol).LetNode <> 0 Then
        lProcedure = g_aSymbols(lSymbol).LetNode
        lIndex = g_aSymbols(lSymbol).LetIndex
    Else
        eChosen = IIf(eMode >= ucsBndLet, ucsBndValue, eMode)
        lProcedure = g_aSymbols(lSymbol).Node
        lIndex = g_aSymbols(lSymbol).Index
        If lProcedure = 0 Then
            ReportError IIf(eMode >= ucsBndLet, ucsErrReadOnly, ucsErrNoValue), lCallee, Param:=GetNodeName(lCallee)
            Exit Function
        ElseIf eMode >= ucsBndLet Then
            '--- only the result can take the value
            Select Case GetSlot(g_uTree.Nodes(lProcedure).DataType)
            Case ucsTypObj, ucsTypVar, ucsTypArr
                bInner = (lNode <> lCallee)
            Case Else
                ReportError ucsErrReadOnly, lCallee, Param:=GetNodeName(lCallee)
                Exit Function
            End Select
        End If
    End If
    If lNode <> lCallee And (bBang Or Not pvHasParameters(lProcedure, eChosen)) Then
        If g_uTree.Nodes(lCallee).NextNode <> 0 Then
            Select Case GetSlot(g_uTree.Nodes(lProcedure).DataType)
            Case ucsTypObj, ucsTypVar, ucsTypArr
                bInner = True
            End Select
        End If
    Else
        bInner = False
    End If
    If bInner Then
        '--- the call becomes the callee of the indexes
        If pvFinishInvoke(lCallee, WrapNode(lCallee, ucsNodCall), lSymbol, lProcedure, lIndex, ucsBndValue) Then
            pvBindInvoke = pvBindIndex(lNode, lCallee, eMode)
        End If
        Exit Function
    End If
    If lNode = lCallee Then
        lCallee = WrapNode(lNode, ucsNodCall)
    End If
    pvBindInvoke = pvFinishInvoke(lNode, lCallee, lSymbol, lProcedure, lIndex, eChosen)
    If pvBindInvoke And eMode >= ucsBndLet And eChosen = ucsBndValue Then
        If eMode = ucsBndLet And (GetSlot(g_uTree.Nodes(lNode).DataType) = ucsTypObj Or g_uTree.Nodes(lNode).DataType = ucsTypVar) Then
            pvBindInvoke = pvBindDefault(lNode, eMode)
        ElseIf eMode = ucsBndSet And GetSlot(g_uTree.Nodes(lNode).DataType) = ucsTypObj Then
            '--- VB6 finds only at run time that the property cannot be set
            ReportWarning ucsWrnReadOnly, lNode, Param:=GetNodeName(lCallee)
            pvBindInvoke = pvBindLate(lNode, WrapNode(lNode, ucsNodCall), ucsAccLateIndex)
        Else
            ReportError ucsErrReadOnly, lNode, Param:=GetNodeName(lCallee)
            pvBindInvoke = False
        End If
    End If
End Function

'--- True if there are any beside the value of an assignment
Private Function pvHasParameters(ByVal lProcedure As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim lParam          As Long

    lParam = g_uTree.Nodes(lProcedure).FirstChild
    If g_uTree.Nodes(lParam).Kind = ucsNodParameter Then
        pvHasParameters = True
        If eMode >= ucsBndLet Then
            pvHasParameters = (g_uTree.Nodes(g_uTree.Nodes(lParam).NextNode).Kind = ucsNodParameter)
        End If
    End If
End Function

Private Function pvFinishInvoke(ByVal lNode As Long, ByVal lCallee As Long, ByVal lSymbol As Long, ByVal lProcedure As Long, ByVal lIndex As Long, ByVal eMode As UcsBindEnum) As Boolean
    Dim lName           As Long
    Dim lParam          As Long

    lName = g_uTree.Nodes(lCallee).NameId
    If Not pvCheckOnlyReads(lCallee, (g_uTree.Nodes(lProcedure).Flags And ucsFlgGet) <> 0) Then
        Exit Function
    End If
    pvFinishInvoke = pvBindArguments(lCallee, g_uTree.Nodes(lProcedure).FirstChild, eMode >= ucsBndLet, g_uTree.Nodes(lProcedure).Kind = ucsNodDeclare)
    If pvFinishInvoke And g_uTree.Nodes(lProcedure).Kind = ucsNodDeclare Then
        pvCheckConventions lCallee, lProcedure
        lProcedure = pvFitDeclare(lCallee, lProcedure)
        lIndex = g_uTree.Nodes(lProcedure).Index
    End If
    g_uTree.Nodes(lNode).NameId = lName
    g_uTree.Nodes(lNode).Symbol = lProcedure
    g_uTree.Nodes(lNode).DataType = g_uTree.Nodes(lProcedure).DataType
    g_uTree.Nodes(lNode).Access = ucsAccProcedure
    g_uTree.Nodes(lNode).Index = lIndex
    If g_aSymbols(lSymbol).Owner <> ucsTypNone And g_uTree.Nodes(lProcedure).Kind <> ucsNodDeclare Then
        g_uTree.Nodes(lNode).Access = ucsAccMethod
        g_uTree.Nodes(lNode).Index = g_aSymbols(lSymbol).Owner * LNG_TYPE_FACTOR + lIndex
    End If
    If eMode >= ucsBndLet Then
        lParam = GetValueParameter(lProcedure)
        If lParam = 0 Then
            pvFinishInvoke = False
        Else
            g_uTree.Nodes(lNode).DataType = g_uTree.Nodes(lParam).DataType
        End If
    ElseIf eMode = ucsBndValue And g_uTree.Nodes(lNode).DataType = ucsTypNone Then
        ReportError ucsErrNoValue, lCallee, Param:=GetNameText(lName)
        pvFinishInvoke = False
    End If
End Function

'--- a value after ByVal that does not fit in an address needs a Declare with its type
Private Function pvFitDeclare(ByVal lCallee As Long, ByVal lDeclare As Long) As Long
    Dim aTypes()        As UcsDataTypeEnum
    Dim lParam          As Long
    Dim lArg            As Long
    Dim lCount          As Long
    Dim bFound          As Boolean

    pvFitDeclare = lDeclare
    ReDim aTypes(0 To 0) As UcsDataTypeEnum
    lParam = g_uTree.Nodes(lDeclare).FirstChild
    lArg = g_uTree.Nodes(lCallee).NextNode
    Do While g_uTree.Nodes(lParam).Kind = ucsNodParameter And lArg <> 0
        ReDim Preserve aTypes(0 To lCount) As UcsDataTypeEnum
        aTypes(lCount) = ucsTypNone
        If (g_uTree.Nodes(lParam).Flags And ucsFlgAny) <> 0 And g_uTree.Nodes(lArg).Kind = ucsNodByVal Then
            Select Case g_uTree.Nodes(lArg).DataType
            Case ucsTypSng, ucsTypDbl, ucsTypCur, ucsTypDate
                aTypes(lCount) = g_uTree.Nodes(lArg).DataType
                g_uTree.Nodes(lArg).Kind = ucsNodParen
                bFound = True
            End Select
        End If
        lCount = lCount + 1
        lParam = g_uTree.Nodes(lParam).NextNode
        lArg = g_uTree.Nodes(lArg).NextNode
    Loop
    If bFound Then
        pvFitDeclare = GetTypedDeclare(lDeclare, aTypes)
    End If
End Function

'--- what is only under the mouse can read properties, but a function would change something without being asked to
Private Function pvCheckOnlyReads(ByVal lNode As Long, ByVal bProperty As Boolean) As Boolean
    g_bHasCalls = True
    pvCheckOnlyReads = (bProperty Or Not g_bOnlyReads)
    If Not pvCheckOnlyReads Then
        ReportError ucsErrNoValue, lNode, Param:=GetNodeName(lNode)
    End If
End Function

'--- the last parameter of Property Let and Set
Public Function GetValueParameter(ByVal lProcedure As Long) As Long
    Dim lParam          As Long

    lParam = g_uTree.Nodes(lProcedure).FirstChild
    Do While g_uTree.Nodes(lParam).Kind = ucsNodParameter
        GetValueParameter = lParam
        lParam = g_uTree.Nodes(lParam).NextNode
    Loop
End Function

'--- puts the arguments in the order of the parameters, those that are left out become Omitted. The rest, for a
'--- ParamArray, stay at the end
Private Function pvBindArguments(ByVal lCallee As Long, ByVal lParam As Long, ByVal bHasValue As Boolean, ByVal bDeclare As Boolean) As Boolean
    Dim aParams()       As Long
    Dim lParams         As Long
    Dim lRest           As Long
    Dim aArgs()         As Long
    Dim lArg            As Long
    Dim lIdx            As Long
    Dim lNext           As Long
    Dim bNamed          As Boolean
    Dim lLast           As Long

    ReDim aParams(0 To 0) As Long
    Do While g_uTree.Nodes(lParam).Kind = ucsNodParameter
        If g_uTree.Nodes(g_uTree.Nodes(lParam).NextNode).Kind <> ucsNodParameter And bHasValue Then
            Exit Do
        ElseIf (g_uTree.Nodes(lParam).Flags And ucsFlgParamArray) <> 0 Then
            lRest = lParam
        Else
            lParams = lParams + 1
            ReDim Preserve aParams(0 To lParams) As Long
            aParams(lParams) = lParam
        End If
        lParam = g_uTree.Nodes(lParam).NextNode
    Loop
    ReDim aArgs(0 To lParams) As Long
    pvBindArguments = True
    lArg = g_uTree.Nodes(lCallee).NextNode
    lLast = 0
    Do While lArg <> 0
        lNext = g_uTree.Nodes(lArg).NextNode
        If g_uTree.Nodes(lArg).Kind = ucsNodNamedArgument Then
            bNamed = True
            For lIdx = 1 To lParams
                If g_uTree.Nodes(aParams(lIdx)).NameId = g_uTree.Nodes(lArg).NameId Then
                    Exit For
                End If
            Next
            If lIdx > lParams Then
                ReportError ucsErrNoSuchArgument, lArg, Param:=GetNodeName(lArg)
                pvBindArguments = False
                Exit Function
            ElseIf aArgs(lIdx) <> 0 Or g_uTree.Nodes(lArg).FirstChild = 0 Then
                ReportError ucsErrArgumentCount, lCallee, Param:=GetNodeName(lCallee)
                pvBindArguments = False
                Exit Function
            End If
            If g_uTree.Nodes(aParams(lIdx)).Token <> 0 Then
                NoteNode lArg, aParams(lIdx)
            End If
            aArgs(lIdx) = g_uTree.Nodes(lArg).FirstChild
        ElseIf bNamed Then
            ReportError ucsErrExpected, lArg, Param:="named argument"
            pvBindArguments = False
            Exit Function
        ElseIf lLast < lParams Then
            lLast = lLast + 1
            aArgs(lLast) = lArg
        Else
            Exit Do
        End If
        lArg = lNext
    Loop
    '--- lArg is the first one for the ParamArray
    If lArg <> 0 And lRest = 0 Then
        ReportError ucsErrArgumentCount, lCallee, Param:=GetNodeName(lCallee)
        pvBindArguments = False
        Exit Function
    End If
    lLast = lCallee
    For lIdx = 1 To lParams
        If aArgs(lIdx) = 0 Then
            aArgs(lIdx) = AddNode(ucsNodOmitted, lCallee)
        End If
        If g_uTree.Nodes(aArgs(lIdx)).Kind = ucsNodOmitted Then
            If (g_uTree.Nodes(aParams(lIdx)).Flags And ucsFlgOptional) = 0 Then
                ReportError ucsErrArgumentCount, lCallee, Param:=GetNodeName(lCallee)
                pvBindArguments = False
                Exit Function
            End If
        End If
        g_uTree.Nodes(lLast).NextNode = aArgs(lIdx)
        lLast = aArgs(lIdx)
    Next
    g_uTree.Nodes(lLast).NextNode = lArg
    For lIdx = 1 To lParams
        If g_uTree.Nodes(aArgs(lIdx)).Kind <> ucsNodOmitted Then
            If bDeclare And g_uTree.Nodes(aParams(lIdx)).DataType = ucsTypStr And (g_uTree.Nodes(aParams(lIdx)).Flags And ucsFlgAnsi) <> 0 Then
                pvConvertToAnsi aArgs(lIdx)
            End If
            If Not BindArgument(aArgs(lIdx), aParams(lIdx), IsDeclare:=bDeclare, Callee:=lCallee) Then
                pvBindArguments = False
            End If
        End If
    Next
    Do While lArg <> 0
        If g_uTree.Nodes(lArg).Kind = ucsNodByVal Then
            g_uTree.Nodes(lArg).Kind = ucsNodParen
        End If
        If g_uTree.Nodes(lArg).Kind <> ucsNodOmitted Then
            If Not BindExpression(lArg) Then
                pvBindArguments = False
            ElseIf Not CheckConversion(lArg, ucsTypVar) Then
                pvBindArguments = False
            End If
        End If
        lArg = g_uTree.Nodes(lArg).NextNode
    Loop
End Function

Public Function BindArgument(ByVal lArg As Long, ByVal lParam As Long, Optional ByVal IsDeclare As Boolean, Optional ByVal Callee As Long) As Boolean
    Dim eType           As UcsDataTypeEnum
    Dim bByRef          As Boolean
    Dim eArg            As UcsDataTypeEnum

    eType = g_uTree.Nodes(lParam).DataType
    bByRef = ((g_uTree.Nodes(lParam).Flags And (ucsFlgByVal Or ucsFlgBuffer)) = 0)
    If (g_uTree.Nodes(lParam).Flags And ucsFlgAny) <> 0 Then
        BindArgument = pvBindAnyArgument(lArg, lParam)
        Exit Function
    ElseIf g_uTree.Nodes(lArg).Kind = ucsNodByVal And GetSlot(eType) = ucsTypRec Then
        BindArgument = pvBindRecordAddress(lArg, eType)
        Exit Function
    ElseIf g_uTree.Nodes(lArg).Kind = ucsNodByVal Then
        '--- parentheses do the same
        g_uTree.Nodes(lArg).Kind = ucsNodParen
    End If
    If eType = ucsTypNone Then
        g_bFailed = True
        Exit Function
    ElseIf IsDeclare And GetSlot(eType) = ucsTypRec And (g_uTree.Nodes(lParam).Flags And ucsFlgByVal) <> 0 Then
        ReportError ucsErrMustBeByRef, lArg, Param:=GetNodeName(lParam)
        Exit Function
    End If
    If GetSlot(eType) = ucsTypObj Then
        BindArgument = BindObject(lArg)
        If BindArgument Then
            BindArgument = BindPictureValue(lArg, eType)
        End If
    ElseIf eType = ucsTypVar Or eType >= LNG_TYPE_FIRST Then
        BindArgument = BindExpression(lArg)
    Else
        BindArgument = BindValue(lArg)
    End If
    If Not BindArgument Then
        Exit Function
    ElseIf pvIsTypedArray(lArg, eType) Then
        BindArgument = CheckConversion(lArg, eType)
        Exit Function
    End If
    If HasBaseType(g_uTree.Nodes(lArg).DataType, eType) Then
        CheckConversion lArg, eType
    End If
    eArg = g_uTree.Nodes(lArg).DataType
    If bByRef And eArg <> eType And eType <> ucsTypVar And IsPassedByRef(lArg) Then
        BindArgument = False
        If GetKind(eArg) = ucsKndFixedString And eType = ucsTypStr Then
            BindArgument = True
        ElseIf GetSlot(eArg) = ucsTypArr And GetSlot(eType) = ucsTypArr Then
            BindArgument = (GetElement(eArg) = GetElement(eType))
        ElseIf GetSlot(eArg) = ucsTypObj And GetSlot(eType) = ucsTypObj Then
            '--- a new object comes back only if it fits
            BindArgument = CanConvert(eArg, eType, lArg)
        ElseIf eArg = ucsTypVar And eType < LNG_TYPE_FIRST And eType <> ucsTypObj Then
            '--- a function of a DLL gets a copy, and the Variant gets the new value
            BindArgument = IsDeclare
        ElseIf Callee <> 0 And eArg < LNG_TYPE_FIRST And eType < LNG_TYPE_FIRST Then
            If pvIsControlCall(Callee) Then
                BindFailure lArg, ucsErrTypeMismatch
                BindArgument = CheckConversion(lArg, eType)
            End If
        End If
        If Not BindArgument Then
            ReportError ucsErrByRefType, lArg, Param:=GetTypeTitle(eType)
        End If
    ElseIf GetSlot(eType) = ucsTypArr And GetSlot(eArg) <> ucsTypArr And (eArg <> ucsTypVar Or IsPassedByRef(lArg)) And Not (GetElement(eType) = ucsTypByte And eArg = ucsTypStr And Not IsPassedByRef(lArg)) Then
        ReportError ucsErrByRefType, lArg, Param:=GetTypeTitle(eType)
        BindArgument = False
    Else
        BindArgument = CheckConversion(lArg, eType)
    End If
End Function

'--- a number after ByVal is the address of the UDT, so memory with another type can be passed. Before a UDT ByVal
'--- does the same as parentheses
Private Function pvBindRecordAddress(ByVal lArg As Long, ByVal eType As UcsDataTypeEnum) As Boolean
    Dim lExpr           As Long

    lExpr = g_uTree.Nodes(lArg).FirstChild
    If Not BindValue(lExpr) Then
        Exit Function
    End If
    Select Case GetSlot(g_uTree.Nodes(lExpr).DataType)
    Case ucsTypInt, ucsTypLong, ucsTypPtr
        g_uTree.Nodes(lArg).DataType = ucsTypPtr
        pvBindRecordAddress = CheckConversion(lExpr, ucsTypPtr)
    Case ucsTypVar
        '--- it can have an address or a UDT
        ReportError ucsErrWrongType, lArg, Param:=GetTypeTitle(eType)
    Case Else
        g_uTree.Nodes(lArg).Kind = ucsNodParen
        g_uTree.Nodes(lArg).DataType = g_uTree.Nodes(lExpr).DataType
        pvBindRecordAddress = CheckConversion(lArg, eType)
    End Select
End Function

'--- As Any: the address of the argument, or with ByVal its value
Private Function pvBindAnyArgument(ByVal lArg As Long, ByVal lParam As Long) As Boolean
    Dim lExpr           As Long
    Dim eType           As UcsDataTypeEnum
    Dim bAnsi           As Boolean

    bAnsi = ((g_uTree.Nodes(lParam).Flags And ucsFlgAnsi) <> 0)
    If (g_uTree.Nodes(lParam).Flags And ucsFlgBuffer) <> 0 And g_uTree.Nodes(lArg).Kind <> ucsNodByVal Then
        lExpr = WrapNode(lArg, ucsNodByVal)
    End If
    lExpr = lArg
    If g_uTree.Nodes(lArg).Kind = ucsNodByVal Then
        lExpr = g_uTree.Nodes(lArg).FirstChild
    End If
    If Not BindExpression(lExpr) Then
        Exit Function
    End If
    eType = GetValueType(lExpr)
    If g_uTree.Nodes(lArg).Kind = ucsNodByVal And GetSlot(eType) = ucsTypRec Then
        '--- VB6 puts the whole UDT among the arguments, which no function As Any expects
        UnwrapNode lArg
        lExpr = lArg
    End If
    If g_uTree.Nodes(lArg).Kind = ucsNodByVal Then
        g_uTree.Nodes(lArg).DataType = eType
        Select Case GetSlot(eType)
        Case ucsTypBool, ucsTypByte, ucsTypInt, ucsTypLong, ucsTypPtr, ucsTypStr, ucsTypObj, ucsTypSng, ucsTypDbl, ucsTypCur, ucsTypDate
            pvBindAnyArgument = True
        End Select
    Else
        pvBindAnyArgument = Not bAnsi Or eType = ucsTypStr Or GetSlot(eType) = ucsTypArr Or Not HasText(eType) Or (GetSlot(eType) = ucsTypRec And HasAddress(lExpr))
    End If
    If Not pvBindAnyArgument Then
        ReportError ucsErrWrongType, lArg, Param:=GetTypeText(ucsTypLong)
    End If
End Function

'--- built-in functions

'--- the UDTs that have a part at this address. Outside code can keep it, so an edit of them needs a warning
Private Sub pvMarkAddressed(ByVal lNode As Long)
    Dim eType           As UcsDataTypeEnum

    Do While lNode <> 0
        eType = g_uTree.Nodes(lNode).DataType
        If GetKind(eType) = ucsKndArray Then
            eType = g_uOutput.Types(eType).ElementType
        End If
        If GetKind(eType) = ucsKndRecord Then
            g_uOutput.Types(eType).IsAddressed = True
        End If
        Select Case g_uTree.Nodes(lNode).Kind
        Case ucsNodMember, ucsNodCall
            lNode = g_uTree.Nodes(lNode).FirstChild
        Case Else
            lNode = 0
        End Select
    Loop
End Sub

Private Function pvBindBuiltin(ByVal lNode As Long, ByVal lCallee As Long, ByVal eBuiltin As UcsBuiltinEnum, ByVal eMode As UcsBindEnum) As Boolean
    Dim uBuiltin        As UcsBuiltinType
    Dim lParams         As Long
    Dim lArg            As Long
    Dim lIdx            As Long
    Dim eParam          As UcsDataTypeEnum
    Dim lSize           As Long
    Dim bKeepsNull      As Boolean

    bKeepsNull = (g_uTree.Tokens(g_uTree.Nodes(lCallee).Token).DataType <> ucsTypStr)
    If eBuiltin = ucsBltNone Then
        ReportError IIf(eMode >= ucsBndLet, ucsErrNotVariable, ucsErrNotDeclared), lCallee, Param:=GetNodeName(lCallee)
        Exit Function
    End If
    If eBuiltin = ucsBltError And eMode = ucsBndCall Then
        '--- the statement
        eBuiltin = ucsBltErrRaise
    End If
    If Not IsBuiltinReady(eBuiltin) Then
        ReportError ucsErrNotSupported, lCallee, Param:=GetBuiltinName(eBuiltin)
        Exit Function
    End If
    Select Case eBuiltin
    Case ucsBltArray, ucsBltTypeName, ucsBltVarPtr, ucsBltErl, ucsBltErrDescription, ucsBltErrHelpContext, ucsBltErrHelpFile, ucsBltErrLastDllError, ucsBltErrNumber, ucsBltErrSource
        '--- the code around an expression that is only read, and what is a property
    Case Else
        If Not pvCheckOnlyReads(lCallee, False) Then
            Exit Function
        End If
    End Select
    GetBuiltin eBuiltin, uBuiltin
    lParams = uBuiltin.ParamCount
    If eMode >= ucsBndLet Then
        lParams = lParams - 1
    ElseIf lParams = 0 And lNode <> lCallee Then
        If g_uTree.Nodes(lCallee).NextNode <> 0 Then
            pvBindBuiltin = pvBindBuiltinIndex(lNode, lCallee, eBuiltin, eMode)
            Exit Function
        End If
    End If
    If lNode = lCallee Then
        lCallee = WrapNode(lNode, ucsNodCall)
    End If
    If Not pvPlaceNamed(lCallee, uBuiltin) Then
        Exit Function
    End If
    lArg = g_uTree.Nodes(lCallee).NextNode
    g_uTree.Nodes(lNode).Access = ucsAccBuiltin
    g_uTree.Nodes(lNode).Index = eBuiltin
    g_uTree.Nodes(lNode).NameId = g_uTree.Nodes(lCallee).NameId
    g_uTree.Nodes(lNode).DataType = uBuiltin.DataType
    If eMode >= ucsBndLet Then
        g_uTree.Nodes(lNode).DataType = uBuiltin.Params(lParams).DataType
    ElseIf uBuiltin.DataType = LNG_TYPE_STRINGS Then
        g_uTree.Nodes(lNode).DataType = GetDynamicArray(ucsTypStr)
    End If
    pvBindBuiltin = True
    If eBuiltin = ucsBltIsEmpty And lArg <> 0 Then
        If pvIsRecordArray(lArg) Then
            g_uTree.Nodes(lNode).Kind = ucsNodLiteral
            g_uTree.Nodes(lNode).Access = ucsAccNone
            g_uTree.Nodes(lNode).Flags = ucsFlgConstant
            g_uTree.Nodes(lNode).Value = False
            Exit Function
        End If
    End If
    For lIdx = GetFirstParam(eBuiltin, lArg) To lParams - 1
        eParam = uBuiltin.Params(lIdx).DataType
        If eBuiltin = ucsBltLen Or eBuiltin = ucsBltLenB Then
            '--- these take anything
            eParam = ucsTypNone
        End If
        If eParam = LNG_TYPE_ARGUMENTS Then
            Do While lArg <> 0
                If g_uTree.Nodes(lArg).Kind = ucsNodOmitted And (eBuiltin = ucsBltFilePrint Or eBuiltin = ucsBltArray Or eBuiltin = ucsBltCallByName) Then
                    '--- a comma goes to the next zone, elsewhere the argument is missing
                ElseIf eBuiltin = ucsBltArray And HasLongDigits(lArg) Then
                    '--- good only for bytes, and it is not known yet where the array goes
                    g_uTree.Nodes(lArg).Flags = ucsFlgConstant
                ElseIf Not pvBindBuiltinArgument(lArg, ucsTypVar) Then
                    pvBindBuiltin = False
                End If
                lArg = g_uTree.Nodes(lArg).NextNode
            Loop
            lIdx = lIdx + 1
            Exit For
        ElseIf eBuiltin = ucsBltIIf And lIdx = 0 And lArg <> 0 Then
            If Not pvBindCondition(lArg) Then
                pvBindBuiltin = False
            End If
        ElseIf lArg = 0 Then
            If Not uBuiltin.Params(lIdx).IsOptional Then
                Exit For
            End If
        ElseIf g_uTree.Nodes(lArg).Kind = ucsNodOmitted Then
            If Not uBuiltin.Params(lIdx).IsOptional Then
                Exit For
            End If
        ElseIf pvTakesValue(eBuiltin) And eParam = ucsTypVar Then
            If Not BindValue(lArg) Then
                pvBindBuiltin = False
            ElseIf Not CheckConversion(lArg, eParam) Then
                pvBindBuiltin = False
            End If
        ElseIf Not pvBindBuiltinArgument(lArg, eParam) Then
            pvBindBuiltin = False
        End If
        If lArg <> 0 Then
            lArg = g_uTree.Nodes(lArg).NextNode
        End If
    Next
    If lArg <> 0 Or lIdx < lParams Then
        ReportError ucsErrArgumentCount, lCallee, Param:=GetNodeName(lCallee)
        pvBindBuiltin = False
    End If
    If Not pvBindBuiltin Then
        Exit Function
    End If
    lArg = g_uTree.Nodes(lCallee).NextNode
    Select Case eBuiltin
    Case ucsBltObjPtr
        g_uTree.Nodes(lNode).DataType = GetPointerType()
    Case ucsBltVarPtr
        g_uTree.Nodes(lNode).DataType = GetPointerType()
        If HasAddress(lArg) And IsEvaluating() Then
            g_eAddressType = g_uTree.Nodes(lArg).DataType
        Else
            pvMarkAddressed lArg
        End If
    Case ucsBltLen, ucsBltLenB
        lSize = pvGetLength(lArg, eBuiltin = ucsBltLenB)
        If lSize >= 0 Then
            g_uTree.Nodes(lNode).Kind = ucsNodLiteral
            g_uTree.Nodes(lNode).Access = ucsAccNone
            g_uTree.Nodes(lNode).Flags = ucsFlgConstant
            g_uTree.Nodes(lNode).Value = lSize
        Else
            pvBindBuiltin = CheckConversion(lArg, ucsTypStr)
        End If
    Case ucsBltIsMissing
        If g_uTree.Nodes(lArg).DataType = ucsTypVar Then
            '--- an argument that is an array without elements is there, a ParamArray without them is not
            g_uTree.Nodes(lNode).Index = ucsBltIsMissingVar
        End If
    Case ucsBltLBound, ucsBltUBound
        If g_uTree.Nodes(lArg).DataType = ucsTypVar Then
            g_uTree.Nodes(lNode).Index = IIf(eBuiltin = ucsBltLBound, ucsBltLBoundVar, ucsBltUBoundVar)
        ElseIf GetSlot(g_uTree.Nodes(lArg).DataType) <> ucsTypArr Then
            ReportError ucsErrNotArray, lArg, Param:=GetNodeName(lArg)
            pvBindBuiltin = False
        End If
    Case ucsBltStrPtr
        g_uTree.Nodes(lNode).DataType = GetPointerType()
        If GetSlot(g_uTree.Nodes(lArg).DataType) = ucsTypObj Then
            pvBindBuiltin = pvTakeValue(lArg)
        End If
        If pvBindBuiltin Then
            pvBindBuiltin = CheckConversion(lArg, ucsTypStr)
        End If
    Case ucsBltArray
        If g_aUnits(g_lUnit).BaseIndex <> 0 Then
            g_uTree.Nodes(lNode).Index = ucsBltArrayFrom1Var
        End If
    Case Else
        If uBuiltin.DataType = LNG_TYPE_SAME Then
            g_uTree.Nodes(lNode).DataType = GetSameType(GetValueType(lArg))
        End If
    End Select
    If pvBindBuiltin And eMode = ucsBndValue And g_uTree.Nodes(lNode).DataType = ucsTypNone Then
        ReportError ucsErrNoValue, lCallee, Param:=GetNodeName(lCallee)
        pvBindBuiltin = False
    ElseIf pvBindBuiltin And bKeepsNull And g_uTree.Nodes(lNode).Kind <> ucsNodLiteral Then
        For lIdx = GetFirstParam(eBuiltin, lArg) To lParams - 1
            If uBuiltin.Params(lIdx).KeepsNull And MayBeNull(lArg) Then
                g_uTree.Nodes(lNode).DataType = ucsTypVar
            End If
            If lArg <> 0 Then
                lArg = g_uTree.Nodes(lArg).NextNode
            End If
        Next
    End If
End Function

'--- a value whose type is not known before the program runs
Public Function MayBeNull(ByVal lNode As Long) As Boolean
    If lNode <> 0 Then
        If g_uTree.Nodes(lNode).Kind <> ucsNodOmitted And (g_uTree.Nodes(lNode).Flags And ucsFlgConstant) = 0 Then
            MayBeNull = (GetValueType(lNode) = ucsTypVar)
        Else
            MayBeNull = IsNull(g_uTree.Nodes(lNode).Value)
        End If
    End If
End Function

'--- a function that gives Null when its argument is Null. Where the result needs a type, it is the one of the function
Public Function KeepsNull(ByVal lNode As Long) As Boolean
    Dim eType           As UcsDataTypeEnum

    If g_uTree.Nodes(lNode).Access = ucsAccBuiltin And g_uTree.Nodes(lNode).DataType = ucsTypVar Then
        eType = GetBuiltinType(g_uTree.Nodes(lNode).Index)
        KeepsNull = (eType <> ucsTypVar And eType <> LNG_TYPE_SAME)
    End If
End Function

'--- a function without parameters, the arguments are for its result
'--- the arguments with names go to their places, with omitted ones between them
Private Function pvPlaceNamed(ByVal lCallee As Long, uBuiltin As UcsBuiltinType) As Boolean
    Dim lArg            As Long
    Dim lLast           As Long
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim aArgs()         As Long
    Dim lLastArg        As Long

    pvPlaceNamed = True
    lLast = lCallee
    lArg = g_uTree.Nodes(lCallee).NextNode
    Do While lArg <> 0
        If g_uTree.Nodes(lArg).Kind = ucsNodNamedArgument Then
            Exit Do
        End If
        lCount = lCount + 1
        lLast = lArg
        lArg = g_uTree.Nodes(lArg).NextNode
    Loop
    If lArg = 0 Then
        Exit Function
    End If
    ReDim aArgs(0 To uBuiltin.ParamCount) As Long
    Do While lArg <> 0
        For lIdx = lCount To uBuiltin.ParamCount - 1
            If g_uTree.Nodes(lArg).Kind = ucsNodNamedArgument Then
                If StrComp(uBuiltin.Params(lIdx).Name, GetNodeName(lArg), vbTextCompare) = 0 Then
                    Exit For
                End If
            End If
        Next
        If lIdx >= uBuiltin.ParamCount Then
            ReportError ucsErrNoSuchArgument, lArg, Param:=GetNodeName(lArg)
            pvPlaceNamed = False
            Exit Function
        End If
        aArgs(lIdx) = g_uTree.Nodes(lArg).FirstChild
        lArg = g_uTree.Nodes(lArg).NextNode
    Loop
    For lIdx = uBuiltin.ParamCount - 1 To lCount Step -1
        If aArgs(lIdx) <> 0 Then
            Exit For
        End If
    Next
    lLastArg = lIdx
    For lIdx = lCount To lLastArg
        If aArgs(lIdx) = 0 Then
            aArgs(lIdx) = AddNode(ucsNodOmitted, lCallee)
        End If
        g_uTree.Nodes(lLast).NextNode = aArgs(lIdx)
        lLast = aArgs(lIdx)
    Next
    g_uTree.Nodes(lLast).NextNode = 0
End Function

Private Function pvBindBuiltinIndex(ByVal lNode As Long, ByVal lCallee As Long, ByVal eBuiltin As UcsBuiltinEnum, ByVal eMode As UcsBindEnum) As Boolean
    If pvBindBuiltin(lCallee, lCallee, eBuiltin, ucsBndValue) Then
        pvBindBuiltinIndex = pvBindIndex(lNode, lCallee, eMode)
    End If
End Function

'--- of IIf, which takes any value in VB6. An object without a default member is an error only at run time
Private Function pvBindCondition(ByVal lArg As Long) As Boolean
    If BindExpression(lArg) Then
        If GetKind(g_uTree.Nodes(lArg).DataType) = ucsKndClass Then
            If pvFindDefault(lArg) = 0 Then
                If FindObjectField(g_uTree.Nodes(lArg).DataType) = 0 Then
                    If Not pvBindLate(lArg, WrapNode(lArg, ucsNodCall), ucsAccLateIndex) Then
                        Exit Function
                    End If
                End If
            End If
        End If
        If pvTakeValue(lArg) Then
            pvBindCondition = CheckConversion(lArg, ucsTypBool)
        End If
    End If
End Function

'--- the default member of an object, such as Abs(txtPrice), and not the object
Private Function pvTakesValue(ByVal eBuiltin As UcsBuiltinEnum) As Boolean
    Select Case eBuiltin
    Case ucsBltAbs, ucsBltFix, ucsBltInt, ucsBltSgn, ucsBltHex, ucsBltOct, ucsBltRound, ucsBltIsNumeric, ucsBltIsDate, ucsBltFormat
        pvTakesValue = True
    End Select
End Function

Private Function pvBindBuiltinArgument(ByVal lArg As Long, ByVal eParam As UcsDataTypeEnum) As Boolean
    Select Case eParam
    Case ucsTypVar, ucsTypObj
        If BindExpression(lArg) Then
            pvBindBuiltinArgument = CheckConversion(lArg, eParam)
        End If
    Case LNG_TYPE_REF
        pvBindBuiltinArgument = BindExpression(lArg)
    Case ucsTypNone
        pvBindBuiltinArgument = BindValue(lArg)
    Case Else
        If BindValue(lArg) Then
            pvBindBuiltinArgument = CheckConversion(lArg, eParam)
        End If
    End Select
End Function

'--- the size of a variable that is not a text, otherwise -1
'--- a variable that cannot go to a Variant
Private Function pvIsRecordArray(ByVal lNode As Long) As Boolean
    Dim lSymbol         As Long

    If g_uTree.Nodes(lNode).Kind = ucsNodName And g_uTree.Nodes(lNode).NextNode = 0 Then
        lSymbol = FindSymbol(g_uTree.Nodes(lNode).NameId, 0)
        If lSymbol <> 0 Then
            If GetKind(g_aSymbols(lSymbol).DataType) = ucsKndArray Then
                pvIsRecordArray = (GetKind(GetElement(g_aSymbols(lSymbol).DataType)) = ucsKndRecord)
            End If
        End If
    End If
End Function

Private Function pvGetLength(ByVal lArg As Long, ByVal bBytes As Boolean) As Long
    Dim eType           As UcsDataTypeEnum

    pvGetLength = -1
    eType = g_uTree.Nodes(lArg).DataType
    If GetKind(eType) = ucsKndRecord Then
        '--- also of a function, which is not called
        pvGetLength = g_uOutput.Types(eType).Size
        If Not bBytes Then
            pvGetLength = pvCountBytes(eType)
        End If
    ElseIf HasAddress(lArg) Then
        If eType <> ucsTypStr And eType <> ucsTypVar And eType < LNG_TYPE_FIRST Then
            pvGetLength = GetTypeSize(g_uOutput.Types, eType)
        End If
    End If
End Function

'--- Len of a UDT is its size in a file, without space between the fields
Private Function pvCountBytes(ByVal eType As UcsDataTypeEnum) As Long
    Dim lIdx            As Long

    Select Case GetKind(eType)
    Case ucsKndRecord
        For lIdx = 1 To g_uOutput.Types(eType).FieldCount
            pvCountBytes = pvCountBytes + pvCountBytes(g_uOutput.Types(eType).Fields(lIdx).DataType)
        Next
    Case ucsKndFixedString
        pvCountBytes = g_uOutput.Types(eType).Length
    Case ucsKndArray
        pvCountBytes = GetPointerSize()
        If g_uOutput.Types(eType).DimCount > 0 Then
            pvCountBytes = CountElements(g_uOutput.Types, eType) * pvCountBytes(GetElement(eType))
        End If
    Case Else
        pvCountBytes = GetTypeSize(g_uOutput.Types, eType)
    End Select
End Function

'--- InStr alone has an optional parameter in front, the start, which is there only with three arguments
Public Function GetFirstParam(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As Long) As Long
    Dim lCount          As Long

    If eBuiltin = ucsBltInStr Or eBuiltin = ucsBltInStrB Then
        Do While lArg <> 0
            lCount = lCount + 1
            lArg = g_uTree.Nodes(lArg).NextNode
        Loop
        If lCount = 2 Then
            GetFirstParam = 1
        End If
    End If
End Function
