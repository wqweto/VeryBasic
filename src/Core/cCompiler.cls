VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cCompiler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' VeryBasic
'
' Compiles a syntax tree to bytecode. Every expression is bound first,
' which finds its names and types, and then emitted
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

Private Enum UcsSymbolEnum
    ucsSymGlobal = 1
    ucsSymLocal
    ucsSymConstant
    ucsSymProcedure
    ucsSymConversion
    ucsSymModule
    ucsSymBuiltin
End Enum

Private Enum UcsConstantStateEnum
    ucsStaNew = 0
    ucsStaBusy
    ucsStaDone
    ucsStaFailed
End Enum

'--- Index is the number of the slot, of the module variable or of the procedure
Private Type UcsSymbolType
    Kind                As UcsSymbolEnum
    NameId              As Long
    DataType            As UcsDataTypeEnum
    Index               As Long
    IsByRef             As Boolean
    Node                As Long
    State               As UcsConstantStateEnum
    Value               As Variant
End Type

Private Type UcsLoopType
    NameId              As Long
    ExitLabel           As Long
End Type

'--- a label of the source; Label is its number in m_aLabels
Private Type UcsNamedLabelType
    NameId              As Long
    Label               As Long
    Node                As Long
    IsPlaced            As Boolean
End Type

Private Type UcsFixupType
    Position            As Long
    Label               As Long
End Type

'--- values of UcsVariable.Role, the following ones are for temporary values
Private Const LNG_ROLE_LIMIT            As Long = 1
Private Const LNG_ROLE_STEP             As Long = 2
Private Const LNG_ROLE_SELECT           As Long = 3
Private Const LNG_ROLE_TEMP             As Long = 4
Private Const LNG_NO_LINE               As Long = -1

Private m_bDebug                    As Boolean
Private m_uTree                     As UcsSyntaxTree
Private m_uDiags                    As UcsDiagnostics
Private m_uProgram                  As UcsProgram
Private m_aSymbols()                As UcsSymbolType
Private m_lSymbols                  As Long
Private m_aModuleNames()            As Long
Private m_aLocalNames()             As Long
Private m_uProc                     As UcsProcedure
Private m_lProcSymbol               As Long
Private m_lResultSymbol             As Long
Private m_lStack                    As Long
Private m_aLabels()                 As Long
Private m_lLabels                   As Long
Private m_aFixups()                 As UcsFixupType
Private m_lFixups                   As Long
Private m_aLoops()                  As UcsLoopType
Private m_lLoops                    As Long
Private m_aNamedLabels()            As UcsNamedLabelType
Private m_lNamedLabels              As Long
Private m_lPendingLine              As Long
Private m_bHasJumps                 As Boolean

'=========================================================================
' Error management
'=========================================================================

Private Sub pvFail(ByVal eNumber As UcsErrorEnum, ByVal lNode As Long, Optional Param As String)
    Dim lToken          As Long

    lToken = m_uTree.Nodes(lNode).Token
    m_uProc.HasErrors = True
    AddDiagnostic m_uDiags, eNumber, m_uTree.Tokens(lToken).Line, m_uTree.Tokens(lToken).Column, Param:=Param
End Sub

'--- for syntax that the parser knows but the compiler does not
Private Sub pvFailSupport(ByVal lNode As Long)
    pvFail ucsErrNotSupported, lNode, Param:=GetNameText(m_uTree.Tokens(m_uTree.Nodes(lNode).Token).NameId)
End Sub

'=========================================================================
' Methods
'=========================================================================

Public Function CompileFile(sFile As String) As Boolean
    Dim sText           As String

    If ReadSourceFile(sFile, sText) Then
        CompileFile = CompileText(sFile, sText)
    Else
        AddDiagnostic m_uDiags, ucsErrCannotRead, 1, 1, Param:=sFile
    End If
End Function

'--- after errors the program is complete except for the procedures with HasErrors
Public Function CompileText(sFile As String, sText As String, Optional ByVal Debugging As Boolean) As Boolean
    m_bDebug = Debugging
    ParseSource sText, m_uTree, m_uDiags
    m_uProgram.FileName = sFile
    pvCompileModule
    SortDiagnostics m_uDiags
    CompileText = (m_uDiags.Count = 0)
End Function

Friend Sub frGetProgram(uProgram As UcsProgram)
    uProgram = m_uProgram
End Sub

Friend Sub frGetDiagnostics(uDiags As UcsDiagnostics)
    uDiags = m_uDiags
End Sub

'--- module

Private Sub pvCompileModule()
    Dim lStart          As Long
    Dim lNode           As Long

    ReDim m_aSymbols(1 To 256) As UcsSymbolType
    pvAddBuiltins
    ReDim m_aModuleNames(1 To GetNameCount()) As Long
    ReDim m_aLocalNames(1 To GetNameCount()) As Long
    For lNode = 1 To m_lSymbols
        m_aModuleNames(m_aSymbols(lNode).NameId) = lNode
    Next
    ReDim m_uProgram.Procedures(1 To 64) As UcsProcedure
    ReDim m_uProgram.Globals(0 To 63) As UcsVariable
    lStart = m_uTree.Nodes(m_uTree.Root).FirstChild
    lNode = m_uTree.Nodes(lStart).NextNode
    Do While lNode <> 0
        pvDeclareModuleItem lNode
        lNode = m_uTree.Nodes(lNode).NextNode
    Loop
    pvFindStart lStart
    '--- constants come first, because procedures need their values
    lNode = m_uTree.Nodes(lStart).NextNode
    Do While lNode <> 0
        If m_uTree.Nodes(lNode).Kind = ucsNodConstant Then
            pvEvaluateConstant m_uTree.Nodes(lNode).Symbol
        End If
        lNode = m_uTree.Nodes(lNode).NextNode
    Loop
    lNode = lStart
    Do While lNode <> 0
        If m_uTree.Nodes(lNode).Kind = ucsNodProcedure And m_uTree.Nodes(lNode).Symbol <> 0 Then
            pvCompileProcedure lNode
        End If
        lNode = m_uTree.Nodes(lNode).NextNode
    Loop
    pvMarkErrors
End Sub

'--- the errors of the parser are known only by their lines
Private Sub pvMarkErrors()
    Dim lIdx            As Long
    Dim bFound          As Boolean
    Dim lJdx            As Long

    For lIdx = 1 To m_uDiags.Count
        bFound = False
        For lJdx = 1 To m_uProgram.ProcedureCount
            With m_uProgram.Procedures(lJdx)
                If m_uDiags.Items(lIdx).Line >= .StartLine And m_uDiags.Items(lIdx).Line <= .EndLine Then
                    .HasErrors = True
                    bFound = True
                End If
            End With
        Next
        '--- outside procedures it can be in a statement of the start code
        If Not bFound And m_uProgram.StartProcedure <> 0 Then
            If m_uProgram.Procedures(m_uProgram.StartProcedure).StartLine = 0 Then
                m_uProgram.Procedures(m_uProgram.StartProcedure).HasErrors = True
            End If
        End If
    Next
End Sub

Private Sub pvAddBuiltins()
    Dim lIdx            As Long
    Dim sName           As String
    Dim lDot            As Long
    Dim sModule         As String
    Dim uConstant       As UcsConstantType

    pvAddConversion "CBool", ucsTypBool
    pvAddConversion "CByte", ucsTypByte
    pvAddConversion "CInt", ucsTypInt
    pvAddConversion "CLng", ucsTypLong
    pvAddConversion "CSng", ucsTypSng
    pvAddConversion "CDbl", ucsTypDbl
    pvAddConversion "CCur", ucsTypCur
    pvAddConversion "CDate", ucsTypDate
    pvAddConversion "CStr", ucsTypStr
    pvAddConversion "CVar", ucsTypVar
    For lIdx = 1 To GetBuiltinCount()
        sName = GetBuiltinName(lIdx)
        lDot = InStr(sName, ".")
        If lDot = 0 Then
            pvAddSymbol ucsSymBuiltin, InternName(sName), 0
            m_aSymbols(m_lSymbols).Index = lIdx
        ElseIf Left$(sName, lDot - 1) <> sModule And InStr(sName, ":") = 0 Then
            sModule = Left$(sName, lDot - 1)
            pvAddSymbol ucsSymModule, InternName(sModule), 0
        End If
    Next
    For lIdx = 1 To GetConstantCount()
        GetConstant lIdx, uConstant
        pvAddSymbol ucsSymConstant, InternName(uConstant.Name), 0
        m_aSymbols(m_lSymbols).DataType = uConstant.DataType
        m_aSymbols(m_lSymbols).State = ucsStaDone
        m_aSymbols(m_lSymbols).Value = uConstant.Value
    Next
    pvAddSymbol ucsSymConstant, InternName("Empty"), 0
    m_aSymbols(m_lSymbols).DataType = ucsTypVar
    m_aSymbols(m_lSymbols).State = ucsStaDone
    pvAddSymbol ucsSymConstant, InternName("Null"), 0
    m_aSymbols(m_lSymbols).DataType = ucsTypVar
    m_aSymbols(m_lSymbols).State = ucsStaDone
    m_aSymbols(m_lSymbols).Value = Null
End Sub

Private Sub pvAddConversion(sName As String, ByVal eType As UcsDataTypeEnum)
    pvAddSymbol ucsSymConversion, InternName(sName), 0
    m_aSymbols(m_lSymbols).DataType = eType
End Sub

Private Sub pvDeclareModuleItem(ByVal lNode As Long)
    Dim lName           As Long

    lName = m_uTree.Nodes(lNode).NameId
    Select Case m_uTree.Nodes(lNode).Kind
    Case ucsNodAttribute
        Exit Sub
    Case ucsNodVariable, ucsNodConstant, ucsNodProcedure
        If lName = 0 Then
            Exit Sub
        End If
    Case Else
        pvFailSupport lNode
        Exit Sub
    End Select
    If m_aModuleNames(lName) <> 0 Then
        '--- a built-in name can be declared again, a name of the module cannot
        If m_aSymbols(m_aModuleNames(lName)).Node <> 0 Then
            pvFail ucsErrAlreadyDeclared, lNode, Param:=GetNameText(lName)
            Exit Sub
        End If
    End If
    Select Case m_uTree.Nodes(lNode).Kind
    Case ucsNodVariable
        pvCheckType lNode
        pvAddSymbol ucsSymGlobal, lName, lNode
        m_aSymbols(m_lSymbols).Index = m_uProgram.GlobalCount
        If m_uProgram.GlobalCount > UBound(m_uProgram.Globals) Then
            ReDim Preserve m_uProgram.Globals(0 To 2 * m_uProgram.GlobalCount - 1) As UcsVariable
        End If
        m_uProgram.Globals(m_uProgram.GlobalCount).Name = GetNameText(lName)
        m_uProgram.Globals(m_uProgram.GlobalCount).DataType = m_uTree.Nodes(lNode).DataType
        m_uProgram.GlobalCount = m_uProgram.GlobalCount + 1
    Case ucsNodConstant
        pvAddSymbol ucsSymConstant, lName, lNode
    Case ucsNodProcedure
        If (m_uTree.Nodes(lNode).Flags And (ucsFlgGet Or ucsFlgLet Or ucsFlgSet Or ucsFlgArray)) <> 0 Then
            pvFailSupport lNode
        End If
        pvCheckType lNode
        pvAddSymbol ucsSymProcedure, lName, lNode
        m_aSymbols(m_lSymbols).Index = pvAddProcedure()
    End Select
    m_aModuleNames(lName) = m_lSymbols
End Sub

'--- types that can be written but not compiled yet
Private Sub pvCheckType(ByVal lNode As Long)
    Dim lType           As Long

    lType = m_uTree.Nodes(lNode).TypeNode
    If (m_uTree.Nodes(lNode).Flags And ucsFlgArray) <> 0 Then
        pvFail ucsErrNotSupported, lNode, Param:="Array"
    ElseIf lType <> 0 Then
        Select Case m_uTree.Nodes(lType).DataType
        Case ucsTypObj
            pvFail ucsErrNotSupported, lType, Param:=GetTypeText(m_uTree.Nodes(lType).DataType)
        Case ucsTypNone
            If m_uTree.Nodes(lType).NameId <> 0 Then
                pvFail ucsErrUnknownType, lType, Param:=GetNameText(m_uTree.Nodes(lType).NameId)
            Else
                pvFail ucsErrNotSupported, lType, Param:="String *"
            End If
        Case Else
            Exit Sub
        End Select
    Else
        Exit Sub
    End If
    m_uTree.Nodes(lNode).DataType = ucsTypNone
End Sub

Private Function pvAddProcedure() As Long
    If m_uProgram.ProcedureCount = UBound(m_uProgram.Procedures) Then
        ReDim Preserve m_uProgram.Procedures(1 To 2 * m_uProgram.ProcedureCount) As UcsProcedure
    End If
    m_uProgram.ProcedureCount = m_uProgram.ProcedureCount + 1
    pvAddProcedure = m_uProgram.ProcedureCount
End Function

Private Function pvAddSymbol(ByVal eKind As UcsSymbolEnum, ByVal lName As Long, ByVal lNode As Long) As Long
    Dim uEmpty          As UcsSymbolType

    If m_lSymbols = UBound(m_aSymbols) Then
        ReDim Preserve m_aSymbols(1 To 2 * m_lSymbols) As UcsSymbolType
    End If
    m_lSymbols = m_lSymbols + 1
    m_aSymbols(m_lSymbols) = uEmpty
    m_aSymbols(m_lSymbols).Kind = eKind
    m_aSymbols(m_lSymbols).NameId = lName
    m_aSymbols(m_lSymbols).Node = lNode
    m_aSymbols(m_lSymbols).DataType = ucsTypNone
    If lNode <> 0 Then
        m_aSymbols(m_lSymbols).DataType = m_uTree.Nodes(lNode).DataType
        m_uTree.Nodes(lNode).Symbol = m_lSymbols
    End If
    pvAddSymbol = m_lSymbols
End Function

'--- the program starts in Main, or in the code outside procedures if there is any
Private Sub pvFindStart(ByVal lStart As Long)
    Dim lBlock          As Long
    Dim lMain           As Long
    Dim lNode           As Long

    lBlock = m_uTree.Nodes(lStart).FirstChild
    lMain = m_aModuleNames(pvInternName("Main"))
    If lMain <> 0 Then
        If m_aSymbols(lMain).Kind <> ucsSymProcedure Then
            lMain = 0
        End If
    End If
    If m_uTree.Nodes(lBlock).FirstChild <> 0 Then
        If lMain <> 0 Then
            pvFail ucsErrMainAndCode, m_uTree.Nodes(lBlock).FirstChild
        End If
        pvAddSymbol ucsSymProcedure, 0, lStart
        m_aSymbols(m_lSymbols).Index = pvAddProcedure()
        m_uProgram.StartProcedure = m_aSymbols(m_lSymbols).Index
    ElseIf lMain <> 0 Then
        m_uProgram.StartProcedure = m_aSymbols(lMain).Index
        lNode = m_aSymbols(lMain).Node
        If m_uTree.Nodes(m_uTree.Nodes(lNode).FirstChild).Kind = ucsNodParameter Then
            pvFail ucsErrMainArguments, lNode
        ElseIf m_uTree.Nodes(lNode).DataType <> ucsTypNone And m_uTree.Nodes(lNode).DataType <> ucsTypLong Then
            pvFail ucsErrMainArguments, lNode
        End If
    Else
        pvFail ucsErrNoMain, m_uTree.Root
    End If
End Sub

Private Function pvInternName(sName As String) As Long
    pvInternName = InternName(sName)
    If pvInternName > UBound(m_aModuleNames) Then
        ReDim Preserve m_aModuleNames(1 To pvInternName) As Long
        ReDim Preserve m_aLocalNames(1 To pvInternName) As Long
    End If
End Function

'--- constants

Private Function pvEvaluateConstant(ByVal lSymbol As Long) As Boolean
    Dim lExpr           As Long
    Dim eType           As UcsDataTypeEnum
    Dim vValue          As Variant
    Dim eError          As UcsErrorEnum

    Select Case m_aSymbols(lSymbol).State
    Case ucsStaDone
        pvEvaluateConstant = True
        Exit Function
    Case ucsStaFailed
        m_uProc.HasErrors = True
        Exit Function
    Case ucsStaBusy
        pvFail ucsErrNotConstant, m_aSymbols(lSymbol).Node
        Exit Function
    End Select
    m_aSymbols(lSymbol).State = ucsStaBusy
    lExpr = m_uTree.Nodes(m_aSymbols(lSymbol).Node).FirstChild
    If lExpr <> 0 Then
        If pvBindExpression(lExpr) Then
            If pvIsConstantExpression(lExpr) Then
                eType = m_aSymbols(lSymbol).DataType
                If eType = ucsTypNone Then
                    eType = m_uTree.Nodes(lExpr).DataType
                End If
                eError = pvEvaluateExpression(lExpr, eType, vValue)
                If eError = ucsErrNone Then
                    m_aSymbols(lSymbol).DataType = eType
                    If eType = ucsTypVar Then
                        m_aSymbols(lSymbol).DataType = GetVariantType(VarType(vValue))
                    End If
                    m_aSymbols(lSymbol).Value = vValue
                    m_aSymbols(lSymbol).State = ucsStaDone
                    pvEvaluateConstant = True
                    Exit Function
                End If
                pvFail ucsErrConstantFailed, lExpr, Param:=GetErrorText(eError)
            Else
                pvFail ucsErrNotConstant, lExpr
            End If
        End If
    End If
    m_aSymbols(lSymbol).State = ucsStaFailed
End Function

Private Function pvIsConstantExpression(ByVal lNode As Long) As Boolean
    Dim lChild          As Long

    If (m_uTree.Nodes(lNode).Flags And ucsFlgConstant) <> 0 Then
        pvIsConstantExpression = True
        Exit Function
    End If
    Select Case m_uTree.Nodes(lNode).Kind
    Case ucsNodParen, ucsNodUnary, ucsNodBinary
        lChild = m_uTree.Nodes(lNode).FirstChild
        Do While lChild <> 0
            If Not pvIsConstantExpression(lChild) Then
                Exit Function
            End If
            lChild = m_uTree.Nodes(lChild).NextNode
        Loop
        pvIsConstantExpression = True
    End Select
End Function

'--- runs the expression, so constants follow the same rules as the program
Private Function pvEvaluateExpression(ByVal lExpr As Long, ByVal eType As UcsDataTypeEnum, vValue As Variant) As UcsErrorEnum
    Dim uSaved          As UcsProcedure
    Dim lStack          As Long
    Dim lProcSymbol     As Long
    Dim uProcedure      As UcsProcedure

    uSaved = m_uProc
    lStack = m_lStack
    lProcSymbol = m_lProcSymbol
    pvStartProcedure "Const"
    m_uProc.ResultSlot = pvAddLocal(vbNullString, eType, IsByRef:=False)
    pvEmitExpression lExpr, eType
    pvEmit ucsOpcStoreLocalBool - ucsTypBool + eType, 0, -1
    pvEmit ucsOpcRet
    uProcedure = m_uProc
    m_uProc = uSaved
    m_lStack = lStack
    m_lProcSymbol = lProcSymbol
    pvEvaluateExpression = EvaluateProcedure(uProcedure, vValue)
End Function

'--- procedures

Private Sub pvStartProcedure(sName As String)
    Dim uEmpty          As UcsProcedure

    m_uProc = uEmpty
    m_uProc.Name = sName
    m_uProc.ResultSlot = -1
    ReDim m_uProc.Code(0 To 255) As Long
    ReDim m_uProc.Statements(1 To 32) As UcsStatement
    ReDim m_uProc.Constants(0 To 15) As Variant
    ReDim m_uProc.Locals(0 To 15) As UcsVariable
    m_lStack = 0
    m_lPendingLine = LNG_NO_LINE
End Sub

Private Sub pvCompileProcedure(ByVal lNode As Long)
    Dim lChild          As Long
    Dim lFirstSymbol    As Long
    Dim eType           As UcsDataTypeEnum
    Dim lIdx            As Long

    m_lProcSymbol = m_uTree.Nodes(lNode).Symbol
    eType = m_uTree.Nodes(lNode).DataType
    If m_uTree.Nodes(lNode).NameId = 0 Then
        pvStartProcedure "(module)"
    Else
        pvStartProcedure GetNameText(m_uTree.Nodes(lNode).NameId)
        m_uProc.StartLine = m_uTree.Tokens(m_uTree.Nodes(lNode).Token).Line
        m_uProc.EndLine = m_uTree.Tokens(m_uTree.Nodes(lNode).EndToken).Line
    End If
    lFirstSymbol = m_lSymbols + 1
    m_lResultSymbol = 0
    m_lLabels = 0
    m_lFixups = 0
    m_lLoops = 0
    ReDim m_aLabels(1 To 64) As Long
    ReDim m_aFixups(1 To 64) As UcsFixupType
    ReDim m_aLoops(1 To 16) As UcsLoopType
    ReDim m_aNamedLabels(1 To 16) As UcsNamedLabelType
    m_lNamedLabels = 0
    m_bHasJumps = pvHasJumps(m_uTree.Nodes(lNode).LastChild)
    lChild = m_uTree.Nodes(lNode).FirstChild
    Do While m_uTree.Nodes(lChild).Kind = ucsNodParameter
        pvCheckType lChild
        If (m_uTree.Nodes(lChild).Flags And (ucsFlgOptional Or ucsFlgParamArray)) <> 0 Then
            pvFailSupport lChild
        End If
        pvDeclareLocal lChild, IsByRef:=((m_uTree.Nodes(lChild).Flags And ucsFlgByVal) = 0)
        m_uProc.ParamCount = m_uProc.ParamCount + 1
        If m_uTree.Nodes(lChild).DataType = ucsTypNone Then
            m_uProc.HasErrors = True
        End If
        lChild = m_uTree.Nodes(lChild).NextNode
    Loop
    If eType <> ucsTypNone Then
        '--- not in the local names, because the name also stands for the function
        m_uProc.ResultSlot = pvAddLocal(m_uProc.Name, eType, IsByRef:=False)
        m_lResultSymbol = pvAddSymbol(ucsSymLocal, m_uTree.Nodes(lNode).NameId, 0)
        m_aSymbols(m_lResultSymbol).DataType = eType
        m_aSymbols(m_lResultSymbol).Index = m_uProc.ResultSlot
    End If
    pvCompileBlock lChild
    pvStartStatement m_uTree.Nodes(lNode).EndToken
    pvEmit ucsOpcRet
    For lIdx = 1 To m_lNamedLabels
        If Not m_aNamedLabels(lIdx).IsPlaced Then
            pvFail ucsErrNoLabel, m_aNamedLabels(lIdx).Node, Param:=GetNameText(m_aNamedLabels(lIdx).NameId)
        End If
    Next
    For lIdx = 1 To m_lFixups
        m_uProc.Code(m_aFixups(lIdx).Position) = m_aLabels(m_aFixups(lIdx).Label)
    Next
    m_uProgram.Procedures(m_aSymbols(m_lProcSymbol).Index) = m_uProc
    For lIdx = lFirstSymbol To m_lSymbols
        If m_aSymbols(lIdx).NameId <> 0 Then
            m_aLocalNames(m_aSymbols(lIdx).NameId) = 0
        End If
    Next
    m_lSymbols = lFirstSymbol - 1
    m_lResultSymbol = 0
End Sub

'--- code that can enter a loop without its first line needs the checks of the debugger
Private Function pvHasJumps(ByVal lNode As Long) As Boolean
    Do While lNode <> 0
        Select Case m_uTree.Nodes(lNode).Kind
        Case ucsNodGoTo, ucsNodOnError, ucsNodResume
            pvHasJumps = True
        Case Else
            If m_uTree.Nodes(lNode).FirstChild <> 0 Then
                pvHasJumps = pvHasJumps(m_uTree.Nodes(lNode).FirstChild)
            End If
        End Select
        If pvHasJumps Then
            Exit Do
        End If
        lNode = m_uTree.Nodes(lNode).NextNode
    Loop
End Function

Private Sub pvDeclareLocal(ByVal lNode As Long, Optional IsByRef As Boolean)
    Dim lName           As Long
    Dim lSymbol         As Long

    lName = m_uTree.Nodes(lNode).NameId
    If m_aLocalNames(lName) <> 0 Or (m_lResultSymbol <> 0 And lName = m_uTree.Nodes(m_aSymbols(m_lProcSymbol).Node).NameId) Then
        pvFail ucsErrAlreadyDeclared, lNode, Param:=GetNameText(lName)
        Exit Sub
    End If
    If m_uTree.Nodes(lNode).Kind = ucsNodConstant Then
        lSymbol = pvAddSymbol(ucsSymConstant, lName, lNode)
        pvEvaluateConstant lSymbol
    Else
        lSymbol = pvAddSymbol(ucsSymLocal, lName, lNode)
        m_aSymbols(lSymbol).IsByRef = IsByRef
        m_aSymbols(lSymbol).Index = pvAddLocal(GetNameText(lName), m_uTree.Nodes(lNode).DataType, IsByRef:=IsByRef)
    End If
    m_aLocalNames(lName) = lSymbol
End Sub

Private Function pvAddLocal(sName As String, ByVal eType As UcsDataTypeEnum, Optional IsByRef As Boolean, Optional ByVal Role As Long) As Long
    If m_uProc.LocalCount > UBound(m_uProc.Locals) Then
        ReDim Preserve m_uProc.Locals(0 To 2 * m_uProc.LocalCount - 1) As UcsVariable
    End If
    m_uProc.Locals(m_uProc.LocalCount).Name = sName
    m_uProc.Locals(m_uProc.LocalCount).DataType = eType
    m_uProc.Locals(m_uProc.LocalCount).IsByRef = IsByRef
    m_uProc.Locals(m_uProc.LocalCount).Role = Role
    If Role <> 0 Then
        m_uProc.Locals(m_uProc.LocalCount).Statement = m_uProc.StatementCount
    End If
    pvAddLocal = m_uProc.LocalCount
    m_uProc.LocalCount = m_uProc.LocalCount + 1
End Function

'--- statements

Private Sub pvCompileBlock(ByVal lBlock As Long)
    Dim lNode           As Long

    lNode = m_uTree.Nodes(lBlock).FirstChild
    Do While lNode <> 0
        Select Case m_uTree.Nodes(lNode).Kind
        Case ucsNodVariable
            pvCompileVariable lNode
        Case ucsNodConstant
            pvCheckType lNode
            pvDeclareLocal lNode
        Case ucsNodAttribute
            '--- for the procedure as a whole
        Case ucsNodAssign
            pvCompileAssign lNode
        Case ucsNodCallStatement
            pvCompileCallStatement lNode
        Case ucsNodIf
            pvCompileIf lNode
        Case ucsNodFor
            pvCompileFor lNode
        Case ucsNodDo
            pvCompileDo lNode
        Case ucsNodExit
            pvCompileExit lNode
        Case ucsNodEnd
            pvStartStatement m_uTree.Nodes(lNode).Token
            pvEmit ucsOpcEnd
        Case ucsNodStop
            pvStartStatement m_uTree.Nodes(lNode).Token
            pvEmit ucsOpcStop
        Case ucsNodSelect
            pvCompileSelect lNode
        Case ucsNodLabel
            pvCompileLabel lNode
        Case ucsNodGoTo, ucsNodOnError, ucsNodResume
            pvCompileJump lNode
        Case Else
            pvStartStatement m_uTree.Nodes(lNode).Token
            pvFailSupport lNode
        End Select
        lNode = m_uTree.Nodes(lNode).NextNode
    Loop
End Sub

'--- the initial value is assigned each time, and gives the type if there is none
Private Sub pvCompileVariable(ByVal lNode As Long)
    Dim lExpr           As Long
    Dim bBound          As Boolean
    Dim lSymbol         As Long

    If (m_uTree.Nodes(lNode).Flags And ucsFlgStatic) <> 0 Then
        pvFailSupport lNode
    End If
    lExpr = m_uTree.Nodes(lNode).FirstChild
    If lExpr = 0 Then
        pvCheckType lNode
        pvDeclareLocal lNode
        Exit Sub
    End If
    pvStartStatement m_uTree.Nodes(lNode).Token
    bBound = pvBindExpression(lExpr)
    If m_uTree.Nodes(lNode).TypeNode <> 0 Then
        pvCheckType lNode
    ElseIf m_uTree.Nodes(lNode).DataType = ucsTypNone And bBound Then
        m_uTree.Nodes(lNode).DataType = m_uTree.Nodes(lExpr).DataType
    End If
    pvDeclareLocal lNode
    lSymbol = m_aLocalNames(m_uTree.Nodes(lNode).NameId)
    If bBound And m_uTree.Nodes(lNode).Symbol = lSymbol And m_uTree.Nodes(lNode).DataType <> ucsTypNone Then
        pvEmitExpression lExpr, m_aSymbols(lSymbol).DataType
        pvEmitStore lSymbol
    End If
End Sub

Private Sub pvStartStatement(ByVal lToken As Long)
    m_uProc.StatementCount = m_uProc.StatementCount + 1
    If m_uProc.StatementCount > UBound(m_uProc.Statements) Then
        ReDim Preserve m_uProc.Statements(1 To 2 * m_uProc.StatementCount) As UcsStatement
    End If
    With m_uProc.Statements(m_uProc.StatementCount)
        .Position = m_uProc.CodeSize
        .Line = m_uTree.Tokens(lToken).Line
        .Column = m_uTree.Tokens(lToken).Column
    End With
    pvEmit ucsOpcStmt
    If m_lPendingLine <> LNG_NO_LINE Then
        pvEmit ucsOpcSetLine, m_lPendingLine
        m_lPendingLine = LNG_NO_LINE
    End If
End Sub

'--- a label is the place of the next statement
Private Sub pvCompileLabel(ByVal lNode As Long)
    Dim lIdx            As Long

    lIdx = pvFindNamedLabel(m_uTree.Nodes(lNode).NameId, lNode)
    If m_aNamedLabels(lIdx).IsPlaced Then
        pvFail ucsErrAlreadyDeclared, lNode, Param:=GetNameText(m_uTree.Nodes(lNode).NameId)
        Exit Sub
    End If
    m_aNamedLabels(lIdx).IsPlaced = True
    pvPlaceLabel m_aNamedLabels(lIdx).Label
    If m_uTree.Tokens(m_uTree.Nodes(lNode).Token).Kind = ucsTokLiteral Then
        m_lPendingLine = m_uTree.Tokens(m_uTree.Nodes(lNode).Token).Value
    End If
    If m_uTree.Nodes(lNode).NextNode = 0 Then
        pvStartStatement m_uTree.Nodes(lNode).Token
    End If
End Sub

Private Function pvFindNamedLabel(ByVal lName As Long, ByVal lNode As Long) As Long
    Dim lIdx            As Long

    For lIdx = 1 To m_lNamedLabels
        If m_aNamedLabels(lIdx).NameId = lName Then
            pvFindNamedLabel = lIdx
            Exit Function
        End If
    Next
    m_lNamedLabels = m_lNamedLabels + 1
    If m_lNamedLabels > UBound(m_aNamedLabels) Then
        ReDim Preserve m_aNamedLabels(1 To 2 * m_lNamedLabels) As UcsNamedLabelType
    End If
    m_aNamedLabels(m_lNamedLabels).NameId = lName
    m_aNamedLabels(m_lNamedLabels).Label = pvAddLabel()
    m_aNamedLabels(m_lNamedLabels).Node = lNode
    m_aNamedLabels(m_lNamedLabels).IsPlaced = False
    pvFindNamedLabel = m_lNamedLabels
End Function

'--- GoTo, On Error and Resume
Private Sub pvCompileJump(ByVal lNode As Long)
    Dim eJump           As UcsOpcodeEnum
    Dim eNext           As UcsOpcodeEnum
    Dim eOther          As UcsOpcodeEnum

    Select Case m_uTree.Nodes(lNode).Kind
    Case ucsNodGoTo
        eJump = ucsOpcJump
    Case ucsNodOnError
        eJump = ucsOpcOnError
        eNext = ucsOpcOnErrorNext
        eOther = ucsOpcOnErrorOff
    Case Else
        eJump = ucsOpcResumeAt
        eNext = ucsOpcResumeNext
        eOther = ucsOpcResume
    End Select
    pvStartStatement m_uTree.Nodes(lNode).Token
    If (m_uTree.Nodes(lNode).Flags And ucsFlgNext) <> 0 Then
        pvEmit eNext
    ElseIf m_uTree.Nodes(lNode).NameId <> 0 Then
        pvEmitJump eJump, m_aNamedLabels(pvFindNamedLabel(m_uTree.Nodes(lNode).NameId, lNode)).Label
    Else
        pvEmit eOther
    End If
End Sub

Private Sub pvCompileSelect(ByVal lNode As Long)
    Dim lExpr           As Long
    Dim lCase           As Long
    Dim lEnd            As Long
    Dim eType           As UcsDataTypeEnum
    Dim lSlot           As Long
    Dim lFirst          As Long
    Dim lStatement      As Long
    Dim lItem           As Long
    Dim lBody           As Long
    Dim lNext           As Long

    pvStartStatement m_uTree.Nodes(lNode).Token
    lEnd = pvAddLabel()
    lSlot = -1
    lCase = m_uTree.Nodes(lNode).FirstChild
    If lCase <> 0 Then
        If m_uTree.Nodes(lCase).Kind <> ucsNodCase Then
            lExpr = lCase
            lCase = m_uTree.Nodes(lCase).NextNode
            If pvBindExpression(lExpr) Then
                eType = m_uTree.Nodes(lExpr).DataType
                pvEmitExpression lExpr, eType
                lSlot = pvAddLocal(vbNullString, eType, Role:=LNG_ROLE_SELECT)
                pvEmit ucsOpcStoreLocalBool - ucsTypBool + eType, lSlot, -1
            End If
        End If
    End If
    lFirst = m_uProc.StatementCount + 1
    Do While lCase <> 0
        lStatement = m_uProc.StatementCount + 1
        lItem = m_uTree.Nodes(lCase).FirstChild
        lNext = pvAddLabel()
        If m_uTree.Nodes(lItem).Kind = ucsNodCaseItem Then
            lBody = pvAddLabel()
            pvStartStatement m_uTree.Nodes(lCase).Token
            Do While m_uTree.Nodes(lItem).Kind = ucsNodCaseItem
                If m_uTree.Nodes(m_uTree.Nodes(lItem).NextNode).Kind = ucsNodCaseItem Then
                    pvEmitCaseItem lItem, lSlot, eType, lBody, JumpIfTrue:=True
                Else
                    pvEmitCaseItem lItem, lSlot, eType, lNext, JumpIfTrue:=False
                End If
                lItem = m_uTree.Nodes(lItem).NextNode
            Loop
            pvPlaceLabel lBody
        End If
        pvCompileBlock lItem
        If m_uTree.Nodes(lCase).NextNode <> 0 Then
            pvEmitJump ucsOpcJump, lEnd
        End If
        pvPlaceLabel lNext
        pvMarkBranch lNode, lCase, lFirst, lStatement
        lCase = m_uTree.Nodes(lCase).NextNode
    Loop
    pvFinishBranches lNode, lFirst
    pvPlaceLabel lEnd
End Sub

Private Sub pvEmitCaseItem(ByVal lItem As Long, ByVal lSlot As Long, ByVal eType As UcsDataTypeEnum, ByVal lLabel As Long, ByVal JumpIfTrue As Boolean)
    Dim lLow            As Long
    Dim lHigh           As Long
    Dim bBound          As Boolean

    lLow = m_uTree.Nodes(lItem).FirstChild
    If lLow = 0 Then
        Exit Sub
    End If
    lHigh = m_uTree.Nodes(lLow).NextNode
    bBound = pvBindExpression(lLow)
    If lHigh <> 0 Then
        bBound = pvBindExpression(lHigh) And bBound
    End If
    If Not bBound Or lSlot < 0 Then
        Exit Sub
    End If
    If lHigh = 0 Then
        pvEmitSlotCompare lSlot, eType, m_uTree.Nodes(lItem).Operator, lLow
    Else
        pvEmitSlotCompare lSlot, eType, ucsOprGe, lLow
        pvEmitSlotCompare lSlot, eType, ucsOprLe, lHigh
        pvEmit ucsOpcAndBool, , -1
    End If
    If JumpIfTrue Then
        pvEmitJump ucsOpcJumpIf, lLabel, -1
    Else
        pvEmitJump ucsOpcJumpIfNot, lLabel, -1
    End If
End Sub

Private Sub pvEmitSlotCompare(ByVal lSlot As Long, ByVal eType As UcsDataTypeEnum, ByVal eOperator As UcsOperatorEnum, ByVal lExpr As Long)
    Dim eCalc           As UcsDataTypeEnum
    Dim eResult         As UcsDataTypeEnum

    GetBinaryTypes eOperator, eType, m_uTree.Nodes(lExpr).DataType, eCalc, eResult
    pvEmit ucsOpcLoadLocalBool - ucsTypBool + eType, lSlot, 1
    pvEmitConversion eType, eCalc
    pvEmitExpression lExpr, eCalc
    pvEmitOperator eOperator, eCalc
    pvEmitTest eResult
End Sub

'--- a comparison of Variants can be Null, which counts as False
Private Sub pvEmitTest(ByVal eType As UcsDataTypeEnum)
    If eType = ucsTypVar Then
        pvEmit ucsOpcTestVar
    End If
End Sub

'--- code that comes from above the line of a branch continues after the whole block, see UcsStatement
Private Sub pvMarkBranch(ByVal lNode As Long, ByVal lBranch As Long, ByVal lFirst As Long, ByVal lStatement As Long)
    If lStatement > lFirst And lStatement <= m_uProc.StatementCount Then
        m_uProc.Statements(lStatement).Skip = -lNode
        m_uProc.Statements(lStatement).SkipLine = m_uTree.Tokens(m_uTree.Nodes(lBranch).Token).Line
    End If
End Sub

Private Sub pvFinishBranches(ByVal lNode As Long, ByVal lFirst As Long)
    Dim lIdx            As Long

    For lIdx = lFirst To m_uProc.StatementCount
        If m_uProc.Statements(lIdx).Skip = -lNode Then
            m_uProc.Statements(lIdx).Skip = m_uProc.StatementCount + 1
        End If
    Next
End Sub

Private Sub pvCompileAssign(ByVal lNode As Long)
    Dim lTarget         As Long
    Dim lExpr           As Long
    Dim lSymbol         As Long
    Dim bBound          As Boolean

    pvStartStatement m_uTree.Nodes(lNode).Token
    lTarget = m_uTree.Nodes(lNode).FirstChild
    lExpr = m_uTree.Nodes(lTarget).NextNode
    If m_uTree.Nodes(lTarget).Kind = ucsNodCall Or (m_uTree.Nodes(lNode).Flags And Not ucsFlgLet) <> 0 Then
        pvFailSupport lNode
        Exit Sub
    End If
    If m_uTree.Nodes(lTarget).Kind = ucsNodMember Then
        pvCompileBuiltinAssign lTarget, lExpr
        Exit Sub
    End If
    lSymbol = pvBindVariable(lTarget)
    If lExpr <> 0 Then
        bBound = pvBindExpression(lExpr)
    End If
    If lSymbol <> 0 And bBound Then
        pvEmitExpression lExpr, m_aSymbols(lSymbol).DataType
        pvEmitStore lSymbol
    End If
End Sub

Private Sub pvCompileBuiltinAssign(ByVal lTarget As Long, ByVal lExpr As Long)
    Dim lModule         As Long
    Dim eBuiltin        As UcsBuiltinEnum
    Dim uBuiltin        As UcsBuiltinType

    lModule = m_uTree.Nodes(lTarget).FirstChild
    If m_uTree.Nodes(lModule).Kind = ucsNodName Then
        If m_aLocalNames(m_uTree.Nodes(lModule).NameId) = 0 Then
            eBuiltin = FindBuiltin("Let:" & GetNameText(m_uTree.Nodes(lModule).NameId) & "." & GetNameText(m_uTree.Nodes(lTarget).NameId))
        End If
    End If
    If eBuiltin = ucsBltNone Then
        pvFail ucsErrNotVariable, lTarget, Param:=GetNameText(m_uTree.Nodes(lTarget).NameId)
    ElseIf lExpr <> 0 Then
        If pvBindExpression(lExpr) Then
            GetBuiltin eBuiltin, uBuiltin
            pvEmitExpression lExpr, uBuiltin.Params(0).DataType
            pvEmit ucsOpcCallBuiltin, eBuiltin, -1
        End If
    End If
End Sub

Private Sub pvCompileCallStatement(ByVal lNode As Long)
    Dim lCall           As Long
    Dim eType           As UcsDataTypeEnum

    lCall = m_uTree.Nodes(lNode).FirstChild
    If lCall = 0 Then
        Exit Sub
    End If
    pvStartStatement m_uTree.Nodes(lNode).Token
    If pvBindCall(lCall) Then
        pvEmitCall lCall
        eType = m_uTree.Nodes(lCall).DataType
        If eType <> ucsTypNone Then
            pvEmit ucsOpcPopBool - ucsTypBool + eType, , -1
        End If
    End If
End Sub

Private Sub pvCompileIf(ByVal lNode As Long)
    Dim lEnd            As Long
    Dim lBranch         As Long
    Dim lCondition      As Long
    Dim lNext           As Long
    Dim lFirst          As Long
    Dim lStatement      As Long

    lFirst = m_uProc.StatementCount + 1
    lEnd = pvAddLabel()
    lBranch = m_uTree.Nodes(lNode).FirstChild
    Do While lBranch <> 0
        lCondition = m_uTree.Nodes(lBranch).FirstChild
        lStatement = m_uProc.StatementCount + 1
        If lCondition <> 0 Then
            If m_uTree.Nodes(lCondition).Kind = ucsNodBlock Then
                pvCompileBlock lCondition
            Else
                lNext = pvAddLabel()
                pvStartStatement m_uTree.Nodes(lBranch).Token
                pvEmitCondition lCondition, lNext, JumpIfTrue:=False
                If m_uTree.Nodes(lCondition).NextNode <> 0 Then
                    pvCompileBlock m_uTree.Nodes(lCondition).NextNode
                End If
                If m_uTree.Nodes(lBranch).NextNode <> 0 Then
                    pvEmitJump ucsOpcJump, lEnd
                End If
                pvPlaceLabel lNext
            End If
        End If
        pvMarkBranch lNode, lBranch, lFirst, lStatement
        lBranch = m_uTree.Nodes(lBranch).NextNode
    Loop
    pvFinishBranches lNode, lFirst
    pvPlaceLabel lEnd
End Sub

Private Sub pvEmitCondition(ByVal lExpr As Long, ByVal lLabel As Long, ByVal JumpIfTrue As Boolean)
    If pvBindExpression(lExpr) Then
        If m_uTree.Nodes(lExpr).DataType = ucsTypVar Then
            pvEmitExpression lExpr, ucsTypVar
            pvEmitTest ucsTypVar
        Else
            pvEmitExpression lExpr, ucsTypBool
        End If
        If JumpIfTrue Then
            pvEmitJump ucsOpcJumpIf, lLabel, -1
        Else
            pvEmitJump ucsOpcJumpIfNot, lLabel, -1
        End If
    End If
End Sub

Private Sub pvCompileFor(ByVal lNode As Long)
    Dim lVariable       As Long
    Dim lBody           As Long
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim lStep           As Long
    Dim bBound          As Boolean
    Dim lSymbol         As Long
    Dim eType           As UcsDataTypeEnum
    Dim lLimitSlot      As Long
    Dim lStepSlot       As Long
    Dim lStart          As Long

    pvStartStatement m_uTree.Nodes(lNode).Token
    lVariable = m_uTree.Nodes(lNode).FirstChild
    If lVariable = 0 Then
        Exit Sub
    End If
    lBody = m_uTree.Nodes(lVariable).NextNode
    lFirst = m_uTree.Nodes(lBody).NextNode
    If lFirst <> 0 Then
        lLast = m_uTree.Nodes(lFirst).NextNode
    End If
    lSymbol = pvBindVariable(lVariable)
    If lSymbol <> 0 Then
        eType = m_aSymbols(lSymbol).DataType
        If Not IsNumericType(eType) And eType <> ucsTypDate And eType <> ucsTypVar Then
            pvFail ucsErrLoopVariable, lVariable
            lSymbol = 0
        End If
    End If
    If lFirst <> 0 And lLast <> 0 Then
        bBound = pvBindExpression(lFirst)
        bBound = pvBindExpression(lLast) And bBound
        lStep = m_uTree.Nodes(lLast).NextNode
        If lStep <> 0 Then
            bBound = pvBindExpression(lStep) And bBound
        End If
    End If
    lStart = pvAddLabel()
    m_lLoops = m_lLoops + 1
    If m_lLoops > UBound(m_aLoops) Then
        ReDim Preserve m_aLoops(1 To 2 * m_lLoops) As UcsLoopType
    End If
    m_aLoops(m_lLoops).NameId = ucsKwdFor
    m_aLoops(m_lLoops).ExitLabel = pvAddLabel()
    bBound = bBound And lSymbol <> 0
    If bBound Then
        '--- all values are calculated before the variable changes
        pvEmitExpression lFirst, eType
        pvEmitExpression lLast, eType
        lLimitSlot = pvAddLocal(vbNullString, eType, Role:=LNG_ROLE_LIMIT)
        pvEmit ucsOpcStoreLocalBool - ucsTypBool + eType, lLimitSlot, -1
        pvEmitLoopMark ucsOpcLoopStart, lLimitSlot
        lStepSlot = -1
        If lStep <> 0 Then
            If (m_uTree.Nodes(lStep).Flags And ucsFlgConstant) = 0 Then
                pvEmitExpression lStep, eType
                lStepSlot = pvAddLocal(vbNullString, eType, Role:=LNG_ROLE_STEP)
                pvEmit ucsOpcStoreLocalBool - ucsTypBool + eType, lStepSlot, -1
                pvEmitLoopMark ucsOpcLoopStart, lStepSlot
            End If
        End If
        pvEmitStore lSymbol
        pvEmitLoopTest lSymbol, lLimitSlot, lStep, lStepSlot, m_aLoops(m_lLoops).ExitLabel, JumpIfTrue:=False
    End If
    pvPlaceLabel lStart
    pvCompileBlock lBody
    pvStartStatement m_uTree.Nodes(lNode).EndToken
    If bBound Then
        pvEmitLoopMark ucsOpcLoopCheck, lLimitSlot
        If lStepSlot >= 0 Then
            pvEmitLoopMark ucsOpcLoopCheck, lStepSlot
        End If
        pvEmitLoad lSymbol
        If lStepSlot >= 0 Then
            pvEmit ucsOpcLoadLocalBool - ucsTypBool + eType, lStepSlot, 1
        ElseIf lStep <> 0 Then
            pvEmitExpression lStep, eType
        Else
            pvEmitConstant 1, ucsTypInt, eType
        End If
        If eType = ucsTypDate Then
            pvEmit ucsOpcAddDbl, , -1
            pvEmit ucsOpcConvDate, ucsTypDbl
        Else
            pvEmit ucsOpcAddByte - ucsTypByte + eType, , -1
        End If
        pvEmitStore lSymbol
        pvEmitLoopTest lSymbol, lLimitSlot, lStep, lStepSlot, lStart, JumpIfTrue:=True
    End If
    pvPlaceLabel m_aLoops(m_lLoops).ExitLabel
    m_lLoops = m_lLoops - 1
End Sub

'--- only an edit, the debugger or a jump can continue inside a loop that was never entered
Private Sub pvEmitLoopMark(ByVal eOpcode As UcsOpcodeEnum, ByVal lSlot As Long)
    If Not m_bDebug And Not m_bHasJumps Then
        Exit Sub
    End If
    If m_uProc.Locals(lSlot).DataType <> ucsTypVar Then
        pvEmit eOpcode, lSlot
    ElseIf eOpcode = ucsOpcLoopCheck Then
        pvEmit ucsOpcLoopCheckVar, lSlot
    End If
End Sub

Private Sub pvEmitLoopTest(ByVal lSymbol As Long, ByVal lLimitSlot As Long, ByVal lStep As Long, ByVal lStepSlot As Long, ByVal lLabel As Long, ByVal JumpIfTrue As Boolean)
    Dim eType           As UcsDataTypeEnum
    Dim eCompare        As UcsOpcodeEnum
    Dim lDown           As Long
    Dim lDone           As Long

    eType = m_aSymbols(lSymbol).DataType
    If lStepSlot < 0 Then
        eCompare = ucsOpcLeBool
        If lStep <> 0 Then
            If m_uTree.Nodes(lStep).Value < 0 Then
                eCompare = ucsOpcGeBool
            End If
        End If
        pvEmitLoad lSymbol
        pvEmit ucsOpcLoadLocalBool - ucsTypBool + eType, lLimitSlot, 1
        pvEmit eCompare - ucsTypBool + eType, , -1
        pvEmitTest eType
    Else
        '--- the sign of the step is not known until the program runs
        lDown = pvAddLabel()
        lDone = pvAddLabel()
        pvEmit ucsOpcLoadLocalBool - ucsTypBool + eType, lStepSlot, 1
        pvEmitConstant 0, ucsTypInt, eType
        pvEmit ucsOpcGeBool - ucsTypBool + eType, , -1
        pvEmitTest eType
        pvEmitJump ucsOpcJumpIfNot, lDown, -1
        pvEmitLoad lSymbol
        pvEmit ucsOpcLoadLocalBool - ucsTypBool + eType, lLimitSlot, 1
        pvEmit ucsOpcLeBool - ucsTypBool + eType, , -1
        pvEmitTest eType
        pvEmitJump ucsOpcJump, lDone, -1
        pvPlaceLabel lDown
        pvEmitLoad lSymbol
        pvEmit ucsOpcLoadLocalBool - ucsTypBool + eType, lLimitSlot, 1
        pvEmit ucsOpcGeBool - ucsTypBool + eType, , -1
        pvEmitTest eType
        pvPlaceLabel lDone
    End If
    If JumpIfTrue Then
        pvEmitJump ucsOpcJumpIf, lLabel, -1
    Else
        pvEmitJump ucsOpcJumpIfNot, lLabel, -1
    End If
End Sub

Private Sub pvCompileDo(ByVal lNode As Long)
    Dim lBody           As Long
    Dim lCondition      As Long
    Dim bUntil          As Boolean
    Dim bTestAtEnd      As Boolean
    Dim lStart          As Long

    lBody = m_uTree.Nodes(lNode).FirstChild
    lCondition = m_uTree.Nodes(lBody).NextNode
    bUntil = ((m_uTree.Nodes(lNode).Flags And ucsFlgUntil) <> 0)
    bTestAtEnd = ((m_uTree.Nodes(lNode).Flags And ucsFlgTestAtEnd) <> 0)
    lStart = pvAddLabel()
    pvPlaceLabel lStart
    m_lLoops = m_lLoops + 1
    If m_lLoops > UBound(m_aLoops) Then
        ReDim Preserve m_aLoops(1 To 2 * m_lLoops) As UcsLoopType
    End If
    m_aLoops(m_lLoops).NameId = ucsKwdDo
    If m_uTree.Nodes(lNode).NameId <> 0 Then
        m_aLoops(m_lLoops).NameId = m_uTree.Nodes(lNode).NameId
    End If
    m_aLoops(m_lLoops).ExitLabel = pvAddLabel()
    pvStartStatement m_uTree.Nodes(lNode).Token
    If lCondition <> 0 And Not bTestAtEnd Then
        pvEmitCondition lCondition, m_aLoops(m_lLoops).ExitLabel, JumpIfTrue:=bUntil
    End If
    pvCompileBlock lBody
    pvStartStatement m_uTree.Nodes(lNode).EndToken
    If lCondition <> 0 And bTestAtEnd Then
        pvEmitCondition lCondition, lStart, JumpIfTrue:=Not bUntil
    Else
        pvEmitJump ucsOpcJump, lStart
    End If
    pvPlaceLabel m_aLoops(m_lLoops).ExitLabel
    m_lLoops = m_lLoops - 1
End Sub

Private Sub pvCompileExit(ByVal lNode As Long)
    Dim lKeyword        As Long
    Dim lIdx            As Long

    pvStartStatement m_uTree.Nodes(lNode).Token
    lKeyword = m_uTree.Nodes(lNode).NameId
    Select Case lKeyword
    Case ucsKwdFor, ucsKwdDo
        For lIdx = m_lLoops To 1 Step -1
            If m_aLoops(lIdx).NameId = lKeyword Then
                pvEmitJump ucsOpcJump, m_aLoops(lIdx).ExitLabel
                Exit Sub
            End If
        Next
    Case Else
        If m_aSymbols(m_lProcSymbol).NameId <> 0 And (lKeyword = ucsKwdFunction) = (m_uProc.ResultSlot >= 0) Then
            pvEmit ucsOpcRet
            Exit Sub
        End If
    End Select
    pvFail ucsErrExitOutside, lNode, Param:="Exit " & GetNameText(lKeyword)
End Sub

'--- binding

Private Function pvFindSymbol(ByVal lName As Long) As Long
    pvFindSymbol = m_aLocalNames(lName)
    If pvFindSymbol = 0 Then
        pvFindSymbol = m_aModuleNames(lName)
    End If
End Function

Private Function pvBindVariable(ByVal lNode As Long) As Long
    Dim lName           As Long
    Dim lSymbol         As Long

    lName = m_uTree.Nodes(lNode).NameId
    If m_uTree.Nodes(lNode).Kind <> ucsNodName Then
        pvFail ucsErrNotVariable, lNode, Param:=GetNameText(lName)
        Exit Function
    End If
    lSymbol = pvFindSymbol(lName)
    If lSymbol = 0 Then
        pvFail ucsErrNotDeclared, lNode, Param:=GetNameText(lName)
        Exit Function
    End If
    If lSymbol = m_lProcSymbol And m_lResultSymbol <> 0 Then
        lSymbol = m_lResultSymbol
    End If
    If m_aSymbols(lSymbol).Kind <> ucsSymLocal And m_aSymbols(lSymbol).Kind <> ucsSymGlobal Then
        pvFail ucsErrNotVariable, lNode, Param:=GetNameText(lName)
        Exit Function
    End If
    If m_aSymbols(lSymbol).DataType = ucsTypNone Then
        m_uProc.HasErrors = True
        Exit Function
    End If
    m_uTree.Nodes(lNode).Symbol = lSymbol
    m_uTree.Nodes(lNode).DataType = m_aSymbols(lSymbol).DataType
    pvBindVariable = lSymbol
End Function

Private Function pvBindExpression(ByVal lNode As Long) As Boolean
    Dim lLeft           As Long
    Dim lRight          As Long
    Dim eCalc           As UcsDataTypeEnum
    Dim eResult         As UcsDataTypeEnum

    lLeft = m_uTree.Nodes(lNode).FirstChild
    Select Case m_uTree.Nodes(lNode).Kind
    Case ucsNodLiteral
        m_uTree.Nodes(lNode).Flags = ucsFlgConstant
        pvBindExpression = True
    Case ucsNodParen
        If lLeft <> 0 Then
            pvBindExpression = pvBindExpression(lLeft)
            m_uTree.Nodes(lNode).DataType = m_uTree.Nodes(lLeft).DataType
        End If
    Case ucsNodUnary
        If lLeft <> 0 Then
            pvBindExpression = pvBindExpression(lLeft)
            If pvBindExpression Then
                pvBindUnary lNode, lLeft
            End If
        End If
    Case ucsNodBinary
        If lLeft <> 0 Then
            lRight = m_uTree.Nodes(lLeft).NextNode
        End If
        If lRight <> 0 Then
            pvBindExpression = pvBindExpression(lLeft)
            pvBindExpression = pvBindExpression(lRight) And pvBindExpression
            If m_uTree.Nodes(lNode).Operator = ucsOprLike Or m_uTree.Nodes(lNode).Operator = ucsOprIs Then
                pvFailSupport lNode
                pvBindExpression = False
            End If
            If pvBindExpression Then
                GetBinaryTypes m_uTree.Nodes(lNode).Operator, m_uTree.Nodes(lLeft).DataType, m_uTree.Nodes(lRight).DataType, eCalc, eResult
                m_uTree.Nodes(lNode).DataType = eResult
            End If
        End If
    Case ucsNodName
        pvBindExpression = pvBindName(lNode)
    Case ucsNodCall, ucsNodMember
        pvBindExpression = pvBindCall(lNode)
        If pvBindExpression Then
            pvBindExpression = pvCheckValue(lNode)
        End If
    Case Else
        pvFailSupport lNode
    End Select
End Function

Private Sub pvBindUnary(ByVal lNode As Long, ByVal lOperand As Long)
    Dim eType           As UcsDataTypeEnum

    eType = GetUnaryType(m_uTree.Nodes(lNode).Operator, m_uTree.Nodes(lOperand).DataType)
    m_uTree.Nodes(lNode).DataType = eType
    If m_uTree.Nodes(lNode).Operator <> ucsOprNeg Or (m_uTree.Nodes(lOperand).Flags And ucsFlgConstant) = 0 Then
        Exit Sub
    End If
    '--- the lowest whole numbers have no positive counterpart
    Select Case eType
    Case ucsTypInt
        If m_uTree.Nodes(lOperand).Value = -32768 Or m_uTree.Nodes(lOperand).DataType <> ucsTypInt Then
            Exit Sub
        End If
    Case ucsTypLong
        If m_uTree.Nodes(lOperand).Value = &H80000000 Then
            Exit Sub
        End If
    Case ucsTypSng, ucsTypDbl
        If m_uTree.Nodes(lOperand).DataType = ucsTypStr Then
            Exit Sub
        End If
    Case Else
        Exit Sub
    End Select
    m_uTree.Nodes(lNode).Value = -m_uTree.Nodes(lOperand).Value
    m_uTree.Nodes(lNode).Flags = ucsFlgConstant
End Sub

Private Function pvBindName(ByVal lNode As Long) As Boolean
    Dim lName           As Long
    Dim lSymbol         As Long

    lName = m_uTree.Nodes(lNode).NameId
    lSymbol = pvFindSymbol(lName)
    If lSymbol = 0 Then
        pvFail ucsErrNotDeclared, lNode, Param:=GetNameText(lName)
        Exit Function
    End If
    Select Case m_aSymbols(lSymbol).Kind
    Case ucsSymLocal, ucsSymGlobal
        pvBindName = (pvBindVariable(lNode) <> 0)
    Case ucsSymConstant
        If pvEvaluateConstant(lSymbol) Then
            m_uTree.Nodes(lNode).DataType = m_aSymbols(lSymbol).DataType
            m_uTree.Nodes(lNode).Value = m_aSymbols(lSymbol).Value
            m_uTree.Nodes(lNode).Flags = ucsFlgConstant
            pvBindName = True
        End If
    Case ucsSymProcedure
        If lSymbol = m_lProcSymbol And m_lResultSymbol <> 0 Then
            pvBindName = (pvBindVariable(lNode) <> 0)
        ElseIf pvBindCall(lNode) Then
            pvBindName = pvCheckValue(lNode)
        End If
    Case ucsSymBuiltin
        If pvBindCall(lNode) Then
            pvBindName = pvCheckValue(lNode)
        End If
    Case ucsSymModule
        '--- Err alone is its number
        If FindBuiltin(GetNameText(lName) & ".Number") <> ucsBltNone Then
            pvBindName = pvBindArgumentsOf(FindBuiltin(GetNameText(lName) & ".Number"), lNode, lNode, 0)
        Else
            pvFail ucsErrNotVariable, lNode, Param:=GetNameText(lName)
        End If
    Case ucsSymConversion
        pvFail ucsErrArgumentCount, lNode, Param:=GetNameText(lName)
    Case Else
        pvFail ucsErrNotVariable, lNode, Param:=GetNameText(lName)
    End Select
End Function

Private Function pvCheckValue(ByVal lNode As Long) As Boolean
    Dim lCallee         As Long

    If m_uTree.Nodes(lNode).DataType <> ucsTypNone Then
        pvCheckValue = True
    Else
        lCallee = pvGetCallee(lNode)
        pvFail ucsErrNoValue, lCallee, Param:=GetNameText(m_uTree.Nodes(lCallee).NameId)
    End If
End Function

'--- a call without parentheses is only the name or member
Private Function pvGetCallee(ByVal lNode As Long) As Long
    pvGetCallee = lNode
    If m_uTree.Nodes(lNode).Kind = ucsNodCall Then
        pvGetCallee = m_uTree.Nodes(lNode).FirstChild
    End If
End Function

Private Function pvGetArgument(ByVal lNode As Long) As Long
    If m_uTree.Nodes(lNode).Kind = ucsNodCall Then
        pvGetArgument = m_uTree.Nodes(m_uTree.Nodes(lNode).FirstChild).NextNode
    End If
End Function

Private Function pvBindCall(ByVal lNode As Long) As Boolean
    Dim lCallee         As Long
    Dim lArg            As Long
    Dim lName           As Long
    Dim lSymbol         As Long

    lCallee = pvGetCallee(lNode)
    lArg = pvGetArgument(lNode)
    lName = m_uTree.Nodes(lCallee).NameId
    If m_uTree.Nodes(lCallee).Kind = ucsNodMember Then
        pvBindCall = pvBindBuiltin(lNode, lCallee, lArg)
        Exit Function
    ElseIf m_uTree.Nodes(lCallee).Kind <> ucsNodName Then
        pvFail ucsErrNotProcedure, lCallee, Param:=GetNameText(lName)
        Exit Function
    End If
    lSymbol = pvFindSymbol(lName)
    If lSymbol = 0 Then
        pvFail ucsErrNotDeclared, lCallee, Param:=GetNameText(lName)
        Exit Function
    End If
    Select Case m_aSymbols(lSymbol).Kind
    Case ucsSymProcedure
        m_uTree.Nodes(lNode).DataType = m_aSymbols(lSymbol).DataType
        pvBindCall = pvBindArguments(lCallee, lArg, m_uTree.Nodes(m_aSymbols(lSymbol).Node).FirstChild)
    Case ucsSymBuiltin
        pvBindCall = pvBindArgumentsOf(m_aSymbols(lSymbol).Index, lNode, lCallee, lArg)
        Exit Function
    Case ucsSymConversion
        m_uTree.Nodes(lNode).DataType = m_aSymbols(lSymbol).DataType
        If lArg = 0 Then
            pvFail ucsErrArgumentCount, lCallee, Param:=GetNameText(lName)
        ElseIf m_uTree.Nodes(lArg).NextNode <> 0 Then
            pvFail ucsErrArgumentCount, lCallee, Param:=GetNameText(lName)
        Else
            pvBindCall = pvBindExpression(lArg)
        End If
    Case Else
        pvFail ucsErrNotProcedure, lCallee, Param:=GetNameText(lName)
        Exit Function
    End Select
    m_uTree.Nodes(lCallee).Symbol = lSymbol
End Function

Private Function pvBindArguments(ByVal lCallee As Long, ByVal lArg As Long, ByVal lParam As Long) As Boolean
    Dim bResult         As Boolean

    bResult = True
    Do While lArg <> 0 And m_uTree.Nodes(lParam).Kind = ucsNodParameter
        If Not pvBindExpression(lArg) Then
            bResult = False
        ElseIf pvIsPassedByRef(lArg, lParam) And m_uTree.Nodes(lArg).DataType <> m_uTree.Nodes(lParam).DataType And m_uTree.Nodes(lParam).DataType <> ucsTypVar Then
            pvFail ucsErrByRefType, lArg, Param:=GetTypeText(m_uTree.Nodes(lParam).DataType)
            bResult = False
        End If
        lArg = m_uTree.Nodes(lArg).NextNode
        lParam = m_uTree.Nodes(lParam).NextNode
    Loop
    If lArg <> 0 Or m_uTree.Nodes(lParam).Kind = ucsNodParameter Then
        pvFail ucsErrArgumentCount, lCallee, Param:=GetNameText(m_uTree.Nodes(lCallee).NameId)
        bResult = False
    End If
    pvBindArguments = bResult
End Function

'--- only a variable is passed itself, the value of anything else goes to a temporary one
Private Function pvIsPassedByRef(ByVal lArg As Long, ByVal lParam As Long) As Boolean
    If (m_uTree.Nodes(lParam).Flags And ucsFlgByVal) = 0 Then
        pvIsPassedByRef = pvIsVariableNode(lArg)
    End If
End Function

Private Function pvBindBuiltin(ByVal lNode As Long, ByVal lCallee As Long, ByVal lArg As Long) As Boolean
    Dim lModule         As Long
    Dim sName           As String
    Dim lSymbol         As Long
    Dim eBuiltin        As UcsBuiltinEnum

    lModule = m_uTree.Nodes(lCallee).FirstChild
    sName = GetNameText(m_uTree.Nodes(lCallee).NameId)
    If m_uTree.Nodes(lModule).Kind = ucsNodName Then
        lSymbol = pvFindSymbol(m_uTree.Nodes(lModule).NameId)
        If lSymbol = 0 Then
            pvFail ucsErrNotDeclared, lModule, Param:=GetNameText(m_uTree.Nodes(lModule).NameId)
            Exit Function
        End If
        If m_aSymbols(lSymbol).Kind = ucsSymModule Then
            eBuiltin = FindBuiltin(GetNameText(m_uTree.Nodes(lModule).NameId) & "." & sName)
        End If
    End If
    If eBuiltin = ucsBltNone Then
        pvFail ucsErrNotDeclared, lCallee, Param:=sName
        Exit Function
    End If
    pvBindBuiltin = pvBindArgumentsOf(eBuiltin, lNode, lCallee, lArg)
End Function

'--- the arguments of a built-in function. Its number replaces the symbol of the callee
Private Function pvBindArgumentsOf(ByVal eBuiltin As UcsBuiltinEnum, ByVal lNode As Long, ByVal lCallee As Long, ByVal lArg As Long) As Boolean
    Dim uBuiltin        As UcsBuiltinType
    Dim lIdx            As Long
    Dim bResult         As Boolean

    GetBuiltin eBuiltin, uBuiltin
    If Not IsBuiltinReady(eBuiltin) Then
        pvFail ucsErrNotSupported, lCallee, Param:=uBuiltin.Name
        Exit Function
    End If
    m_uTree.Nodes(lCallee).Symbol = eBuiltin
    m_uTree.Nodes(lCallee).Flags = m_uTree.Nodes(lCallee).Flags Or ucsFlgBuiltin
    m_uTree.Nodes(lNode).DataType = uBuiltin.DataType
    bResult = True
    For lIdx = pvGetFirstParam(eBuiltin, lArg) To uBuiltin.ParamCount - 1
        If lArg = 0 Or m_uTree.Nodes(lArg).Kind = ucsNodOmitted Then
            If Not uBuiltin.Params(lIdx).IsOptional Then
                Exit For
            End If
        ElseIf Not pvBindExpression(lArg) Then
            bResult = False
        End If
        If lArg <> 0 Then
            lArg = m_uTree.Nodes(lArg).NextNode
        End If
    Next
    If lArg <> 0 Or lIdx < uBuiltin.ParamCount Then
        pvFail ucsErrArgumentCount, lCallee, Param:=GetNameText(m_uTree.Nodes(lCallee).NameId)
        bResult = False
    ElseIf uBuiltin.DataType = LNG_TYPE_SAME Then
        m_uTree.Nodes(lNode).DataType = GetSameType(m_uTree.Nodes(pvGetArgument(lNode)).DataType)
    End If
    pvBindArgumentsOf = bResult
End Function

'--- InStr alone has an optional parameter in front, the start, which is there only with three arguments
Private Function pvGetFirstParam(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As Long) As Long
    Dim lCount          As Long

    If eBuiltin = ucsBltInStr Or eBuiltin = ucsBltInStrB Then
        Do While lArg <> 0
            lCount = lCount + 1
            lArg = m_uTree.Nodes(lArg).NextNode
        Loop
        If lCount = 2 Then
            pvGetFirstParam = 1
        End If
    End If
End Function

'--- emitting

Private Sub pvEmitExpression(ByVal lNode As Long, ByVal eTarget As UcsDataTypeEnum)
    Dim eType           As UcsDataTypeEnum
    Dim lLeft           As Long

    eType = m_uTree.Nodes(lNode).DataType
    lLeft = m_uTree.Nodes(lNode).FirstChild
    If (m_uTree.Nodes(lNode).Flags And ucsFlgConstant) <> 0 Then
        pvEmitConstant m_uTree.Nodes(lNode).Value, eType, eTarget
        Exit Sub
    End If
    Select Case m_uTree.Nodes(lNode).Kind
    Case ucsNodParen
        pvEmitExpression lLeft, eTarget
        Exit Sub
    Case ucsNodUnary
        pvEmitExpression lLeft, eType
        If m_uTree.Nodes(lNode).Operator = ucsOprNot Then
            pvEmit ucsOpcNotBool - ucsTypBool + eType
        ElseIf eType = ucsTypDate Then
            pvEmit ucsOpcConvDbl, ucsTypDate
            pvEmit ucsOpcNegDbl
            pvEmit ucsOpcConvDate, ucsTypDbl
        Else
            pvEmit ucsOpcNegInt - ucsTypInt + eType
        End If
    Case ucsNodBinary
        pvEmitBinary lNode, lLeft, m_uTree.Nodes(lLeft).NextNode
    Case ucsNodName
        If pvIsVariableNode(lNode) Then
            pvEmitLoad m_uTree.Nodes(lNode).Symbol
        Else
            pvEmitCall lNode
        End If
    Case ucsNodCall, ucsNodMember
        pvEmitCall lNode
    End Select
    pvEmitConversion eType, eTarget
End Sub

Private Function pvIsVariableNode(ByVal lNode As Long) As Boolean
    If m_uTree.Nodes(lNode).Kind = ucsNodName And m_uTree.Nodes(lNode).Symbol <> 0 And (m_uTree.Nodes(lNode).Flags And ucsFlgBuiltin) = 0 Then
        Select Case m_aSymbols(m_uTree.Nodes(lNode).Symbol).Kind
        Case ucsSymLocal, ucsSymGlobal
            pvIsVariableNode = True
        End Select
    End If
End Function

Private Sub pvEmitBinary(ByVal lNode As Long, ByVal lLeft As Long, ByVal lRight As Long)
    Dim eCalc           As UcsDataTypeEnum
    Dim eResult         As UcsDataTypeEnum

    GetBinaryTypes m_uTree.Nodes(lNode).Operator, m_uTree.Nodes(lLeft).DataType, m_uTree.Nodes(lRight).DataType, eCalc, eResult
    pvEmitExpression lLeft, eCalc
    pvEmitExpression lRight, eCalc
    pvEmitOperator m_uTree.Nodes(lNode).Operator, eCalc
    If eResult = ucsTypDate Then
        pvEmitConversion eCalc, eResult
    End If
End Sub

Private Sub pvEmitOperator(ByVal eOperator As UcsOperatorEnum, ByVal eCalc As UcsDataTypeEnum)
    Select Case eOperator
    Case ucsOprAdd
        If eCalc = ucsTypStr Then
            pvEmit ucsOpcConcat, , -1
        Else
            pvEmit ucsOpcAddByte - ucsTypByte + eCalc, , -1
        End If
    Case ucsOprSub
        pvEmit ucsOpcSubByte - ucsTypByte + eCalc, , -1
    Case ucsOprMul
        pvEmit ucsOpcMulByte - ucsTypByte + eCalc, , -1
    Case ucsOprDiv
        pvEmit ucsOpcDivSng - ucsTypSng + eCalc, , -1
    Case ucsOprIDiv
        pvEmit ucsOpcIDivByte - ucsTypByte + eCalc, , -1
    Case ucsOprMod
        pvEmit ucsOpcModByte - ucsTypByte + eCalc, , -1
    Case ucsOprPow
        pvEmit ucsOpcPowDbl - ucsTypDbl + eCalc, , -1
    Case ucsOprConcat
        If eCalc = ucsTypVar Then
            pvEmit ucsOpcConcatVar, , -1
        Else
            pvEmit ucsOpcConcat, , -1
        End If
    Case ucsOprEq
        pvEmit ucsOpcEqBool - ucsTypBool + eCalc, , -1
    Case ucsOprNe
        pvEmit ucsOpcNeBool - ucsTypBool + eCalc, , -1
    Case ucsOprLt
        pvEmit ucsOpcLtBool - ucsTypBool + eCalc, , -1
    Case ucsOprLe
        pvEmit ucsOpcLeBool - ucsTypBool + eCalc, , -1
    Case ucsOprGt
        pvEmit ucsOpcGtBool - ucsTypBool + eCalc, , -1
    Case ucsOprGe
        pvEmit ucsOpcGeBool - ucsTypBool + eCalc, , -1
    Case ucsOprAnd
        pvEmit ucsOpcAndBool - ucsTypBool + eCalc, , -1
    Case ucsOprOr
        pvEmit ucsOpcOrBool - ucsTypBool + eCalc, , -1
    Case ucsOprXor
        pvEmit ucsOpcXorBool - ucsTypBool + eCalc, , -1
    Case ucsOprEqv
        pvEmit ucsOpcEqvBool - ucsTypBool + eCalc, , -1
    Case ucsOprImp
        pvEmit ucsOpcImpBool - ucsTypBool + eCalc, , -1
    End Select
End Sub

Private Sub pvEmitCall(ByVal lNode As Long)
    Dim lCallee         As Long
    Dim lArg            As Long
    Dim lSymbol         As Long
    Dim lParam          As Long
    Dim lCount          As Long
    Dim lResult         As Long

    lCallee = pvGetCallee(lNode)
    lArg = pvGetArgument(lNode)
    lSymbol = m_uTree.Nodes(lCallee).Symbol
    If m_uTree.Nodes(lNode).DataType <> ucsTypNone Then
        lResult = 1
    End If
    If (m_uTree.Nodes(lCallee).Flags And ucsFlgBuiltin) <> 0 Then
        pvEmitBuiltin lSymbol, lArg, lResult
        If GetBuiltinType(lSymbol) = LNG_TYPE_SAME Then
            pvEmitConversion ucsTypVar, m_uTree.Nodes(lNode).DataType
        End If
        Exit Sub
    ElseIf m_aSymbols(lSymbol).Kind = ucsSymConversion Then
        pvEmitExpression lArg, m_aSymbols(lSymbol).DataType
        Exit Sub
    End If
    lParam = m_uTree.Nodes(m_aSymbols(lSymbol).Node).FirstChild
    Do While lArg <> 0
        pvEmitArgument lArg, lParam
        lCount = lCount + 1
        lArg = m_uTree.Nodes(lArg).NextNode
        lParam = m_uTree.Nodes(lParam).NextNode
    Loop
    pvEmit ucsOpcCall, m_aSymbols(lSymbol).Index, lResult - lCount
End Sub

Private Sub pvEmitBuiltin(ByVal eBuiltin As UcsBuiltinEnum, ByVal lArg As Long, ByVal lResult As Long)
    Dim uBuiltin        As UcsBuiltinType
    Dim lFirst          As Long
    Dim lIdx            As Long

    GetBuiltin eBuiltin, uBuiltin
    lFirst = pvGetFirstParam(eBuiltin, lArg)
    If lFirst > 0 Then
        pvEmitConstant 1, ucsTypInt, ucsTypLong
    End If
    For lIdx = lFirst To uBuiltin.ParamCount - 1
        If m_uTree.Nodes(lArg).Kind = 0 Or m_uTree.Nodes(lArg).Kind = ucsNodOmitted Then
            If uBuiltin.Params(lIdx).IsMissing Then
                pvEmit ucsOpcPushSpecial, 2, 1
            Else
                pvEmitConstant uBuiltin.Params(lIdx).Value, uBuiltin.Params(lIdx).DataType, uBuiltin.Params(lIdx).DataType
            End If
        Else
            pvEmitExpression lArg, uBuiltin.Params(lIdx).DataType
        End If
        If lArg <> 0 Then
            lArg = m_uTree.Nodes(lArg).NextNode
        End If
    Next
    pvEmit ucsOpcCallBuiltin, eBuiltin, lResult - uBuiltin.ParamCount
End Sub

Private Sub pvEmitArgument(ByVal lArg As Long, ByVal lParam As Long)
    Dim eType           As UcsDataTypeEnum
    Dim lSymbol         As Long
    Dim lSlot           As Long

    eType = m_uTree.Nodes(lParam).DataType
    If pvIsPassedByRef(lArg, lParam) Then
        lSymbol = m_uTree.Nodes(lArg).Symbol
        If m_aSymbols(lSymbol).Kind = ucsSymGlobal Then
            pvEmit ucsOpcPushGlobalRef, m_aSymbols(lSymbol).Index, 1
        ElseIf m_aSymbols(lSymbol).IsByRef Then
            pvEmit ucsOpcPushParamRef, m_aSymbols(lSymbol).Index, 1
        Else
            pvEmit ucsOpcPushLocalRef, m_aSymbols(lSymbol).Index, 1
        End If
        If m_uTree.Nodes(lArg).DataType <> eType Then
            pvEmit ucsOpcRefToVar, m_uTree.Nodes(lArg).DataType
            lSlot = pvAddLocal(vbNullString, eType, Role:=LNG_ROLE_TEMP + pvCountTemps())
            '--- a Variant that still refers to a variable would pass the new value on to it
            pvEmit ucsOpcClearLocal, lSlot
            pvEmit ucsOpcStoreLocalVar, lSlot, -1
            pvEmit ucsOpcPushLocalRef, lSlot, 1
        End If
        Exit Sub
    End If
    pvEmitExpression lArg, eType
    If (m_uTree.Nodes(lParam).Flags And ucsFlgByVal) = 0 Then
        lSlot = pvAddLocal(vbNullString, eType, Role:=LNG_ROLE_TEMP + pvCountTemps())
        pvEmit ucsOpcStoreLocalBool - ucsTypBool + eType, lSlot, -1
        pvEmit ucsOpcPushLocalRef, lSlot, 1
    End If
End Sub

Private Function pvCountTemps() As Long
    Dim lIdx            As Long

    For lIdx = m_uProc.LocalCount - 1 To 0 Step -1
        If m_uProc.Locals(lIdx).Statement = m_uProc.StatementCount And m_uProc.Locals(lIdx).Role >= LNG_ROLE_TEMP Then
            pvCountTemps = pvCountTemps + 1
        End If
    Next
End Function

Private Sub pvEmitLoad(ByVal lSymbol As Long)
    With m_aSymbols(lSymbol)
        If .Kind = ucsSymGlobal Then
            pvEmit ucsOpcLoadGlobalBool - ucsTypBool + .DataType, .Index, 1
        ElseIf .IsByRef Then
            pvEmit ucsOpcLoadRefBool - ucsTypBool + .DataType, .Index, 1
        Else
            pvEmit ucsOpcLoadLocalBool - ucsTypBool + .DataType, .Index, 1
        End If
    End With
End Sub

Private Sub pvEmitStore(ByVal lSymbol As Long)
    With m_aSymbols(lSymbol)
        If .Kind = ucsSymGlobal Then
            pvEmit ucsOpcStoreGlobalBool - ucsTypBool + .DataType, .Index, -1
        ElseIf .IsByRef Then
            pvEmit ucsOpcStoreRefBool - ucsTypBool + .DataType, .Index, -1
        Else
            pvEmit ucsOpcStoreLocalBool - ucsTypBool + .DataType, .Index, -1
        End If
    End With
End Sub

Private Sub pvEmitConversion(ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum)
    If eFrom <> eTo Then
        pvEmit ucsOpcConvBool - ucsTypBool + eTo, eFrom
    End If
End Sub

Private Sub pvEmitConstant(vValue As Variant, ByVal eType As UcsDataTypeEnum, ByVal eTarget As UcsDataTypeEnum)
    Dim vTyped          As Variant

    vTyped = vValue
    If eType <> eTarget Then
        If pvConvertConstant(vTyped, eType, eTarget) Then
            eType = eTarget
        End If
    End If
    Select Case eType
    Case ucsTypBool, ucsTypByte, ucsTypInt, ucsTypLong
        pvEmit ucsOpcPushBool - ucsTypBool + eType, CLng(vTyped), 1
    Case ucsTypVar
        pvEmit ucsOpcPushSpecial, Abs(IsNull(vTyped)), 1
    Case Else
        pvEmit ucsOpcPushBool - ucsTypBool + eType, pvAddConstant(vTyped), 1
    End Select
    pvEmitConversion eType, eTarget
End Sub

'--- converts whole numbers and floating point literals that fit, the rest is left for run time
Private Function pvConvertConstant(vValue As Variant, ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum) As Boolean
    Select Case eFrom
    Case ucsTypByte, ucsTypInt, ucsTypLong
        pvConvertConstant = True
        Select Case eTo
        Case ucsTypByte
            pvConvertConstant = (vValue >= 0 And vValue <= 255)
            If pvConvertConstant Then
                vValue = CByte(vValue)
            End If
        Case ucsTypInt
            pvConvertConstant = (vValue >= -32768 And vValue <= 32767)
            If pvConvertConstant Then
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
            pvConvertConstant = False
        End Select
    Case ucsTypDbl
        If eTo = ucsTypSng Then
            pvConvertConstant = (Abs(vValue) < 3E+38)
            If pvConvertConstant Then
                vValue = CSng(vValue)
            End If
        ElseIf eTo = ucsTypCur Then
            pvConvertConstant = (Abs(vValue) < 900000000000000#)
            If pvConvertConstant Then
                vValue = CCur(vValue)
            End If
        End If
    End Select
End Function

Private Function pvAddConstant(vValue As Variant) As Long
    Dim lIdx            As Long

    For lIdx = 0 To m_uProc.ConstantCount - 1
        If VarType(m_uProc.Constants(lIdx)) = VarType(vValue) Then
            If m_uProc.Constants(lIdx) = vValue Then
                pvAddConstant = lIdx
                Exit Function
            End If
        End If
    Next
    If m_uProc.ConstantCount > UBound(m_uProc.Constants) Then
        ReDim Preserve m_uProc.Constants(0 To 2 * m_uProc.ConstantCount - 1) As Variant
    End If
    m_uProc.Constants(m_uProc.ConstantCount) = vValue
    pvAddConstant = m_uProc.ConstantCount
    m_uProc.ConstantCount = m_uProc.ConstantCount + 1
End Function

Private Sub pvEmit(ByVal eOpcode As UcsOpcodeEnum, Optional ByVal Operand As Long, Optional ByVal StackChange As Long)
    If m_uProc.CodeSize + 2 > UBound(m_uProc.Code) Then
        ReDim Preserve m_uProc.Code(0 To 2 * UBound(m_uProc.Code) + 1) As Long
    End If
    m_uProc.Code(m_uProc.CodeSize) = eOpcode
    m_uProc.CodeSize = m_uProc.CodeSize + 1
    If GetOpcodeOperand(eOpcode) <> ucsOpdNone Then
        m_uProc.Code(m_uProc.CodeSize) = Operand
        m_uProc.CodeSize = m_uProc.CodeSize + 1
    End If
    m_lStack = m_lStack + StackChange
    If m_lStack > m_uProc.MaxStack Then
        m_uProc.MaxStack = m_lStack
    End If
End Sub

Private Sub pvEmitJump(ByVal eOpcode As UcsOpcodeEnum, ByVal lLabel As Long, Optional ByVal StackChange As Long)
    pvEmit eOpcode, , StackChange
    m_lFixups = m_lFixups + 1
    If m_lFixups > UBound(m_aFixups) Then
        ReDim Preserve m_aFixups(1 To 2 * m_lFixups) As UcsFixupType
    End If
    m_aFixups(m_lFixups).Position = m_uProc.CodeSize - 1
    m_aFixups(m_lFixups).Label = lLabel
End Sub

Private Function pvAddLabel() As Long
    m_lLabels = m_lLabels + 1
    If m_lLabels > UBound(m_aLabels) Then
        ReDim Preserve m_aLabels(1 To 2 * m_lLabels) As Long
    End If
    pvAddLabel = m_lLabels
End Function

Private Sub pvPlaceLabel(ByVal lLabel As Long)
    m_aLabels(lLabel) = m_uProc.CodeSize
End Sub
