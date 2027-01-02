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

'--- files and imports
Private Const STR_FILE_EXTENSION        As String = ".veb"
Private Const STR_OBJECT_FILE           As String = ".obj"
Private Const STR_RUNTIME_LIBRARY       As String = "msvbvm60"
Private Const STR_ERR_OBJECT            As String = "ErrObject"
Private Const STR_AUTO_IMPORTS          As String = "Console App " & STR_ERR_OBJECT
Private Const STR_APP_OBJECT            As String = "App"
Private Const STR_RUNTIME_FILES         As String = "mdCabinet mdErrors mdFileNumbers mdResourceFile mdOwnDates mdOwnFiles mdOwnMemory mdOwnNative mdOwnNumbers mdOwnProgram mdOwnSystem mdOwnText"
Private Const STR_LIBRARY_FILES         As String = "mdOwnLibrary mdRegistration"
Private Const STR_RUNTIME_CONSTANTS     As String = "#Const STUB = 1" & vbCrLf & "#Const OWN = 1" & vbCrLf
Private Const LNG_MAX_IMPORTS           As Long = 10000
'--- attributes
Private Const STR_APP_ATTRIBUTES        As String = " Comments CompanyName FileDescription Icon LargeAddressAware LegalCopyright LegalTrademarks Manifest MaxMethodAddresses ProductName ProjectName ResFile ThreadingModel Title Type Version Windowed "
Private Const STR_ATTRIBUTES            As String = " VB_Base VB_Control VB_Creatable VB_Customizable VB_Description VB_Exposed VB_Ext_KEY VB_GlobalNameSpace VB_HelpID VB_InterfaceId VB_Invoke_Func VB_Invoke_Property VB_Invoke_PropertyPut VB_Invoke_PropertyPutRef VB_MemberFlags VB_Name VB_PredeclaredId VB_ProcData VB_TemplateDerived VB_UserMemId VB_VarDescription VB_VarHelpID VB_VarMemberFlags VB_VarProcData VB_VarUserMemId "
'--- names
Private Const STR_OBJECT_EVENT          As String = "BaseObject"
Private Const STR_OWN_EVENT             As String = "BaseOwn"
Private Const STR_ARGUMENTS             As String = " Arguments"
Private Const STR_OBJECT_ADDRESS        As String = "ObjPtr"
Private Const STR_VARIABLE_ADDRESS      As String = "VarPtr"
Private Const STR_ANY_TYPE              As String = "As Any"
Private Const LNG_PARAMETER_SIZE        As Long = 8
Private Const STR_TEXT_ADDRESS          As String = "StrPtr"
Private Const LNG_MAX_BASES             As Long = 5
Private Const LNG_FORM_SLOTS            As Long = 439
Private Const LNG_CONTROL_SLOTS         As Long = 482
Private Const LNG_PAGE_SLOTS            As Long = 445
Private Const LNG_INTERFACE_SLOTS       As Long = 3
Private Const STR_LOAD_ELEMENT          As String = "LoadElement"
Private Const STR_UNLOAD_ELEMENT        As String = "UnloadElement"
Private Const STR_STATEMENT             As String = "Veb__Statement"
Private Const STR_IID_IUNKNOWN          As String = "{00000000-0000-0000-C000-000000000046}"
'--- messages
Private Const STR_ERR_EVALUATE          As String = "Cannot be calculated here"
Private Const STR_PROGRESS              As String = "Compiling"

'--- options
Private m_bBuilding                 As Boolean
Private m_bIsLibrary                As Boolean
Private m_bNeedsTables              As Boolean
Private m_bUsesAddresses            As Boolean
Private m_bTesting                  As Boolean
Private m_bX64                      As Boolean
Private m_bIsNative                 As Boolean
Private m_bKeepState                As Boolean
Private m_cSettings                 As Collection
Private m_cProjects                 As Collection
'--- progress
Private m_dblLoaded                 As Double
Private m_dblLoadShare              As Double
'--- texts
Private m_aTexts()                  As UcsTextType
Private m_lTexts                    As Long
Private m_aUnitTexts()              As String
Private m_aStamps()                 As String
'--- result
Private m_uProgram                  As UcsProgram
Private m_uDiags                    As UcsDiagnostics
Private m_uWarnings                 As UcsDiagnostics
Private m_cTests                    As Collection
Private m_aEvents()                 As Collection
'--- object files
Private m_sObjectDll                As String
Private m_lObjectNode               As Long
Private m_bObjectFailed             As Boolean
'--- current procedure
Private m_aLoops()                  As UcsLoopType
Private m_lLoops                    As Long
Private m_aNamedLabels()            As UcsNamedLabelType
Private m_lNamedLabels              As Long
Private m_bHasJumps                 As Boolean
Private m_bHasGoSubs                As Boolean
Private m_aReturns()                As Long
Private m_lReturns                  As Long
Private m_lReturnLabel              As Long
Private m_lReturnStack              As Long
Private m_lReturnSlot               As Long
Private m_bStaticLocals             As Boolean
'--- kept program
Private m_lState                    As Long
Private m_lEvaluator                As Long
Private m_uScope                    As UcsScopeType
Private m_uCompiled                 As UcsProcedure
Private m_bSameStatics              As Boolean
Private m_bReuseStatics             As Boolean

Private Type UcsLoopType
    NameId              As Long
    ExitLabel           As Long
End Type

'--- a text that is used instead of the one on the disk
Private Type UcsTextType
    File                As String
    Text                As String
End Type

'--- the variables that the procedure STR_EVALUATE can use, with the types and files of the debugger
Private Type UcsScopeType
    Types()             As UcsTypeInfo
    Files()             As String
    Locals()            As UcsVariable
    LocalCount          As Long
    WithName            As String
End Type

'--- a label of the source; Label is its number in mdEmitter
Private Type UcsNamedLabelType
    NameId              As Long
    Label               As Long
    Node                As Long
    IsPlaced            As Boolean
End Type

'=========================================================================
' Methods
'=========================================================================

Public Function CompileFile(sFile As String, Optional ByVal Debugging As Boolean, Optional ByVal Building As Boolean, Optional ByVal IsLibrary As Boolean, Optional ByVal Testing As Boolean, Optional ByVal IsX64 As Boolean, Optional ByVal KeepState As Boolean, Optional ByVal IsNative As Boolean) As Boolean
    Dim sText           As String

    m_bBuilding = Building
    m_bIsLibrary = IsLibrary
    m_bTesting = Testing
    m_bX64 = IsX64
    m_bIsNative = IsNative
    m_bKeepState = KeepState
    m_lState = 0
    m_lEvaluator = 0
    If pvReadText(sFile, sText) Then
        CompileFile = CompileText(sFile, sText, Debugging:=Debugging)
    Else
        ReDim m_uProgram.Files(1 To 1) As String
        m_uProgram.Files(1) = sFile
        AddDiagnostic m_uDiags, ucsErrCannotRead, 1, 1, Param:=sFile
    End If
End Function

'--- after errors the program is complete except for the procedures with HasErrors
Public Function CompileText(sFile As String, sText As String, Optional ByVal Debugging As Boolean) As Boolean
    g_bDebug = Debugging
    g_bTesting = m_bTesting
#If Win64 Then
    '--- it runs programs in its own process
    g_bX64 = True
#Else
    g_bX64 = m_bX64
#End If
    g_eAddressType = ucsTypNone
    InitSymbols
    InitTypeLibs
    Set m_cSettings = New Collection
    m_bNeedsTables = False
    m_bUsesAddresses = False
    Set m_cProjects = New Collection
    m_dblLoaded = 0
    m_dblLoadShare = 1
    pvLoadUnit sFile, sText
    '--- what the compiler loads by itself is not counted
    m_dblLoadShare = 0
    m_bIsLibrary = m_bIsLibrary Or (UCase$(frGetSetting("Type")) = "DLL")
    pvLoadLibraries
    PrepareViews
    If m_bKeepState Then
        g_eQuery = ucsQryNotes
    End If
    If g_eQuery <> ucsQryNone Then
        InitQuery
    End If
    pvCompileProgram
    If m_bKeepState Then
        g_eQuery = ucsQryNone
    ElseIf g_eQuery <> ucsQryNone Then
        FinishQuery m_aUnitTexts
    End If
    pvCheckAttributes 1
    SortDiagnostics g_uDiags
    SortDiagnostics g_uWarnings
    m_uDiags = g_uDiags
    m_uWarnings = g_uWarnings
    If m_bKeepState Then
        m_lState = g_lState
    Else
        m_uProgram = g_uOutput
        TerminateSymbols
    End If
    CompileText = (m_uDiags.Count = 0)
End Function

'--- True until another program is compiled, after CompileFile with KeepState
Friend Property Get frHasState() As Boolean
    frHasState = (m_lState <> 0 And m_lState = g_lState)
End Property

'--- what a name of the kept program means, for GetQueryPlaces
Friend Sub frAskNotes(ByVal eQuery As UcsQueryEnum, sFile As String, ByVal lLine As Long, ByVal lColumn As Long)
    AskNotes eQuery, sFile, lLine, lColumn, m_aUnitTexts
    g_lUnit = 1
    g_eClass = ucsTypNone
End Sub

'--- compiles the text of the procedure STR_EVALUATE as if it was in this file and class of the kept program. The class is
'--- one of frSetScope. Only the first error is returned
Friend Function frCompileEvaluator(ByVal lUnit As Long, ByVal eClass As UcsDataTypeEnum, sText As String, uProcedure As UcsProcedure, sError As String, Optional ByVal OnlyReads As Boolean) As Boolean
    Dim uEmpty          As UcsProcedure
    Dim lDiags          As Long
    Dim lWarnings       As Long

    uProcedure = uEmpty
    lDiags = g_uDiags.Count
    lWarnings = g_uWarnings.Count
    g_eAddressType = ucsTypNone
    g_bOnlyReads = OnlyReads
    g_bHasCalls = False
    If pvCompileAgain(lUnit, pvFindScopeType(eClass), sText, 0) Then
        uProcedure = g_uOutput.Procedures(m_lEvaluator)
    End If
    g_bOnlyReads = False
    sError = pvFindFirstError(lDiags + 1)
    frCompileEvaluator = (uProcedure.CodeSize > 0 And g_uDiags.Count = lDiags)
    g_uDiags.Count = lDiags
    g_uWarnings.Count = lWarnings
    If m_lEvaluator <> 0 Then
        g_uOutput.Procedures(m_lEvaluator) = uEmpty
    End If
End Function

'--- compiles a text with one procedure, as a part of this file and class of the kept program. The program does not
'--- change, except for the types and library methods that were not used before. A query looks in the text too
Private Function pvCompileAgain(ByVal lUnit As Long, ByVal eClass As UcsDataTypeEnum, sText As String, ByVal lSkipped As Long) As Boolean
    Dim lSymbols        As Long
    Dim lUnits          As Long
    Dim lTokens         As Long
    Dim lNodes          As Long
    Dim lGlobals        As Long
    Dim lFields         As Long
    Dim lMethod         As Long
    Dim uTree           As UcsSyntaxTree
    Dim lNode           As Long
    Dim bEvaluator      As Boolean

    lSymbols = g_lSymbols
    lUnits = g_lUnits
    lTokens = g_uTree.TokenCount
    lNodes = g_uTree.NodeCount
    lGlobals = g_uOutput.GlobalCount
    If eClass <> ucsTypNone Then
        lFields = g_uOutput.Types(eClass).FieldCount
    End If
    lMethod = 1
    Do While GetUsedMethod(lMethod) <> 0
        lMethod = lMethod + 1
    Loop
    ParseSource sText, uTree, g_uDiags
    '--- a copy of the name, because the array grows
    AddUnit uTree, CStr(g_aUnits(lUnit).FileName)
    ReDim Preserve m_aUnitTexts(1 To g_lUnits) As String
    m_aUnitTexts(g_lUnits) = sText
    If g_eQuery <> ucsQryNone Then
        ExtendQuery g_lUnits, lSkipped
    End If
    lNode = pvFindProcedureNode(g_aUnits(g_lUnits).Root)
    g_lUnit = lUnit
    g_eClass = eClass
    If lNode <> 0 Then
        bEvaluator = (GetNodeName(lNode) = STR_EVALUATE)
        If m_lEvaluator = 0 Then
            m_lEvaluator = AllocProcedure(lNode)
        End If
        g_uTree.Nodes(lNode).Index = m_lEvaluator
        If bEvaluator Then
            pvCompileEvaluator lNode
        Else
            pvCompileChanged lNode
        End If
        pvCompileAgain = True
    End If
    pvCheckAttributes lNodes + 1
    If g_eQuery <> ucsQryNone Then
        FinishQueryAt lUnit, eClass, m_aUnitTexts
    End If
    g_lUnit = 1
    g_eClass = ucsTypNone
    RemoveLocals lSymbols + 1
    g_lUnits = lUnits
    ReDim Preserve m_aUnitTexts(1 To lUnits) As String
    If Not bEvaluator Then
        '--- new static variables, and objects of type libraries that need a variable
        If g_uOutput.GlobalCount <> lGlobals Then
            g_uOutput.GlobalCount = lGlobals
            m_bSameStatics = False
        End If
        If eClass <> ucsTypNone Then
            If g_uOutput.Types(eClass).FieldCount <> lFields Then
                g_uOutput.Types(eClass).FieldCount = lFields
                m_bSameStatics = False
            End If
        End If
    End If
    If GetUsedMethod(lMethod) = 0 Then
        g_uTree.TokenCount = lTokens
        g_uTree.NodeCount = lNodes
    End If
    Do While GetUsedMethod(lMethod) <> 0
        pvCompileMethod GetUsedMethod(lMethod)
        lMethod = lMethod + 1
    Loop
End Function

'--- the first one with a name, also in a class
Private Function pvFindProcedureNode(ByVal lParent As Long) As Long
    Dim lNode           As Long

    lNode = g_uTree.Nodes(lParent).FirstChild
    Do While lNode <> 0 And pvFindProcedureNode = 0
        If g_uTree.Nodes(lNode).Kind = ucsNodProcedure And g_uTree.Nodes(lNode).NameId <> 0 Then
            pvFindProcedureNode = lNode
        ElseIf g_uTree.Nodes(lNode).Kind = ucsNodClass Then
            pvFindProcedureNode = pvFindProcedureNode(lNode)
        End If
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Function

'--- takes the place of the one with its name in the program, if there is such a one. Its code goes to m_lEvaluator
Private Sub pvCompileChanged(ByVal lNode As Long)
    Dim lSymbol         As Long
    Dim lStatics        As Long
    Dim lIdx            As Long
    Dim lCount          As Long
    Dim uEmpty          As UcsProcedure

    lSymbol = FindDeclared(g_uTree.Nodes(lNode).NameId, g_lUnit, g_eClass)
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).Kind <> ucsSymProcedure Or g_aSymbols(lSymbol).IsEvent Then
            lSymbol = 0
        End If
    End If
    If lSymbol = 0 Then
        lSymbol = AddSymbol(ucsSymProcedure, g_uTree.Nodes(lNode).NameId, lNode)
        LinkSymbol lSymbol
        g_aSymbols(lSymbol).Index = m_lEvaluator
    End If
    g_uTree.Nodes(lNode).Symbol = lSymbol
    pvResolveSignature lNode
    g_bModuleScope = False
    lStatics = g_lSymbols
    m_bReuseStatics = True
    pvDeclareStatics lNode, g_uTree.Nodes(lNode).LastChild, (g_uTree.Nodes(lNode).Flags And ucsFlgStatic) <> 0
    m_bReuseStatics = False
    g_bModuleScope = True
    '--- the symbols of constants are there only once more
    For lIdx = lStatics + 1 To g_lSymbols
        If g_aSymbols(lIdx).Kind <> ucsSymConstant Then
            lCount = lCount + 1
        End If
    Next
    m_bSameStatics = (lCount = pvCountStatics(pvGetProcedureName(lNode) & "."))
    RemoveLocals g_lSymbols + 1
    pvCompileProcedure lNode, 0
    m_uCompiled = g_uOutput.Procedures(m_lEvaluator)
    '--- nothing can call it
    g_uOutput.Procedures(m_lEvaluator) = uEmpty
End Sub

'--- the number of the static variable that the program already has, or a new one
Private Function pvAddStatic(ByVal lNode As Long, sName As String, ByVal eType As UcsDataTypeEnum) As Long
    Dim lIdx            As Long

    If m_bReuseStatics And g_eClass = ucsTypNone Then
        For lIdx = 0 To g_uOutput.GlobalCount - 1
            With g_uOutput.Globals(lIdx)
                If .File = g_lUnit And .DataType = eType Then
                    If StrComp(.Name, sName, vbTextCompare) = 0 Then
                        pvAddStatic = lIdx
                        Exit Function
                    End If
                End If
            End With
        Next
    ElseIf m_bReuseStatics Then
        For lIdx = 1 To g_uOutput.Types(g_eClass).FieldCount
            With g_uOutput.Types(g_eClass).Fields(lIdx)
                If .DataType = eType Then
                    If .IsNew = pvIsNew(lNode) Then
                        If StrComp(.Name, sName, vbTextCompare) = 0 Then
                            pvAddStatic = lIdx
                            Exit Function
                        End If
                    End If
                End If
            End With
        Next
    End If
    If g_eClass = ucsTypNone Then
        pvAddStatic = AddProgramVariable(sName, eType)
    Else
        pvAddStatic = AddField(g_eClass, 0, sName, eType, False, pvIsNew(lNode))
    End If
End Function

Private Function pvCountStatics(sPrefix As String) As Long
    Dim lIdx            As Long

    If g_eClass = ucsTypNone Then
        For lIdx = 0 To g_uOutput.GlobalCount - 1
            If g_uOutput.Globals(lIdx).File = g_lUnit Then
                If StrComp(Left$(g_uOutput.Globals(lIdx).Name, Len(sPrefix)), sPrefix, vbTextCompare) = 0 Then
                    pvCountStatics = pvCountStatics + 1
                End If
            End If
        Next
    Else
        For lIdx = 1 To g_uOutput.Types(g_eClass).FieldCount
            If StrComp(Left$(g_uOutput.Types(g_eClass).Fields(lIdx).Name, Len(sPrefix)), sPrefix, vbTextCompare) = 0 Then
                pvCountStatics = pvCountStatics + 1
            End If
        Next
    End If
End Function

'--- not a method of the class, but it can use everything in it
Private Sub pvCompileEvaluator(ByVal lNode As Long)
    Dim lSymbol         As Long

    lSymbol = AddSymbol(ucsSymProcedure, g_uTree.Nodes(lNode).NameId, lNode)
    LinkSymbol lSymbol
    g_aSymbols(lSymbol).Index = m_lEvaluator
    pvResolveSignature lNode
    g_bModuleScope = False
    pvDeclareStatics lNode, g_uTree.Nodes(lNode).LastChild, False
    g_bModuleScope = True
    RemoveLocals g_lSymbols + 1
    pvCompileProcedure lNode, 0
End Sub

Private Function pvFindFirstError(ByVal lFirst As Long) As String
    Dim lIdx            As Long
    Dim lBest           As Long

    pvFindFirstError = STR_ERR_EVALUATE
    For lIdx = lFirst To g_uDiags.Count
        If lBest = 0 Then
            lBest = lIdx
        ElseIf g_uDiags.Items(lIdx).Line < g_uDiags.Items(lBest).Line Or (g_uDiags.Items(lIdx).Line = g_uDiags.Items(lBest).Line And g_uDiags.Items(lIdx).Column < g_uDiags.Items(lBest).Column) Then
            lBest = lIdx
        End If
        pvFindFirstError = g_uDiags.Items(lBest).Text
    Next
End Function

'--- what fits at a place in a newer text of a file, or what a name there means. Only the procedure around the place is
'--- compiled. IsStatement is True if the text is from PrepareNames or PrepareCall. False without an answer: when another
'--- file or program was compiled, or without IsStale when something has changed outside of procedures
Friend Function frAskChanged(ByVal eQuery As UcsQueryEnum, sFile As String, sText As String, ByVal lLine As Long, ByVal lColumn As Long, ByVal IsStatement As Boolean, ByVal IsStale As Boolean) As Boolean
    Dim lUnit           As Long
    Dim aLines()        As String
    Dim lFirst          As Long
    Dim eClass          As UcsDataTypeEnum
    Dim sSource         As String
    Dim lSkipped        As Long
    Dim aOld()          As String
    Dim aMap()          As Long
    Dim lOld            As Long
    Dim lDiags          As Long
    Dim lWarnings       As Long
    Dim aPlaces()       As UcsPlace
    Dim lPlaces         As Long
    Dim sName           As String

    If Not frHasState Then
        Exit Function
    End If
    lUnit = pvFindUnit(sFile)
    If lUnit = 0 Then
        Exit Function
    End If
    SplitLines sText, aLines
    If Not IsStale Then
        If Not pvHasSameNames(lUnit, aLines) Then
            Exit Function
        End If
    End If
    If IsStatement Then
        '--- on the first of its lines
        Do While lLine > 1 And LenB(Trim$(aLines(lLine))) = 0
            lLine = lLine - 1
        Loop
    End If
    lFirst = FindProcedureLine(aLines, lLine)
    eClass = pvFindClassType(lUnit, FindClassName(aLines, IIf(lFirst <> 0, lFirst, lLine)))
    lDiags = g_uDiags.Count
    lWarnings = g_uWarnings.Count
    If lFirst <> 0 And eQuery = ucsQryUse Then
        If lLine < lFirst + CountHeaderLines(aLines, lFirst) Then
            '--- a name in a declaration, also of the events that it is connected to
            lFirst = 0
        End If
    End If
    If eQuery = ucsQryTypes Or eQuery = ucsQryEvents Then
        StartQuery eQuery, sFile, lLine, lColumn
        FinishQueryAt lUnit, eClass, m_aUnitTexts
    ElseIf lFirst <> 0 Then
        sSource = GetProcedureText(aLines, lFirst, IIf(eClass <> ucsTypNone, FindClassName(aLines, lFirst), vbNullString), lSkipped)
        StartQuery eQuery, sFile, lLine - lSkipped, lColumn
        pvCompileAgain lUnit, eClass, sSource, lSkipped
    Else
        If Not IsStatement Then
            pvMapUnit aLines, m_aUnitTexts(lUnit), aMap
            If lLine <= UBound(aMap) Then
                lOld = aMap(lLine)
            End If
        End If
        If lOld <> 0 Then
            AskNotes eQuery, sFile, lOld, lColumn, m_aUnitTexts
        Else
            sSource = GetModuleText(aLines, lLine, STR_STATEMENT, lSkipped)
            StartQuery eQuery, sFile, lLine - lSkipped, lColumn
            pvCompileAgain lUnit, eClass, sSource, lSkipped
        End If
    End If
    g_eQuery = ucsQryNone
    g_lUnit = 1
    g_eClass = ucsTypNone
    g_uDiags.Count = lDiags
    g_uWarnings.Count = lWarnings
    If eQuery = ucsQryUse Then
        '--- the declaration can be below a change, in this file or in another one
        GetQueryPlaces aPlaces, lPlaces, sName
        If lPlaces > 0 Then
            lFirst = pvFindUnit(aPlaces(1).File)
            sName = sText
            If lFirst = lUnit Or pvGetNewText(lFirst, sName) Then
                SplitLines m_aUnitTexts(lFirst), aOld
                pvMapUnit aOld, sName, aMap
                MovePlaces aPlaces(1).File, aMap
            End If
        End If
    End If
    frAskChanged = True
End Function

'--- what a name of the kept program means and where it is. False if some text is not the one that was compiled. An empty
'--- text is the one of frAddText or of the file
Friend Function frAskSame(ByVal eQuery As UcsQueryEnum, sFile As String, ByVal lLine As Long, ByVal lColumn As Long, sText As String) As Boolean
    Dim lUnit           As Long
    Dim lIdx            As Long
    Dim sNew            As String

    lUnit = pvFindUnit(sFile)
    If lUnit = 0 Then
        Exit Function
    ElseIf LenB(sText) <> 0 And sText <> m_aUnitTexts(lUnit) Then
        Exit Function
    End If
    For lIdx = 1 To g_lUnits
        If lIdx <> lUnit Or LenB(sText) = 0 Then
            If pvGetNewText(lIdx, sNew) Then
                Exit Function
            End If
        End If
    Next
    frAskNotes eQuery, sFile, lLine, lColumn
    frAskSame = True
End Function

'--- the same for a statement that is alone, in a file and class of the kept program
Friend Sub frAskStatement(ByVal eQuery As UcsQueryEnum, ByVal lUnit As Long, ByVal eClass As UcsDataTypeEnum, sStatement As String, ByVal lColumn As Long)
    Dim lDiags          As Long
    Dim lWarnings       As Long

    lDiags = g_uDiags.Count
    lWarnings = g_uWarnings.Count
    StartQuery eQuery, CStr(g_aUnits(lUnit).FileName), 2, lColumn
    pvCompileAgain lUnit, eClass, "Private Sub " & STR_STATEMENT & "()" & vbCrLf & sStatement & vbCrLf & "End Sub", 0
    g_eQuery = ucsQryNone
    g_uDiags.Count = lDiags
    g_uWarnings.Count = lWarnings
End Sub

'--- how the names in these lines of a newer text of a file are written where they are declared, also in the newer texts of
'--- the other files. The lines get them
Friend Sub frFixCases(sFile As String, aLines() As String, ByVal lFirst As Long, ByVal lLast As Long)
    Dim lUnit           As Long
    Dim lProcedure      As Long
    Dim sSource         As String
    Dim lSkipped        As Long
    Dim eClass          As UcsDataTypeEnum
    Dim lDiags          As Long
    Dim lWarnings       As Long
    Dim aCases()        As UcsCaseType
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim cTexts          As Collection

    lUnit = pvFindUnit(sFile)
    If lUnit = 0 Then
        Exit Sub
    End If
    lDiags = g_uDiags.Count
    lWarnings = g_uWarnings.Count
    lProcedure = FindProcedureLine(aLines, lFirst)
    eClass = pvFindClassType(lUnit, FindClassName(aLines, IIf(lProcedure <> 0, lProcedure, lFirst)))
    If lProcedure <> 0 Then
        sSource = GetProcedureText(aLines, lProcedure, IIf(eClass <> ucsTypNone, FindClassName(aLines, lProcedure), vbNullString), lSkipped)
    ElseIf LenB(GetBlockWord(aLines, lFirst)) = 0 And Not IsDeclaration(aLines(lFirst)) Then
        sSource = GetModuleText(aLines, lFirst, STR_STATEMENT, lSkipped)
    Else
        lSkipped = lFirst - 1
        sSource = aLines(lFirst)
        For lIdx = lFirst + 1 To lLast
            sSource = sSource & vbCrLf & aLines(lIdx)
        Next
    End If
    StartQuery ucsQryCases, sFile, lFirst - lSkipped, lLast - lSkipped
    pvCompileAgain lUnit, eClass, sSource, lSkipped
    GetQueryCases aCases, lCount
    g_eQuery = ucsQryNone
    g_lUnit = 1
    g_eClass = ucsTypNone
    g_uDiags.Count = lDiags
    g_uWarnings.Count = lWarnings
    Set cTexts = New Collection
    For lIdx = 1 To lCount
        With aCases(lIdx)
            If .Unit > g_lUnits Then
                '--- in the same procedure
                pvFindCase aLines, .UnitLine + lSkipped, .Name
            ElseIf .Unit > 0 Then
                pvFindNewCase .Unit, IIf(.Unit = lUnit, Join(aLines, vbCrLf), vbNullString), .UnitLine, .Name, cTexts
            End If
            If StrComp(Mid$(aLines(.Line), .Column, Len(.Name)), .Name, vbTextCompare) = 0 Then
                Mid$(aLines(.Line), .Column, Len(.Name)) = .Name
            End If
        End With
    Next
End Sub

'--- a name that is declared on this line of a newer text has a new case. Gives the lines in the newer texts of the other
'--- files that use it, each as a file, a line and its text
Friend Function frSpreadName(sFile As String, aLines() As String, ByVal lLine As Long, ByVal sName As String) As Collection
    Dim lUnit           As Long
    Dim aMap()          As Long
    Dim aOld()          As String
    Dim sOld            As String
    Dim aPlaces()       As UcsPlace
    Dim lCount          As Long
    Dim sText           As String
    Dim lIdx            As Long
    Dim lOther          As Long
    Dim sNew            As String
    Dim aNew()          As String

    Set frSpreadName = New Collection
    lUnit = pvFindUnit(sFile)
    If lUnit = 0 Then
        Exit Function
    End If
    pvMapUnit aLines, m_aUnitTexts(lUnit), aMap
    If aMap(lLine) = 0 Then
        Exit Function
    End If
    SplitLines m_aUnitTexts(lUnit), aOld
    sOld = sName
    pvFindCase aOld, aMap(lLine), sOld
    If sOld = sName Then
        Exit Function
    End If
    frAskNotes ucsQryUses, sFile, aMap(lLine), InStr(aOld(aMap(lLine)), sOld) + 1
    GetQueryPlaces aPlaces, lCount, sText
    For lIdx = 2 To lCount
        lOther = pvFindUnit(aPlaces(lIdx).File)
        If lOther <> lUnit And lOther <> 0 Then
            If Not g_aUnits(lOther).IsLibrary Then
                If Not pvGetNewText(lOther, sNew) Then
                    sNew = m_aUnitTexts(lOther)
                End If
                SplitLines m_aUnitTexts(lOther), aOld
                SplitLines sNew, aNew
                pvMapUnit aOld, sNew, aMap
                If aMap(aPlaces(lIdx).Line) <> 0 Then
                    sNew = pvReplaceCase(aNew(aMap(aPlaces(lIdx).Line)), sName)
                    If sNew <> aNew(aMap(aPlaces(lIdx).Line)) Then
                        frSpreadName.Add Array(aPlaces(lIdx).File, aMap(aPlaces(lIdx).Line), sNew)
                    End If
                End If
            End If
        End If
    Next
End Function

Private Function pvReplaceCase(sLine As String, sName As String) As String
    Dim lPos            As Long

    pvReplaceCase = " " & sLine & " "
    lPos = InStr(1, pvReplaceCase, sName, vbTextCompare)
    Do While lPos > 0
        If Not IsNameChar(Mid$(pvReplaceCase, lPos - 1, 1)) And Not IsNameChar(Mid$(pvReplaceCase, lPos + Len(sName), 1)) Then
            Mid$(pvReplaceCase, lPos, Len(sName)) = sName
        End If
        lPos = InStr(lPos + 1, pvReplaceCase, sName, vbTextCompare)
    Loop
    pvReplaceCase = Mid$(pvReplaceCase, 2, Len(sLine))
End Function

'--- how a name is written on a line, it stays as it is if it is not there
Private Sub pvFindCase(aLines() As String, ByVal lLine As Long, sName As String)
    Dim lPos            As Long
    Dim sLine           As String

    If lLine >= 1 And lLine <= UBound(aLines) Then
        sLine = " " & aLines(lLine) & " "
        lPos = InStr(1, sLine, sName, vbTextCompare)
        Do While lPos > 0
            If Not IsNameChar(Mid$(sLine, lPos - 1, 1)) And Not IsNameChar(Mid$(sLine, lPos + Len(sName), 1)) Then
                sName = Mid$(sLine, lPos, Len(sName))
                Exit Do
            End If
            lPos = InStr(lPos + 1, sLine, sName, vbTextCompare)
        Loop
    End If
End Sub

'--- the same for a line of the text that was compiled. The lines of a newer text are kept in the collection
Private Sub pvFindNewCase(ByVal lUnit As Long, sText As String, ByVal lLine As Long, sName As String, cTexts As Collection)
    Dim sNew            As String
    Dim aOld()          As String
    Dim aMap()          As Long
    Dim vElem           As Variant
    Dim aNew()          As String

    For Each vElem In cTexts
        If vElem(0) = lUnit Then
            Exit For
        End If
    Next
    If IsEmpty(vElem) Then
        SplitLines m_aUnitTexts(lUnit), aOld
        sNew = sText
        If LenB(sNew) = 0 Then
            If Not pvGetNewText(lUnit, sNew) Then
                sNew = m_aUnitTexts(lUnit)
            End If
        End If
        If sNew = m_aUnitTexts(lUnit) Then
            ReDim aMap(0 To 0) As Long
        Else
            pvMapUnit aOld, sNew, aMap
        End If
        SplitLines sNew, aNew
        vElem = Array(lUnit, aNew, aMap)
        cTexts.Add vElem
    End If
    aNew = vElem(1)
    aMap = vElem(2)
    If UBound(aMap) > 0 Then
        lLine = aMap(lLine)
    End If
    pvFindCase aNew, lLine, sName
End Sub

'--- where each line is in a newer text
Private Sub pvMapUnit(aLines() As String, sNew As String, aMap() As Long)
    Dim aNew()          As String
    Dim aWeights()      As Long

    SplitLines sNew, aNew
    ReDim aMap(0 To UBound(aLines)) As Long
    ReDim aWeights(0 To UBound(aLines)) As Long
    MapLines aLines, 1, UBound(aLines), aNew, 1, UBound(aNew), aWeights, aMap
End Sub

Private Function pvFindUnit(sFile As String) As Long
    Dim sPath           As String
    Dim lIdx            As Long

    sPath = GetFullPath(sFile)
    For lIdx = 1 To g_lUnits
        If StrComp(GetFullPath(g_aUnits(lIdx).FileName), sPath, vbTextCompare) = 0 Then
            pvFindUnit = lIdx
            Exit For
        End If
    Next
End Function

Private Function pvFindClassType(ByVal lUnit As Long, sClass As String) As UcsDataTypeEnum
    Dim lSymbol         As Long

    pvFindClassType = ucsTypNone
    If LenB(sClass) <> 0 Then
        g_lUnit = lUnit
        g_eClass = ucsTypNone
        lSymbol = FindTypeSymbol(InternName(sClass))
        If lSymbol <> 0 Then
            If g_aSymbols(lSymbol).Kind = ucsSymType And GetKind(g_aSymbols(lSymbol).DataType) = ucsKndClass Then
                pvFindClassType = g_aSymbols(lSymbol).DataType
            End If
        End If
    End If
End Function

'--- the text of a file now, False if it is still the one that was compiled
Private Function pvGetNewText(ByVal lUnit As Long, sText As String) As Boolean
    Dim sPath           As String
    Dim lIdx            As Long

    If Not g_aUnits(lUnit).IsLibrary Then
        sPath = GetFullPath(g_aUnits(lUnit).FileName)
        For lIdx = 1 To m_lTexts
            If StrComp(m_aTexts(lIdx).File, sPath, vbTextCompare) = 0 Then
                sText = m_aTexts(lIdx).Text
                pvGetNewText = (sText <> m_aUnitTexts(lUnit))
                Exit Function
            End If
        Next
        If LenB(m_aStamps(lUnit)) = 0 Or GetFileStamp(sPath) <> m_aStamps(lUnit) Then
            If Not ReadSourceFile(sPath, sText) Then
                sText = vbNullString
            End If
            pvGetNewText = (sText <> m_aUnitTexts(lUnit))
        End If
    End If
End Function

'--- True if all files, and these lines of one of them, have the declarations that were compiled
Private Function pvHasSameNames(ByVal lUnit As Long, aLines() As String) As Boolean
    Dim aOld()          As String
    Dim aChanges()      As UcsEditedType
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim sText           As String
    Dim aNew()          As String

    ReDim aChanges(1 To 16) As UcsEditedType
    SplitLines m_aUnitTexts(lUnit), aOld
    If Not AddChanges(lUnit, aOld, aLines, aChanges, lCount) Then
        Exit Function
    End If
    For lIdx = 1 To g_lUnits
        If lIdx <> lUnit Then
            If pvGetNewText(lIdx, sText) Then
                SplitLines m_aUnitTexts(lIdx), aOld
                SplitLines sText, aNew
                If Not AddChanges(lIdx, aOld, aNew, aChanges, lCount) Then
                    Exit Function
                End If
            End If
        End If
    Next
    pvHasSameNames = True
End Function

'--- variables that are new, gone or have another type, comments and empty lines outside of the procedures. The kept program gets
'--- them, and the procedures with these names count as changed. False if there is something else, then it has to be compiled again
Friend Function frTakeDeclarations(ByVal lUnit As Long, aNew() As String, aAffected() As Boolean, aClasses() As Long, lClasses As Long) As Boolean
    Dim aOld()          As String
    Dim aResult()       As String
    Dim aMap()          As Long
    Dim aItems()        As UcsDeclarationType
    Dim lItems          As Long
    Dim lIdx            As Long
    Dim lDiags          As Long
    Dim lTokens         As Long
    Dim cNames          As Collection

    SplitLines m_aUnitTexts(lUnit), aOld
    ReDim aAffected(1 To g_lUnits) As Boolean
    ReDim aClasses(1 To 1) As Long
    lClasses = 0
    If Not frHasState Or g_aUnits(lUnit).IsLibrary Or pvIsBroken(m_uDiags, 1, File:=lUnit) Then
        Exit Function
    ElseIf Not MapDeclarations(aOld, aNew, aResult, aMap, aItems, lItems) Then
        Exit Function
    End If
    lDiags = g_uDiags.Count
    lTokens = g_uTree.TokenCount
    Set cNames = New Collection
    For lIdx = 1 To lItems
        g_lUnit = lUnit
        g_eClass = pvFindClassType(lUnit, aItems(lIdx).ClassName)
        If g_eClass = ucsTypNone And LenB(aItems(lIdx).ClassName) <> 0 Then
            Exit For
        ElseIf Not pvTakeVariables(aItems(lIdx), cNames, pvGetLineStart(aResult, IIf(aItems(lIdx).IsGone, 1, aItems(lIdx).Line))) Then
            Exit For
        ElseIf g_eClass <> ucsTypNone Then
            CalcLayout g_uOutput.Types, g_eClass
            lClasses = lClasses + 1
            ReDim Preserve aClasses(1 To lClasses) As Long
            aClasses(lClasses) = g_eClass
        End If
    Next
    g_lUnit = 1
    g_eClass = ucsTypNone
    If lIdx <= lItems Or g_uDiags.Count <> lDiags Then
        '--- the kept program is not good any more
        m_lState = 0
        Exit Function
    ElseIf Not pvTouchUnits(lUnit, cNames, lTokens, aResult, aMap, aAffected) Then
        m_lState = 0
        Exit Function
    End If
    pvReplaceUnit lUnit, aOld, aResult, aMap, lTokens
    aAffected(lUnit) = True
    frTakeDeclarations = True
End Function

'--- cNames gets the number of each name that is used somewhere already, if it is public, and its class
Private Function pvTakeVariables(uItem As UcsDeclarationType, cNames As Collection, ByVal lStart As Long) As Boolean
    Dim lNames          As Long
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim lIdx            As Long
    Dim lNode           As Long
    Dim lSymbol         As Long
    Dim lUnits          As Long
    Dim lTokens         As Long

    lNames = GetNameCount()
    ParseSource uItem.Text, uTree, uDiags
    '--- after the one for the code of the module
    lNode = uTree.Nodes(uTree.Nodes(uTree.Root).FirstChild).NextNode
    If uDiags.Count > 0 Or lNode = 0 Then
        Exit Function
    End If
    Do While lNode <> 0
        If uTree.Nodes(lNode).Kind <> ucsNodVariable Or uTree.Nodes(lNode).NameId = 0 Then
            Exit Function
        ElseIf g_eClass <> ucsTypNone And pvIsPublicFlag(uTree.Nodes(lNode).Flags) Then
            '--- a member of the class, also for other programs
            Exit Function
        End If
        If uTree.Nodes(lNode).NameId <= lNames Then
            cNames.Add Array(uTree.Nodes(lNode).NameId, pvIsPublicFlag(uTree.Nodes(lNode).Flags), g_eClass)
        End If
        If uItem.IsGone Then
            lSymbol = FindDeclared(uTree.Nodes(lNode).NameId, g_lUnit, g_eClass)
            If lSymbol = 0 Then
                Exit Function
            ElseIf g_aSymbols(lSymbol).SinkType <> 0 Or (g_aSymbols(lSymbol).Kind <> ucsSymGlobal And g_aSymbols(lSymbol).Kind <> ucsSymField) Then
                Exit Function
            End If
            RemoveVariable lSymbol
        End If
        lNode = uTree.Nodes(lNode).NextNode
    Loop
    If Not uItem.IsGone Then
        lUnits = g_lUnits
        lTokens = g_uTree.TokenCount
        AddUnit uTree, CStr(g_aUnits(g_lUnit).FileName)
        lNode = g_aUnits(g_lUnits).Root
        g_lUnits = lUnits
        AddTokens g_lUnit, lTokens + 1, g_uTree.TokenCount
        For lIdx = lTokens + 1 To g_uTree.TokenCount
            g_uTree.Tokens(lIdx).Line = uItem.Line
            g_uTree.Tokens(lIdx).Position = g_uTree.Tokens(lIdx).Position + lStart
        Next
        g_bFailed = False
        pvDeclareItems lNode
        pvResolveItems lNode
        pvTakeVariables = Not g_bFailed
        g_bFailed = False
        lNode = g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).NextNode
        Do While lNode <> 0 And pvTakeVariables
            KeepVariable lNode
            lNode = g_uTree.Nodes(lNode).NextNode
        Loop
    Else
        pvTakeVariables = True
    End If
End Function

'--- what is compiled again because of these names, in all files that can use them. Other tokens than the first ones are new
Private Function pvTouchUnits(ByVal lUnit As Long, cNames As Collection, ByVal lTokens As Long, aResult() As String, aMap() As Long, aAffected() As Boolean) As Boolean
    Dim vElem           As Variant
    Dim lOther          As Long
    Dim eClass          As UcsDataTypeEnum
    Dim sClass          As String
    Dim aHits()         As Boolean
    Dim lHits           As Long
    Dim aOld()          As String
    Dim aLines()        As String
    Dim aSame()         As Long
    Dim lIdx            As Long
    Dim sText           As String

    For Each vElem In cNames
        eClass = vElem(2)
        sClass = vbNullString
        If eClass <> ucsTypNone Then
            sClass = g_uOutput.Types(eClass).Name
        End If
        For lOther = 1 To g_lUnits
            lHits = 0
            If lOther = lUnit Or (Not g_aUnits(lOther).IsLibrary And (vElem(1) Or eClass <> ucsTypNone)) Then
                lHits = pvFindHits(lOther, CLng(vElem(0)), lTokens, aHits)
            End If
            If lOther = lUnit And lHits > 0 Then
                If Not TouchProcedures(aResult, pvMapHits(aHits, aMap, UBound(aResult)), sClass, IsOther:=False) Then
                    Exit Function
                End If
            ElseIf lHits > 0 And (eClass = ucsTypNone Or InStr(1, m_aUnitTexts(lOther), "class " & sClass, vbTextCompare) > 0) Then
                SplitLines m_aUnitTexts(lOther), aOld
                aLines = aOld
                If Not TouchProcedures(aLines, aHits, sClass, IsOther:=True) Then
                    Exit Function
                End If
                ReDim aSame(0 To UBound(aOld)) As Long
                For lIdx = 1 To UBound(aOld)
                    aSame(lIdx) = lIdx
                Next
                pvReplaceUnit lOther, aOld, aLines, aSame, lTokens
                aAffected(lOther) = True
            End If
            If vElem(1) And lOther <> lUnit Then
                If pvGetNewText(lOther, sText) Then
                    '--- a procedure that was changed earlier can have the name too
                    aAffected(lOther) = True
                End If
            End If
        Next
    Next
    pvTouchUnits = True
End Function

'--- the lines with the name in the text that was compiled
Private Function pvFindHits(ByVal lUnit As Long, ByVal lName As Long, ByVal lTokens As Long, aHits() As Boolean) As Long
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim lIdx            As Long

    Do While GetUnitTokens(lUnit, lFirst, lLast)
        If lFirst <= lTokens Then
            For lIdx = lFirst To lLast
                If g_uTree.Tokens(lIdx).NameId = lName Then
                    If pvFindHits = 0 Then
                        ReDim aHits(0 To CountLines(m_aUnitTexts(lUnit)) + 1) As Boolean
                    End If
                    aHits(g_uTree.Tokens(lIdx).Line) = True
                    pvFindHits = pvFindHits + 1
                End If
            Next
        End If
    Loop
End Function

Private Function pvMapHits(aHits() As Boolean, aMap() As Long, ByVal lLines As Long) As Boolean()
    Dim aNew()          As Boolean
    Dim lIdx            As Long

    ReDim aNew(0 To lLines) As Boolean
    For lIdx = 1 To UBound(aMap)
        If aHits(lIdx) Then
            aNew(aMap(lIdx)) = True
        End If
    Next
    pvMapHits = aNew
End Function

'--- another text for a compiled file, in which only the lines are at other places. What the compiler has kept about them moves too
Private Sub pvReplaceUnit(ByVal lUnit As Long, aOld() As String, aNew() As String, aMap() As Long, ByVal lTokens As Long)
    Dim aStarts()       As Long
    Dim aMoves()        As Long
    Dim lPos            As Long
    Dim lIdx            As Long
    Dim lLine           As Long
    Dim lFirst          As Long
    Dim lLast           As Long

    '--- how far each line goes, the old text can have other line breaks
    ReDim aStarts(0 To UBound(aNew)) As Long
    For lIdx = 1 To UBound(aNew)
        aStarts(lIdx) = lPos
        lPos = lPos + Len(aNew(lIdx)) + 2
    Next
    ReDim aMoves(0 To UBound(aOld)) As Long
    lPos = 0
    For lIdx = 1 To UBound(aOld)
        aMoves(lIdx) = aStarts(aMap(lIdx)) - lPos
        lPos = lPos + Len(aOld(lIdx)) + IIf(Mid$(m_aUnitTexts(lUnit), lPos + Len(aOld(lIdx)) + 1, 2) = vbCrLf, 2, 1)
    Next
    Do While GetUnitTokens(lUnit, lFirst, lLast)
        If lFirst <= lTokens Then
            For lIdx = lFirst To lLast
                lLine = g_uTree.Tokens(lIdx).Line
                If lLine <= UBound(aMap) Then
                    g_uTree.Tokens(lIdx).Position = g_uTree.Tokens(lIdx).Position + aMoves(lLine)
                    g_uTree.Tokens(lIdx).Line = aMap(lLine)
                End If
            Next
        End If
    Loop
    pvMoveItems m_uDiags, lUnit, aMap
    pvMoveItems m_uWarnings, lUnit, aMap
    For lIdx = 1 To g_uOutput.ProcedureCount
        If g_uOutput.Procedures(lIdx).File = lUnit Then
            lLine = g_uOutput.Procedures(lIdx).EndLine
            If lLine > 0 And lLine <= UBound(aMap) Then
                If aNew(aMap(lLine)) <> aOld(lLine) Then
                    '--- the code has the numbers of variables that are gone, a start must not use it
                    g_uOutput.Procedures(lIdx).HasErrors = True
                End If
            End If
            pvMoveProcedureLines g_uOutput.Procedures(lIdx), aMap
        End If
    Next
    m_aUnitTexts(lUnit) = Join(aNew, vbCrLf)
    '--- it is not the text of the file
    m_aStamps(lUnit) = vbNullString
End Sub

Private Sub pvMoveItems(uDiags As UcsDiagnostics, ByVal lUnit As Long, aMap() As Long)
    Dim uOld            As UcsDiagnostics
    Dim uEmpty          As UcsDiagnostics
    Dim lIdx            As Long

    uOld = uDiags
    uDiags = uEmpty
    For lIdx = 1 To uOld.Count
        If uOld.Items(lIdx).File = lUnit And uOld.Items(lIdx).Line <= UBound(aMap) Then
            uOld.Items(lIdx).Line = aMap(uOld.Items(lIdx).Line)
        End If
        '--- what was wrong with a line that is gone is gone too
        If uOld.Items(lIdx).Line <> 0 Then
            pvAddDiagnostic uDiags, uOld.Items(lIdx)
        End If
    Next
End Sub

Private Sub pvMoveProcedureLines(uProcedure As UcsProcedure, aMap() As Long)
    Dim lIdx            As Long

    With uProcedure
        If .StartLine > 0 And .EndLine <= UBound(aMap) Then
            .StartLine = aMap(.StartLine)
            .EndLine = aMap(.EndLine)
            For lIdx = 1 To .StatementCount
                If .Statements(lIdx).Line <= UBound(aMap) Then
                    .Statements(lIdx).Line = aMap(.Statements(lIdx).Line)
                End If
                If .Statements(lIdx).SkipLine > 0 And .Statements(lIdx).SkipLine <= UBound(aMap) Then
                    .Statements(lIdx).SkipLine = aMap(.Statements(lIdx).SkipLine)
                End If
            Next
        End If
    End With
End Sub

Private Function pvIsPublicFlag(ByVal eFlags As UcsNodeFlagEnum) As Boolean
    pvIsPublicFlag = ((eFlags And ucsFlgPublic) <> 0)
End Function

'--- where a line starts in the text, as the positions of tokens count
Private Function pvGetLineStart(aLines() As String, ByVal lLine As Long) As Long
    Dim lIdx            As Long

    For lIdx = 1 To lLine - 1
        pvGetLineStart = pvGetLineStart + Len(aLines(lIdx)) + 2
    Next
End Function

'--- the errors and warnings with the newer texts of frAddText. Only the procedures that have changed are compiled. False
'--- if something else has changed too
Friend Function frCheckChanges(uDiags As UcsDiagnostics, uWarnings As UcsDiagnostics) As Boolean
    Dim aChanges()      As UcsEditedType
    Dim lCount          As Long
    Dim uNew            As UcsDiagnostics
    Dim uNewWarnings    As UcsDiagnostics
    Dim lUnit           As Long
    Dim sText           As String
    Dim aOld()          As String
    Dim aNew()          As String
    Dim lIdx            As Long

    If Not frHasState Then
        Exit Function
    End If
    ReDim aChanges(1 To 16) As UcsEditedType
    For lUnit = 1 To g_lUnits
        If pvGetNewText(lUnit, sText) Then
            lIdx = lCount + 1
            SplitLines m_aUnitTexts(lUnit), aOld
            SplitLines sText, aNew
            If pvIsBroken(m_uDiags, 1, File:=lUnit) Then
                Exit Function
            ElseIf Not AddChanges(lUnit, aOld, aNew, aChanges, lCount) Then
                Exit Function
            End If
            For lIdx = lIdx To lCount
                If Not pvCheckChange(aNew, aChanges(lIdx), uNew, uNewWarnings) Then
                    Exit Function
                End If
            Next
        End If
    Next
    pvMoveDiagnostics m_uDiags, aChanges, lCount, uDiags
    pvMoveDiagnostics m_uWarnings, aChanges, lCount, uWarnings
    pvAddDiagnostics uDiags, uNew, 1, 0, 0, 0
    pvAddDiagnostics uWarnings, uNewWarnings, 1, 0, 0, 0
    SortDiagnostics uDiags
    SortDiagnostics uWarnings
    frCheckChanges = True
End Function

'--- leaves the code in m_uCompiled. False if a wrong statement ends the procedure before its last line, because then the
'--- rest of the file means something else too
Private Function pvCheckChange(aLines() As String, uChange As UcsEditedType, uDiags As UcsDiagnostics, uWarnings As UcsDiagnostics) As Boolean
    Dim uEmpty          As UcsProcedure
    Dim lDiags          As Long
    Dim lWarnings       As Long
    Dim eClass          As UcsDataTypeEnum
    Dim sSource         As String
    Dim lSkipped        As Long
    Dim bBroken         As Boolean

    lDiags = g_uDiags.Count
    lWarnings = g_uWarnings.Count
    eClass = pvFindClassType(uChange.File, FindClassName(aLines, uChange.NewFirst))
    sSource = GetProcedureText(aLines, uChange.NewFirst, IIf(eClass <> ucsTypNone, FindClassName(aLines, uChange.NewFirst), vbNullString), lSkipped)
    m_uCompiled = uEmpty
    m_bSameStatics = True
    pvCompileAgain uChange.File, eClass, sSource, 0
    bBroken = pvIsBroken(g_uDiags, lDiags + 1)
    pvMoveProcedure m_uCompiled, lSkipped
    '--- what is wrong with the header has not changed
    pvAddDiagnostics uDiags, g_uDiags, lDiags + 1, uChange.File, lSkipped, uChange.NewFirst + uChange.HeaderLines
    pvAddDiagnostics uWarnings, g_uWarnings, lWarnings + 1, uChange.File, lSkipped, uChange.NewFirst + uChange.HeaderLines
    g_uDiags.Count = lDiags
    g_uWarnings.Count = lWarnings
    '--- in a part of #If that is left out there is no procedure
    pvCheckChange = (LenB(m_uCompiled.Name) = 0 Or m_uCompiled.EndLine = uChange.NewLast) And Not bBroken
End Function

'--- a procedure without its end, or code outside of procedures
Private Function pvIsBroken(uDiags As UcsDiagnostics, ByVal lFirst As Long, Optional ByVal File As Long) As Boolean
    Dim lIdx            As Long

    For lIdx = lFirst To uDiags.Count
        With uDiags.Items(lIdx)
            If File = 0 Or .File = File Then
                If .Number = ucsErrMainAndCode Then
                    pvIsBroken = True
                ElseIf .Number = ucsErrNotClosed And (InStr(.Text, "'End Sub'") > 0 Or InStr(.Text, "'End Function'") > 0 Or InStr(.Text, "'End Property'") > 0) Then
                    pvIsBroken = True
                End If
            End If
        End With
    Next
End Function

Private Sub pvMoveProcedure(uProcedure As UcsProcedure, ByVal lSkipped As Long)
    Dim lIdx            As Long

    With uProcedure
        If .StartLine > 0 Then
            .StartLine = .StartLine + lSkipped
            .EndLine = .EndLine + lSkipped
        End If
        For lIdx = 1 To .StatementCount
            .Statements(lIdx).Line = .Statements(lIdx).Line + lSkipped
            If .Statements(lIdx).SkipLine > 0 Then
                .Statements(lIdx).SkipLine = .Statements(lIdx).SkipLine + lSkipped
            End If
        Next
    End With
End Sub

'--- the code of the procedures that are not the same as in the kept program, and of those in aWanted, which have changed
'--- since the last time. The errors are those of the whole file. False if something else has changed too, or static
'--- variables. The program itself stays as it was compiled
Friend Function frCompileChanges(ByVal lUnit As Long, aLines() As String, aWanted() As UcsEditedType, ByVal lWanted As Long, aChanges() As UcsEditedType, lCount As Long, aProcedures() As UcsProcedure, uDiags As UcsDiagnostics) As Boolean
    Dim aOld()          As String
    Dim aAll()          As UcsEditedType
    Dim lAll            As Long
    Dim lIdx            As Long
    Dim bWanted         As Boolean
    Dim lJdx            As Long
    Dim uNew            As UcsDiagnostics
    Dim uWarnings       As UcsDiagnostics
    Dim uOld            As UcsDiagnostics

    ReDim aAll(1 To 64) As UcsEditedType
    SplitLines m_aUnitTexts(lUnit), aOld
    If pvIsBroken(m_uDiags, 1, File:=lUnit) Then
        Exit Function
    ElseIf Not AddChanges(lUnit, aOld, aLines, aAll, lAll, ListAll:=True) Then
        Exit Function
    End If
    lCount = 0
    ReDim aChanges(1 To lAll + 1) As UcsEditedType
    For lIdx = 1 To lAll
        bWanted = Not aAll(lIdx).IsSame
        For lJdx = 1 To lWanted
            If aWanted(lJdx).NewFirst = aAll(lIdx).NewFirst Then
                bWanted = True
            End If
        Next
        If bWanted Then
            lCount = lCount + 1
            aChanges(lCount) = aAll(lIdx)
        End If
    Next
    ReDim aProcedures(1 To lCount + 1) As UcsProcedure
    For lIdx = 1 To lCount
        If Not pvCheckChange(aLines, aChanges(lIdx), uNew, uWarnings) Then
            Exit Function
        ElseIf Not m_bSameStatics Then
            Exit Function
        End If
        aProcedures(lIdx) = m_uCompiled
    Next
    For lIdx = 1 To m_uDiags.Count
        If m_uDiags.Items(lIdx).File = lUnit Then
            pvAddDiagnostic uOld, m_uDiags.Items(lIdx)
        End If
    Next
    pvMoveDiagnostics uOld, aChanges, lCount, uDiags
    pvAddDiagnostics uDiags, uNew, 1, 0, 0, 0
    SortDiagnostics uDiags
    For lIdx = 1 To lCount
        For lJdx = 1 To uDiags.Count
            If uDiags.Items(lJdx).Line >= aChanges(lIdx).NewFirst And uDiags.Items(lJdx).Line <= aChanges(lIdx).NewLast Then
                aProcedures(lIdx).HasErrors = True
            End If
        Next
    Next
    pvSetText lUnit, Join(aLines, vbCrLf)
    frCompileChanges = True
End Function

'--- the newer text of a file, for the places in it
Private Sub pvSetText(ByVal lUnit As Long, sText As String)
    Dim sPath           As String
    Dim lIdx            As Long

    sPath = GetFullPath(g_aUnits(lUnit).FileName)
    For lIdx = 1 To m_lTexts
        If StrComp(m_aTexts(lIdx).File, sPath, vbTextCompare) = 0 Then
            m_aTexts(lIdx).Text = sText
            Exit Sub
        End If
    Next
    frAddText sPath, sText
End Sub

'--- for a session that starts with this program. True if the files are still the same outside of their procedures
Friend Function frIsCurrent(sFile As String) As Boolean
    Dim aLines()        As String
    Dim sText           As String

    If frHasState And g_bDebug Then
        If pvFindUnit(sFile) = 1 Then
            If Not pvGetNewText(1, sText) Then
                sText = m_aUnitTexts(1)
            End If
            SplitLines sText, aLines
            frIsCurrent = pvHasSameNames(1, aLines)
        End If
    End If
End Function

'--- False if a file has the text that was compiled
Friend Function frGetNewText(ByVal lFile As Long, sText As String) As Boolean
    frGetNewText = pvGetNewText(lFile, sText)
End Function

Private Sub pvAddDiagnostic(uTarget As UcsDiagnostics, uItem As UcsDiagnostic)
    '--- makes the room
    AddDiagnostic uTarget, uItem.Number, uItem.Line, uItem.Column
    uTarget.Items(uTarget.Count) = uItem
End Sub

'--- those from lFirst on that are not before lLine, as parts of a file if there is lFile
Private Sub pvAddDiagnostics(uTarget As UcsDiagnostics, uSource As UcsDiagnostics, ByVal lFirst As Long, ByVal lFile As Long, ByVal lSkipped As Long, ByVal lLine As Long)
    Dim lIdx            As Long
    Dim uItem           As UcsDiagnostic

    For lIdx = lFirst To uSource.Count
        uItem = uSource.Items(lIdx)
        If lFile <> 0 Then
            uItem.File = lFile
            uItem.Line = uItem.Line + lSkipped
        End If
        If uItem.Line >= lLine Then
            pvAddDiagnostic uTarget, uItem
        End If
    Next
End Sub

'--- without those in the bodies that have changed, the others go where their lines are now
Private Sub pvMoveDiagnostics(uSource As UcsDiagnostics, aChanges() As UcsEditedType, ByVal lCount As Long, uTarget As UcsDiagnostics)
    Dim uEmpty          As UcsDiagnostics
    Dim lIdx            As Long
    Dim lLine           As Long
    Dim lJdx            As Long

    uTarget = uEmpty
    For lIdx = 1 To uSource.Count
        lLine = uSource.Items(lIdx).Line
        For lJdx = 1 To lCount
            If aChanges(lJdx).File = uSource.Items(lIdx).File Then
                If uSource.Items(lIdx).Line > aChanges(lJdx).OldLast Then
                    lLine = lLine + (aChanges(lJdx).NewLast - aChanges(lJdx).NewFirst) - (aChanges(lJdx).OldLast - aChanges(lJdx).OldFirst)
                ElseIf uSource.Items(lIdx).Line >= aChanges(lJdx).OldFirst + aChanges(lJdx).HeaderLines Then
                    lLine = 0
                    Exit For
                End If
            End If
        Next
        If lLine <> 0 Then
            AddDiagnostic uTarget, uSource.Items(lIdx).Number, lLine, uSource.Items(lIdx).Column, File:=uSource.Items(lIdx).File
            uTarget.Items(uTarget.Count).Text = uSource.Items(lIdx).Text
        End If
    Next
End Sub

Friend Sub frGetType(ByVal eType As UcsDataTypeEnum, uType As UcsTypeInfo)
    uType = g_uOutput.Types(eType)
End Sub

'--- adds to a program from frGetProgram the types, variables and procedures that expressions have needed since then
Friend Sub frGetAdded(uProgram As UcsProgram)
    Dim lIdx            As Long

    For lIdx = LNG_TYPE_FIRST To LNG_TYPE_FIRST + uProgram.TypeCount - 1
        uProgram.Types(lIdx).IsAddressed = g_uOutput.Types(lIdx).IsAddressed
    Next
    For lIdx = 0 To uProgram.GlobalCount - 1
        If g_uOutput.Globals(lIdx).DataType = ucsTypNone Then
            uProgram.Globals(lIdx) = g_uOutput.Globals(lIdx)
        End If
    Next
    If g_uOutput.TypeCount > uProgram.TypeCount Then
        ReDim Preserve uProgram.Types(LNG_TYPE_FIRST To LNG_TYPE_FIRST + g_uOutput.TypeCount) As UcsTypeInfo
        For lIdx = LNG_TYPE_FIRST + uProgram.TypeCount To LNG_TYPE_FIRST + g_uOutput.TypeCount - 1
            uProgram.Types(lIdx) = g_uOutput.Types(lIdx)
        Next
        uProgram.TypeCount = g_uOutput.TypeCount
    End If
    If g_uOutput.GlobalCount > uProgram.GlobalCount Then
        ReDim Preserve uProgram.Globals(0 To g_uOutput.GlobalCount) As UcsVariable
        For lIdx = uProgram.GlobalCount To g_uOutput.GlobalCount - 1
            uProgram.Globals(lIdx) = g_uOutput.Globals(lIdx)
        Next
        uProgram.GlobalCount = g_uOutput.GlobalCount
    End If
    If g_uOutput.ProcedureCount > uProgram.ProcedureCount Then
        ReDim Preserve uProgram.Procedures(1 To g_uOutput.ProcedureCount) As UcsProcedure
        For lIdx = uProgram.ProcedureCount + 1 To g_uOutput.ProcedureCount
            uProgram.Procedures(lIdx) = g_uOutput.Procedures(lIdx)
        Next
        uProgram.ProcedureCount = g_uOutput.ProcedureCount
    End If
End Sub

'--- the text of a file that is not saved yet, before compiling
Friend Sub frAddText(sFile As String, sText As String)
    m_lTexts = m_lTexts + 1
    ReDim Preserve m_aTexts(1 To m_lTexts) As UcsTextType
    m_aTexts(m_lTexts).File = GetFullPath(sFile)
    m_aTexts(m_lTexts).Text = sText
End Sub

'--- before the texts are given again, for a program that is kept
Friend Sub frClearTexts()
    m_lTexts = 0
End Sub

'--- the text that was compiled, by the number of the file in the program
Friend Function frGetText(ByVal lFile As Long) As String
    frGetText = m_aUnitTexts(lFile)
End Function

'--- variables that become ByRef parameters of the procedure STR_EVALUATE. STR_WITH is the one of With, WithName its module
Friend Sub frSetScope(aTypes() As UcsTypeInfo, aFiles() As String, aLocals() As UcsVariable, ByVal lCount As Long, sWithName As String)
    m_uScope.Types = aTypes
    m_uScope.Files = aFiles
    m_uScope.Locals = aLocals
    m_uScope.LocalCount = lCount
    m_uScope.WithName = sWithName
End Sub

Friend Sub frGetProgram(uProgram As UcsProgram)
    If frHasState Then
        uProgram = g_uOutput
    Else
        uProgram = m_uProgram
    End If
End Sub

Friend Sub frGetFiles(aFiles() As String)
    If frHasState Then
        aFiles = g_uOutput.Files
    Else
        aFiles = m_uProgram.Files
    End If
End Sub

Friend Sub frGetDiagnostics(uDiags As UcsDiagnostics)
    uDiags = m_uDiags
End Sub

'--- False if STR_EVALUATE only looks at variables
Friend Function frHasCalls() As Boolean
    frHasCalls = g_bHasCalls
End Function

'--- the type of the variable in STR_EVALUATE whose address is taken with VarPtr
Friend Function frGetAddressType() As UcsDataTypeEnum
    frGetAddressType = g_eAddressType
End Function

Friend Sub frGetWarnings(uDiags As UcsDiagnostics)
    uDiags = m_uWarnings
End Sub

'--- True for a DLL, which needs no Main
Friend Property Get frIsLibrary() As Boolean
    frIsLibrary = m_bIsLibrary
End Property

'--- only the code of the program, not that of the standard library
Friend Property Get frUsesAddresses() As Boolean
    frUsesAddresses = m_bUsesAddresses
End Property

'--- after CompileFile with Testing the numbers of the procedures that are tests, in the order of the source
Friend Function frGetTests() As Collection
    Set frGetTests = m_cTests
End Function

'--- the value of Attribute App.Name
Friend Function frGetSetting(sName As String) As String
    Dim lIdx            As Long

    '--- without the starting file there are none
    If m_cSettings Is Nothing Then
        Exit Function
    End If
    For lIdx = 1 To m_cSettings.Count Step 2
        If StrComp(m_cSettings(lIdx), sName, vbTextCompare) = 0 Then
            frGetSetting = m_cSettings(lIdx + 1)
        End If
    Next
End Function

'--- files

Private Function pvReadText(sFile As String, sText As String) As Boolean
    Dim sPath           As String
    Dim lIdx            As Long

    sPath = GetFullPath(sFile)
    For lIdx = 1 To m_lTexts
        If StrComp(m_aTexts(lIdx).File, sPath, vbTextCompare) = 0 Then
            sText = m_aTexts(lIdx).Text
            pvReadText = True
            Exit Function
        End If
    Next
    If IsLibraryFile(sFile) Then
        pvReadText = GetLibraryText(pvGetUnitName(sFile), sText)
        sText = pvFillSettings(sText)
    Else
        pvReadText = ReadSourceFile(sFile, sText)
    End If
End Function

Private Function pvGetStamp(sFile As String) As String
    Dim sPath           As String
    Dim lIdx            As Long

    sPath = GetFullPath(sFile)
    For lIdx = 1 To m_lTexts
        If StrComp(m_aTexts(lIdx).File, sPath, vbTextCompare) = 0 Then
            Exit Function
        End If
    Next
    pvGetStamp = GetFileStamp(sFile)
End Function

'--- the parts of the standard library that need no Import
Private Sub pvLoadLibraries()
    Dim vElem           As Variant
    Dim lIdx            As Long
    Dim sFile           As String
    Dim sText           As String

    For Each vElem In Split(STR_AUTO_IMPORTS, " ")
        '--- when debugging or editing each of them can be needed later
        If g_bDebug Or m_bKeepState Or HasName(CStr(vElem)) Or (m_bIsNative And vElem = STR_APP_OBJECT) Then
            For lIdx = 1 To g_lUnits
                If g_aUnits(lIdx).NameId = InternName(CStr(vElem)) Then
                    Exit For
                End If
            Next
            If lIdx > g_lUnits Then
                sFile = STR_LIBRARY_FOLDER & vElem & STR_FILE_EXTENSION
                If pvReadText(sFile, sText) Then
                    lIdx = pvLoadUnit(sFile, sText)
                    g_aUnits(lIdx).IsPrefix = True
                    g_aUnits(lIdx).IsShared = (vElem = STR_ERR_OBJECT)
                End If
            End If
        End If
    Next
    If m_bIsNative Then
        For Each vElem In Split(STR_RUNTIME_FILES & IIf(m_bIsLibrary, " " & STR_LIBRARY_FILES, vbNullString), " ")
            sFile = STR_LIBRARY_FOLDER & vElem & STR_FILE_EXTENSION
            If pvReadText(sFile, sText) Then
                lIdx = pvLoadUnit(sFile, STR_RUNTIME_CONSTANTS & sText)
                g_aUnits(lIdx).IsRuntime = True
                g_aUnits(lIdx).IsShared = True
            End If
        Next
    End If
End Sub

'--- the values that are known only to the compiler stand between @ signs in the text
Private Function pvFillSettings(sText As String) As String
    Dim vElem           As Variant
    Dim aVersion()      As String

    pvFillSettings = Replace(sText, "@File@", IIf(m_bBuilding, vbNullString, GetFullPath(g_aUnits(1).FileName)))
    For Each vElem In Array("Comments", "CompanyName", "FileDescription", "LegalCopyright", "LegalTrademarks", "ProductName", "Title")
        pvFillSettings = Replace(pvFillSettings, "@" & vElem & "@", Replace(frGetSetting(CStr(vElem)), """", """"""))
    Next
    aVersion = Split(frGetSetting("Version") & "...", ".")
    pvFillSettings = Replace(pvFillSettings, "@Library@", CStr(CLng(m_bBuilding And m_bIsLibrary)))
    pvFillSettings = Replace(pvFillSettings, "@Major@", CStr(Val(aVersion(0))))
    pvFillSettings = Replace(pvFillSettings, "@Minor@", CStr(Val(aVersion(1))))
    pvFillSettings = Replace(pvFillSettings, "@Revision@", CStr(Val(aVersion(2))))
End Function

Private Function pvLoadUnit(sFile As String, sText As String, Optional ByVal Project As Long, Optional ByVal IsProject As Boolean) As Long
    Dim uTree           As UcsSyntaxTree
    Dim lFirst          As Long
    Dim lUnit           As Long
    Dim lNode           As Long
    Dim dblStart        As Double
    Dim dblShare        As Double

    ReportProgress "Loading", Share:=m_dblLoaded, Detail:=Mid$(sFile, InStrRev(sFile, "\") + 1)
    lFirst = g_uDiags.Count + 1
    ParseSource sText, uTree, g_uDiags
    lUnit = AddUnit(uTree, sFile)
    ReDim Preserve g_uOutput.Files(1 To lUnit) As String
    g_uOutput.Files(lUnit) = sFile
    ReDim Preserve m_aUnitTexts(1 To lUnit) As String
    m_aUnitTexts(lUnit) = sText
    ReDim Preserve m_aStamps(1 To lUnit) As String
    If m_bKeepState And Not IsLibraryFile(sFile) Then
        m_aStamps(lUnit) = pvGetStamp(sFile)
    End If
    For lFirst = lFirst To g_uDiags.Count
        g_uDiags.Items(lFirst).File = lUnit
    Next
    g_aUnits(lUnit).NameId = InternName(pvGetUnitName(sFile))
    g_aUnits(lUnit).IsShared = (lUnit = 1)
    g_aUnits(lUnit).IsLibrary = IsLibraryFile(sFile)
    g_aUnits(lUnit).PathId = InternName(GetFullPath(sFile))
    g_aUnits(lUnit).IsProject = IsProject
    g_aUnits(lUnit).Project = Project
    If Not m_bNeedsTables And Not g_aUnits(lUnit).IsLibrary Then
        m_bNeedsTables = (InStr(1, sText, STR_OBJECT_ADDRESS, vbTextCompare) <> 0)
    End If
    If Not g_aUnits(lUnit).IsLibrary Then
        g_aUnits(lUnit).HasAddresses = (InStr(1, sText, STR_VARIABLE_ADDRESS, vbTextCompare) <> 0 Or InStr(1, sText, STR_ANY_TYPE, vbTextCompare) <> 0)
        m_bUsesAddresses = m_bUsesAddresses Or g_aUnits(lUnit).HasAddresses Or m_bNeedsTables Or InStr(1, sText, STR_TEXT_ADDRESS, vbTextCompare) <> 0
    End If
    '--- it and each file that it imports have an equal part of its share
    dblStart = m_dblLoaded
    dblShare = m_dblLoadShare
    m_dblLoadShare = dblShare / (pvCountImports(lUnit) + 1)
    m_dblLoaded = dblStart + m_dblLoadShare
    lNode = g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild
    Do While lNode <> 0
        Select Case g_uTree.Nodes(lNode).Kind
        Case ucsNodAttribute
            If LCase$(GetNodeName(lNode)) = "vb_name" And g_uTree.Nodes(g_uTree.Nodes(lNode).LastChild).Kind = ucsNodLiteral Then
                g_aUnits(lUnit).NameId = InternName(CStr(g_uTree.Nodes(g_uTree.Nodes(lNode).LastChild).Value))
            ElseIf lUnit = 1 And pvIsAppAttribute(lNode) Then
                m_cSettings.Add GetNodeName(lNode)
                m_cSettings.Add CStr(g_uTree.Nodes(g_uTree.Nodes(lNode).LastChild).Value)
            End If
        Case ucsNodOption
            If LCase$(GetNodeName(lNode)) = "base" Then
                g_aUnits(lUnit).BaseIndex = g_uTree.Nodes(lNode).Value
            ElseIf LCase$(GetNodeName(lNode)) = "compare" Then
                g_aUnits(lUnit).IsTextCompare = g_uTree.Nodes(lNode).Value
            ElseIf LCase$(GetNodeName(lNode)) = "declare" Then
                g_aUnits(lUnit).IsAnsi = True
            End If
        Case ucsNodImport
            pvImportUnit lUnit, lNode
        End Select
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
    m_dblLoaded = dblStart + dblShare
    m_dblLoadShare = dblShare
    pvLoadUnit = lUnit
End Function

Private Function pvCountImports(ByVal lUnit As Long) As Long
    Dim lNode           As Long

    lNode = g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild
    Do While lNode <> 0
        If g_uTree.Nodes(lNode).Kind = ucsNodImport Then
            pvCountImports = pvCountImports + 1
        End If
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Function

'--- attributes in all files, those of VB6 that are about forms are accepted too
Private Sub pvCheckAttributes(ByVal lFirst As Long)
    Dim lNode           As Long
    Dim sName           As String

    For lNode = lFirst To g_uTree.NodeCount
        If g_uTree.Nodes(lNode).Kind = ucsNodAttribute Then
            sName = GetNodeName(lNode)
            If pvIsAppAttribute(lNode) Then
                If InStr(1, STR_APP_ATTRIBUTES, " " & sName & " ", vbTextCompare) = 0 Then
                    ReportWarning ucsWrnAttribute, lNode, Param:="App." & sName
                ElseIf LCase$(sName) = "resfile" Then
                    pvCheckResourceFile lNode
                End If
            ElseIf pvIsResourceAttribute(lNode) Then
                ReportWarning ucsWrnResource, lNode, Param:="Res." & sName
            ElseIf InStr(1, STR_ATTRIBUTES, " " & sName & " ", vbTextCompare) = 0 Then
                ReportWarning ucsWrnAttribute, lNode, Param:=sName
            End If
        End If
    Next
End Sub

'--- the program gets the full path, the file is read when it is used. Those of other projects follow it
Private Sub pvCheckResourceFile(ByVal lNode As Long)
    Dim lUnit           As Long
    Dim sFile           As String
    Dim sPath           As String
    Dim baFile()        As Byte
    Dim aItems()        As UcsResource
    Dim lCount          As Long
    Dim sSame           As String

    For lUnit = 1 To g_lUnits
        If lNode <= g_aUnits(lUnit).LastNode Then
            Exit For
        End If
    Next
    If lUnit > g_lUnits Then
        Exit Sub
    ElseIf lUnit > 1 And Not g_aUnits(lUnit).IsProject Then
        Exit Sub
    End If
    sFile = CStr(g_uTree.Nodes(g_uTree.Nodes(lNode).LastChild).Value)
    If LenB(sFile) = 0 Then
        Exit Sub
    End If
    sPath = GetFullPath(CombinePath(g_aUnits(lUnit).FileName, sFile))
    g_uOutput.ResourceFile = IIf(lUnit > 1, g_uOutput.ResourceFile & STR_FILE_SEPARATOR, vbNullString) & sPath
    If Not ReadBinaryFile(sPath, baFile) Then
        ReportError ucsErrCannotRead, lNode, Param:=sFile
    ElseIf Not ReadResourceFile(sPath, aItems, lCount) Then
        ReportError ucsErrNoResourceFile, lNode, Param:=sFile
    ElseIf lUnit > 1 Then
        ReadResourceFiles g_uOutput.ResourceFile, aItems, lCount, sSame
        If LenB(sSame) <> 0 Then
            ReportWarning ucsWrnSameResource, lNode, Param:=sSame
        End If
    End If
End Sub

'--- Attribute App.Name = value
Private Function pvIsAppAttribute(ByVal lNode As Long) As Boolean
    Dim lPath           As Long

    lPath = g_uTree.Nodes(lNode).FirstChild
    If g_uTree.Nodes(lPath).Kind = ucsNodMember And g_uTree.Nodes(g_uTree.Nodes(lNode).LastChild).Kind = ucsNodLiteral Then
        pvIsAppAttribute = (LCase$(GetNodeName(g_uTree.Nodes(lPath).FirstChild)) = "app")
    End If
End Function

'--- Attribute Res.Name = value, or with arguments after the name
Private Function pvIsResourceAttribute(ByVal lNode As Long) As Boolean
    Dim lPath           As Long

    lPath = g_uTree.Nodes(lNode).FirstChild
    If g_uTree.Nodes(lPath).Kind = ucsNodCall Then
        lPath = g_uTree.Nodes(lPath).FirstChild
    End If
    If g_uTree.Nodes(lPath).Kind = ucsNodMember Then
        pvIsResourceAttribute = (LCase$(GetNodeName(g_uTree.Nodes(lPath).FirstChild)) = "res")
    End If
End Function

Private Function pvGetUnitName(sFile As String) As String
    pvGetUnitName = Mid$(sFile, InStrRev(sFile, "\") + 1)
    If InStrRev(pvGetUnitName, ".") > 1 Then
        pvGetUnitName = Left$(pvGetUnitName, InStrRev(pvGetUnitName, ".") - 1)
    End If
End Function

'--- a file is loaded once and belongs to the project that is the first to import it. The node keeps the number of its unit
Private Sub pvImportUnit(ByVal lUnit As Long, ByVal lNode As Long)
    Dim sFile           As String
    Dim lIdx            As Long
    Dim sText           As String
    Dim bProject        As Boolean
    Dim lPath           As Long
    Dim dblStart        As Double

    dblStart = m_dblLoaded
    If (g_uTree.Nodes(lNode).Flags And ucsFlgLibrary) <> 0 Then
        If Not ImportTypeLibrary(CStr(g_uTree.Nodes(lNode).Value), g_aUnits(lUnit).FileName, GetNodeName(lNode), IIf(g_aUnits(lUnit).IsLibrary, -1, g_aUnits(lUnit).Project)) Then
            ReportError ucsErrNoLibrary, lNode, Param:=CStr(g_uTree.Nodes(lNode).Value)
        End If
        Exit Sub
    End If
    sFile = CombinePath(g_aUnits(lUnit).FileName, CStr(g_uTree.Nodes(lNode).Value))
    If InStr(Mid$(sFile, InStrRev(sFile, "\") + 1), ".") = 0 Then
        sFile = sFile & STR_FILE_EXTENSION
    End If
    bProject = (g_uTree.Nodes(lNode).Flags And ucsFlgProject) <> 0 And Not IsLibraryFile(sFile)
    lPath = InternName(GetFullPath(sFile))
    For lIdx = 1 To g_lUnits
        If g_aUnits(lIdx).PathId = lPath Then
            Exit For
        End If
    Next
    If lIdx > g_lUnits Then
        If g_lUnits >= LNG_MAX_IMPORTS Or Not pvReadText(sFile, sText) Then
            ReportError ucsErrCannotRead, lNode, Param:=CStr(g_uTree.Nodes(lNode).Value)
            Exit Sub
        End If
        If bProject Then
            g_lProjects = g_lProjects + 1
            lIdx = pvLoadUnit(sFile, sText, Project:=g_lProjects, IsProject:=True)
            m_cProjects.Add lIdx
        Else
            lIdx = pvLoadUnit(sFile, sText, Project:=g_aUnits(lUnit).Project)
        End If
    ElseIf bProject And Not g_aUnits(lIdx).IsProject Then
        ReportError ucsErrOtherProject, lNode, Param:=CStr(g_uTree.Nodes(lNode).Value)
        Exit Sub
    End If
    m_dblLoaded = dblStart + m_dblLoadShare
    g_uTree.Nodes(lNode).Index = lIdx
    If g_uTree.Nodes(lNode).NameId = 0 Then
        g_aUnits(lIdx).IsShared = True
    End If
End Sub

'--- declarations

Private Sub pvCompileProgram()
    Dim lUnit           As Long
    Dim bLinked         As Boolean
    Dim sText           As String
    Dim lMain           As Long

    InitNames
    InitLinker
    m_lObjectNode = 0
    m_bObjectFailed = False
    pvAddBuiltins
    For lUnit = 1 To g_lUnits
        g_lUnit = -1
        LinkSymbol AddSymbol(ucsSymUnit, g_aUnits(lUnit).NameId, 0)
        g_aSymbols(g_lSymbols).Index = lUnit
    Next
    For lUnit = 1 To g_lUnits
        g_lUnit = lUnit
        pvDeclareTypes g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild
    Next
    For lUnit = 1 To g_lUnits
        g_lUnit = lUnit
        pvLinkParts g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild
    Next
    For lUnit = 1 To g_lUnits
        g_lUnit = lUnit
        pvDeclareItems g_aUnits(lUnit).Root
        ReportProgress STR_PROGRESS, Share:=0.05 * lUnit / g_lUnits
    Next
    CompleteTypes
    For lUnit = 1 To g_lUnits
        g_lUnit = lUnit
        pvResolveItems g_aUnits(lUnit).Root
        ReportProgress STR_PROGRESS, Share:=0.05 + 0.05 * lUnit / g_lUnits
    Next
    ReDim m_aEvents(LNG_TYPE_FIRST To LNG_TYPE_FIRST + g_uOutput.TypeCount) As Collection
    For lUnit = 1 To g_lUnits
        g_lUnit = lUnit
        pvConnectEvents g_aUnits(lUnit).Root
        ReportProgress STR_PROGRESS, Share:=0.1 + 0.05 * lUnit / g_lUnits
    Next
    Erase m_aEvents
    pvCheckBases
    pvCompleteClasses
    pvAddTables
    If HasObjectFiles() And Not m_bObjectFailed Then
        If m_bBuilding Then
            m_sObjectDll = STR_LINKED_LIBRARY
            bLinked = ResolveObjectFiles(sText)
        Else
            bLinked = LinkObjectFiles(m_sObjectDll, sText)
        End If
        If Not bLinked Then
            ReportError ucsErrNotLinked, m_lObjectNode, Param:=sText
        End If
    End If
    For lUnit = 1 To g_lUnits
        g_lUnit = lUnit
        pvEvaluateConstants g_aUnits(lUnit).Root
        ReportProgress STR_PROGRESS, Share:=0.15 + 0.05 * lUnit / g_lUnits
    Next
    g_lUnit = 1
    If m_bTesting Then
        pvFindTests
        pvAddStart
    Else
        lMain = pvFindStart()
    End If
    For lUnit = 2 To g_lUnits
        pvInferTypes lUnit
        ReportProgress STR_PROGRESS, Share:=0.2 + 0.05 * lUnit / g_lUnits
    Next
    pvInferTypes 1
    For lUnit = 1 To g_lUnits
        g_lUnit = lUnit
        ReportProgress STR_PROGRESS, Share:=0.25 + 0.75 * lUnit / g_lUnits
        pvCompileItems g_aUnits(lUnit).Root, lMain
    Next
    g_lUnit = 1
    lUnit = 1
    Do While GetUsedMethod(lUnit) <> 0
        pvCompileMethod GetUsedMethod(lUnit)
        lUnit = lUnit + 1
    Loop
    pvMarkErrors
End Sub

'--- the errors of the parser are known only by their lines
Private Sub pvMarkErrors()
    Dim lIdx            As Long
    Dim bFound          As Boolean
    Dim lJdx            As Long

    For lIdx = 1 To g_uDiags.Count
        bFound = False
        For lJdx = 1 To g_uOutput.ProcedureCount
            With g_uOutput.Procedures(lJdx)
                If g_uDiags.Items(lIdx).File = .File And g_uDiags.Items(lIdx).Line >= .StartLine And g_uDiags.Items(lIdx).Line <= .EndLine Then
                    .HasErrors = True
                    bFound = True
                End If
            End With
        Next
        '--- outside procedures it can be in a statement of the start code
        If Not bFound And g_uOutput.StartProcedure <> 0 Then
            If g_uOutput.Procedures(g_uOutput.StartProcedure).StartLine = 0 Then
                g_uOutput.Procedures(g_uOutput.StartProcedure).HasErrors = True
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
    pvAddConversion "CLngPtr", GetPointerType()
    pvAddConversion "CLngLng", ucsTypPtr
    pvAddConversion "CSng", ucsTypSng
    pvAddConversion "CDbl", ucsTypDbl
    pvAddConversion "CCur", ucsTypCur
    pvAddConversion "CDate", ucsTypDate
    pvAddConversion "CStr", ucsTypStr
    pvAddConversion "CVar", ucsTypVar
    pvAddConversion "CVDate", ucsTypDate
    For lIdx = 1 To GetBuiltinCount()
        sName = GetBuiltinName(lIdx)
        lDot = InStr(sName, ".")
        If Left$(sName, 4) = "Let:" Then
            '--- found by its full name
        ElseIf lDot = 0 Then
            pvAddBuiltin ucsSymBuiltin, sName
            g_aSymbols(g_lSymbols).Index = lIdx
        ElseIf Left$(sName, lDot - 1) <> sModule Then
            sModule = Left$(sName, lDot - 1)
            pvAddBuiltin ucsSymModule, sModule
        End If
    Next
    For lIdx = 1 To GetConstantCount()
        GetConstant lIdx, uConstant
        pvAddBuiltinConstant uConstant.Name, uConstant.DataType, uConstant.Value
    Next
    pvAddBuiltinConstant "Empty", ucsTypVar, Empty
    pvAddBuiltinConstant "Null", ucsTypVar, Null
End Sub

Private Sub pvAddBuiltin(ByVal eKind As UcsSymbolEnum, sName As String)
    LinkSymbol AddSymbol(eKind, InternName(sName), 0)
End Sub

Private Sub pvAddBuiltinConstant(sName As String, ByVal eType As UcsDataTypeEnum, vValue As Variant)
    pvAddBuiltin ucsSymConstant, sName
    g_aSymbols(g_lSymbols).DataType = eType
    g_aSymbols(g_lSymbols).State = ucsStaDone
    g_aSymbols(g_lSymbols).Value = vValue
End Sub

Private Sub pvAddConversion(sName As String, ByVal eType As UcsDataTypeEnum)
    pvAddBuiltin ucsSymConversion, sName
    g_aSymbols(g_lSymbols).DataType = eType
End Sub

'--- everything is public unless written otherwise, variables and constants the other way round
Private Function pvIsPublic(ByVal lNode As Long) As Boolean
    Select Case g_uTree.Nodes(lNode).Kind
    Case ucsNodVariable, ucsNodConstant
        pvIsPublic = ((g_uTree.Nodes(lNode).Flags And ucsFlgPublic) <> 0)
    Case Else
        pvIsPublic = ((g_uTree.Nodes(lNode).Flags And ucsFlgPrivate) = 0)
    End Select
End Function

'--- the names of UDTs, classes and enums come first, because everything else can use them
Private Sub pvDeclareTypes(ByVal lNode As Long)
    Dim lName           As Long
    Dim lSymbol         As Long
    Dim eType           As UcsDataTypeEnum

    Do While lNode <> 0
        lName = g_uTree.Nodes(lNode).NameId
        Select Case g_uTree.Nodes(lNode).Kind
        Case ucsNodType, ucsNodClass, ucsNodEnum
            If lName = 0 Then
                '--- already reported by the parser
            ElseIf (g_uTree.Nodes(lNode).Flags And ucsFlgPartial) <> 0 Then
                '--- needs the class that it is a part of, see pvLinkParts
            ElseIf pvIsTypeDeclared(lName) Then
                ReportError ucsErrAlreadyDeclared, lNode, Param:=GetNameText(lName)
            Else
                lSymbol = AddSymbol(IIf(g_uTree.Nodes(lNode).Kind = ucsNodEnum, ucsSymEnum, ucsSymType), lName, lNode)
                g_aSymbols(lSymbol).IsPublic = pvIsPublic(lNode)
                eType = ucsTypLong
                If g_uTree.Nodes(lNode).Kind = ucsNodType Then
                    eType = AddType(ucsKndRecord, GetNameText(lName))
                ElseIf g_uTree.Nodes(lNode).Kind = ucsNodClass Then
                    eType = AddType(ucsKndClass, GetNameText(lName))
                End If
                g_aSymbols(lSymbol).DataType = eType
                LinkType lSymbol
                If g_uTree.Nodes(lNode).Kind = ucsNodClass Then
                    g_eClass = eType
                    pvDeclareTypes g_uTree.Nodes(lNode).FirstChild
                    g_eClass = ucsTypNone
                End If
            End If
        End Select
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Sub

'--- the parts of a class share its symbol, Index of each of them is the next one
Private Sub pvLinkParts(ByVal lNode As Long)
    Dim lSymbol         As Long
    Dim lLast           As Long

    Do While lNode <> 0
        If g_uTree.Nodes(lNode).Kind = ucsNodClass And (g_uTree.Nodes(lNode).Flags And ucsFlgPartial) <> 0 And g_uTree.Nodes(lNode).NameId <> 0 Then
            lSymbol = pvFindWholeClass(g_uTree.Nodes(lNode).NameId)
            If lSymbol = 0 Then
                ReportError ucsErrNoClassPart, lNode, Param:=GetNodeName(lNode)
            Else
                g_uTree.Nodes(lNode).Symbol = lSymbol
                lLast = g_aSymbols(lSymbol).Node
                Do While g_uTree.Nodes(lLast).Index <> 0
                    lLast = g_uTree.Nodes(lLast).Index
                Loop
                g_uTree.Nodes(lLast).Index = lNode
                g_eClass = g_aSymbols(lSymbol).DataType
                pvDeclareTypes g_uTree.Nodes(lNode).FirstChild
                g_eClass = ucsTypNone
            End If
        End If
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Sub

'--- the class is in the same file as the part or in one that imports it
Private Function pvFindWholeClass(ByVal lName As Long) As Long
    Dim lUnit           As Long
    Dim lNode           As Long
    Dim bImports        As Boolean

    For lUnit = 1 To g_lUnits
        bImports = (lUnit = g_lUnit)
        lNode = g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild
        Do While lNode <> 0
            If g_uTree.Nodes(lNode).Kind = ucsNodImport And (g_uTree.Nodes(lNode).Flags And ucsFlgLibrary) = 0 And g_uTree.Nodes(lNode).Index = g_lUnit Then
                bImports = True
            End If
            lNode = g_uTree.Nodes(lNode).NextNode
        Loop
        lNode = g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild
        Do While lNode <> 0 And bImports
            If g_uTree.Nodes(lNode).Kind = ucsNodClass And (g_uTree.Nodes(lNode).Flags And ucsFlgPartial) = 0 And g_uTree.Nodes(lNode).NameId = lName Then
                pvFindWholeClass = g_uTree.Nodes(lNode).Symbol
                Exit Function
            End If
            lNode = g_uTree.Nodes(lNode).NextNode
        Loop
    Next
End Function

Private Function pvIsTypeDeclared(ByVal lName As Long) As Boolean
    Dim lSymbol         As Long

    lSymbol = FindTypeSymbol(lName)
    If lSymbol <> 0 Then
        pvIsTypeDeclared = (g_aSymbols(lSymbol).Unit = g_lUnit)
        If g_eClass <> ucsTypNone And g_aSymbols(lSymbol).DataType = g_eClass Then
            '--- a type can have the name of the class around it
            pvIsTypeDeclared = False
        End If
    End If
End Function

'--- the names in a file or in a class
Private Sub pvDeclareItems(ByVal lParent As Long)
    Dim lNode           As Long
    Dim eClass          As UcsDataTypeEnum
    Dim lMember         As Long
    Dim lLast           As Long

    lNode = g_uTree.Nodes(lParent).FirstChild
    Do While lNode <> 0
        Select Case g_uTree.Nodes(lNode).Kind
        Case ucsNodVariable
            pvDeclareItem lNode, IIf(g_eClass = ucsTypNone, ucsSymGlobal, ucsSymField)
        Case ucsNodConstant
            pvDeclareItem lNode, ucsSymConstant
        Case ucsNodProcedure, ucsNodDeclare
            If g_uTree.Nodes(lNode).NameId <> 0 Then
                pvDeclareProcedure lNode
            End If
        Case ucsNodEvent
            If g_eClass = ucsTypNone Then
                ReportError ucsErrOutsideClass, lNode, Param:="Event"
            ElseIf g_uTree.Nodes(lNode).NameId <> 0 Then
                pvDeclareProcedure lNode
            End If
        Case ucsNodEnum
            '--- the constants of a public one are visible outside of its class
            eClass = g_eClass
            If pvIsPublic(lNode) Then
                g_eClass = ucsTypNone
            End If
            lLast = 0
            lMember = g_uTree.Nodes(lNode).FirstChild
            Do While lMember <> 0
                If pvDeclareEnumMember(lNode, lMember) Then
                    g_aSymbols(g_lSymbols).IsPublic = pvIsPublic(lNode)
                    g_aSymbols(g_lSymbols).Scope = eClass
                    g_aSymbols(g_lSymbols).DataType = ucsTypLong
                    g_aSymbols(g_lSymbols).Index = lLast
                    lLast = g_lSymbols
                End If
                lMember = g_uTree.Nodes(lMember).NextNode
            Loop
            g_eClass = eClass
        Case ucsNodClass
            If g_uTree.Nodes(lNode).Symbol <> 0 Then
                g_eClass = g_aSymbols(g_uTree.Nodes(lNode).Symbol).DataType
                pvDeclareItems lNode
                pvFindDefault lNode
                g_eClass = ucsTypNone
            End If
        Case ucsNodImport
            If g_uTree.Nodes(lNode).NameId <> 0 And g_uTree.Nodes(lNode).Index <> 0 Then
                If pvDeclareItem(lNode, ucsSymUnit) Then
                    g_aSymbols(g_lSymbols).IsPublic = False
                    g_aSymbols(g_lSymbols).Index = g_uTree.Nodes(lNode).Index
                End If
            End If
        Case ucsNodImplements
            pvDeclareInterface lNode
        Case ucsNodAttribute
            If g_eClass <> ucsTypNone Then
                If LCase$(GetNodeName(lNode)) = "vb_globalnamespace" Then
                    If g_uTree.Nodes(g_uTree.Nodes(lNode).LastChild).Kind = ucsNodLiteral Then
                        If CBool(g_uTree.Nodes(g_uTree.Nodes(lNode).LastChild).Value) Then
                            AddGlobalClass g_uTree.Nodes(lParent).Symbol
                        End If
                    End If
                End If
            End If
        Case ucsNodType, ucsNodOption
            '--- nothing to declare
        Case Else
            ReportUnsupported lNode
        End Select
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Sub

'--- the node keeps the type
Private Sub pvDeclareInterface(ByVal lNode As Long)
    Dim eType           As UcsDataTypeEnum

    g_uTree.Nodes(lNode).DataType = ucsTypNone
    If g_eClass = ucsTypNone Then
        ReportError ucsErrOutsideClass, lNode, Param:="Implements"
        Exit Sub
    End If
    eType = ResolveType(g_uTree.Nodes(lNode).TypeNode)
    If eType = ucsTypNone Then
        '--- reported
    ElseIf GetKind(eType) = ucsKndExternal And g_uOutput.Types(eType).InterfaceId = STR_IID_IUNKNOWN Then
        '--- every class has it
        Exit Sub
    ElseIf GetKind(eType) <> ucsKndClass And Not pvIsLibraryInterface(eType) Then
        ReportError ucsErrWrongType, g_uTree.Nodes(lNode).TypeNode, Param:="class or interface"
    ElseIf eType = g_eClass Then
        ReportError ucsErrUnexpected, g_uTree.Nodes(lNode).TypeNode, Param:=g_uOutput.Types(eType).Name
    ElseIf Not AddInterface(g_eClass, eType) Then
        ReportError ucsErrUnexpected, g_uTree.Nodes(lNode).TypeNode, Param:=g_uOutput.Types(eType).Name
    Else
        g_uTree.Nodes(lNode).DataType = eType
    End If
End Sub

'--- the methods of the interface are described for the first class that implements it
Private Function pvIsLibraryInterface(ByVal eType As UcsDataTypeEnum) As Boolean
    If GetKind(eType) = ucsKndExternal Then
        pvIsLibraryInterface = (g_uOutput.Types(eType).FirstMethod <> 0)
        If Not pvIsLibraryInterface Then
            pvIsLibraryInterface = PrepareInterface(eType)
        End If
    End If
End Function

Private Function pvDeclareItem(ByVal lNode As Long, ByVal eKind As UcsSymbolEnum) As Boolean
    Dim lName           As Long
    Dim lSymbol         As Long

    lName = g_uTree.Nodes(lNode).NameId
    If lName = 0 Then
        Exit Function
    End If
    lSymbol = FindDeclared(lName, g_lUnit, g_eClass)
    If lSymbol <> 0 Then
        If Not g_aSymbols(lSymbol).IsEvent Then
            ReportError ucsErrAlreadyDeclared, lNode, Param:=GetNameText(lName)
            Exit Function
        End If
    End If
    LinkSymbol AddSymbol(eKind, lName, lNode)
    g_aSymbols(g_lSymbols).IsPublic = pvIsPublic(lNode)
    pvDeclareItem = True
End Function

'--- a name can also be in another enum of the same module, but then it needs the enum in front of it
Private Function pvDeclareEnumMember(ByVal lEnum As Long, ByVal lNode As Long) As Boolean
    Dim lSymbol         As Long

    lSymbol = FindDeclared(g_uTree.Nodes(lNode).NameId, g_lUnit, g_eClass)
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).EnumNode <> 0 And g_aSymbols(lSymbol).EnumNode <> lEnum Then
            g_aSymbols(lSymbol).IsAmbiguous = True
            AddSymbol ucsSymConstant, g_uTree.Nodes(lNode).NameId, lNode
            pvDeclareEnumMember = True
        End If
    End If
    If Not pvDeclareEnumMember Then
        pvDeclareEnumMember = pvDeclareItem(lNode, ucsSymConstant)
    End If
    If pvDeclareEnumMember Then
        g_aSymbols(g_lSymbols).EnumNode = lEnum
    End If
End Function

'--- the procedures of a property share one symbol. Events have names of their own
Private Sub pvDeclareProcedure(ByVal lNode As Long)
    Dim bEvent          As Boolean
    Dim eAccessor       As UcsNodeFlagEnum
    Dim lSymbol         As Long
    Dim bTaken          As Boolean

    bEvent = (g_uTree.Nodes(lNode).Kind = ucsNodEvent)
    eAccessor = g_uTree.Nodes(lNode).Flags And (ucsFlgGet Or ucsFlgLet Or ucsFlgSet)
    lSymbol = FindDeclared(g_uTree.Nodes(lNode).NameId, g_lUnit, g_eClass, IsEvent:=bEvent)
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).IsEvent <> bEvent Then
            lSymbol = 0
        End If
    End If
    If lSymbol <> 0 Then
        bTaken = True
        If g_aSymbols(lSymbol).Kind = ucsSymProcedure And eAccessor <> 0 And (g_aSymbols(lSymbol).LetNode <> 0 Or g_aSymbols(lSymbol).SetNode <> 0 Or pvIsPropertyGet(g_aSymbols(lSymbol).Node)) Then
            Select Case eAccessor
            Case ucsFlgGet
                bTaken = (g_aSymbols(lSymbol).Node <> 0)
            Case ucsFlgLet
                bTaken = (g_aSymbols(lSymbol).LetNode <> 0)
            Case Else
                bTaken = (g_aSymbols(lSymbol).SetNode <> 0)
            End Select
        End If
        If bTaken Then
            ReportError ucsErrAlreadyDeclared, lNode, Param:=GetNodeName(lNode)
            Exit Sub
        End If
    Else
        lSymbol = AddSymbol(ucsSymProcedure, g_uTree.Nodes(lNode).NameId, 0)
        g_aSymbols(lSymbol).IsEvent = bEvent
        LinkSymbol lSymbol
    End If
    g_uTree.Nodes(lNode).Symbol = lSymbol
    g_aSymbols(lSymbol).IsPublic = g_aSymbols(lSymbol).IsPublic Or (pvIsPublic(lNode) And (g_eClass = ucsTypNone Or g_uTree.Nodes(lNode).Kind = ucsNodProcedure))
    Select Case eAccessor
    Case ucsFlgLet
        g_aSymbols(lSymbol).LetNode = lNode
        g_aSymbols(lSymbol).LetIndex = pvAddProcedure(lNode, ucsMbrLet)
    Case ucsFlgSet
        g_aSymbols(lSymbol).SetNode = lNode
        g_aSymbols(lSymbol).SetIndex = pvAddProcedure(lNode, ucsMbrSet)
    Case Else
        g_aSymbols(lSymbol).Node = lNode
        g_aSymbols(lSymbol).Index = pvAddProcedure(lNode, IIf(eAccessor = ucsFlgGet, ucsMbrGet, ucsMbrMethod))
    End Select
End Sub

Private Function pvIsPropertyGet(ByVal lNode As Long) As Boolean
    pvIsPropertyGet = ((g_uTree.Nodes(lNode).Flags And ucsFlgGet) <> 0)
End Function

'--- returns the number of the procedure or of the method, the node keeps that of the procedure
Private Function pvAddProcedure(ByVal lNode As Long, ByVal eKind As UcsMemberEnum) As Long
    Dim lProcedure      As Long
    Dim sName           As String

    lProcedure = AllocProcedure(lNode)
    pvAddProcedure = lProcedure
    If g_eClass <> ucsTypNone And g_uTree.Nodes(lNode).Kind <> ucsNodDeclare Then
        sName = GetNodeName(lNode)
        pvAddProcedure = AddMethod(g_eClass, sName, eKind, lProcedure, pvIsPublic(lNode))
        If (g_uTree.Nodes(lNode).Flags And ucsFlgFriend) <> 0 Or g_uTree.Nodes(lNode).Kind = ucsNodEvent Then
            '--- not for calls by name
            g_uOutput.Types(g_eClass).Methods(pvAddProcedure).IsPublic = False
        End If
        If LCase$(sName) = "class_initialize" Then
            g_uOutput.Types(g_eClass).Initialize = lProcedure
        ElseIf LCase$(sName) = "class_terminate" Then
            g_uOutput.Types(g_eClass).Terminate = lProcedure
        End If
    End If
End Function

'--- the attributes of the class, and Attribute Name.VB_UserMemId = 0 in it and in its procedures
Private Sub pvFindDefault(ByVal lParent As Long)
    Dim lNode           As Long
    Dim lPath           As Long
    Dim vValue          As Variant
    Dim lSymbol         As Long
    Dim lIdx            As Long

    lNode = g_uTree.Nodes(lParent).FirstChild
    Do While lNode <> 0
        If g_uTree.Nodes(lNode).Kind = ucsNodProcedure Then
            If g_uTree.Nodes(lNode).LastChild <> 0 Then
                pvFindDefault g_uTree.Nodes(lNode).LastChild
            End If
        ElseIf g_uTree.Nodes(lNode).Kind = ucsNodAttribute Then
            lPath = g_uTree.Nodes(lNode).FirstChild
            Select Case LCase$(GetNodeName(lNode))
            Case "vb_base"
                If EvaluateNode(g_uTree.Nodes(lNode).LastChild, ucsTypStr, vValue) Then
                    SetBaseName g_eClass, InternName(CStr(vValue))
                    g_uTree.Nodes(lNode).DataType = g_eClass
                    g_uTree.Nodes(lNode).Symbol = InternName(CStr(vValue))
                End If
            Case "vb_customizable"
                If EvaluateNode(g_uTree.Nodes(lNode).LastChild, ucsTypBool, vValue) Then
                    SetOpenClass g_eClass, CBool(vValue)
                End If
            Case "vb_interfaceid"
                If EvaluateNode(g_uTree.Nodes(lNode).LastChild, ucsTypStr, vValue) Then
                    SetClassId g_eClass, CStr(vValue)
                End If
            Case "vb_exposed"
                If EvaluateNode(g_uTree.Nodes(lNode).LastChild, ucsTypBool, vValue) Then
                    g_uOutput.Types(g_eClass).IsExposed = vValue
                End If
            Case "vb_creatable"
                If EvaluateNode(g_uTree.Nodes(lNode).LastChild, ucsTypBool, vValue) Then
                    g_uOutput.Types(g_eClass).IsNotCreatable = Not vValue
                End If
            Case "vb_usermemid", "vb_varusermemid"
                lSymbol = FindDeclared(g_uTree.Nodes(g_uTree.Nodes(lPath).FirstChild).NameId, g_lUnit, g_eClass)
                If lSymbol <> 0 Then
                    NoteName g_uTree.Nodes(lPath).FirstChild, lSymbol
                    If EvaluateNode(g_uTree.Nodes(lPath).NextNode, ucsTypLong, vValue) Then
                        g_aSymbols(lSymbol).Value = vValue
                        With g_uOutput.Types(g_eClass)
                            For lIdx = 1 To .MethodCount
                                If StrComp(.Methods(lIdx).Name, GetNameText(g_aSymbols(lSymbol).NameId), vbTextCompare) = 0 Then
                                    .Methods(lIdx).IsDefault = (vValue = 0)
                                    .Methods(lIdx).IsEnumerator = (vValue = DISPID_NEWENUM)
                                    If vValue < 0 Then
                                        .Methods(lIdx).MemberId = vValue
                                    End If
                                End If
                            Next
                        End With
                    End If
                End If
            End Select
        End If
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Sub

'--- the types of variables, parameters and results
Private Sub pvResolveItems(ByVal lParent As Long)
    Dim lNode           As Long
    Dim lSymbol         As Long
    Dim eType           As UcsDataTypeEnum
    Dim eSink           As UcsDataTypeEnum

    lNode = g_uTree.Nodes(lParent).FirstChild
    Do While lNode <> 0
        lSymbol = g_uTree.Nodes(lNode).Symbol
        Select Case g_uTree.Nodes(lNode).Kind
        Case ucsNodVariable
            eType = ResolveDeclared(lNode)
            If lSymbol <> 0 Then
                pvCheckNew lNode
                eSink = 0
                If (g_uTree.Nodes(lNode).Flags And ucsFlgWithEvents) <> 0 And eType <> ucsTypNone Then
                    eSink = pvAddSink(lNode, eType)
                End If
                If g_eClass = ucsTypNone Then
                    g_aSymbols(lSymbol).Index = AddProgramVariable(GetNodeName(lNode), IIf(eSink <> 0, eSink, eType))
                Else
                    g_aSymbols(lSymbol).Index = AddField(g_eClass, g_uTree.Nodes(lNode).NameId, GetNodeName(lNode), IIf(eSink <> 0, eSink, eType), g_aSymbols(lSymbol).IsPublic, pvIsNew(lNode))
                End If
                g_aSymbols(lSymbol).SinkType = eSink
                g_aSymbols(lSymbol).DataType = eType
                g_aSymbols(lSymbol).IsNew = pvIsNew(lNode)
            End If
        Case ucsNodConstant
            If lSymbol <> 0 Then
                eType = pvResolveConstant(lNode)
                If eType <> ucsTypNone Or g_aSymbols(lSymbol).State <> ucsStaDone Then
                    '--- the size of an array in a type can have its value already
                    g_aSymbols(lSymbol).DataType = eType
                End If
            End If
        Case ucsNodEvent
            If lSymbol <> 0 Then
                pvResolveSignature lNode
                pvCheckEvent lNode
            End If
        Case ucsNodProcedure
            If lSymbol <> 0 Then
                pvResolveSignature lNode
                g_bModuleScope = False
                pvDeclareStatics lNode, g_uTree.Nodes(lNode).LastChild, (g_uTree.Nodes(lNode).Flags And ucsFlgStatic) <> 0
                g_bModuleScope = True
                '--- only the names of the constants, the static variables stay
                RemoveLocals g_lSymbols + 1
            End If
        Case ucsNodDeclare
            If lSymbol <> 0 Then
                pvResolveDeclare lNode
                pvResolveSignature lNode
            End If
        Case ucsNodClass
            If lSymbol <> 0 Then
                g_eClass = g_aSymbols(lSymbol).DataType
                pvResolveItems lNode
                g_eClass = ucsTypNone
            End If
        End Select
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Sub

'--- the type of a WithEvents variable, 0 if its object cannot have events
Private Function pvAddSink(ByVal lNode As Long, ByVal eType As UcsDataTypeEnum) As UcsDataTypeEnum
    Dim eElement        As UcsDataTypeEnum
    Dim aBounds()       As Long
    Dim lType           As Long
    Dim uType           As UcsLibraryType

    If (g_uTree.Nodes(lNode).Flags And ucsFlgNew) <> 0 Then
        ReportError ucsErrUnexpected, lNode, Param:="New"
        Exit Function
    ElseIf GetKind(eType) = ucsKndArray Then
        '--- an array of controls, whose handlers get the index
        eElement = g_uOutput.Types(eType).ElementType
        If GetKind(eElement) = ucsKndClass And g_uOutput.Types(eType).DimCount <= 1 Then
            aBounds = g_uOutput.Types(eType).Bounds
            pvAddSink = GetArrayType(pvAddSink(lNode, eElement), aBounds, g_uOutput.Types(eType).DimCount)
        Else
            ReportUnsupported lNode
        End If
        Exit Function
    ElseIf GetKind(eType) = ucsKndExternal Then
        lType = FindTypeByName(g_uOutput.Types(eType).Name)
        If lType <> 0 Then
            GetLibraryType lType, uType
        End If
    End If
    If GetKind(eType) = ucsKndClass Or LenB(uType.EventId) <> 0 Then
        pvAddSink = AddType(ucsKndSink, GetNodeName(lNode))
        g_uOutput.Types(pvAddSink).ElementType = eType
        g_uOutput.Types(pvAddSink).InterfaceId = uType.EventId
    Else
        ReportError ucsErrNoEvents, lNode, Param:=FormatTypeName(g_uOutput.Types, eType)
    End If
End Function

Private Sub pvCheckEvent(ByVal lNode As Long)
    Dim lParam          As Long

    lParam = g_uTree.Nodes(lNode).FirstChild
    Do While lParam <> 0
        If (g_uTree.Nodes(lParam).Flags And ucsFlgOptional) <> 0 Then
            ReportError ucsErrUnexpected, lParam, Param:="Optional"
        ElseIf (g_uTree.Nodes(lParam).Flags And ucsFlgParamArray) <> 0 Then
            ReportError ucsErrUnexpected, lParam, Param:="ParamArray"
        End If
        lParam = g_uTree.Nodes(lParam).NextNode
    Loop
End Sub

'--- finds the procedures of the current class for all public members of the one that it implements
Private Sub pvConnectInterface(ByVal lNode As Long, ByVal eType As UcsDataTypeEnum, Optional Prefix As String)
    Dim cMembers        As Collection
    Dim vElem           As Variant
    Dim lMember         As Long
    Dim eFlags          As UcsNodeFlagEnum
    Dim eAccessor       As UcsNodeFlagEnum

    If GetKind(eType) = ucsKndExternal Then
        pvConnectLibrary lNode, eType
        Exit Sub
    ElseIf LenB(Prefix) = 0 Then
        Prefix = g_uOutput.Types(eType).Name
    End If
    Set cMembers = GetClassMembers(eType)
    For Each vElem In cMembers
        lMember = vElem
        eFlags = g_uTree.Nodes(lMember).Flags
        eAccessor = eFlags And (ucsFlgGet Or ucsFlgLet Or ucsFlgSet)
        If g_uTree.Nodes(lMember).Symbol = 0 Then
            '--- not a member
        ElseIf g_uTree.Nodes(lMember).Kind = ucsNodProcedure And pvIsPublic(lMember) And (eFlags And ucsFlgFriend) = 0 Then
            Select Case LCase$(GetNodeName(lMember))
            Case "class_initialize", "class_terminate"
                '--- each class has its own
            Case Else
                pvConnectMember lNode, eType, Prefix, lMember, eAccessor
            End Select
        ElseIf g_uTree.Nodes(lMember).Kind = ucsNodVariable And pvIsPublic(lMember) Then
            pvConnectMember lNode, eType, Prefix, lMember, ucsFlgGet
            If GetSlot(g_uTree.Nodes(lMember).DataType) <> ucsTypObj Then
                pvConnectMember lNode, eType, Prefix, lMember, ucsFlgLet
            End If
            If GetSlot(g_uTree.Nodes(lMember).DataType) = ucsTypObj Or g_uTree.Nodes(lMember).DataType = ucsTypVar Then
                pvConnectMember lNode, eType, Prefix, lMember, ucsFlgSet
            End If
        End If
    Next
End Sub

Private Sub pvConnectMember(ByVal lNode As Long, ByVal eType As UcsDataTypeEnum, sPrefix As String, ByVal lMember As Long, ByVal eAccessor As UcsNodeFlagEnum)
    Dim sName           As String
    Dim lProcedure      As Long
    Dim lIdx            As Long

    sName = sPrefix & "_" & GetNodeName(lMember)
    lProcedure = pvFindImplementation(lNode, sName, eAccessor)
    If lProcedure = 0 Then
        '--- reported
    ElseIf g_uTree.Nodes(lMember).Kind = ucsNodVariable Then
        If eAccessor = ucsFlgGet And g_uTree.Nodes(lProcedure).DataType <> g_uTree.Nodes(lMember).DataType Then
            If Not (IsPictureType(g_uTree.Nodes(lProcedure).DataType) And IsPictureType(g_uTree.Nodes(lMember).DataType)) Then
                ReportError ucsErrWrongHandler, lProcedure, Param:=sName
            End If
        End If
    ElseIf Not pvIsSameSignature(lProcedure, lMember) Then
        ReportError ucsErrWrongHandler, lProcedure, Param:=sName
    Else
        NotePart lProcedure, 0, Len(sPrefix), GetTypeNode(eType)
        NotePart lProcedure, Len(sPrefix) + 1, Len(GetNodeName(lMember)), lMember
        With g_uOutput.Types(g_eClass)
            For lIdx = 1 To .MethodCount
                If .Methods(lIdx).Procedure = g_uTree.Nodes(lProcedure).Index Then
                    .Methods(lIdx).Target = g_uTree.Nodes(lMember).Index
                End If
            Next
        End With
    End If
End Sub

'--- the same for an interface from a type library
Private Sub pvConnectLibrary(ByVal lNode As Long, ByVal eType As UcsDataTypeEnum)
    Dim lType           As Long
    Dim lIndex          As Long
    Dim uMember         As UcsLibraryMember
    Dim lFirstMethod    As Long
    Dim eAccessor       As UcsNodeFlagEnum
    Dim sName           As String
    Dim lProcedure      As Long
    Dim eClass          As UcsDataTypeEnum

    lType = FindTypeByName(g_uOutput.Types(eType).Name)
    lIndex = 1
    Do While GetInterfaceMethod(lType, lIndex, uMember, lFirstMethod)
        If LenB(uMember.Name) <> 0 Then
            SetInterfaceArgSize eType, lIndex, uMember
            Select Case uMember.Kind
            Case ucsMbrGet
                eAccessor = ucsFlgGet
            Case ucsMbrLet
                eAccessor = ucsFlgLet
            Case ucsMbrSet
                eAccessor = ucsFlgSet
            Case Else
                eAccessor = 0
            End Select
            sName = GetMemberPrefix(g_uOutput.Types(eType).Name) & uMember.Name
            If Not pvIsKnownMember(uMember) Or (uMember.HasResult And Not uMember.HasStatus) Then
                '--- also a method that returns a UDT as in C++
                ReportError ucsErrNotSupported, lNode, Param:=sName
            Else
                lProcedure = pvFindImplementation(lNode, sName, eAccessor)
                If lProcedure <> 0 Then
                    If Not pvIsLibrarySignature(lProcedure, uMember) Then
                        ReportError ucsErrWrongHandler, lProcedure, Param:=sName
                    End If
                End If
            End If
        End If
        lIndex = lIndex + 1
    Loop
    '--- a class of the program can stand for the same interface, as PropertyBag does for that of VB6
    eClass = FindClassById(g_uOutput.Types(eType).InterfaceId)
    If eClass <> ucsTypNone And eClass <> g_eClass Then
        If AddInterface(g_eClass, eClass) Then
            pvConnectInterface lNode, eClass, Prefix:=GetShortName(g_uOutput.Types(eType).Name)
        End If
    End If
End Sub

Private Function pvIsKnownMember(uMember As UcsLibraryMember) As Boolean
    Dim lIdx            As Long

    pvIsKnownMember = True
    For lIdx = 0 To UBound(uMember.Params)
        If GetLibraryParamType(uMember.Params(lIdx)) = ucsTypNone And (lIdx < UBound(uMember.Params) Or uMember.DataType <> ucsTypNone) Then
            pvIsKnownMember = False
        End If
    Next
End Function

Private Function pvIsLibrarySignature(ByVal lProcedure As Long, uMember As UcsLibraryMember) As Boolean
    Dim lParam          As Long
    Dim lIdx            As Long
    Dim bByVal          As Boolean

    If Not pvIsSameType(g_uTree.Nodes(lProcedure).DataType, GetLibraryParamType(uMember.Params(UBound(uMember.Params)))) Then
        Exit Function
    End If
    lParam = g_uTree.Nodes(lProcedure).FirstChild
    For lIdx = 0 To UBound(uMember.Params) - 1
        If g_uTree.Nodes(lParam).Kind <> ucsNodParameter Then
            Exit Function
        End If
        bByVal = ((uMember.Params(lIdx).Flags And (ucsFlgByVal Or ucsFlgBuffer)) <> 0)
        If Not pvIsSameType(g_uTree.Nodes(lParam).DataType, GetLibraryParamType(uMember.Params(lIdx))) Then
            Exit Function
        ElseIf ((g_uTree.Nodes(lParam).Flags And ucsFlgByVal) <> 0) <> bByVal Or ((g_uTree.Nodes(lParam).Flags Xor uMember.Params(lIdx).Flags) And ucsFlgParamArray) <> 0 Then
            Exit Function
        End If
        lParam = g_uTree.Nodes(lParam).NextNode
    Next
    pvIsLibrarySignature = (g_uTree.Nodes(lParam).Kind <> ucsNodParameter)
End Function

'--- a class of a type library is its default interface
Private Function pvIsSameType(ByVal eLeft As UcsDataTypeEnum, ByVal eRight As UcsDataTypeEnum) As Boolean
    pvIsSameType = (eLeft = eRight)
    If GetKind(eLeft) = ucsKndExternal And GetKind(eRight) = ucsKndExternal Then
        pvIsSameType = (g_uOutput.Types(eLeft).InterfaceId = g_uOutput.Types(eRight).InterfaceId)
    End If
End Function

'--- the procedure of the current class with this name, 0 if it was reported that there is none
Private Function pvFindImplementation(ByVal lNode As Long, sName As String, ByVal eAccessor As UcsNodeFlagEnum) As Long
    Dim lSymbol         As Long
    Dim lProcedure      As Long
    Dim sFull           As String

    lSymbol = FindDeclared(InternName(sName), g_lUnit, g_eClass)
    If lSymbol <> 0 Then
        Select Case eAccessor
        Case ucsFlgLet
            lProcedure = g_aSymbols(lSymbol).LetNode
        Case ucsFlgSet
            lProcedure = g_aSymbols(lSymbol).SetNode
        Case Else
            lProcedure = g_aSymbols(lSymbol).Node
        End Select
        If g_uTree.Nodes(lProcedure).Kind <> ucsNodProcedure Then
            lProcedure = 0
        ElseIf (g_uTree.Nodes(lProcedure).Flags And (ucsFlgGet Or ucsFlgLet Or ucsFlgSet)) <> eAccessor Then
            lProcedure = 0
        End If
    End If
    If lProcedure = 0 Then
        sFull = sName
        Select Case eAccessor
        Case ucsFlgGet
            sFull = "Property Get " & sName
        Case ucsFlgLet
            sFull = "Property Let " & sName
        Case ucsFlgSet
            sFull = "Property Set " & sName
        End Select
        ReportError ucsErrNotImplemented, lNode, Param:=sFull
    End If
    pvFindImplementation = lProcedure
End Function

'--- the procedures for the events of WithEvents variables, after all signatures are known
Private Sub pvConnectEvents(ByVal lParent As Long)
    Dim lNode           As Long
    Dim eSink           As UcsDataTypeEnum
    Dim bElement        As Boolean
    Dim lType           As Long
    Dim lIdx            As Long
    Dim uMember         As UcsLibraryMember

    lNode = g_uTree.Nodes(lParent).FirstChild
    Do While lNode <> 0
        If g_uTree.Nodes(lNode).Kind = ucsNodImplements Then
            If g_uTree.Nodes(lNode).DataType <> ucsTypNone Then
                pvConnectInterface lNode, g_uTree.Nodes(lNode).DataType
            End If
        ElseIf g_uTree.Nodes(lNode).Symbol = 0 Then
            '--- not declared because of an error
        ElseIf g_uTree.Nodes(lNode).Kind = ucsNodClass Then
            g_eClass = g_aSymbols(g_uTree.Nodes(lNode).Symbol).DataType
            pvConnectEvents lNode
            g_eClass = ucsTypNone
        ElseIf g_uTree.Nodes(lNode).Kind = ucsNodVariable Then
            eSink = g_aSymbols(g_uTree.Nodes(lNode).Symbol).SinkType
            bElement = (GetKind(eSink) = ucsKndArray)
            If bElement Then
                eSink = g_uOutput.Types(eSink).ElementType
            End If
            If eSink = 0 Then
                '--- without events
            ElseIf LenB(g_uOutput.Types(eSink).InterfaceId) <> 0 Then
                lType = FindEventType(FindTypeByName(g_uOutput.Types(g_uOutput.Types(eSink).ElementType).Name))
                lIdx = 1
                Do While GetLibraryMember(lType, lIdx, uMember)
                    pvConnectEvent eSink, lNode, uMember.Name, uMember.Id, 0, uMember.ParamCount, bElement
                    lIdx = lIdx + 1
                Loop
            Else
                pvConnectClassEvents eSink, lNode, bElement
            End If
        End If
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Sub

'--- an object from a type library that the class adds to its own members has a sink too. Its events come after those of
'--- the class and of its base, and before the others, as the members do
Private Sub pvConnectClassEvents(ByVal eSink As UcsDataTypeEnum, ByVal lNode As Long, ByVal bElement As Boolean)
    Dim eType           As UcsDataTypeEnum
    Dim lField          As Long
    Dim lType           As Long
    Dim eBase           As UcsDataTypeEnum
    Dim cEvents         As Collection
    Dim sNames          As String
    Dim vElem           As Variant
    Dim lEvent          As Long
    Dim eOuter          As UcsDataTypeEnum
    Dim uType           As UcsLibraryType
    Dim lIdx            As Long
    Dim uMember         As UcsLibraryMember

    eType = g_uOutput.Types(eSink).ElementType
    lField = FindObjectField(eType)
    If lField <> 0 Then
        If g_aSymbols(lField).DataType = ucsTypObj Then
            lField = 0
        End If
    End If
    If lField <> 0 Then
        lType = FindTypeByName(g_uOutput.Types(g_aSymbols(lField).DataType).Name)
        GetLibraryType lType, uType
        lType = FindEventType(lType)
        If FindBaseField(eType) <> 0 Then
            eBase = g_aSymbols(FindBaseField(eType)).DataType
        End If
    End If
    '--- each control of the same class needs the same list
    If eType > UBound(m_aEvents) Then
        Set cEvents = GetClassEvents(eType)
    Else
        If m_aEvents(eType) Is Nothing Then
            Set m_aEvents(eType) = GetClassEvents(eType)
        End If
        Set cEvents = m_aEvents(eType)
    End If
    sNames = "|"
    If lType <> 0 Then
        For Each vElem In cEvents
            If g_aSymbols(g_uTree.Nodes(vElem).Symbol).Owner = eType Or g_aSymbols(g_uTree.Nodes(vElem).Symbol).Owner = eBase Then
                sNames = sNames & LCase$(GetNodeName(vElem)) & "|"
            End If
        Next
        eOuter = AddType(ucsKndSink, GetNodeName(lNode))
        g_uOutput.Types(eOuter).ElementType = g_aSymbols(lField).DataType
        g_uOutput.Types(eOuter).InterfaceId = uType.EventId
        g_uOutput.Types(eSink).BaseField = eOuter
        lIdx = 1
        Do While GetLibraryMember(lType, lIdx, uMember)
            If InStr(sNames, "|" & LCase$(uMember.Name) & "|") = 0 Then
                pvConnectEvent eOuter, lNode, uMember.Name, uMember.Id, 0, uMember.ParamCount, bElement
                sNames = sNames & "-" & LCase$(uMember.Name) & "|"
            End If
            lIdx = lIdx + 1
        Loop
    End If
    For Each vElem In cEvents
        lEvent = vElem
        If InStr(sNames, "|-" & LCase$(GetNodeName(lEvent)) & "|") = 0 Then
            pvConnectEvent eSink, lNode, GetNodeName(lEvent), g_uTree.Nodes(lEvent).Index, lEvent, 0, bElement
        End If
    Next
End Sub

'--- lEvent is the declaration of the event, for an event from a type library only the number of parameters is known
Private Sub pvConnectEvent(ByVal eSink As UcsDataTypeEnum, ByVal lVariable As Long, sEvent As String, ByVal lTarget As Long, ByVal lEvent As Long, ByVal lParams As Long, ByVal bElement As Boolean)
    Dim sVariable       As String
    Dim lSymbol         As Long
    Dim lNode           As Long
    Dim lCount          As Long
    Dim lParam          As Long
    Dim bFits           As Boolean

    sVariable = GetNodeName(lVariable)
    lSymbol = FindDeclared(InternName(sVariable & "_" & sEvent), g_lUnit, g_eClass)
    If lSymbol = 0 And g_eClass <> ucsTypNone Then
        If FindBaseField(g_eClass) = g_uTree.Nodes(lVariable).Symbol Then
            '--- Form_Load is right for any name of the variable with the form
            sVariable = GetShortName(g_uOutput.Types(g_aSymbols(g_uTree.Nodes(lVariable).Symbol).DataType).Name)
            lSymbol = FindDeclared(InternName(sVariable & "_" & sEvent), g_lUnit, g_eClass)
        End If
    End If
    If lSymbol = 0 Then
        Exit Sub
    ElseIf g_aSymbols(lSymbol).Kind <> ucsSymProcedure Then
        Exit Sub
    End If
    lNode = g_aSymbols(lSymbol).Node
    If g_uTree.Nodes(lNode).Kind <> ucsNodProcedure Then
        Exit Sub
    End If
    If lEvent <> 0 Then
        If g_eClass <> ucsTypNone Then
            If FindBaseField(g_eClass) = g_uTree.Nodes(lVariable).Symbol Then
                '--- what happens to the object itself has another event than what the form around it hears
                lCount = pvFindEvent(g_uOutput.Types(eSink).ElementType, STR_OWN_EVENT & sEvent)
                If lCount <> 0 Then
                    lTarget = g_uTree.Nodes(lCount).Index
                End If
            End If
        End If
        bFits = pvIsSameSignature(lNode, lEvent, HasIndex:=bElement)
        If Not bFits Then
            '--- a handler for the object in the control gets the parameters that the OCX has
            lCount = pvFindEvent(g_uOutput.Types(eSink).ElementType, STR_OBJECT_EVENT & sEvent)
            If lCount <> 0 Then
                bFits = pvIsSameSignature(lNode, lCount, HasIndex:=bElement)
                lTarget = g_uTree.Nodes(lCount).Index
            End If
        End If
    Else
        lParam = g_uTree.Nodes(lNode).FirstChild
        Do While g_uTree.Nodes(lParam).Kind = ucsNodParameter
            lCount = lCount + 1
            lParam = g_uTree.Nodes(lParam).NextNode
        Loop
        bFits = (lCount = lParams + Abs(bElement))
    End If
    NotePart lNode, 0, Len(sVariable), lVariable
    If lEvent <> 0 Then
        NotePart lNode, Len(sVariable) + 1, Len(sEvent), lEvent
    End If
    If bFits Then
        lCount = AddMethod(eSink, sEvent, ucsMbrMethod, g_uTree.Nodes(lNode).Index, False)
        g_uOutput.Types(eSink).Methods(lCount).Target = lTarget
    Else
        ReportError ucsErrWrongHandler, lNode, Param:=GetNodeName(lNode)
    End If
End Sub

Private Function pvFindEvent(ByVal eType As UcsDataTypeEnum, sName As String) As Long
    Dim vElem           As Variant

    For Each vElem In GetClassEvents(eType)
        If StrComp(GetNodeName(vElem), sName, vbTextCompare) = 0 Then
            pvFindEvent = vElem
            Exit Function
        End If
    Next
End Function

'--- HasIndex is for a first parameter that only the first one has
Private Function pvIsSameSignature(ByVal lFirst As Long, ByVal lSecond As Long, Optional ByVal HasIndex As Boolean) As Boolean
    Dim lLeft           As Long
    Dim lRight          As Long

    If Not pvIsSameType(g_uTree.Nodes(lFirst).DataType, g_uTree.Nodes(lSecond).DataType) Then
        Exit Function
    End If
    lLeft = g_uTree.Nodes(lFirst).FirstChild
    lRight = g_uTree.Nodes(lSecond).FirstChild
    If HasIndex Then
        If g_uTree.Nodes(lLeft).Kind <> ucsNodParameter Or (g_uTree.Nodes(lLeft).Flags And ucsFlgOptional) <> 0 Then
            Exit Function
        ElseIf g_uTree.Nodes(lLeft).DataType <> ucsTypInt And g_uTree.Nodes(lLeft).DataType <> ucsTypLong Then
            Exit Function
        End If
        lLeft = g_uTree.Nodes(lLeft).NextNode
    End If
    Do While g_uTree.Nodes(lLeft).Kind = ucsNodParameter And g_uTree.Nodes(lRight).Kind = ucsNodParameter
        If Not pvIsSameType(g_uTree.Nodes(lLeft).DataType, g_uTree.Nodes(lRight).DataType) Then
            Exit Function
        ElseIf ((g_uTree.Nodes(lLeft).Flags Xor g_uTree.Nodes(lRight).Flags) And (ucsFlgByVal Or ucsFlgOptional Or ucsFlgParamArray)) <> 0 Then
            Exit Function
        End If
        lLeft = g_uTree.Nodes(lLeft).NextNode
        lRight = g_uTree.Nodes(lRight).NextNode
    Loop
    pvIsSameSignature = (g_uTree.Nodes(lLeft).Kind <> ucsNodParameter And g_uTree.Nodes(lRight).Kind <> ucsNodParameter)
End Function

'--- a constant can be without a type
Private Function pvResolveConstant(ByVal lNode As Long) As UcsDataTypeEnum
    pvResolveConstant = g_uTree.Nodes(lNode).DataType
    If g_uTree.Nodes(lNode).TypeNode <> 0 Or (g_uTree.Nodes(lNode).Flags And ucsFlgArray) <> 0 Then
        pvResolveConstant = ResolveDeclared(lNode)
        If pvResolveConstant = ucsTypNone Then
            '--- reported, or an array without a type
            If g_uTree.Nodes(lNode).TypeNode = 0 Then
                ReportError ucsErrMissingType, lNode, Param:=GetNodeName(lNode)
            End If
        ElseIf GetKind(pvResolveConstant) = ucsKndArray Then
            If g_uOutput.Types(pvResolveConstant).DimCount > 0 Then
                ReportError ucsErrExpected, g_uTree.Nodes(lNode).Bounds, Param:="()"
                pvResolveConstant = ucsTypNone
            ElseIf GetElement(pvResolveConstant) >= ucsTypObj Then
                ReportError ucsErrWrongType, g_uTree.Nodes(lNode).TypeNode, Param:=GetTypeText(ucsTypStr)
                pvResolveConstant = ucsTypNone
            End If
        ElseIf GetKind(pvResolveConstant) = ucsKndFixedString Then
            '--- EvaluateConstant gives the value its length
            pvResolveConstant = ucsTypStr
        ElseIf pvResolveConstant >= LNG_TYPE_FIRST Or pvResolveConstant = ucsTypObj Then
            ReportError ucsErrWrongType, g_uTree.Nodes(lNode).TypeNode, Param:=GetTypeText(ucsTypVar)
            pvResolveConstant = ucsTypNone
        End If
        If pvResolveConstant = ucsTypNone And g_uTree.Nodes(lNode).Symbol <> 0 Then
            g_aSymbols(g_uTree.Nodes(lNode).Symbol).State = ucsStaFailed
        End If
    End If
End Function

Private Function pvIsNew(ByVal lNode As Long) As Boolean
    pvIsNew = ((g_uTree.Nodes(lNode).Flags And ucsFlgNew) <> 0)
End Function

Private Sub pvCheckNew(ByVal lNode As Long)
    Dim eType           As UcsDataTypeEnum

    If pvIsNew(lNode) Then
        eType = g_uTree.Nodes(lNode).DataType
        If GetKind(eType) = ucsKndArray Then
            eType = GetElement(eType)
        End If
        If Not CheckCreatable(eType, g_uTree.Nodes(lNode).TypeNode) Then
            g_uTree.Nodes(lNode).Flags = g_uTree.Nodes(lNode).Flags And Not ucsFlgNew
        End If
    End If
End Sub

Private Sub pvResolveSignature(ByVal lNode As Long)
    Dim lParam          As Long
    Dim eType           As UcsDataTypeEnum
    Dim vValue          As Variant
    Dim bOptional       As Boolean

    If g_uTree.Nodes(lNode).DataType <> ucsTypNone Or g_uTree.Nodes(lNode).TypeNode <> 0 Then
        ResolveDeclared lNode
    End If
    lParam = g_uTree.Nodes(lNode).FirstChild
    Do While g_uTree.Nodes(lParam).Kind = ucsNodParameter
        If (g_uTree.Nodes(lParam).Flags And ucsFlgParamArray) <> 0 Then
            If g_uTree.Nodes(g_uTree.Nodes(lParam).NextNode).Kind = ucsNodParameter And (g_uTree.Nodes(lNode).Flags And (ucsFlgLet Or ucsFlgSet)) = 0 Then
                ReportError ucsErrExpected, g_uTree.Nodes(lParam).NextNode, Param:=")"
            End If
        End If
        eType = ResolveDeclared(lParam)
        If (g_uTree.Nodes(lParam).Flags And ucsFlgByVal) <> 0 And (GetSlot(eType) = ucsTypRec And g_uTree.Nodes(lNode).Kind <> ucsNodDeclare Or GetSlot(eType) = ucsTypArr) Then
            '--- of a Declare only the calls are not possible, as in VB6
            ReportError ucsErrMustBeByRef, lParam, Param:=GetNodeName(lParam)
        ElseIf GetKind(eType) = ucsKndFixedString Then
            ReportError ucsErrWrongType, lParam, Param:=GetTypeText(ucsTypStr)
        ElseIf (g_uTree.Nodes(lParam).Flags And ucsFlgParamArray) <> 0 And GetElement(eType) <> ucsTypVar Then
            ReportError ucsErrWrongType, lParam, Param:="Variant()"
        End If
        If (g_uTree.Nodes(lParam).Flags And ucsFlgOptional) <> 0 Then
            bOptional = True
        ElseIf bOptional And (g_uTree.Nodes(lNode).Flags And (ucsFlgLet Or ucsFlgSet)) = 0 Then
            ReportError ucsErrExpected, lParam, Param:="Optional"
        End If
        If g_uTree.Nodes(g_uTree.Nodes(lParam).FirstChild).Kind = ucsNodNothing And (GetSlot(eType) = ucsTypObj Or eType = ucsTypVar) Then
            '--- the value it has anyway
        ElseIf g_uTree.Nodes(lParam).FirstChild <> 0 And GetSlot(eType) = ucsTypObj Then
            '--- any constant is accepted and the object is still Nothing, as in VB6
            EvaluateNode g_uTree.Nodes(lParam).FirstChild, ucsTypNone, vValue
        ElseIf g_uTree.Nodes(lParam).FirstChild <> 0 And eType >= LNG_TYPE_FIRST Then
            If GetKind(eType) <> ucsKndFixedString Then
                ReportError ucsErrWrongType, lParam, Param:=GetTypeText(ucsTypVar)
            End If
        ElseIf g_uTree.Nodes(lParam).FirstChild <> 0 And eType <> ucsTypNone Then
            If EvaluateNode(g_uTree.Nodes(lParam).FirstChild, eType, vValue) Then
                g_uTree.Nodes(lParam).Value = vValue
            End If
        End If
        lParam = g_uTree.Nodes(lParam).NextNode
    Loop
End Sub

'--- leaves only the parameters under the node and keeps the names of the function and the library in its value
Private Sub pvResolveDeclare(ByVal lNode As Long)
    Dim eFlags          As UcsNodeFlagEnum
    Dim lChild          As Long
    Dim vLibrary        As Variant
    Dim vAlias          As Variant

    eFlags = g_uTree.Nodes(lNode).Flags
    If g_aUnits(g_lUnit).IsAnsi Then
        eFlags = eFlags Or ucsFlgAnsi
        g_uTree.Nodes(lNode).Flags = eFlags
    End If
    lChild = g_uTree.Nodes(lNode).FirstChild
    With g_uTree.Tokens(g_uTree.Nodes(lNode).Token)
        '--- the names of functions are case-sensitive
        vAlias = Mid$(m_aUnitTexts(g_lUnit), .Position, .Size)
    End With
    If Left$(vAlias, 1) = "[" Then
        vAlias = Split(Mid$(vAlias, 2), "]")(0)
    ElseIf vAlias Like "*[%&!#@$]" Then
        '--- the character is its type
        vAlias = Left$(vAlias, Len(vAlias) - 1)
    End If
    If EvaluateNode(lChild, ucsTypStr, vLibrary) Then
        lChild = g_uTree.Nodes(lChild).NextNode
        If lChild <> 0 And g_uTree.Nodes(lChild).Kind <> ucsNodParameter Then
            If EvaluateNode(lChild, ucsTypStr, vAlias) Then
                lChild = g_uTree.Nodes(lChild).NextNode
            End If
        End If
    End If
    Do While lChild <> 0 And g_uTree.Nodes(lChild).Kind <> ucsNodParameter
        lChild = g_uTree.Nodes(lChild).NextNode
    Loop
    g_uTree.Nodes(lNode).FirstChild = lChild
    If LCase$(Right$(vLibrary, Len(STR_OBJECT_FILE))) = STR_OBJECT_FILE Then
        pvResolveObjectFunction lNode, GetFullPath(CombinePath(g_aUnits(g_lUnit).FileName, CStr(vLibrary))), CStr(vAlias)
        eFlags = g_uTree.Nodes(lNode).Flags
    Else
        AddKnownFunction CStr(vLibrary), CStr(vAlias)
        g_uTree.Nodes(lNode).Value = vAlias & "|" & vLibrary
    End If
    Do While lChild <> 0
        pvResolveDeclareParameter lChild, eFlags
        lChild = g_uTree.Nodes(lChild).NextNode
    Loop
End Sub

'--- the name in the object file says which calling convention the function has
Private Sub pvResolveObjectFunction(ByVal lNode As Long, sFile As String, sName As String)
    Dim sText           As String
    Dim sSymbol         As String
    Dim bIsCDecl        As Boolean

    If m_lObjectNode = 0 Then
        m_lObjectNode = lNode
    End If
    If Not AddObjectFile(sFile, sText) Then
        m_bObjectFailed = True
        ReportError ucsErrNotLinked, lNode, Param:=sText
        Exit Sub
    End If
    sSymbol = FindObjectFunction(sFile, sName)
    If LenB(sSymbol) = 0 Then
        ReportError ucsErrNotLinked, lNode, Param:=Mid$(sFile, InStrRev(sFile, "\") + 1) & ": there is no function '" & sName & "'"
        Exit Sub
    End If
    bIsCDecl = (g_uTree.Nodes(lNode).Flags And ucsFlgCDecl) <> 0
    If InStr(2, sSymbol, "@") > 0 Then
        If bIsCDecl Then
            ReportError ucsErrNotLinked, lNode, Param:=Mid$(sFile, InStrRev(sFile, "\") + 1) & ": '" & sName & "' is not CDecl"
            Exit Sub
        End If
    ElseIf Left$(sSymbol, 1) = "_" Then
        g_uTree.Nodes(lNode).Flags = g_uTree.Nodes(lNode).Flags Or ucsFlgCDecl
    End If
    g_uTree.Nodes(lNode).Value = sSymbol & "|" & STR_OBJECT_FILE
End Sub

'--- a function can write in a String that is passed ByVal, so the procedure takes the variable itself.
'--- Name() As Any is the address of an array variable, as for a single value
Private Sub pvResolveDeclareParameter(ByVal lParam As Long, ByVal eDeclare As UcsNodeFlagEnum)
    Dim eFlags          As UcsNodeFlagEnum
    Dim lType           As Long

    eFlags = g_uTree.Nodes(lParam).Flags
    lType = g_uTree.Nodes(lParam).TypeNode
    If (eFlags And ucsFlgParamArray) <> 0 And (eDeclare And ucsFlgCDecl) = 0 Then
        ReportError ucsErrExpected, lParam, Param:="CDecl"
    End If
    If lType <> 0 Then
        If LCase$(GetNodeName(lType)) = "any" Then
            If FindTypeSymbol(g_uTree.Nodes(lType).NameId) = 0 Then
                If (eFlags And ucsFlgByVal) <> 0 Then
                    eFlags = eFlags Or ucsFlgBuffer
                End If
                eFlags = (eFlags And Not ucsFlgArray) Or ucsFlgAny Or ucsFlgByVal Or (eDeclare And ucsFlgAnsi)
                g_uTree.Nodes(lParam).TypeNode = 0
                g_uTree.Nodes(lParam).DataType = GetPointerType()
                lType = 0
            End If
        End If
    End If
    If (eFlags And (ucsFlgByVal Or ucsFlgAny Or ucsFlgArray)) = ucsFlgByVal Then
        If lType <> 0 Then
            If g_uTree.Nodes(lType).DataType = ucsTypStr Then
                eFlags = (eFlags And Not ucsFlgByVal) Or ucsFlgBuffer
            End If
        ElseIf g_uTree.Nodes(lParam).DataType = ucsTypStr Then
            eFlags = (eFlags And Not ucsFlgByVal) Or ucsFlgBuffer
        End If
    End If
    g_uTree.Nodes(lParam).Flags = eFlags
End Sub

'--- Static variables live as long as the module or the object. The node keeps the symbol
Private Sub pvDeclareStatics(ByVal lProcedure As Long, ByVal lNode As Long, ByVal bAll As Boolean)
    Dim eType           As UcsDataTypeEnum
    Dim lSymbol         As Long
    Dim sName           As String

    Do While lNode <> 0
        If g_uTree.Nodes(lNode).Kind = ucsNodVariable And g_uTree.Nodes(lNode).FirstChild = 0 Then
            If bAll Or (g_uTree.Nodes(lNode).Flags And ucsFlgStatic) <> 0 Then
                eType = ResolveDeclared(lNode)
                pvCheckNew lNode
                sName = pvGetProcedureName(lProcedure) & "." & GetNodeName(lNode)
                lSymbol = AddSymbol(IIf(g_eClass = ucsTypNone, ucsSymGlobal, ucsSymField), g_uTree.Nodes(lNode).NameId, lNode)
                g_aSymbols(lSymbol).Index = pvAddStatic(lNode, sName, eType)
                g_aSymbols(lSymbol).DataType = eType
                g_aSymbols(lSymbol).IsNew = pvIsNew(lNode)
            End If
        ElseIf g_uTree.Nodes(lNode).Kind = ucsNodConstant Then
            '--- a constant of the procedure can be the size of a static array
            If FindLocal(g_uTree.Nodes(lNode).NameId) = 0 Then
                lSymbol = AddSymbol(ucsSymConstant, g_uTree.Nodes(lNode).NameId, lNode)
                g_aSymbols(lSymbol).DataType = pvResolveConstant(lNode)
                LinkLocal lSymbol
            End If
        ElseIf g_uTree.Nodes(lNode).FirstChild <> 0 Then
            pvDeclareStatics lProcedure, g_uTree.Nodes(lNode).FirstChild, bAll
        End If
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Sub

'--- each Attribute VB_Base has to name a field of the class whose type is another class, of the program or of a library
Private Sub pvCheckBases()
    Dim lNode           As Long
    Dim eType           As UcsDataTypeEnum

    For lNode = 1 To g_uTree.NodeCount
        If g_uTree.Nodes(lNode).Kind = ucsNodAttribute Then
            eType = g_uTree.Nodes(lNode).DataType
            If eType >= LNG_TYPE_FIRST Then
                If LCase$(GetNodeName(lNode)) = "vb_base" Then
                    If Not pvIsBaseName(eType, g_uTree.Nodes(lNode).Symbol) Then
                        If Not IsObjectAlias(eType) Then
                            If FindClassAlias(eType) = 0 Then
                                ReportError ucsErrExpected, g_uTree.Nodes(lNode).LastChild, Param:="name of a variable with an object"
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next
End Sub

Private Function pvIsBaseName(ByVal eType As UcsDataTypeEnum, ByVal lName As Long) As Boolean
    Dim lSymbol         As Long

    lSymbol = FindBaseField(eType)
    If lSymbol <> 0 Then
        pvIsBaseName = (g_aSymbols(lSymbol).NameId = lName)
    End If
    lSymbol = FindObjectField(eType)
    If lSymbol <> 0 And Not pvIsBaseName Then
        pvIsBaseName = (g_aSymbols(lSymbol).NameId = lName)
    End If
End Function

Private Sub pvCompleteClasses()
    Dim lIdx            As Long
    Dim lSymbol         As Long

    For lIdx = LNG_TYPE_FIRST To LNG_TYPE_FIRST + g_uOutput.TypeCount - 1
        If g_uOutput.Types(lIdx).Kind = ucsKndClass Then
            g_uOutput.Types(lIdx).ProgId = GetProgId(lIdx)
            If GetTypeProject(lIdx) = 1 And LenB(frGetSetting("ProjectName")) <> 0 And Not m_bIsLibrary Then
                g_uOutput.Types(lIdx).ProgId = frGetSetting("ProjectName") & "." & g_uOutput.Types(lIdx).Name
            End If
            g_uOutput.Types(lIdx).Project = GetTypeProject(lIdx)
            CalcLayout g_uOutput.Types, lIdx
            lSymbol = FindBaseField(lIdx)
            If lSymbol <> 0 Then
                g_uOutput.Types(lIdx).BaseField = g_aSymbols(lSymbol).Index
            End If
            lSymbol = FindObjectField(lIdx)
            If lSymbol <> 0 Then
                g_uOutput.Types(lIdx).ObjectField = g_aSymbols(lSymbol).Index
                If FindBaseField(lIdx) <> 0 Then
                    If FindObjectField(g_aSymbols(FindBaseField(lIdx)).DataType) <> 0 Then
                        SetPartType g_aSymbols(lSymbol).DataType
                    End If
                End If
            End If
        End If
    Next
End Sub

'--- programs with machine code of their own find the methods of an object by their places, which are those of VB6. Only they
'--- ask for the address of an object
Private Sub pvAddTables()
    Dim lUnit           As Long
    Dim lNode           As Long
    Dim eType           As UcsDataTypeEnum

    If Not m_bNeedsTables Or g_bX64 Then
        Exit Sub
    End If
    For lUnit = 1 To g_lUnits
        If Not g_aUnits(lUnit).IsLibrary Then
            lNode = g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild
            Do While lNode <> 0
                If g_uTree.Nodes(lNode).Kind = ucsNodClass And (g_uTree.Nodes(lNode).Flags And ucsFlgPartial) = 0 And g_uTree.Nodes(lNode).Symbol <> 0 Then
                    eType = g_aSymbols(g_uTree.Nodes(lNode).Symbol).DataType
                    If GetKind(eType) = ucsKndClass And Not (m_bIsLibrary And g_uOutput.Types(eType).IsExposed) Then
                        pvAddTable lNode, eType
                    End If
                End If
                lNode = g_uTree.Nodes(lNode).NextNode
            Loop
        End If
    Next
End Sub

'--- public variables, three places for each Implements, public variables with events, public methods, all others. The part of
'--- the class that veb import writes is not in the code of VB6
Private Sub pvAddTable(ByVal lClass As Long, ByVal eType As UcsDataTypeEnum)
    Dim eBase           As UcsDataTypeEnum
    Dim lLevel          As Long
    Dim lPass           As Long
    Dim lNode           As Long
    Dim lSymbol         As Long
    Dim lIdx            As Long
    Dim bEvents         As Boolean

    eBase = eType
    For lLevel = 1 To LNG_MAX_BASES
        lSymbol = FindBaseField(eBase)
        If lSymbol = 0 Then
            Exit For
        End If
        eBase = g_aSymbols(lSymbol).DataType
        Select Case GetShortName(g_uOutput.Types(eBase).Name)
        Case "Form", "MDIForm"
            g_uOutput.Types(eType).SlotBase = LNG_FORM_SLOTS
        Case "UserControl"
            g_uOutput.Types(eType).SlotBase = LNG_CONTROL_SLOTS
        Case "PropertyPage"
            g_uOutput.Types(eType).SlotBase = LNG_PAGE_SLOTS
        End Select
    Next
    ReDim g_uOutput.Types(eType).Slots(0 To 15) As Long
    For lPass = 1 To 5
        lNode = g_uTree.Nodes(lClass).FirstChild
        Do While lNode <> 0
            lSymbol = g_uTree.Nodes(lNode).Symbol
            Select Case g_uTree.Nodes(lNode).Kind
            Case ucsNodVariable
                bEvents = ((g_uTree.Nodes(lNode).Flags And ucsFlgWithEvents) <> 0)
                If lSymbol <> 0 And (lPass = 1 And Not bEvents Or lPass = 3 And bEvents) Then
                    If g_aSymbols(lSymbol).IsPublic Then
                        pvAddFieldSlots eType, lSymbol
                    End If
                End If
            Case ucsNodImplements
                If lPass = 2 Then
                    For lIdx = 1 To LNG_INTERFACE_SLOTS
                        pvAddSlot eType, 0
                    Next
                End If
            Case ucsNodProcedure
                If lPass >= 4 Then
                    For lIdx = 1 To g_uOutput.Types(eType).MethodCount
                        If g_uOutput.Types(eType).Methods(lIdx).Procedure = g_uTree.Nodes(lNode).Index And g_uOutput.Types(eType).Methods(lIdx).IsPublic = (lPass = 4) Then
                            pvAddSlot eType, lIdx
                        End If
                    Next
                End If
            End Select
            lNode = g_uTree.Nodes(lNode).NextNode
        Loop
    Next
    If g_uOutput.Types(eType).SlotCount > LNG_MAX_SLOTS Then
        g_uOutput.Types(eType).SlotCount = 0
    End If
End Sub

'--- Get and Let, and Set too when the variable can have an object
Private Sub pvAddFieldSlots(ByVal eType As UcsDataTypeEnum, ByVal lSymbol As Long)
    Select Case GetSlot(g_aSymbols(lSymbol).DataType)
    Case ucsTypArr, ucsTypRec
        '--- VB6 has none of these
    Case Else
        pvAddSlot eType, GetFieldSlot(g_aSymbols(lSymbol).Index, ucsMbrGet)
        pvAddSlot eType, GetFieldSlot(g_aSymbols(lSymbol).Index, ucsMbrLet)
        If GetSlot(g_aSymbols(lSymbol).DataType) = ucsTypObj Or GetSlot(g_aSymbols(lSymbol).DataType) = ucsTypVar Then
            pvAddSlot eType, GetFieldSlot(g_aSymbols(lSymbol).Index, ucsMbrSet)
        End If
    End Select
End Sub

Private Sub pvAddSlot(ByVal eType As UcsDataTypeEnum, ByVal lSlot As Long)
    With g_uOutput.Types(eType)
        If .SlotCount > UBound(.Slots) Then
            ReDim Preserve .Slots(0 To 2 * .SlotCount) As Long
        End If
        .Slots(.SlotCount) = lSlot
        .SlotCount = .SlotCount + 1
    End With
End Sub

'--- constants come before procedures, because these need their values
Private Sub pvEvaluateConstants(ByVal lParent As Long)
    Dim lNode           As Long

    lNode = g_uTree.Nodes(lParent).FirstChild
    Do While lNode <> 0
        Select Case g_uTree.Nodes(lNode).Kind
        Case ucsNodConstant
            If g_uTree.Nodes(lNode).Symbol <> 0 Then
                EvaluateConstant g_uTree.Nodes(lNode).Symbol
            End If
        Case ucsNodEnum, ucsNodClass
            pvEvaluateConstants lNode
        End Select
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Sub

'--- module variables that take their type from the initial value, in the order in which they get it. After an error nothing is
'--- left to assign
Private Sub pvInferTypes(ByVal lUnit As Long)
    Dim lNode           As Long
    Dim lTarget         As Long
    Dim lSymbol         As Long
    Dim lErrors         As Long
    Dim eType           As UcsDataTypeEnum

    g_lUnit = lUnit
    lNode = g_uTree.Nodes(g_uTree.Nodes(g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild).FirstChild).FirstChild
    Do While lNode <> 0
        If pvIsInitialValue(lNode) Then
            lTarget = g_uTree.Nodes(lNode).FirstChild
            lSymbol = FindDeclared(g_uTree.Nodes(lTarget).NameId, lUnit, ucsTypNone)
            If pvNeedsType(lSymbol) Then
                lErrors = g_uDiags.Count
                eType = pvInferType(g_uTree.Nodes(lTarget).NextNode, g_aSymbols(lSymbol).Node)
                If eType <> ucsTypNone Then
                    g_aSymbols(lSymbol).DataType = eType
                    g_uTree.Nodes(g_aSymbols(lSymbol).Node).DataType = eType
                    g_uOutput.Globals(g_aSymbols(lSymbol).Index).DataType = eType
                    g_uTree.Nodes(lNode).DataType = eType
                Else
                    If g_uDiags.Count = lErrors Then
                        '--- it uses a variable that gets its type later
                        ReportError ucsErrMissingType, g_aSymbols(lSymbol).Node, Param:=GetNodeName(lTarget)
                    End If
                    g_uTree.Nodes(lNode).Kind = ucsNodAttribute
                End If
            End If
        End If
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
    g_lUnit = 1
End Sub

Private Function pvNeedsType(ByVal lSymbol As Long) As Boolean
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).Kind = ucsSymGlobal And g_aSymbols(lSymbol).DataType = ucsTypNone Then
            With g_uTree.Nodes(g_aSymbols(lSymbol).Node)
                pvNeedsType = (.TypeNode = 0 And (.Flags And (ucsFlgArray Or ucsFlgWithEvents)) = 0)
            End With
        End If
    End If
End Function

'--- the type that a value gives to its variable. Nothing and Variants give none
Private Function pvInferType(ByVal lExpr As Long, ByVal lVariable As Long) As UcsDataTypeEnum
    pvInferType = ucsTypNone
    If BindExpression(lExpr) Then
        pvInferType = GetValueType(lExpr)
        If KeepsNull(lExpr) Then
            pvInferType = GetBuiltinType(g_uTree.Nodes(lExpr).Index)
        End If
        If g_uTree.Nodes(lExpr).Kind = ucsNodNothing Or pvInferType = ucsTypVar Then
            ReportError ucsErrMissingType, lVariable, Param:=GetNodeName(lVariable)
            pvInferType = ucsTypNone
        End If
    End If
End Function

'--- the program starts in Main, or in the code outside procedures. The initial values of module variables come
'--- before both. Returns the node of Main if the start code has to call it
Private Function pvFindStart() As Long
    Dim lUnit           As Long
    Dim lStart          As Long
    Dim lNode           As Long
    Dim lCode           As Long
    Dim bValues         As Boolean
    Dim lMain           As Long

    For lUnit = 1 To g_lUnits
        lStart = g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild
        lNode = g_uTree.Nodes(g_uTree.Nodes(lStart).FirstChild).FirstChild
        Do While lNode <> 0
            If pvIsInitialValue(lNode) Then
                bValues = True
            ElseIf lUnit > 1 Then
                ReportError ucsErrCodeInImport, lNode
                Exit Do
            ElseIf lCode = 0 Then
                lCode = lNode
            End If
            lNode = g_uTree.Nodes(lNode).NextNode
        Loop
    Next
    lMain = pvFindMain(1)
    If lMain <> 0 Then
        pvCheckMain lMain
        g_uOutput.StartProcedure = g_uTree.Nodes(lMain).Index
        If lCode <> 0 Then
            ReportError ucsErrMainAndCode, lCode
        End If
    ElseIf lCode = 0 And Not bValues And Not m_bIsLibrary Then
        ReportError ucsErrNoMain, g_aUnits(1).Root
        Exit Function
    End If
    If lCode <> 0 Or bValues Or lMain = 0 Or pvHasProjectMain() Then
        lStart = pvAddStart()
        If lMain <> 0 Then
            g_uTree.Nodes(lStart).DataType = g_uTree.Nodes(lMain).DataType
            pvFindStart = lMain
        End If
    End If
End Function

'--- the node of Main in a file, or 0
Private Function pvFindMain(ByVal lUnit As Long) As Long
    Dim lSymbol         As Long

    lSymbol = FindDeclared(InternName("Main"), lUnit, ucsTypNone)
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).Kind = ucsSymProcedure Then
            pvFindMain = g_aSymbols(lSymbol).Node
        End If
    End If
End Function

Private Sub pvCheckMain(ByVal lMain As Long)
    If g_uTree.Nodes(g_uTree.Nodes(lMain).FirstChild).Kind = ucsNodParameter Then
        ReportError ucsErrMainArguments, lMain
    ElseIf g_uTree.Nodes(lMain).DataType <> ucsTypNone And g_uTree.Nodes(lMain).DataType <> ucsTypLong Then
        ReportError ucsErrMainArguments, lMain
    End If
End Sub

Private Function pvHasProjectMain() As Boolean
    Dim vElem           As Variant

    For Each vElem In m_cProjects
        If pvFindMain(vElem) <> 0 Then
            pvCheckMain pvFindMain(vElem)
            pvHasProjectMain = True
        End If
    Next
End Function

Private Function pvAddStart() As Long
    pvAddStart = g_uTree.Nodes(g_aUnits(1).Root).FirstChild
    g_uTree.Nodes(pvAddStart).Symbol = AddSymbol(ucsSymProcedure, 0, 0)
    pvAddProcedure pvAddStart, ucsMbrMethod
    g_uOutput.StartProcedure = g_uTree.Nodes(pvAddStart).Index
End Function

'--- each Sub outside classes that has no parameters and a name that starts with Test
Private Sub pvFindTests()
    Dim lUnit           As Long
    Dim lNode           As Long

    Set m_cTests = New Collection
    For lUnit = 1 To g_lUnits
        lNode = 0
        If Not g_aUnits(lUnit).IsLibrary Then
            lNode = g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild
        End If
        Do While lNode <> 0
            If pvIsTest(lNode) Then
                m_cTests.Add g_uTree.Nodes(lNode).Index
            End If
            lNode = g_uTree.Nodes(lNode).NextNode
        Loop
    Next
End Sub

Private Function pvIsTest(ByVal lNode As Long) As Boolean
    With g_uTree.Nodes(lNode)
        If .Kind = ucsNodProcedure And .Symbol <> 0 And .DataType = ucsTypNone And (.Flags And (ucsFlgGet Or ucsFlgLet Or ucsFlgSet)) = 0 Then
            If LCase$(Left$(GetNodeName(lNode), 4)) = "test" Then
                pvIsTest = (g_uTree.Nodes(.FirstChild).Kind <> ucsNodParameter)
            End If
        End If
    End With
End Function

Private Function pvIsInitialValue(ByVal lNode As Long) As Boolean
    pvIsInitialValue = (g_uTree.Nodes(lNode).Kind = ucsNodAssign And (g_uTree.Nodes(lNode).Flags And ucsFlgPrivate) <> 0)
End Function

'--- procedures

Private Sub pvCompileItems(ByVal lParent As Long, ByVal lMain As Long)
    Dim lNode           As Long

    lNode = g_uTree.Nodes(lParent).FirstChild
    Do While lNode <> 0
        If g_uTree.Nodes(lNode).Symbol <> 0 Then
            Select Case g_uTree.Nodes(lNode).Kind
            Case ucsNodProcedure
                If NeedsProcedure(lNode) Then
                    pvCompileProcedure lNode, lMain
                End If
            Case ucsNodDeclare
                pvCompileDeclare lNode
            Case ucsNodEvent
                pvCompileEvent lNode
            Case ucsNodClass
                g_eClass = g_aSymbols(g_uTree.Nodes(lNode).Symbol).DataType
                pvCompileItems lNode, 0
                g_eClass = ucsTypNone
            End Select
        End If
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Sub

Private Function pvGetProcedureName(ByVal lNode As Long) As String
    Dim eFlags          As UcsNodeFlagEnum

    pvGetProcedureName = GetNodeName(lNode)
    eFlags = g_uTree.Nodes(lNode).Flags
    If LenB(pvGetProcedureName) = 0 Then
        pvGetProcedureName = "(module)"
    End If
    If g_eClass <> ucsTypNone Then
        pvGetProcedureName = g_uOutput.Types(g_eClass).Name & "." & pvGetProcedureName
    End If
    If (eFlags And ucsFlgGet) <> 0 Then
        pvGetProcedureName = pvGetProcedureName & " [Get]"
    ElseIf (eFlags And ucsFlgLet) <> 0 Then
        pvGetProcedureName = pvGetProcedureName & " [Let]"
    ElseIf (eFlags And ucsFlgSet) <> 0 Then
        pvGetProcedureName = pvGetProcedureName & " [Set]"
    ElseIf g_uTree.Nodes(lNode).Kind = ucsNodEvent Then
        pvGetProcedureName = pvGetProcedureName & " [Event]"
    End If
End Function

Private Sub pvCompileProcedure(ByVal lNode As Long, ByVal lMain As Long)
    Dim lFirstSymbol    As Long
    Dim eType           As UcsDataTypeEnum
    Dim lChild          As Long
    Dim lIdx            As Long
    Dim bMakesControls  As Boolean

    g_bModuleScope = False
    g_bFailed = False
    g_lProcSymbol = g_uTree.Nodes(lNode).Symbol
    g_lResultSymbol = 0
    g_lMeSymbol = 0
    g_lWithSymbol = 0
    g_lWithName = 0
    m_lLoops = 0
    ReDim m_aLoops(1 To 16) As UcsLoopType
    m_lNamedLabels = 0
    ReDim m_aNamedLabels(1 To 16) As UcsNamedLabelType
    lFirstSymbol = g_lSymbols + 1
    eType = g_uTree.Nodes(lNode).DataType
    StartCode pvGetProcedureName(lNode)
    g_uProc.File = g_lUnit
    g_uProc.IsLibrary = g_aUnits(g_lUnit).IsLibrary
    g_uProc.IsCDecl = ((g_uTree.Nodes(lNode).Flags And ucsFlgCDecl) <> 0)
    If g_uProc.IsCDecl And g_eClass <> ucsTypNone And (g_uTree.Nodes(lNode).Flags And (ucsFlgPrivate Or ucsFlgFriend)) = 0 Then
        '--- other programs call public methods, which COM needs as stdcall
        ReportError ucsErrUnexpected, lNode, Param:="CDecl"
    End If
    If g_uTree.Nodes(lNode).NameId <> 0 Then
        g_uProc.StartLine = g_uTree.Tokens(g_uTree.Nodes(lNode).Token).Line
        g_uProc.EndLine = g_uTree.Tokens(g_uTree.Nodes(lNode).EndToken).Line
    End If
    m_bHasJumps = False
    m_bHasGoSubs = False
    pvFindJumps g_uTree.Nodes(lNode).LastChild
    m_bStaticLocals = ((g_uTree.Nodes(lNode).Flags And ucsFlgStatic) <> 0)
    If g_eClass <> ucsTypNone Then
        g_lMeSymbol = AddSymbol(ucsSymLocal, 0, 0)
        g_aSymbols(g_lMeSymbol).DataType = g_eClass
        g_aSymbols(g_lMeSymbol).Index = AddLocal("Me", g_eClass)
        g_uProc.ParamCount = 1
    End If
    lChild = pvDeclareParameters(lNode)
    If GetNodeName(lNode) = STR_EVALUATE Then
        pvDeclareScope
    End If
    If eType <> ucsTypNone Then
        '--- not in the local names, because the name also stands for the function
        g_lResultSymbol = AddSymbol(ucsSymLocal, 0, 0)
        g_aSymbols(g_lResultSymbol).DataType = eType
        g_aSymbols(g_lResultSymbol).Index = AddLocal(IIf(g_uTree.Nodes(lNode).NameId = 0, vbNullString, GetNodeName(lNode)), eType)
        g_uProc.ResultSlot = g_aSymbols(g_lResultSymbol).Index
    End If
    If m_bHasGoSubs Then
        m_lReturns = 0
        ReDim m_aReturns(1 To 16) As Long
        m_lReturnLabel = AddLabel()
        m_lReturnStack = AddLocal(vbNullString, ucsTypStr, Role:=LNG_ROLE_RETURN)
        m_lReturnSlot = AddLocal(vbNullString, ucsTypLong, Role:=LNG_ROLE_RETURN)
    End If
    If g_bDebug And g_uTree.Nodes(lNode).NameId <> 0 Then
        If GetNodeName(lNode) <> STR_EVALUATE Then
            '--- for a breakpoint on the line of the procedure
            StartStatement g_uTree.Nodes(lNode).Token
        End If
    End If
    If g_aUnits(g_lUnit).HasAddresses And Not g_bX64 And Not g_bFailed Then
        If pvHasParameterAddress(lNode, g_uTree.Nodes(lNode).FirstChild) Then
            pvPlaceParameters lNode
        End If
    End If
    If g_uTree.Nodes(lNode).NameId = 0 Then
        For lIdx = 2 To g_lUnits
            pvCompileInitialValues lIdx
        Next
        If Not m_bTesting Then
            pvCallProjectMains
        End If
    End If
    If g_uTree.Nodes(lNode).NameId = 0 And m_bTesting Then
        pvCompileInitialValues 1
    Else
        bMakesControls = pvMakesControls(lNode)
        If bMakesControls Then
            EmitControlsStart
        End If
        '--- the initial values of the main file are among its code outside procedures
        pvCompileBlock lChild
    End If
    StartStatement g_uTree.Nodes(lNode).EndToken
    If lMain <> 0 And g_uTree.Nodes(lNode).NameId = 0 Then
        Emit ucsOpcCall, g_uTree.Nodes(lMain).Index, Abs(eType <> ucsTypNone)
        If eType <> ucsTypNone Then
            Emit ucsOpcStoreLocalBool + eType, g_uProc.ResultSlot, -1
        End If
    End If
    Emit ucsOpcRet
    If bMakesControls Then
        EmitControlsEnd
    End If
    If m_bHasGoSubs Then
        PlaceLabel m_lReturnLabel
        For lIdx = 1 To m_lReturns
            pvEmitJumpIfEqual m_lReturnSlot, lIdx, m_aReturns(lIdx), JumpIfTrue:=True
        Next
        Emit ucsOpcRet
    End If
    For lIdx = 1 To m_lNamedLabels
        If Not m_aNamedLabels(lIdx).IsPlaced Then
            ReportError ucsErrNoLabel, m_aNamedLabels(lIdx).Node, Param:=GetNameText(m_aNamedLabels(lIdx).NameId)
        End If
    Next
    FinishCode
    g_uOutput.Procedures(g_uTree.Nodes(lNode).Index) = g_uProc
    RemoveLocals lFirstSymbol
    g_bModuleScope = True
End Sub

'--- Form_CreateControls, which the designer part of a form has
Private Function pvMakesControls(ByVal lNode As Long) As Boolean
    Dim lBase           As Long

    If g_eClass <> ucsTypNone And Not g_aUnits(g_lUnit).IsLibrary Then
        lBase = FindBaseField(g_eClass)
        If lBase <> 0 Then
            If IsLibraryClass(g_aSymbols(lBase).DataType, "Form") Then
                pvMakesControls = (LCase$(GetNodeName(lNode)) = LCase$(GetNameText(g_aSymbols(lBase).NameId)) & "_createcontrols")
            End If
        End If
    End If
End Function

'--- a project that another one imports comes before it. Other threads of a native EXE call the procedures later, so their
'--- numbers are kept for GetTypeProject - 1
Private Sub pvCallProjectMains()
    Dim vElem           As Variant
    Dim lMain           As Long

    g_uOutput.ProjectCount = g_lProjects
    ReDim g_uOutput.ProjectMains(0 To g_lProjects) As Long
    For Each vElem In m_cProjects
        lMain = pvFindMain(vElem)
        If lMain <> 0 Then
            g_uOutput.ProjectMains(g_aUnits(vElem).Project) = g_uTree.Nodes(lMain).Index
            Emit ucsOpcCall, g_uTree.Nodes(lMain).Index, Abs(g_uTree.Nodes(lMain).DataType <> ucsTypNone)
            If g_uTree.Nodes(lMain).DataType <> ucsTypNone Then
                Emit ucsOpcPopBool + g_uTree.Nodes(lMain).DataType, , -1
            End If
        End If
    Next
End Sub

'--- True if the code takes the address of a ByVal parameter with others after it. On x86 such code expects them there, as they are
'--- on the stack
Private Function pvHasParameterAddress(ByVal lProcedure As Long, ByVal lNode As Long) As Boolean
    Dim lCallee         As Long
    Dim lArg            As Long

    Do While lNode <> 0
        If g_uTree.Nodes(lNode).Kind = ucsNodCall Then
            lCallee = g_uTree.Nodes(lNode).FirstChild
            lArg = g_uTree.Nodes(lCallee).NextNode
            If lArg <> 0 And g_uTree.Nodes(lCallee).Kind = ucsNodName Then
                If LCase$(GetNodeName(lCallee)) = LCase$(STR_VARIABLE_ADDRESS) Then
                    pvHasParameterAddress = pvIsFollowedParameter(lProcedure, lArg)
                Else
                    pvHasParameterAddress = pvCopiesParameters(lProcedure, lCallee)
                End If
            End If
        End If
        If Not pvHasParameterAddress Then
            pvHasParameterAddress = pvHasParameterAddress(lProcedure, g_uTree.Nodes(lNode).FirstChild)
        End If
        If pvHasParameterAddress Then
            Exit Do
        End If
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Function

'--- CopyMemory Target, First, 4 * 8 copies the parameter First and those after it
Private Function pvCopiesParameters(ByVal lProcedure As Long, ByVal lCallee As Long) As Boolean
    Dim lSymbol         As Long
    Dim lArg            As Long
    Dim lParam          As Long
    Dim lLast           As Long

    lSymbol = FindDeclared(g_uTree.Nodes(lCallee).NameId, g_lUnit, g_eClass)
    If lSymbol = 0 Then
        lSymbol = FindDeclared(g_uTree.Nodes(lCallee).NameId, 0, ucsTypNone)
    End If
    If lSymbol = 0 Then
        Exit Function
    ElseIf g_aSymbols(lSymbol).Kind <> ucsSymProcedure Then
        Exit Function
    ElseIf g_uTree.Nodes(g_aSymbols(lSymbol).Node).Kind <> ucsNodDeclare Then
        Exit Function
    End If
    lArg = g_uTree.Nodes(lCallee).NextNode
    lLast = lArg
    Do While g_uTree.Nodes(lLast).NextNode <> 0
        lLast = g_uTree.Nodes(lLast).NextNode
    Loop
    If g_uTree.Nodes(lLast).Kind = ucsNodLiteral And IsNumeric(g_uTree.Nodes(lLast).Value) Then
        If g_uTree.Nodes(lLast).Value <= LNG_PARAMETER_SIZE Then
            '--- a single one
            Exit Function
        End If
    End If
    lParam = g_uTree.Nodes(g_aSymbols(lSymbol).Node).FirstChild
    Do While lArg <> 0 And g_uTree.Nodes(lParam).Kind = ucsNodParameter And Not pvCopiesParameters
        If (g_uTree.Nodes(lParam).Flags And ucsFlgAny) <> 0 Then
            pvCopiesParameters = pvIsFollowedParameter(lProcedure, lArg)
        End If
        lArg = g_uTree.Nodes(lArg).NextNode
        lParam = g_uTree.Nodes(lParam).NextNode
    Loop
End Function

Private Function pvIsFollowedParameter(ByVal lProcedure As Long, ByVal lArg As Long) As Boolean
    Dim lParam          As Long

    If g_uTree.Nodes(lArg).Kind = ucsNodName Then
        lParam = g_uTree.Nodes(lProcedure).FirstChild
        Do While g_uTree.Nodes(lParam).Kind = ucsNodParameter
            If g_uTree.Nodes(lParam).NameId = g_uTree.Nodes(lArg).NameId Then
                pvIsFollowedParameter = ((g_uTree.Nodes(lParam).Flags And ucsFlgByVal) <> 0 And g_uTree.Nodes(g_uTree.Nodes(lParam).NextNode).Kind = ucsNodParameter)
            End If
            lParam = g_uTree.Nodes(lParam).NextNode
        Loop
    End If
End Function

'--- moves the ByVal parameters to a UDT, where each has at least 4 bytes. The names with a space are for the debugger, see
'--- cDebugSession.pvFindVersionSlot
Private Sub pvPlaceParameters(ByVal lNode As Long)
    Dim eType           As UcsDataTypeEnum
    Dim lParam          As Long
    Dim lSlot           As Long
    Dim lBlock          As Long
    Dim lSymbol         As Long
    Dim aFields()       As Long
    Dim eSlot           As UcsDataTypeEnum

    eType = AddType(ucsKndRecord, pvGetProcedureName(lNode) & STR_ARGUMENTS)
    ReDim aFields(0 To g_uProc.ParamCount) As Long
    lSlot = Abs(g_eClass <> ucsTypNone)
    lParam = g_uTree.Nodes(lNode).FirstChild
    Do While g_uTree.Nodes(lParam).Kind = ucsNodParameter
        eSlot = IIf(g_uProc.Locals(lSlot).IsByRef, ucsTypLong, g_uProc.Locals(lSlot).DataType)
        aFields(lSlot) = AddField(eType, 0, "p" & lSlot, eSlot, True, False)
        Select Case GetSlot(eSlot)
        Case ucsTypByte
            AddField eType, 0, "b" & lSlot, ucsTypByte, True, False
            AddField eType, 0, "f" & lSlot, ucsTypInt, True, False
        Case ucsTypBool, ucsTypInt
            AddField eType, 0, "f" & lSlot, ucsTypInt, True, False
        End Select
        lSlot = lSlot + 1
        lParam = g_uTree.Nodes(lParam).NextNode
    Loop
    FinishRecord eType
    lBlock = AddLocal(STR_ARGUMENTS, eType)
    lSlot = Abs(g_eClass <> ucsTypNone)
    lParam = g_uTree.Nodes(lNode).FirstChild
    Do While g_uTree.Nodes(lParam).Kind = ucsNodParameter
        lSymbol = FindLocal(g_uTree.Nodes(lParam).NameId)
        If g_uProc.Locals(lSlot).IsByRef Then
            EmitArgumentCopy lSlot, lBlock, eType, aFields(lSlot), -1
        Else
            g_aSymbols(lSymbol).Index = AddLocal(" " & GetNodeName(lParam), g_uProc.Locals(lSlot).DataType, IsByRef:=True)
            g_aSymbols(lSymbol).IsByRef = True
            EmitArgumentCopy lSlot, lBlock, eType, aFields(lSlot), g_aSymbols(lSymbol).Index
        End If
        lSlot = lSlot + 1
        lParam = g_uTree.Nodes(lParam).NextNode
    Loop
End Sub

'--- returns the node after the last one
Private Function pvDeclareParameters(ByVal lNode As Long) As Long
    Dim lChild          As Long

    lChild = g_uTree.Nodes(lNode).FirstChild
    Do While g_uTree.Nodes(lChild).Kind = ucsNodParameter
        If g_uTree.Nodes(lNode).Kind = ucsNodDeclare And FindLocal(g_uTree.Nodes(lChild).NameId) <> 0 Then
            '--- in a Declare the names have no use
            AddLocal vbNullString, g_uTree.Nodes(lChild).DataType, IsByRef:=((g_uTree.Nodes(lChild).Flags And ucsFlgByVal) = 0)
        Else
            pvDeclareLocal lChild, IsByRef:=((g_uTree.Nodes(lChild).Flags And ucsFlgByVal) = 0)
        End If
        g_uProc.Locals(g_uProc.LocalCount - 1).IsOptional = ((g_uTree.Nodes(lChild).Flags And ucsFlgOptional) <> 0)
        g_uProc.Locals(g_uProc.LocalCount - 1).IsParamArray = ((g_uTree.Nodes(lChild).Flags And ucsFlgParamArray) <> 0)
        g_uProc.Locals(g_uProc.LocalCount - 1).Value = g_uTree.Nodes(lChild).Value
        g_uProc.ParamCount = g_uProc.ParamCount + 1
        If g_uTree.Nodes(lChild).DataType = ucsTypNone Then
            g_bFailed = True
        End If
        lChild = g_uTree.Nodes(lChild).NextNode
    Loop
    pvDeclareParameters = lChild
End Function

'--- a procedure with a single instruction, which calls the procedures for the event. After the parameters it has the
'--- numbers of the connection in use and of the last one, and the index of the control in an array
Private Sub pvCompileEvent(ByVal lNode As Long)
    Dim lFirstSymbol    As Long

    g_bModuleScope = False
    g_bFailed = False
    g_lProcSymbol = g_uTree.Nodes(lNode).Symbol
    g_lResultSymbol = 0
    lFirstSymbol = g_lSymbols + 1
    StartCode pvGetProcedureName(lNode)
    g_uProc.File = g_lUnit
    g_uProc.IsLibrary = g_aUnits(g_lUnit).IsLibrary
    g_uProc.StartLine = g_uTree.Tokens(g_uTree.Nodes(lNode).Token).Line
    g_uProc.EndLine = g_uProc.StartLine
    AddLocal "Me", g_eClass
    g_uProc.ParamCount = 1
    pvDeclareParameters lNode
    StartStatement g_uTree.Nodes(lNode).Token
    AddLocal vbNullString, ucsTypLong, Role:=LNG_ROLE_EACH
    AddLocal vbNullString, ucsTypLong, Role:=LNG_ROLE_LIMIT
    AddLocal vbNullString, ucsTypLong, Role:=LNG_ROLE_ITEM
    Emit ucsOpcNextEvent
    Emit ucsOpcRet
    FinishCode
    g_uOutput.Procedures(g_uTree.Nodes(lNode).Index) = g_uProc
    RemoveLocals lFirstSymbol
    g_bModuleScope = True
End Sub

'--- a procedure with a single instruction, which calls the function
Private Sub pvCompileDeclare(ByVal lNode As Long)
    Dim lFirstSymbol    As Long
    Dim eType           As UcsDataTypeEnum
    Dim lChild          As Long
    Dim sKinds          As String
    Dim bHasText        As Boolean
    Dim sName           As String
    Dim sOptions        As String

    g_bModuleScope = False
    g_bFailed = False
    g_lProcSymbol = g_uTree.Nodes(lNode).Symbol
    g_lResultSymbol = 0
    lFirstSymbol = g_lSymbols + 1
    eType = g_uTree.Nodes(lNode).DataType
    StartCode pvGetProcedureName(lNode)
    g_uProc.File = g_lUnit
    g_uProc.IsLibrary = g_aUnits(g_lUnit).IsLibrary
    g_uProc.StartLine = g_uTree.Tokens(g_uTree.Nodes(lNode).Token).Line
    g_uProc.EndLine = g_uTree.Tokens(g_uTree.Nodes(lNode).EndToken).Line
    pvDeclareParameters lNode
    lChild = g_uTree.Nodes(lNode).FirstChild
    Do While lChild <> 0
        sKinds = sKinds & pvGetNativeKind(lChild, g_uTree.Nodes(lNode).Flags)
        bHasText = bHasText Or g_uTree.Nodes(lChild).DataType = ucsTypStr
        lChild = g_uTree.Nodes(lChild).NextNode
    Loop
    sName = g_uTree.Nodes(lNode).Value
    If InStr(sName, "|") > 0 Then
        sName = Left$(sName, InStr(sName, "|") - 1)
    End If
    If bHasText And (g_uTree.Nodes(lNode).Flags And ucsFlgAnsi) = 0 And sName Like "*[a-z0-9]A" Then
        ReportWarning ucsWrnAnsiFunction, lNode, Param:=sName
    End If
    If eType = ucsTypNone Then
        sKinds = sKinds & "-"
        '--- a type that is not known is already reported
        g_bFailed = g_bFailed Or g_uTree.Nodes(lNode).TypeNode <> 0
    ElseIf GetSlot(eType) = ucsTypRec And GetTypeSize(g_uOutput.Types, eType) > LNG_MAX_RESULT Then
        '--- the function gets the address for it
        sOptions = "F"
        sKinds = sKinds & "E"
        g_uProc.ResultSlot = AddLocal(GetNodeName(lNode), eType)
    ElseIf GetSlot(eType) = ucsTypRec Then
        sKinds = sKinds & GetTypeSize(g_uOutput.Types, eType)
        g_uProc.ResultSlot = AddLocal(GetNodeName(lNode), eType)
    Else
        sKinds = sKinds & GetNativeKind(GetSlot(eType))
        g_uProc.ResultSlot = AddLocal(GetNodeName(lNode), eType)
    End If
    If (g_uTree.Nodes(lNode).Flags And ucsFlgAnsi) <> 0 Then
        sOptions = sOptions & "A"
    End If
    If (g_uTree.Nodes(lNode).Flags And ucsFlgCDecl) <> 0 Then
        sOptions = sOptions & "C"
    End If
    StartStatement g_uTree.Nodes(lNode).Token
    EmitNativeCall sOptions & "|" & sKinds & "|" & Replace(pvGetDeclareText(g_uTree.Nodes(lNode).Value), "|" & STR_OBJECT_FILE, "|" & m_sObjectDll)
    Emit ucsOpcRet
    FinishCode
    g_uOutput.Procedures(g_uTree.Nodes(lNode).Index) = g_uProc
    RemoveLocals lFirstSymbol
    g_bModuleScope = True
End Sub

'--- the name and the library of a function. What is in the DLL of VBA, for modules that are for Office too, is in the one of VB6
Private Function pvGetDeclareText(ByVal sText As String) As String
    pvGetDeclareText = sText
    If LCase$(Mid$(sText, InStr(sText, "|") + 1)) Like "vbe[67]*" Then
        pvGetDeclareText = Left$(sText, InStr(sText, "|")) & STR_RUNTIME_LIBRARY
    End If
End Function

'--- of an interface without IDispatch or a function, see GetLibraryMethod. It has no lines, so errors are at the
'--- place of the call
Private Sub pvCompileMethod(ByVal lNode As Long)
    Dim lChild          As Long
    Dim sKinds          As String
    Dim eType           As UcsDataTypeEnum
    Dim aParts()        As String

    g_bFailed = False
    eType = g_uTree.Nodes(lNode).DataType
    StartCode GetNodeName(lNode)
    g_uProc.File = 1
    g_uProc.IsLibrary = True
    lChild = g_uTree.Nodes(lNode).FirstChild
    Do While lChild <> 0
        AddLocal vbNullString, g_uTree.Nodes(lChild).DataType, IsByRef:=((g_uTree.Nodes(lChild).Flags And ucsFlgByVal) = 0)
        g_uProc.ParamCount = g_uProc.ParamCount + 1
        sKinds = sKinds & Replace(pvGetNativeKind(lChild, g_uTree.Nodes(lNode).Flags), "J", GetNativeKind(GetPointerType()))
        lChild = g_uTree.Nodes(lChild).NextNode
    Loop
    If eType = ucsTypNone Then
        sKinds = sKinds & "-"
    Else
        If GetSlot(eType) = ucsTypRec And Not Left$(g_uTree.Nodes(lNode).Value, InStr(g_uTree.Nodes(lNode).Value, "|")) Like "*[FR]*" Then
            '--- in the registers
            sKinds = sKinds & GetTypeSize(g_uOutput.Types, eType)
        Else
            sKinds = sKinds & GetNativeKind(GetSlot(eType))
        End If
        g_uProc.ResultSlot = AddLocal(vbNullString, eType)
    End If
    StartStatement 1
    g_uProc.Statements(1).Line = 0
    '--- the options, the place of the method or the library, and the name of a function in it
    aParts = Split(g_uTree.Nodes(lNode).Value & "|" & GetNodeName(lNode), "|")
    EmitNativeCall aParts(0) & "|" & sKinds & "|" & aParts(2) & "|" & aParts(1)
    Emit ucsOpcRet
    FinishCode
    g_uOutput.Procedures(g_uTree.Nodes(lNode).Index) = g_uProc
End Sub

'--- the letters are explained in mdNative
Private Function pvGetNativeKind(ByVal lParam As Long, ByVal eDeclare As UcsNodeFlagEnum) As String
    Dim eFlags          As UcsNodeFlagEnum
    Dim eType           As UcsDataTypeEnum

    eFlags = g_uTree.Nodes(lParam).Flags
    eType = g_uTree.Nodes(lParam).DataType
    pvGetNativeKind = GetNativeKind(GetPointerType())
    If eType = ucsTypNone Then
        Exit Function
    ElseIf (eFlags And ucsFlgParamArray) <> 0 And (eDeclare And ucsFlgCDecl) <> 0 Then
        pvGetNativeKind = "P"
    ElseIf (eFlags And ucsFlgBuffer) <> 0 And (eFlags And ucsFlgAny) = 0 Then
        pvGetNativeKind = "T"
    ElseIf (eFlags And ucsFlgByVal) <> 0 Then
        pvGetNativeKind = GetNativeKind(GetSlot(eType))
    ElseIf eType = ucsTypStr Then
        pvGetNativeKind = "U"
    ElseIf (eDeclare And ucsFlgAnsi) <> 0 And HasText(eType) Then
        pvGetNativeKind = "E"
    End If
End Function

'--- those of the module variables of a file
Private Sub pvCompileInitialValues(ByVal lUnit As Long)
    Dim lNode           As Long

    g_lUnit = lUnit
    lNode = g_uTree.Nodes(g_uTree.Nodes(g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild).FirstChild).FirstChild
    Do While lNode <> 0
        If pvIsInitialValue(lNode) Then
            pvCompileAssign lNode
        End If
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
    g_lUnit = 1
End Sub

'--- code that can enter a loop without its first line needs the checks of the debugger
Private Sub pvFindJumps(ByVal lNode As Long)
    Do While lNode <> 0 And Not m_bHasGoSubs
        Select Case g_uTree.Nodes(lNode).Kind
        Case ucsNodGoTo, ucsNodOnError, ucsNodResume
            m_bHasJumps = True
        Case ucsNodGoSub
            m_bHasJumps = True
            m_bHasGoSubs = True
        Case Else
            If g_uTree.Nodes(lNode).FirstChild <> 0 Then
                pvFindJumps g_uTree.Nodes(lNode).FirstChild
            End If
        End Select
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Sub

Private Sub pvDeclareLocal(ByVal lNode As Long, Optional ByVal IsByRef As Boolean)
    Dim lName           As Long
    Dim lSymbol         As Long

    lName = g_uTree.Nodes(lNode).NameId
    If FindLocal(lName) <> 0 Or (g_lResultSymbol <> 0 And lName = g_aSymbols(g_lProcSymbol).NameId) Then
        ReportError ucsErrAlreadyDeclared, lNode, Param:=GetNameText(lName)
        Exit Sub
    End If
    If g_uTree.Nodes(lNode).Kind = ucsNodConstant Then
        lSymbol = AddSymbol(ucsSymConstant, lName, lNode)
        g_aSymbols(lSymbol).DataType = pvResolveConstant(lNode)
        LinkLocal lSymbol
        EvaluateConstant lSymbol
    Else
        lSymbol = AddSymbol(ucsSymLocal, lName, lNode)
        g_aSymbols(lSymbol).DataType = g_uTree.Nodes(lNode).DataType
        g_aSymbols(lSymbol).IsByRef = IsByRef
        g_aSymbols(lSymbol).IsNew = pvIsNew(lNode)
        g_aSymbols(lSymbol).Index = AddLocal(GetNameText(lName), g_uTree.Nodes(lNode).DataType, IsByRef:=IsByRef)
        LinkLocal lSymbol
    End If
End Sub

'--- the variables of the procedure where the debugger evaluates something
Private Sub pvDeclareScope()
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim lName           As Long
    Dim lSymbol         As Long

    For lIdx = 0 To m_uScope.LocalCount - 1
        eType = pvFindScopeType(m_uScope.Locals(lIdx).DataType)
        lName = InternName(m_uScope.Locals(lIdx).Name)
        If eType <> ucsTypNone Then
            If FindLocal(lName) = 0 Then
                lSymbol = AddSymbol(ucsSymLocal, lName, 0)
                g_aSymbols(lSymbol).DataType = eType
                g_aSymbols(lSymbol).IsByRef = True
                g_aSymbols(lSymbol).Index = AddLocal(m_uScope.Locals(lIdx).Name, eType, IsByRef:=True)
                LinkLocal lSymbol
                g_uProc.ParamCount = g_uProc.ParamCount + 1
                If m_uScope.Locals(lIdx).Name = STR_WITH Then
                    g_lWithSymbol = lSymbol
                End If
            End If
        End If
    Next
    If LenB(m_uScope.WithName) <> 0 Then
        g_lWithName = InternName(m_uScope.WithName)
    End If
End Sub

'--- the type of the program that is the same as one of the debugger, ucsTypNone if there is no such type now
Private Function pvFindScopeType(ByVal eType As UcsDataTypeEnum) As UcsDataTypeEnum
    Dim eElement        As UcsDataTypeEnum
    Dim lIdx            As Long

    Select Case GetTypeKind(m_uScope.Types, eType)
    Case ucsKndNone
        pvFindScopeType = eType
    Case ucsKndExternal
        pvFindScopeType = GetExternalType(m_uScope.Types(eType).Name)
    Case ucsKndFixedString
        pvFindScopeType = GetFixedType(m_uScope.Types(eType).Length)
    Case ucsKndArray
        pvFindScopeType = ucsTypNone
        eElement = pvFindScopeType(m_uScope.Types(eType).ElementType)
        If eElement <> ucsTypNone Then
            pvFindScopeType = GetArrayType(eElement, m_uScope.Types(eType).Bounds, m_uScope.Types(eType).DimCount)
        End If
    Case Else
        pvFindScopeType = ucsTypNone
        If FindTypeByName(m_uScope.Types(eType).Name) <> 0 Then
            pvFindScopeType = GetLibraryRecord(m_uScope.Types(eType).Name)
            Exit Function
        End If
        For lIdx = LNG_TYPE_FIRST To LNG_TYPE_FIRST + g_uOutput.TypeCount - 1
            If g_uOutput.Types(lIdx).Kind = m_uScope.Types(eType).Kind Then
                If StrComp(g_uOutput.Types(lIdx).Path, m_uScope.Types(eType).Path, vbTextCompare) = 0 Then
                    If StrComp(g_uOutput.Files(g_uOutput.Types(lIdx).File), m_uScope.Files(m_uScope.Types(eType).File), vbTextCompare) = 0 Then
                        pvFindScopeType = lIdx
                        Exit For
                    End If
                End If
            End If
        Next
    End Select
End Function

'--- statements

Private Sub pvCompileBlock(ByVal lBlock As Long)
    Dim lNode           As Long

    lNode = g_uTree.Nodes(lBlock).FirstChild
    Do While lNode <> 0
        Select Case g_uTree.Nodes(lNode).Kind
        Case ucsNodVariable
            pvCompileVariable lNode
        Case ucsNodConstant
            pvDeclareLocal lNode
        Case ucsNodAttribute
            '--- for the procedure as a whole
        Case ucsNodAssign
            pvCompileAssign lNode
        Case ucsNodCallStatement
            pvCompileCallStatement lNode
        Case ucsNodRaiseEvent
            If g_uTree.Nodes(lNode).FirstChild <> 0 Then
                StartStatement g_uTree.Nodes(lNode).Token
                If BindEvent(g_uTree.Nodes(lNode).FirstChild) Then
                    EmitCallStatement g_uTree.Nodes(lNode).FirstChild
                    ClearTemps
                End If
            End If
        Case ucsNodIf
            pvCompileIf lNode
        Case ucsNodFor
            pvCompileFor lNode
        Case ucsNodForEach
            pvCompileForEach lNode
        Case ucsNodDo
            pvCompileDo lNode
        Case ucsNodWith
            pvCompileWith lNode
        Case ucsNodExit
            pvCompileExit lNode
        Case ucsNodEnd
            If m_bIsLibrary Then
                ReportError ucsErrNoEnd, lNode
            End If
            StartStatement g_uTree.Nodes(lNode).Token
            Emit ucsOpcEnd
        Case ucsNodStop
            pvCheckWord lNode
            StartStatement g_uTree.Nodes(lNode).Token
            Emit ucsOpcStop
        Case ucsNodReturn
            pvCheckWord lNode
            pvCompileReturn lNode
        Case ucsNodSelect
            pvCompileSelect lNode
        Case ucsNodLabel
            pvCompileLabel lNode
        Case ucsNodGoTo, ucsNodOnError, ucsNodResume
            pvCompileJump lNode
        Case ucsNodGoSub
            StartStatement g_uTree.Nodes(lNode).Token
            pvEmitGoSub lNode, pvAddReturn()
        Case ucsNodOnJump
            pvCompileOnJump lNode
        Case ucsNodReDim
            pvCompileReDim lNode
        Case ucsNodErase
            pvCompileErase lNode
        Case ucsNodFileData
            pvCompileFileData lNode
        Case ucsNodFileInput
            pvCompileFileInput lNode
        Case Else
            StartStatement g_uTree.Nodes(lNode).Token
            ReportUnsupported lNode
        End Select
        lNode = g_uTree.Nodes(lNode).NextNode
    Loop
End Sub

'--- a procedure with the same name was probably meant
Private Sub pvCheckWord(ByVal lNode As Long)
    Dim lName           As Long
    Dim lSymbol         As Long

    lName = g_uTree.Tokens(g_uTree.Nodes(lNode).Token).NameId
    If g_uTree.Tokens(g_uTree.Nodes(lNode).Token + 1).Kind = ucsTokFileNumber Then
        Exit Sub
    End If
    Select Case LCase$(GetNameText(lName))
    Case "open", "name"
        '--- the As in them makes them clear
        Exit Sub
    End Select
    lSymbol = FindSymbol(lName, 0)
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).Kind = ucsSymProcedure Then
            ReportWarning ucsWrnStatement, lNode, Param:=GetNameText(lName)
        End If
    End If
End Sub

'--- the initial value is assigned each time, and gives the type if there is none
Private Sub pvCompileVariable(ByVal lNode As Long)
    Dim lExpr           As Long
    Dim eType           As UcsDataTypeEnum
    Dim lTarget         As Long

    lExpr = g_uTree.Nodes(lNode).FirstChild
    If lExpr = 0 Then
        If m_bStaticLocals Or (g_uTree.Nodes(lNode).Flags And ucsFlgStatic) <> 0 Then
            If FindLocal(g_uTree.Nodes(lNode).NameId) <> 0 Then
                ReportError ucsErrAlreadyDeclared, lNode, Param:=GetNodeName(lNode)
            Else
                LinkLocal g_uTree.Nodes(lNode).Symbol
            End If
        Else
            ResolveDeclared lNode
            pvCheckNew lNode
            pvDeclareLocal lNode
        End If
        Exit Sub
    End If
    StartStatement g_uTree.Nodes(lNode).Token
    If g_uTree.Nodes(lNode).TypeNode <> 0 Or g_uTree.Nodes(lNode).DataType <> ucsTypNone Then
        eType = ResolveDeclared(lNode)
        If GetSlot(eType) = ucsTypObj Then
            If BindExpression(lExpr) Then
                If CheckConversion(lExpr, eType) Then
                    lTarget = lExpr
                End If
            End If
        ElseIf BindValue(lExpr) And eType <> ucsTypNone Then
            If CheckConversion(lExpr, eType) Then
                lTarget = lExpr
            End If
        End If
    Else
        eType = pvInferType(lExpr, lNode)
        If eType <> ucsTypNone Then
            lTarget = lExpr
        End If
        g_uTree.Nodes(lNode).DataType = eType
    End If
    pvDeclareLocal lNode
    If lTarget <> 0 And g_uTree.Nodes(lNode).Symbol <> 0 Then
        If FindLocal(g_uTree.Nodes(lNode).NameId) = g_uTree.Nodes(lNode).Symbol Then
            lTarget = AddNode(ucsNodName, lNode)
            g_uTree.Nodes(lTarget).NameId = g_uTree.Nodes(lNode).NameId
            If GetKind(eType) = ucsKndArray Then
                If g_uOutput.Types(eType).DimCount > 0 Then
                    ReportError ucsErrReadOnly, lNode, Param:=GetNodeName(lNode)
                End If
            End If
            If BindExpression(lTarget) Then
                EmitAssign lTarget, lExpr, ucsMbrLet
            End If
            ClearTemps
        End If
    End If
End Sub

'--- a label is the place of the next statement
Private Sub pvCompileLabel(ByVal lNode As Long)
    Dim lIdx            As Long

    lIdx = pvFindNamedLabel(g_uTree.Nodes(lNode).NameId, lNode)
    If m_aNamedLabels(lIdx).IsPlaced Then
        ReportError ucsErrAlreadyDeclared, lNode, Param:=GetNodeName(lNode)
        Exit Sub
    End If
    m_aNamedLabels(lIdx).IsPlaced = True
    PlaceLabel m_aNamedLabels(lIdx).Label
    If g_uTree.Tokens(g_uTree.Nodes(lNode).Token).Kind = ucsTokLiteral Then
        SetPendingLine g_uTree.Tokens(g_uTree.Nodes(lNode).Token).Value
    End If
    If g_uTree.Nodes(lNode).NextNode = 0 Then
        StartStatement g_uTree.Nodes(lNode).Token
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
    m_aNamedLabels(m_lNamedLabels).Label = AddLabel()
    m_aNamedLabels(m_lNamedLabels).Node = lNode
    m_aNamedLabels(m_lNamedLabels).IsPlaced = False
    pvFindNamedLabel = m_lNamedLabels
End Function

'--- GoTo, On Error and Resume
Private Sub pvCompileJump(ByVal lNode As Long)
    Dim eJump           As UcsOpcodeEnum
    Dim eNext           As UcsOpcodeEnum
    Dim eOther          As UcsOpcodeEnum

    Select Case g_uTree.Nodes(lNode).Kind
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
    StartStatement g_uTree.Nodes(lNode).Token
    If (g_uTree.Nodes(lNode).Flags And ucsFlgNext) <> 0 Then
        Emit eNext
    ElseIf g_uTree.Nodes(lNode).NameId <> 0 Then
        EmitJump eJump, m_aNamedLabels(pvFindNamedLabel(g_uTree.Nodes(lNode).NameId, lNode)).Label
    Else
        Emit eOther
    End If
End Sub

'--- GoSub keeps the number of its place in m_aReturns, and Return goes there from the end of the procedure
Private Function pvAddReturn() As Long
    m_lReturns = m_lReturns + 1
    If m_lReturns > UBound(m_aReturns) Then
        ReDim Preserve m_aReturns(1 To 2 * m_lReturns) As Long
    End If
    m_aReturns(m_lReturns) = AddLabel()
    pvAddReturn = m_lReturns
End Function

Private Sub pvEmitGoSub(ByVal lNode As Long, ByVal lReturn As Long)
    Emit ucsOpcPushLocalRef, m_lReturnStack, 1
    Emit ucsOpcPushLong, lReturn, 1
    Emit ucsOpcCallBuiltin, ucsBltPushReturnVar, -2
    EmitJump ucsOpcJump, m_aNamedLabels(pvFindNamedLabel(g_uTree.Nodes(lNode).NameId, lNode)).Label
    PlaceLabel m_aReturns(lReturn)
End Sub

Private Sub pvEmitJumpIfEqual(ByVal lSlot As Long, ByVal lValue As Long, ByVal lLabel As Long, ByVal JumpIfTrue As Boolean)
    Emit ucsOpcLoadLocalLong, lSlot, 1
    Emit ucsOpcPushLong, lValue, 1
    Emit ucsOpcEqLong, , -1
    EmitJump IIf(JumpIfTrue, ucsOpcJumpIf, ucsOpcJumpIfNot), lLabel, -1
End Sub

'--- without a label for the number the next statement follows
Private Sub pvCompileOnJump(ByVal lNode As Long)
    Dim lExpr           As Long
    Dim lSlot           As Long
    Dim lLabel          As Long
    Dim lIdx            As Long
    Dim lNext           As Long
    Dim lEnd            As Long

    StartStatement g_uTree.Nodes(lNode).Token
    lExpr = g_uTree.Nodes(lNode).FirstChild
    If Not BindValue(lExpr) Then
        Exit Sub
    ElseIf Not CheckConversion(lExpr, ucsTypLong) Then
        Exit Sub
    End If
    EmitExpression lExpr, ucsTypLong
    Emit ucsOpcCallBuiltin, ucsBltCheckJumpVar
    lSlot = AddLocal(vbNullString, ucsTypLong, Role:=LNG_ROLE_SELECT)
    Emit ucsOpcStoreLocalLong, lSlot, -1
    ClearTemps
    lEnd = AddLabel()
    lLabel = g_uTree.Nodes(lExpr).NextNode
    Do While lLabel <> 0
        lIdx = lIdx + 1
        If g_uTree.Nodes(lLabel).Kind = ucsNodGoTo Then
            pvEmitJumpIfEqual lSlot, lIdx, m_aNamedLabels(pvFindNamedLabel(g_uTree.Nodes(lLabel).NameId, lLabel)).Label, JumpIfTrue:=True
        Else
            lNext = AddLabel()
            pvEmitJumpIfEqual lSlot, lIdx, lNext, JumpIfTrue:=False
            pvEmitGoSub lLabel, pvAddReturn()
            EmitJump ucsOpcJump, lEnd
            PlaceLabel lNext
        End If
        lLabel = g_uTree.Nodes(lLabel).NextNode
    Loop
    PlaceLabel lEnd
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

    StartStatement g_uTree.Nodes(lNode).Token
    lEnd = AddLabel()
    lSlot = -1
    lCase = g_uTree.Nodes(lNode).FirstChild
    If lCase <> 0 Then
        If g_uTree.Nodes(lCase).Kind <> ucsNodCase Then
            lExpr = lCase
            lCase = g_uTree.Nodes(lCase).NextNode
            If BindValue(lExpr) Then
                If CheckConversion(lExpr, ucsTypStr) Then
                    eType = GetValueType(lExpr)
                    EmitExpression lExpr, eType
                    lSlot = AddLocal(vbNullString, eType, Role:=LNG_ROLE_SELECT)
                    Emit ucsOpcStoreLocalBool + eType, lSlot, -1
                    ClearTemps
                End If
            End If
        End If
    End If
    lFirst = g_uProc.StatementCount + 1
    Do While lCase <> 0
        lStatement = g_uProc.StatementCount + 1
        lItem = g_uTree.Nodes(lCase).FirstChild
        lNext = AddLabel()
        If g_uTree.Nodes(lItem).Kind = ucsNodCaseItem Then
            lBody = AddLabel()
            StartStatement g_uTree.Nodes(lCase).Token
            Do While g_uTree.Nodes(lItem).Kind = ucsNodCaseItem
                If g_uTree.Nodes(g_uTree.Nodes(lItem).NextNode).Kind = ucsNodCaseItem Then
                    pvEmitCaseItem lItem, lSlot, eType, lBody, JumpIfTrue:=True
                Else
                    pvEmitCaseItem lItem, lSlot, eType, lNext, JumpIfTrue:=False
                End If
                lItem = g_uTree.Nodes(lItem).NextNode
            Loop
            PlaceLabel lBody
        End If
        pvCompileBlock lItem
        If g_uTree.Nodes(lCase).NextNode <> 0 Then
            EmitJump ucsOpcJump, lEnd
        End If
        PlaceLabel lNext
        pvMarkBranch lNode, lCase, lFirst, lStatement
        lCase = g_uTree.Nodes(lCase).NextNode
    Loop
    pvFinishBranches lNode, lFirst
    PlaceLabel lEnd
End Sub

Private Sub pvEmitCaseItem(ByVal lItem As Long, ByVal lSlot As Long, ByVal eType As UcsDataTypeEnum, ByVal lLabel As Long, ByVal JumpIfTrue As Boolean)
    Dim lLow            As Long
    Dim lHigh           As Long
    Dim bBound          As Boolean

    lLow = g_uTree.Nodes(lItem).FirstChild
    If lLow = 0 Then
        Exit Sub
    End If
    lHigh = g_uTree.Nodes(lLow).NextNode
    bBound = pvBindCaseValue(lLow)
    If lHigh <> 0 Then
        bBound = pvBindCaseValue(lHigh) And bBound
    End If
    If Not bBound Or lSlot < 0 Then
        Exit Sub
    End If
    If lHigh = 0 Then
        EmitSlotCompare lSlot, eType, g_uTree.Nodes(lItem).Operator, lLow
    Else
        EmitSlotCompare lSlot, eType, ucsOprGe, lLow
        EmitSlotCompare lSlot, eType, ucsOprLe, lHigh
        Emit ucsOpcAndBool, , -1
    End If
    EmitConditionJump lLabel, JumpIfTrue
End Sub

Private Function pvBindCaseValue(ByVal lExpr As Long) As Boolean
    If BindValue(lExpr) Then
        pvBindCaseValue = CheckConversion(lExpr, ucsTypStr)
    End If
End Function

'--- code that comes from above the line of a branch continues after the whole block, see UcsStatement
Private Sub pvMarkBranch(ByVal lNode As Long, ByVal lBranch As Long, ByVal lFirst As Long, ByVal lStatement As Long)
    If lStatement > lFirst And lStatement <= g_uProc.StatementCount Then
        g_uProc.Statements(lStatement).Skip = -lNode
        g_uProc.Statements(lStatement).SkipLine = g_uTree.Tokens(g_uTree.Nodes(lBranch).Token).Line
    End If
End Sub

Private Sub pvFinishBranches(ByVal lNode As Long, ByVal lFirst As Long)
    Dim lIdx            As Long

    For lIdx = lFirst To g_uProc.StatementCount
        If g_uProc.Statements(lIdx).Skip = -lNode Then
            g_uProc.Statements(lIdx).Skip = g_uProc.StatementCount + 1
        End If
    Next
End Sub

'--- Let and Set
Private Sub pvCompileAssign(ByVal lNode As Long)
    Dim lTarget         As Long
    Dim lExpr           As Long
    Dim eFlags          As UcsNodeFlagEnum

    StartStatement g_uTree.Nodes(lNode).Token
    lTarget = g_uTree.Nodes(lNode).FirstChild
    lExpr = g_uTree.Nodes(lTarget).NextNode
    eFlags = g_uTree.Nodes(lNode).Flags
    If (eFlags And (ucsFlgLeft Or ucsFlgRight)) <> 0 Then
        pvCompileAlign lNode, lTarget, lExpr
    ElseIf pvIsInitialValue(lNode) And g_uTree.Nodes(lNode).DataType <> ucsTypNone Then
        pvStoreInferred lTarget, lExpr
    Else
        If pvIsInitialValue(lNode) Then
            '--- an object goes to its variable and not to its default member
            If BindExpression(lTarget, ucsBndSet) Then
                If GetSlot(g_uTree.Nodes(lTarget).DataType) = ucsTypObj Then
                    eFlags = eFlags Or ucsFlgSet
                End If
            End If
        End If
        pvAssignValue lTarget, lExpr, eFlags
    End If
End Sub

'--- the variable has taken its type from this value, which has its names already
Private Sub pvStoreInferred(ByVal lTarget As Long, ByVal lExpr As Long)
    If BindExpression(lTarget) Then
        EmitAssign lTarget, lExpr, ucsMbrLet
    End If
    ClearTemps
End Sub

Private Sub pvAssignValue(ByVal lTarget As Long, ByVal lExpr As Long, ByVal eFlags As UcsNodeFlagEnum)
    Dim bTarget         As Boolean
    Dim eType           As UcsDataTypeEnum
    Dim bVariable       As Boolean

    If g_uTree.Nodes(lExpr).Kind = ucsNodNothing Then
        bVariable = IsObjectVariable(lTarget)
    End If
    bTarget = BindExpression(lTarget, IIf((eFlags And ucsFlgSet) <> 0 Or bVariable, ucsBndSet, ucsBndLet))
    eType = g_uTree.Nodes(lTarget).DataType
    If bTarget And g_uTree.Nodes(lExpr).Kind = ucsNodNothing And eType = ucsTypVar And Not HasAddress(lTarget) Then
        '--- a member that is found later takes Nothing without Set
        eFlags = eFlags Or ucsFlgSet
    ElseIf bTarget And g_uTree.Nodes(lExpr).Kind = ucsNodNothing And (eFlags And ucsFlgSet) = 0 And (eType = ucsTypVar Or (GetKind(eType) = ucsKndExternal And HasAddress(lTarget))) Then
        BindFailure lExpr, ucsErrObjectNotSet
    End If
    If (eFlags And ucsFlgSet) <> 0 Then
        If Not BindObject(lExpr) Then
            bTarget = False
        ElseIf bTarget Then
            bTarget = BindPictureTarget(lTarget, lExpr)
            eType = g_uTree.Nodes(lTarget).DataType
            If bTarget Then
                bTarget = BindPictureValue(lExpr, eType)
            End If
        End If
        If bTarget Then
            If GetSlot(eType) <> ucsTypObj And eType <> ucsTypVar Then
                ReportError ucsErrWrongType, lTarget, Param:=GetTypeText(ucsTypObj)
            ElseIf CheckConversion(lExpr, ucsTypObj) Then
                If CheckConversion(lExpr, eType) Then
                    pvCheckCopied lExpr, eType
                    If eType = ucsTypVar And HasAddress(lTarget) Then
                        '--- only an object can be stored
                        EmitObjectVariant lExpr
                        EmitStore lTarget
                    Else
                        EmitAssign lTarget, lExpr, ucsMbrSet
                    End If
                End If
            End If
        End If
    ElseIf pvBindAssigned(lExpr, IIf(bTarget, IIf(eType = ucsTypVar And Not HasAddress(lTarget), ucsTypObj, eType), ucsTypNone)) And bTarget Then
        If Not CheckConversion(lExpr, eType) Then
            '--- reported
        ElseIf GetKind(eType) = ucsKndArray And HasAddress(lTarget) Then
            If g_uOutput.Types(eType).DimCount > 0 Or GetSinkType(lTarget) <> 0 Then
                ReportError ucsErrReadOnly, lTarget, Param:=GetNodeName(lTarget)
            Else
                EmitAssign lTarget, lExpr, ucsMbrLet
            End If
        Else
            EmitAssign lTarget, lExpr, ucsMbrLet
        End If
    End If
    ClearTemps
End Sub

'--- a program can copy the address of a control into a variable As UserControl, which is the same object in VB6
Private Sub pvCheckCopied(ByVal lExpr As Long, ByVal eType As UcsDataTypeEnum)
    If g_uTree.Nodes(lExpr).Kind = ucsNodName And g_uTree.Nodes(lExpr).DataType = eType And Not g_aUnits(g_lUnit).IsLibrary Then
        If IsLibraryClass(eType, "UserControl") Then
            WrapNode lExpr, ucsNodParen
            g_uTree.Nodes(lExpr).DataType = eType
            g_uTree.Nodes(lExpr).Access = ucsAccMember
            g_uTree.Nodes(lExpr).Flags = ucsFlgCast
        End If
    End If
End Sub

'--- Property Let can have an object as its value too
Private Function pvBindAssigned(ByVal lExpr As Long, ByVal eTarget As UcsDataTypeEnum) As Boolean
    If GetSlot(eTarget) = ucsTypObj Then
        pvBindAssigned = BindAssignedObject(lExpr, eTarget)
    Else
        pvBindAssigned = BindValue(lExpr)
    End If
End Function

'--- LSet and RSet
Private Sub pvCompileAlign(ByVal lNode As Long, ByVal lTarget As Long, ByVal lExpr As Long)
    Dim lSize           As Long

    If BindExpression(lTarget) And BindValue(lExpr) Then
        If GetKind(g_uTree.Nodes(lTarget).DataType) = ucsKndRecord And GetKind(g_uTree.Nodes(lExpr).DataType) = ucsKndRecord Then
            If g_uTree.Nodes(lTarget).DataType = g_uTree.Nodes(lExpr).DataType Then
                EmitAssign lTarget, lExpr, ucsMbrLet
            ElseIf Not IsPlain(g_uTree.Nodes(lTarget).DataType) Or Not IsPlain(g_uTree.Nodes(lExpr).DataType) Then
                ReportError ucsErrWrongType, lExpr, Param:=GetTypeTitle(g_uTree.Nodes(lTarget).DataType)
            Else
                lSize = g_uOutput.Types(g_uTree.Nodes(lTarget).DataType).Size
                If lSize > g_uOutput.Types(g_uTree.Nodes(lExpr).DataType).Size Then
                    lSize = g_uOutput.Types(g_uTree.Nodes(lExpr).DataType).Size
                End If
                EmitCopyBytes lTarget, lExpr, lSize
            End If
        ElseIf GetValueType(lTarget) <> ucsTypStr Then
            ReportUnsupported lNode
        ElseIf Not HasAddress(lTarget) Then
            ReportError ucsErrNotVariable, lTarget, Param:=GetNodeName(lTarget)
        ElseIf CheckConversion(lExpr, ucsTypStr) Then
            EmitAlign lTarget, lExpr, IIf((g_uTree.Nodes(lNode).Flags And ucsFlgLeft) <> 0, ucsBltLetLSet, ucsBltLetRSet)
        End If
    End If
    ClearTemps
End Sub

Private Sub pvCompileCallStatement(ByVal lNode As Long)
    Dim lCall           As Long

    lCall = g_uTree.Nodes(lNode).FirstChild
    If lCall = 0 Then
        Exit Sub
    End If
    StartStatement g_uTree.Nodes(lNode).Token
    If pvIsDebug(lCall, "assert") Then
        lCall = g_uTree.Nodes(g_uTree.Nodes(lCall).FirstChild).NextNode
        If lCall <> 0 And (g_bDebug Or g_bTesting) Then
            EmitAssert lCall
        ElseIf BindValue(lCall) Then
            '--- only checked
        End If
    ElseIf pvIsDebug(lCall, "print") Then
        pvCompilePrint lCall
    ElseIf pvGetLoadSymbol(lCall) <> 0 Then
        pvCompileLoad lCall, pvGetLoadSymbol(lCall)
    ElseIf BindExpression(lCall, ucsBndCall) Then
        If pvIsFileCall(lCall) Then
            pvCheckWord lNode
        End If
        EmitCallStatement lCall
        ClearTemps
    End If
End Sub

'--- the procedure Load or Unload of the library in a call with one argument
Private Function pvGetLoadSymbol(ByVal lCall As Long) As Long
    Dim lCallee         As Long
    Dim lSymbol         As Long

    lCallee = g_uTree.Nodes(lCall).FirstChild
    If g_uTree.Nodes(lCall).Kind <> ucsNodCall Or (g_uTree.Nodes(lCallee).Kind <> ucsNodName And Not pvIsRuntimeMember(lCallee)) Then
        Exit Function
    ElseIf InStr("|load|unload|", "|" & LCase$(GetNodeName(lCallee)) & "|") = 0 Then
        Exit Function
    ElseIf g_uTree.Nodes(lCallee).NextNode = 0 Then
        Exit Function
    ElseIf g_uTree.Nodes(g_uTree.Nodes(lCallee).NextNode).NextNode <> 0 Then
        Exit Function
    End If
    lSymbol = FindSymbol(g_uTree.Nodes(lCallee).NameId, 0)
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).Kind = ucsSymProcedure And g_aUnits(g_aSymbols(lSymbol).Unit).IsLibrary And g_aSymbols(lSymbol).Owner = ucsTypNone Then
            pvGetLoadSymbol = lSymbol
        End If
    End If
End Function

'--- VB.Load shpLine(1)
Private Function pvIsRuntimeMember(ByVal lNode As Long) As Boolean
    If g_uTree.Nodes(lNode).Kind = ucsNodMember Then
        If g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild).Kind = ucsNodName Then
            pvIsRuntimeMember = (LCase$(GetNodeName(g_uTree.Nodes(lNode).FirstChild)) = "vb")
        End If
    End If
End Function

'--- an element of a control array is a new control, anything else is a form
Private Sub pvCompileLoad(ByVal lCall As Long, ByVal lSymbol As Long)
    Dim lArg            As Long
    Dim bLoad           As Boolean
    Dim lElement        As Long

    lArg = g_uTree.Nodes(g_uTree.Nodes(lCall).FirstChild).NextNode
    bLoad = (LCase$(GetNameText(g_aSymbols(lSymbol).NameId)) = "load")
    If Not BindObject(lArg) Then
        Exit Sub
    End If
    If g_uTree.Nodes(lArg).Access = ucsAccElement Then
        If GetSinkType(lArg) <> 0 And g_uTree.Nodes(lArg).Index = 1 Then
            lElement = FindDeclared(InternName(IIf(bLoad, STR_LOAD_ELEMENT, STR_UNLOAD_ELEMENT)), g_aSymbols(lSymbol).Unit, ucsTypNone)
        End If
    End If
    If lElement = 0 Then
        If CheckConversion(lArg, ucsTypObj) Then
            EmitExpression lArg, ucsTypObj
            Emit ucsOpcCall, g_aSymbols(lSymbol).Index, -1
        End If
    ElseIf bLoad Then
        EmitElementLoad lArg, g_aSymbols(lElement).Index
    Else
        EmitElementUnload lArg, g_aSymbols(lElement).Index
    End If
    ClearTemps
End Sub

Private Function pvIsFileCall(ByVal lCall As Long) As Boolean
    If g_uTree.Nodes(lCall).Access = ucsAccBuiltin Then
        pvIsFileCall = (Left$(GetBuiltinName(g_uTree.Nodes(lCall).Index), 5) = "File:")
    End If
End Function

Private Function pvIsDebug(ByVal lCall As Long, sName As String) As Boolean
    Dim lCallee         As Long
    Dim lBase           As Long

    lCallee = g_uTree.Nodes(lCall).FirstChild
    lBase = g_uTree.Nodes(lCallee).FirstChild
    If g_uTree.Nodes(lCall).Kind = ucsNodCall And g_uTree.Nodes(lCallee).Kind = ucsNodMember And g_uTree.Nodes(lBase).Kind = ucsNodName Then
        If LCase$(GetNodeName(lCallee)) = sName Then
            pvIsDebug = (LCase$(GetNodeName(lBase)) = "debug" And FindLocal(g_uTree.Nodes(lBase).NameId) = 0)
        End If
    End If
End Function

'--- the values go to the debugger, an omitted argument is a comma. Built programs do not calculate them
Private Sub pvCompilePrint(ByVal lCall As Long)
    Dim bBound          As Boolean
    Dim lItem           As Long
    Dim lCount          As Long
    Dim bNewLine        As Boolean

    bNewLine = ((g_uTree.Nodes(lCall).Flags And ucsFlgNoNewLine) = 0)
    bBound = True
    lItem = g_uTree.Nodes(g_uTree.Nodes(lCall).FirstChild).NextNode
    Do While lItem <> 0
        If g_uTree.Nodes(lItem).Kind <> ucsNodOmitted Then
            If Not BindValue(lItem) Then
                bBound = False
            ElseIf Not CheckConversion(lItem, ucsTypVar) Then
                bBound = False
            End If
        End If
        lItem = g_uTree.Nodes(lItem).NextNode
    Loop
    If bBound And g_bDebug Then
        lItem = g_uTree.Nodes(g_uTree.Nodes(lCall).FirstChild).NextNode
        Do While lItem <> 0
            EmitExpression lItem, ucsTypVar
            lCount = lCount + 1
            lItem = g_uTree.Nodes(lItem).NextNode
        Loop
        Emit ucsOpcMakeArray, lCount, 1 - lCount
        EmitConstant bNewLine, ucsTypBool, ucsTypBool
        Emit ucsOpcCallBuiltin, ucsBltDebugPrint, -2
        ClearTemps
    End If
End Sub

Private Sub pvCompileIf(ByVal lNode As Long)
    Dim lEnd            As Long
    Dim lBranch         As Long
    Dim lCondition      As Long
    Dim lNext           As Long
    Dim lFirst          As Long
    Dim lStatement      As Long

    lFirst = g_uProc.StatementCount + 1
    lEnd = AddLabel()
    lBranch = g_uTree.Nodes(lNode).FirstChild
    Do While lBranch <> 0
        lCondition = g_uTree.Nodes(lBranch).FirstChild
        lStatement = g_uProc.StatementCount + 1
        If lCondition <> 0 Then
            If g_uTree.Nodes(lCondition).Kind = ucsNodBlock Then
                pvCompileBlock lCondition
            Else
                lNext = AddLabel()
                StartStatement g_uTree.Nodes(lBranch).Token
                EmitCondition lCondition, lNext, JumpIfTrue:=False
                If g_uTree.Nodes(lCondition).NextNode <> 0 Then
                    pvCompileBlock g_uTree.Nodes(lCondition).NextNode
                End If
                If g_uTree.Nodes(lBranch).NextNode <> 0 Then
                    EmitJump ucsOpcJump, lEnd
                End If
                PlaceLabel lNext
            End If
        End If
        pvMarkBranch lNode, lBranch, lFirst, lStatement
        lBranch = g_uTree.Nodes(lBranch).NextNode
    Loop
    pvFinishBranches lNode, lFirst
    PlaceLabel lEnd
End Sub

Private Sub pvCompileFor(ByVal lNode As Long)
    Dim lVariable       As Long
    Dim lBody           As Long
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim lStep           As Long
    Dim bBound          As Boolean
    Dim bVariable       As Boolean
    Dim eType           As UcsDataTypeEnum
    Dim lLimitSlot      As Long
    Dim lStepSlot       As Long
    Dim lStart          As Long

    StartStatement g_uTree.Nodes(lNode).Token
    lVariable = g_uTree.Nodes(lNode).FirstChild
    If lVariable = 0 Then
        Exit Sub
    End If
    lBody = g_uTree.Nodes(lVariable).NextNode
    lFirst = g_uTree.Nodes(lBody).NextNode
    If lFirst <> 0 Then
        lLast = g_uTree.Nodes(lFirst).NextNode
    End If
    bVariable = BindExpression(lVariable)
    If bVariable Then
        eType = g_uTree.Nodes(lVariable).DataType
        If Not HasAddress(lVariable) Or (Not IsNumericType(eType) And eType <> ucsTypDate And eType <> ucsTypVar) Then
            ReportError ucsErrLoopVariable, lVariable
            bVariable = False
        End If
    End If
    If lFirst <> 0 And lLast <> 0 Then
        bBound = pvBindLoopValue(lFirst)
        bBound = pvBindLoopValue(lLast) And bBound
        lStep = g_uTree.Nodes(lLast).NextNode
        If lStep <> 0 Then
            bBound = pvBindLoopValue(lStep) And bBound
        End If
    End If
    lStart = AddLabel()
    pvStartLoop ucsKwdFor
    bBound = bBound And bVariable
    If bBound Then
        '--- all values are calculated before the variable changes
        EmitExpression lFirst, eType
        EmitExpression lLast, eType
        lLimitSlot = AddLocal(vbNullString, eType, Role:=LNG_ROLE_LIMIT)
        Emit ucsOpcStoreLocalBool + eType, lLimitSlot, -1
        pvEmitLoopMark ucsOpcLoopStart, lLimitSlot
        lStepSlot = -1
        If lStep <> 0 Then
            If (g_uTree.Nodes(lStep).Flags And ucsFlgConstant) = 0 Then
                EmitExpression lStep, eType
                lStepSlot = AddLocal(vbNullString, eType, Role:=LNG_ROLE_STEP)
                Emit ucsOpcStoreLocalBool + eType, lStepSlot, -1
                pvEmitLoopMark ucsOpcLoopStart, lStepSlot
            End If
        End If
        EmitStore lVariable
        ClearTemps
        pvEmitLoopTest lVariable, lLimitSlot, lStep, lStepSlot, m_aLoops(m_lLoops).ExitLabel, JumpIfTrue:=False
    End If
    PlaceLabel lStart
    pvCompileBlock lBody
    StartStatement g_uTree.Nodes(lNode).EndToken
    If bBound Then
        pvEmitLoopMark ucsOpcLoopCheck, lLimitSlot
        If lStepSlot >= 0 Then
            pvEmitLoopMark ucsOpcLoopCheck, lStepSlot
        End If
        EmitLoad lVariable
        If lStepSlot >= 0 Then
            Emit ucsOpcLoadLocalBool + eType, lStepSlot, 1
        ElseIf lStep <> 0 Then
            EmitExpression lStep, eType
        Else
            EmitConstant 1, ucsTypInt, eType
        End If
        If eType = ucsTypDate Then
            Emit ucsOpcAddDbl, , -1
            Emit ucsOpcConvDate, ucsTypDbl
        Else
            Emit ucsOpcAddByte - ucsTypByte + eType, , -1
        End If
        EmitStore lVariable
        pvEmitLoopTest lVariable, lLimitSlot, lStep, lStepSlot, lStart, JumpIfTrue:=True
    End If
    PlaceLabel m_aLoops(m_lLoops).ExitLabel
    m_lLoops = m_lLoops - 1
End Sub

Private Function pvBindLoopValue(ByVal lExpr As Long) As Boolean
    If BindValue(lExpr) Then
        pvBindLoopValue = CheckConversion(lExpr, ucsTypStr)
    End If
End Function

Private Sub pvStartLoop(ByVal lKeyword As Long)
    m_lLoops = m_lLoops + 1
    If m_lLoops > UBound(m_aLoops) Then
        ReDim Preserve m_aLoops(1 To 2 * m_lLoops) As UcsLoopType
    End If
    m_aLoops(m_lLoops).NameId = lKeyword
    m_aLoops(m_lLoops).ExitLabel = AddLabel()
End Sub

'--- only an edit, the debugger or a jump can continue inside a loop that was never entered
Private Sub pvEmitLoopMark(ByVal eOpcode As UcsOpcodeEnum, ByVal lSlot As Long)
    If Not g_bDebug And Not m_bHasJumps Then
        Exit Sub
    End If
    If g_uProc.Locals(lSlot).DataType <> ucsTypVar Then
        Emit eOpcode, lSlot
    ElseIf eOpcode = ucsOpcLoopCheck Then
        Emit ucsOpcLoopCheckVar, lSlot
    End If
End Sub

Private Sub pvEmitLoopTest(ByVal lVariable As Long, ByVal lLimitSlot As Long, ByVal lStep As Long, ByVal lStepSlot As Long, ByVal lLabel As Long, ByVal JumpIfTrue As Boolean)
    Dim eType           As UcsDataTypeEnum
    Dim eCompare        As UcsOpcodeEnum
    Dim lDown           As Long
    Dim lDone           As Long

    eType = g_uTree.Nodes(lVariable).DataType
    If lStepSlot < 0 Then
        eCompare = ucsOpcLeBool
        If lStep <> 0 Then
            If g_uTree.Nodes(lStep).Value < 0 Then
                eCompare = ucsOpcGeBool
            End If
        End If
        EmitLoad lVariable
        Emit ucsOpcLoadLocalBool + eType, lLimitSlot, 1
        Emit eCompare + eType, , -1
        EmitTest eType
    Else
        '--- the sign of the step is not known until the program runs
        lDown = AddLabel()
        lDone = AddLabel()
        Emit ucsOpcLoadLocalBool + eType, lStepSlot, 1
        EmitConstant 0, ucsTypInt, eType
        Emit ucsOpcGeBool + eType, , -1
        EmitTest eType
        EmitJump ucsOpcJumpIfNot, lDown, -1
        EmitLoad lVariable
        Emit ucsOpcLoadLocalBool + eType, lLimitSlot, 1
        Emit ucsOpcLeBool + eType, , -1
        EmitTest eType
        EmitJump ucsOpcJump, lDone, -1
        PlaceLabel lDown
        EmitLoad lVariable
        Emit ucsOpcLoadLocalBool + eType, lLimitSlot, 1
        Emit ucsOpcGeBool + eType, , -1
        EmitTest eType
        PlaceLabel lDone
    End If
    If JumpIfTrue Then
        EmitJump ucsOpcJumpIf, lLabel, -1
    Else
        EmitJump ucsOpcJumpIfNot, lLabel, -1
    End If
End Sub

Private Sub pvCompileForEach(ByVal lNode As Long)
    Dim lVariable       As Long
    Dim lBody           As Long
    Dim lExpr           As Long
    Dim bBound          As Boolean
    Dim eType           As UcsDataTypeEnum
    Dim eElement        As UcsDataTypeEnum
    Dim lSlot           As Long
    Dim bSkip           As Boolean
    Dim lStart          As Long
    Dim lDone           As Long

    StartStatement g_uTree.Nodes(lNode).Token
    lVariable = g_uTree.Nodes(lNode).FirstChild
    If g_uTree.Nodes(lVariable).Kind = ucsNodBlock Then
        Exit Sub
    End If
    lBody = g_uTree.Nodes(lVariable).NextNode
    lExpr = g_uTree.Nodes(lBody).NextNode
    bBound = BindExpression(lVariable)
    If lExpr = 0 Then
        bBound = False
    ElseIf Not BindExpression(lExpr) Then
        bBound = False
    ElseIf Not CheckConversion(lExpr, ucsTypVar) Then
        bBound = False
    End If
    If bBound Then
        eType = g_uTree.Nodes(lVariable).DataType
        eElement = GetElement(g_uTree.Nodes(lExpr).DataType)
        If Not HasAddress(lVariable) Or (eType <> ucsTypVar And (GetSlot(eType) <> ucsTypObj Or (eElement <> ucsTypNone And GetSlot(eElement) <> ucsTypObj))) Then
            ReportError ucsErrWrongType, lVariable, Param:=GetTypeText(ucsTypVar)
            bBound = False
        End If
    End If
    lStart = AddLabel()
    lDone = AddLabel()
    pvStartLoop ucsKwdFor
    If bBound Then
        '--- the second slot is for the element, the third one for the collection and the last one locks an array
        lSlot = AddLocal(vbNullString, ucsTypVar, Role:=LNG_ROLE_EACH)
        AddLocal vbNullString, ucsTypVar, Role:=LNG_ROLE_ITEM
        AddLocal vbNullString, ucsTypVar, Role:=LNG_ROLE_SOURCE
        AddLocal vbNullString, GetDynamicArray(ucsTypByte), Role:=LNG_ROLE_LOCK
        EmitCollection lExpr
        Emit ucsOpcEachStart, lSlot, -1
        ClearTemps
        bSkip = (GetSinkType(lExpr) <> 0)
        If bSkip Then
            '--- the loop can load controls
            Emit ucsOpcClearLocal, lSlot + 3
        End If
        pvEmitNextItem lVariable, lSlot, lDone, bSkip
    End If
    PlaceLabel lStart
    pvCompileBlock lBody
    StartStatement g_uTree.Nodes(lNode).EndToken
    If bBound Then
        pvEmitNextItem lVariable, lSlot, lDone, bSkip
        EmitJump ucsOpcJump, lStart
    End If
    PlaceLabel lDone
    If bBound Then
        '--- the variable keeps an element only after Exit For
        If eType = ucsTypVar Then
            Emit ucsOpcClearLocal, lSlot + 1
            Emit ucsOpcLoadLocalVar, lSlot + 1, 1
        Else
            Emit ucsOpcPushNothing, , 1
        End If
        EmitStore lVariable
    End If
    PlaceLabel m_aLoops(m_lLoops).ExitLabel
    If bBound Then
        Emit ucsOpcClearLocal, lSlot
        Emit ucsOpcClearLocal, lSlot + 1
        Emit ucsOpcClearLocal, lSlot + 2
        Emit ucsOpcClearLocal, lSlot + 3
    End If
    m_lLoops = m_lLoops - 1
End Sub

'--- with bSkip an array of controls has places without a control
Private Sub pvEmitNextItem(ByVal lVariable As Long, ByVal lSlot As Long, ByVal lDone As Long, ByVal bSkip As Boolean)
    Dim lNext           As Long

    If bSkip Then
        lNext = AddLabel()
        PlaceLabel lNext
    End If
    Emit ucsOpcEachNext, lSlot, 1
    EmitJump ucsOpcJumpIfNot, lDone, -1
    If bSkip Then
        Emit ucsOpcLoadLocalVar, lSlot + 1, 1
        EmitConversion ucsTypVar, ucsTypObj
        Emit ucsOpcPushNothing, , 1
        Emit ucsOpcIsSame, , -1
        EmitJump ucsOpcJumpIf, lNext, -1
    End If
    Emit ucsOpcLoadLocalVar, lSlot + 1, 1
    EmitConversion ucsTypVar, g_uTree.Nodes(lVariable).DataType
    EmitStore lVariable
End Sub

Private Sub pvCompileWith(ByVal lNode As Long)
    Dim lBody           As Long
    Dim lExpr           As Long
    Dim lOuter          As Long
    Dim lOuterName      As Long
    Dim lSymbol         As Long
    Dim eType           As UcsDataTypeEnum
    Dim bRecord         As Boolean
    Dim cLocks          As Collection
    Dim vElem           As Variant

    Set cLocks = New Collection
    StartStatement g_uTree.Nodes(lNode).Token
    lBody = g_uTree.Nodes(lNode).FirstChild
    lExpr = g_uTree.Nodes(lBody).NextNode
    lOuter = g_lWithSymbol
    lOuterName = g_lWithName
    Select Case True
    Case pvIsModuleName(lExpr), IsOwnBaseName(lExpr)
        '--- there is no object, the name is put before each dot
        g_lWithName = g_uTree.Nodes(lExpr).NameId
        pvCompileBlock lBody
        StartStatement g_uTree.Nodes(lNode).EndToken
        g_lWithName = lOuterName
        Exit Sub
    End Select
    lSymbol = AddSymbol(ucsSymLocal, 0, 0)
    If BindObject(lExpr) Then
        eType = g_uTree.Nodes(lExpr).DataType
        bRecord = (GetKind(eType) = ucsKndRecord)
        If Not bRecord And GetSlot(eType) <> ucsTypObj And eType <> ucsTypVar Then
            ReportError ucsErrWrongType, lExpr, Param:=GetTypeText(ucsTypObj)
        Else
            g_aSymbols(lSymbol).DataType = eType
            g_aSymbols(lSymbol).IsByRef = bRecord
            g_aSymbols(lSymbol).IsControl = IsFormControl(lExpr)
            g_aSymbols(lSymbol).Index = AddLocal(vbNullString, eType, IsByRef:=bRecord, Role:=LNG_ROLE_WITH)
            EmitWithTarget lExpr, g_aSymbols(lSymbol).Index, cLocks
            ClearTemps
        End If
    End If
    g_lWithName = 0
    g_lWithSymbol = lSymbol
    pvCompileBlock lBody
    StartStatement g_uTree.Nodes(lNode).EndToken
    g_lWithSymbol = lOuter
    g_lWithName = lOuterName
    If g_aSymbols(lSymbol).DataType <> ucsTypNone And Not bRecord Then
        Emit ucsOpcClearLocal, g_aSymbols(lSymbol).Index
    End If
    For Each vElem In cLocks
        Emit ucsOpcClearLocal, vElem
    Next
End Sub

'--- Err, App or a file of the program
Private Function pvIsModuleName(ByVal lNode As Long) As Boolean
    Dim lSymbol         As Long

    If g_uTree.Nodes(lNode).Kind = ucsNodName Then
        lSymbol = FindSymbol(g_uTree.Nodes(lNode).NameId, 0)
        If lSymbol <> 0 Then
            pvIsModuleName = (g_aSymbols(lSymbol).Kind = ucsSymModule Or g_aSymbols(lSymbol).Kind = ucsSymUnit)
        End If
    End If
End Function

Private Sub pvCompileReDim(ByVal lNode As Long)
    Dim lItem           As Long
    Dim eElement        As UcsDataTypeEnum
    Dim lPath           As Long
    Dim eType           As UcsDataTypeEnum

    StartStatement g_uTree.Nodes(lNode).Token
    lItem = g_uTree.Nodes(lNode).FirstChild
    Do While lItem <> 0
        eElement = ucsTypNone
        If g_uTree.Nodes(lItem).TypeNode <> 0 Then
            eElement = ResolveType(g_uTree.Nodes(lItem).TypeNode)
        End If
        lPath = g_uTree.Nodes(lItem).FirstChild
        If g_uTree.Nodes(lPath).Kind = ucsNodName And eElement <> ucsTypNone Then
            If FindSymbol(g_uTree.Nodes(lPath).NameId, 0) = 0 Then
                '--- ReDim can declare a variable of the procedure
                eType = GetDynamicArray(eElement)
                LinkLocal AddSymbol(ucsSymLocal, g_uTree.Nodes(lPath).NameId, 0)
                g_aSymbols(g_lSymbols).DataType = eType
                g_aSymbols(g_lSymbols).Index = AddLocal(GetNodeName(lPath), eType)
            End If
        End If
        If lPath <> 0 Then
            If BindExpression(lPath) Then
                pvEmitReDim lItem, lPath, eElement, (g_uTree.Nodes(lNode).Flags And ucsFlgPreserve) <> 0
            End If
        End If
        lItem = g_uTree.Nodes(lItem).NextNode
    Loop
    ClearTemps
End Sub

Private Sub pvEmitReDim(ByVal lItem As Long, ByVal lPath As Long, ByVal eElement As UcsDataTypeEnum, ByVal bPreserve As Boolean)
    Const LNG_FLAG_VARIANT  As Long = &H100
    Const LNG_FLAG_TYPED    As Long = &H200
    Dim eType           As UcsDataTypeEnum
    Dim lFlag           As Long
    Dim lLimit          As Long
    Dim lDims           As Long

    eType = g_uTree.Nodes(lPath).DataType
    If eType = ucsTypVar Then
        lFlag = LNG_FLAG_VARIANT Or IIf(eElement = ucsTypNone, 0, LNG_FLAG_TYPED)
        eType = GetDynamicArray(IIf(eElement = ucsTypNone, ucsTypVar, eElement))
    ElseIf GetKind(eType) <> ucsKndArray Or Not HasAddress(lPath) Then
        ReportError ucsErrNotArray, lPath, Param:=GetNodeName(lPath)
        Exit Sub
    ElseIf g_uOutput.Types(eType).DimCount > 0 Then
        ReportError ucsErrMissingBounds, lPath, Param:=GetNodeName(lPath)
        Exit Sub
    ElseIf eElement <> ucsTypNone And eElement <> GetElement(eType) Then
        ReportError ucsErrWrongType, g_uTree.Nodes(lItem).TypeNode, Param:=GetTypeTitle(GetElement(eType))
        Exit Sub
    End If
    lLimit = g_uTree.Nodes(g_uTree.Nodes(lItem).Bounds).FirstChild
    If lLimit = 0 Then
        ReportError ucsErrExpected, lItem, Param:="bounds"
        Exit Sub
    End If
    If GetSinkType(lPath) <> 0 Then
        eType = GetSinkType(lPath)
    End If
    EmitAddress lPath
    Do While lLimit <> 0
        If g_uTree.Nodes(lLimit).FirstChild = g_uTree.Nodes(lLimit).LastChild Then
            EmitConstant g_aUnits(g_lUnit).BaseIndex, ucsTypLong, ucsTypLong
        Else
            pvEmitBound g_uTree.Nodes(lLimit).FirstChild
        End If
        pvEmitBound g_uTree.Nodes(lLimit).LastChild
        lDims = lDims + 1
        lLimit = g_uTree.Nodes(lLimit).NextNode
    Loop
    Emit ucsOpcPushLong, lDims Or lFlag, 1
    Emit IIf(bPreserve, ucsOpcReDimPreserve, ucsOpcReDim), eType, -2 * lDims - 2
End Sub

Private Sub pvEmitBound(ByVal lExpr As Long)
    If BindValue(lExpr) Then
        If CheckConversion(lExpr, ucsTypLong) Then
            EmitExpression lExpr, ucsTypLong
        End If
    End If
End Sub

Private Sub pvCompileErase(ByVal lNode As Long)
    Dim lPath           As Long

    StartStatement g_uTree.Nodes(lNode).Token
    lPath = g_uTree.Nodes(lNode).FirstChild
    Do While lPath <> 0
        If BindExpression(lPath) Then
            If Not HasAddress(lPath) Or (g_uTree.Nodes(lPath).DataType <> ucsTypVar And GetKind(g_uTree.Nodes(lPath).DataType) <> ucsKndArray) Then
                ReportError ucsErrNotArray, lPath, Param:=GetNodeName(lPath)
            Else
                EmitErase lPath
            End If
        End If
        lPath = g_uTree.Nodes(lPath).NextNode
    Loop
    ClearTemps
End Sub

'--- Get and Put
Private Sub pvCompileFileData(ByVal lNode As Long)
    Dim bGet            As Boolean
    Dim lNumber         As Long
    Dim lRecord         As Long
    Dim lValue          As Long
    Dim bBound          As Boolean

    StartStatement g_uTree.Nodes(lNode).Token
    pvCheckWord lNode
    bGet = ((g_uTree.Nodes(lNode).Flags And ucsFlgGet) <> 0)
    lNumber = g_uTree.Nodes(lNode).FirstChild
    lRecord = g_uTree.Nodes(lNumber).NextNode
    lValue = g_uTree.Nodes(lRecord).NextNode
    If lNumber = 0 Or lRecord = 0 Or lValue = 0 Then
        Exit Sub
    End If
    bBound = pvBindLong(lNumber)
    If g_uTree.Nodes(lRecord).Kind <> ucsNodOmitted Then
        bBound = pvBindLong(lRecord) And bBound
    End If
    If bGet Then
        If Not BindExpression(lValue) Then
            bBound = False
        ElseIf Not HasAddress(lValue) Then
            ReportError ucsErrExpected, lValue, Param:="variable"
            bBound = False
        End If
    ElseIf Not BindValue(lValue) Then
        bBound = False
    End If
    If bBound Then
        If GetSlot(g_uTree.Nodes(lValue).DataType) = ucsTypObj Or g_uTree.Nodes(lValue).DataType = ucsTypNone Then
            ReportError ucsErrWrongType, lValue, Param:=GetTypeText(ucsTypVar)
        Else
            EmitExpression lNumber, ucsTypLong
            If g_uTree.Nodes(lRecord).Kind = ucsNodOmitted Then
                EmitConstant LNG_FILE_OMITTED, ucsTypLong, ucsTypLong
            Else
                EmitExpression lRecord, ucsTypLong
            End If
            EmitFileData lValue, bGet
        End If
    End If
    ClearTemps
End Sub

Private Function pvBindLong(ByVal lExpr As Long) As Boolean
    If BindValue(lExpr) Then
        pvBindLong = CheckConversion(lExpr, ucsTypLong)
    End If
End Function

'--- each variable is assigned the next item of the file. Its type decides how the item is read
Private Sub pvCompileFileInput(ByVal lNode As Long)
    Dim lNumber         As Long
    Dim lTarget         As Long
    Dim lCall           As Long
    Dim lChild          As Long
    Dim eType           As UcsDataTypeEnum

    StartStatement g_uTree.Nodes(lNode).Token
    lNumber = g_uTree.Nodes(lNode).FirstChild
    If lNumber = 0 Then
        Exit Sub
    End If
    lTarget = g_uTree.Nodes(lNumber).NextNode
    Do While lTarget <> 0
        If BindExpression(lTarget, ucsBndLet) Then
            eType = g_uTree.Nodes(lTarget).DataType
            lCall = AddNode(ucsNodCall, lNode)
            lChild = AddNode(ucsNodName, lNode)
            g_uTree.Nodes(lChild).NameId = InternName("File:Input")
            g_uTree.Nodes(lCall).FirstChild = lChild
            If lNumber <> 0 Then
                g_uTree.Nodes(lNumber).NextNode = 0
            Else
                lNumber = pvAddLong(lNode, 0)
            End If
            g_uTree.Nodes(lChild).NextNode = lNumber
            g_uTree.Nodes(lNumber).NextNode = pvAddLong(lNode, IIf(GetValueType(lTarget) = ucsTypStr, 1, IIf(eType = ucsTypVar, 2, 0)))
            If BindValue(lCall) Then
                If CheckConversion(lCall, eType) Then
                    EmitAssign lTarget, lCall, ucsMbrLet
                End If
            End If
            ClearTemps
            lNumber = 0
        End If
        lTarget = g_uTree.Nodes(lTarget).NextNode
    Loop
End Sub

Private Function pvAddLong(ByVal lNode As Long, ByVal lValue As Long) As Long
    pvAddLong = AddNode(ucsNodLiteral, lNode)
    g_uTree.Nodes(pvAddLong).DataType = ucsTypLong
    g_uTree.Nodes(pvAddLong).Value = lValue
End Function

Private Sub pvCompileDo(ByVal lNode As Long)
    Dim lBody           As Long
    Dim lCondition      As Long
    Dim bUntil          As Boolean
    Dim bTestAtEnd      As Boolean
    Dim lStart          As Long

    lBody = g_uTree.Nodes(lNode).FirstChild
    lCondition = g_uTree.Nodes(lBody).NextNode
    bUntil = ((g_uTree.Nodes(lNode).Flags And ucsFlgUntil) <> 0)
    bTestAtEnd = ((g_uTree.Nodes(lNode).Flags And ucsFlgTestAtEnd) <> 0)
    lStart = AddLabel()
    PlaceLabel lStart
    pvStartLoop IIf(g_uTree.Nodes(lNode).NameId <> 0, g_uTree.Nodes(lNode).NameId, ucsKwdDo)
    StartStatement g_uTree.Nodes(lNode).Token
    If lCondition <> 0 And Not bTestAtEnd Then
        EmitCondition lCondition, m_aLoops(m_lLoops).ExitLabel, JumpIfTrue:=bUntil
    End If
    pvCompileBlock lBody
    StartStatement g_uTree.Nodes(lNode).EndToken
    If lCondition <> 0 And bTestAtEnd Then
        EmitCondition lCondition, lStart, JumpIfTrue:=Not bUntil
    Else
        EmitJump ucsOpcJump, lStart
    End If
    PlaceLabel m_aLoops(m_lLoops).ExitLabel
    m_lLoops = m_lLoops - 1
End Sub

Private Sub pvCompileExit(ByVal lNode As Long)
    Dim lKeyword        As Long
    Dim lIdx            As Long

    StartStatement g_uTree.Nodes(lNode).Token
    lKeyword = g_uTree.Nodes(lNode).NameId
    Select Case lKeyword
    Case ucsKwdFor, ucsKwdDo
        For lIdx = m_lLoops To 1 Step -1
            If m_aLoops(lIdx).NameId = lKeyword Then
                EmitJump ucsOpcJump, m_aLoops(lIdx).ExitLabel
                Exit Sub
            End If
        Next
    Case Else
        If g_aSymbols(g_lProcSymbol).NameId <> 0 And (lKeyword = pvGetProcedureKeyword() Or (pvGetProcedureKeyword() = ucsKwdProperty And (lKeyword = ucsKwdSub Or lKeyword = ucsKwdFunction))) Then
            '--- VB6 takes any of them in a property
            Emit ucsOpcRet
            Exit Sub
        End If
    End Select
    ReportError ucsErrExitOutside, lNode, Param:="Exit " & GetNameText(lKeyword)
End Sub

'--- the value is assigned to the name of the function, an object with Set
'--- alone it goes back to the last GoSub if the procedure has one, otherwise it leaves the procedure
Private Sub pvCompileReturn(ByVal lNode As Long)
    Dim lExpr           As Long
    Dim lTarget         As Long

    StartStatement g_uTree.Nodes(lNode).Token
    If m_bHasGoSubs And g_uTree.Nodes(lNode).FirstChild = 0 Then
        Emit ucsOpcPushLocalRef, m_lReturnStack, 1
        Emit ucsOpcCallBuiltin, ucsBltPopReturnVar
        Emit ucsOpcStoreLocalLong, m_lReturnSlot, -1
        EmitJump ucsOpcJump, m_lReturnLabel
        Exit Sub
    End If
    If g_aSymbols(g_lProcSymbol).NameId = 0 Then
        ReportError ucsErrExitOutside, lNode, Param:="Return"
        Exit Sub
    End If
    lExpr = g_uTree.Nodes(lNode).FirstChild
    If lExpr <> 0 And g_lResultSymbol = 0 Then
        ReportError ucsErrNoValue, lNode, Param:=GetNameText(g_aSymbols(g_lProcSymbol).NameId)
        Exit Sub
    ElseIf lExpr = 0 And g_lResultSymbol <> 0 Then
        ReportError ucsErrExpected, lNode, Param:="expression"
        Exit Sub
    ElseIf lExpr <> 0 Then
        lTarget = AddNode(ucsNodName, lNode)
        g_uTree.Nodes(lTarget).NameId = g_aSymbols(g_lProcSymbol).NameId
        If g_aSymbols(g_lResultSymbol).DataType = ucsTypVar Then
            pvReturnVariant lTarget, lExpr
        Else
            pvAssignValue lTarget, lExpr, IIf(GetSlot(g_aSymbols(g_lResultSymbol).DataType) = ucsTypObj, ucsFlgSet, 0)
        End If
        '--- the word is not a use of the name, for renaming
        NoteNode lTarget, 0
    End If
    Emit ucsOpcRet
End Sub

'--- an object stays an object, its default property is not read
Private Sub pvReturnVariant(ByVal lTarget As Long, ByVal lExpr As Long)
    If BindExpression(lTarget, ucsBndLet) And BindExpression(lExpr) Then
        If g_uTree.Nodes(lExpr).Kind = ucsNodNothing Or GetSlot(g_uTree.Nodes(lExpr).DataType) = ucsTypObj Then
            EmitObjectVariant lExpr
            EmitStore lTarget
        ElseIf CheckConversion(lExpr, ucsTypVar) Then
            EmitExpression lExpr, ucsTypVar
            EmitStore lTarget
        End If
    End If
    ClearTemps
End Sub

Private Function pvGetProcedureKeyword() As Long
    pvGetProcedureKeyword = ucsKwdSub
    If InStr(g_uProc.Name, " [") > 0 Then
        pvGetProcedureKeyword = ucsKwdProperty
    ElseIf g_uProc.ResultSlot >= 0 Then
        pvGetProcedureKeyword = ucsKwdFunction
    End If
End Function
