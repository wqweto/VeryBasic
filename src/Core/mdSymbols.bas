Attribute VB_Name = "mdSymbols"
'=========================================================================
'
' VeryBasic
'
' What the compiler knows about the program: the files, the names declared
' in them and the types
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsSymbolEnum
    ucsSymGlobal = 1
    ucsSymLocal
    ucsSymField
    ucsSymConstant
    ucsSymProcedure
    ucsSymConversion
    ucsSymModule
    ucsSymBuiltin
    ucsSymUnit
    ucsSymType
    ucsSymEnum
End Enum

Public Enum UcsStateEnum
    ucsStaNew = 0
    ucsStaBusy
    ucsStaDone
    ucsStaFailed
End Enum

'--- what a file sees of another one, a higher number comes first
Public Enum UcsViewEnum
    ucsVewNone
    ucsVewLibrary
    ucsVewTypes
    ucsVewAll
End Enum

'--- Index is the number of the slot, the module variable, the field, the procedure, or in a class the method.
'--- A property has one for each of its procedures. Owner is the class, Scope the one whose names a constant can use
Public Type UcsSymbolType
    Kind                As UcsSymbolEnum
    NameId              As Long
    DataType            As UcsDataTypeEnum
    SinkType            As UcsDataTypeEnum
    Index               As Long
    Node                As Long
    LetIndex            As Long
    LetNode             As Long
    SetIndex            As Long
    SetNode             As Long
    Unit                As Long
    Owner               As UcsDataTypeEnum
    Scope               As UcsDataTypeEnum
    IsPublic            As Boolean
    IsByRef             As Boolean
    IsNew               As Boolean
    IsEvent             As Boolean
    IsAmbiguous         As Boolean
    IsControl           As Boolean
    EnumNode            As Long
    State               As UcsStateEnum
    Value               As Variant
    NextSame            As Long
    NextHash            As Long
End Type

'--- a source file. IsShared is set when it is imported without a prefix, IsPrefix when all files can use its name, IsProject
'--- for the first file of a project
Public Type UcsUnitType
    FileName            As String
    NameId              As Long
    Root                As Long
    LastToken           As Long
    LastNode            As Long
    IsShared            As Boolean
    IsLibrary           As Boolean
    IsPrefix            As Boolean
    IsRuntime           As Boolean
    IsProject           As Boolean
    Project             As Long
    PathId              As Long
    BaseIndex           As Long
    IsTextCompare       As Boolean
    IsAnsi              As Boolean
    HasAddresses        As Boolean
End Type

'=========================================================================
' API
'=========================================================================

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

'--- limits and sizes
Private Const LNG_MAX_BASES             As Long = 5
Private Const LNG_ADDRESS32             As Long = 4
Private Const LNG_RANK                  As Long = &H10000
Private Const LNG_HASH_MASK             As Long = &H1FFFF
Private Const LNG_HASH_FACTOR           As Long = 37
'--- names
Public Const STR_APP_OBJECT             As String = "AppObject"
Public Const LNG_MAX_RESULT             As Long = 8
Private Const LNG_DISPATCH_METHODS      As Long = 7
Public Const STR_RUNTIME_LIBRARIES      As String = " vba vb vbrun "
Private Const STR_EXTENDER              As String = "VB.VBControlExtender"
Private Const STR_CONTROL_FILES         As String = " ComctlLib MSComCtl2 MSComDlg RichTextLib "
Private Const STR_CONTROL_LIBRARIES     As String = "|mscomctllib=ComctlLib|comctl2=MSComCtl2|"
Public Const STR_RUNTIME_ENUMS          As String = " applicationstartconstants colorconstants loadpicturecolorconstants loadpicturesizeconstants loadresconstants logeventtypeconstants logmodeconstants varianttypeconstants vbappwinstyle vbcalendar vbcalltype vbcomparemethod vbdatetimeformat vbdayofweek vbfileattribute vbfirstweekofyear vbmsgboxresult vbmsgboxstyle vbstrconv vbtristate vbvartype "
Public Const STR_PADDING                As String = "(padding) "
Private Const STR_GLOBAL_OBJECT         As String = "Veb__Global%1_%2"

'--- source
Public g_uTree                      As UcsSyntaxTree
Public g_aUnits()                   As UcsUnitType
Public g_lUnits                     As Long
Public g_lProjects                  As Long
'--- result
Public g_uOutput                    As UcsProgram
Public g_uDiags                     As UcsDiagnostics
Public g_uWarnings                  As UcsDiagnostics
Public g_lState                     As Long
'--- symbols
Public g_aSymbols()                 As UcsSymbolType
Public g_lSymbols                   As Long
'--- tokens of variables that came later
Private m_aAdded()                  As UcsAddedType
Private m_lAdded                    As Long
'--- current place
Public g_lUnit                      As Long
Public g_eClass                     As UcsDataTypeEnum
Public g_bModuleScope               As Boolean
Public g_bFailed                    As Boolean
'--- names
Private m_aModuleNames()            As Long
Private m_aHash()                   As Long
Private m_aExternals()              As Long
Private m_aTypeNames()              As Long
Private m_aLocalNames()             As Long
Private m_aLinked()                 As Long
Private m_lLinked                   As Long
Private m_aViews()                  As UcsViewEnum
Private m_aOrders()                 As Long
'--- types and library
Private m_aTypeData()               As UcsTypeDataType
Private m_aLibraryMethods()         As Long
Private m_lLibraryMethods           As Long
'--- classes with global names
Private m_aGlobals()                As UcsGlobalType
Private m_lGlobals                  As Long

'--- a class whose members another project uses without an object, and the variable with the object for this project
Private Type UcsGlobalType
    Symbol              As Long
    Project             As Long
    Variable            As Long
End Type

Private Type UcsAddedType
    Unit                As Long
    First               As Long
    Last                As Long
End Type

Private Type UcsTypeDataType
    Node                As Long
    Symbol              As Long
    State               As UcsStateEnum
    IsInterface         As Boolean
    BaseName            As Long
    ObjectName          As Long
    IsOpen              As Boolean
    IsPart              As Boolean
End Type

'=========================================================================
' Error management
'=========================================================================

Public Sub ReportError(ByVal eNumber As UcsErrorEnum, ByVal lNode As Long, Optional Param As String)
    Dim lToken          As Long

    g_bFailed = True
    lToken = g_uTree.Nodes(lNode).Token
    If lToken = 0 Then
        '--- something is missing in the whole file
        AddDiagnostic g_uDiags, eNumber, 1, 1, Param:=Param, File:=pvGetRootUnit(lNode)
        Exit Sub
    End If
    AddDiagnostic g_uDiags, eNumber, g_uTree.Tokens(lToken).Line, g_uTree.Tokens(lToken).Column, Param:=Param, File:=GetTokenUnit(lToken)
End Sub

Public Sub ReportWarning(ByVal eNumber As UcsErrorEnum, ByVal lNode As Long, Param As String)
    Dim lToken          As Long

    lToken = g_uTree.Nodes(lNode).Token
    AddDiagnostic g_uWarnings, eNumber, g_uTree.Tokens(lToken).Line, g_uTree.Tokens(lToken).Column, Param:=Param, File:=GetTokenUnit(lToken)
End Sub

'--- for syntax that the parser knows but the compiler does not
Public Sub ReportUnsupported(ByVal lNode As Long)
    ReportError ucsErrNotSupported, lNode, Param:=GetNameText(g_uTree.Tokens(g_uTree.Nodes(lNode).Token).NameId)
End Sub

'=========================================================================
' Functions
'=========================================================================

Public Sub InitSymbols()
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim uProgram        As UcsProgram

    g_lState = g_lState + 1
    m_lAdded = 0
    ReDim m_aAdded(1 To 4) As UcsAddedType
    g_uTree = uTree
    ReDim g_uTree.Tokens(1 To 1) As UcsToken
    ReDim g_uTree.Nodes(0 To 0) As UcsNode
    g_uDiags = uDiags
    g_uWarnings = uDiags
    g_uOutput = uProgram
    ReDim g_uOutput.Procedures(1 To 64) As UcsProcedure
    ReDim g_uOutput.Globals(0 To 63) As UcsVariable
    ReDim g_uOutput.Types(LNG_TYPE_FIRST To LNG_TYPE_FIRST + 15) As UcsTypeInfo
    ReDim m_aTypeData(LNG_TYPE_FIRST To LNG_TYPE_FIRST + 15) As UcsTypeDataType
    ReDim g_aUnits(1 To 1) As UcsUnitType
    g_lUnits = 0
    g_lProjects = 0
    ReDim m_aViews(0 To 0, 0 To 0) As UcsViewEnum
    ReDim m_aExternals(1 To 1024) As Long
    ReDim g_aSymbols(1 To 1024) As UcsSymbolType
    g_lSymbols = 0
    g_lUnit = 0
    g_eClass = ucsTypNone
    g_bModuleScope = True
    g_bFailed = False
End Sub

'--- frees the memory after the program is compiled
Public Sub TerminateSymbols()
    Dim uTree           As UcsSyntaxTree
    Dim uProgram        As UcsProgram

    g_lState = g_lState + 1
    m_lAdded = 0
    ReDim m_aAdded(1 To 4) As UcsAddedType
    g_uTree = uTree
    g_uOutput = uProgram
    Erase g_aSymbols
    Erase m_aModuleNames
    Erase m_aHash
    Erase m_aExternals
    Erase m_aTypeNames
    Erase m_aLocalNames
    Erase m_aTypeData
End Sub

'--- nodes and files

'--- adds the tree of a file to the one of the program
'--- takes the tokens and the nodes out of uTree
Public Function AddUnit(uTree As UcsSyntaxTree, sFile As String) As Long
    Dim lTokens         As Long
    Dim lNodes          As Long
    Dim lIdx            As Long

    lTokens = g_uTree.TokenCount
    lNodes = g_uTree.NodeCount
    g_lUnits = g_lUnits + 1
    ReDim Preserve g_aUnits(1 To g_lUnits) As UcsUnitType
    If g_lUnits = 1 Then
        g_uTree = uTree
    Else
        '--- with room for the next files, otherwise each of them moves the whole tree
        If lTokens + uTree.TokenCount > UBound(g_uTree.Tokens) Then
            ReDim Preserve g_uTree.Tokens(1 To (3 * (lTokens + uTree.TokenCount)) \ 2) As UcsToken
        End If
        If lNodes + uTree.NodeCount > UBound(g_uTree.Nodes) Then
            ReDim Preserve g_uTree.Nodes(0 To (3 * (lNodes + uTree.NodeCount)) \ 2) As UcsNode
        End If
        If uTree.TokenCount > 0 Then
            pvSwapMemory VarPtr(g_uTree.Tokens(lTokens + 1)), VarPtr(uTree.Tokens(1)), uTree.TokenCount * CLng(VarPtr(uTree.Tokens(2)) - VarPtr(uTree.Tokens(1)))
        End If
        If uTree.NodeCount > 0 Then
            pvSwapMemory VarPtr(g_uTree.Nodes(lNodes + 1)), VarPtr(uTree.Nodes(1)), uTree.NodeCount * CLng(VarPtr(uTree.Nodes(1)) - VarPtr(uTree.Nodes(0)))
        End If
        For lIdx = 1 To uTree.NodeCount
            With g_uTree.Nodes(lNodes + lIdx)
                pvMoveLink .Token, lTokens
                pvMoveLink .EndToken, lTokens
                pvMoveLink .FirstChild, lNodes
                pvMoveLink .LastChild, lNodes
                pvMoveLink .NextNode, lNodes
                pvMoveLink .TypeNode, lNodes
                pvMoveLink .Bounds, lNodes
            End With
        Next
        g_uTree.TokenCount = lTokens + uTree.TokenCount
        g_uTree.NodeCount = lNodes + uTree.NodeCount
    End If
    With g_aUnits(g_lUnits)
        .FileName = sFile
        .Root = lNodes + uTree.Root
        .LastToken = g_uTree.TokenCount
        .LastNode = g_uTree.NodeCount
    End With
    AddUnit = g_lUnits
End Function

Private Sub pvSwapMemory(ByVal lpFirst As LongPtr, ByVal lpSecond As LongPtr, ByVal lSize As Long)
    Dim baBuffer()      As Byte

    ReDim baBuffer(0 To lSize - 1) As Byte
    Call CopyMemory(VarPtr(baBuffer(0)), lpFirst, lSize)
    Call CopyMemory(lpFirst, lpSecond, lSize)
    Call CopyMemory(lpSecond, VarPtr(baBuffer(0)), lSize)
End Sub

Private Sub pvMoveLink(lLink As Long, ByVal lOffset As Long)
    If lLink <> 0 Then
        lLink = lLink + lOffset
    End If
End Sub

'--- tokens that come after those of all files, for what is added to one of them later
Public Sub AddTokens(ByVal lUnit As Long, ByVal lFirst As Long, ByVal lLast As Long)
    m_lAdded = m_lAdded + 1
    If m_lAdded > UBound(m_aAdded) Then
        ReDim Preserve m_aAdded(1 To 2 * m_lAdded) As UcsAddedType
    End If
    m_aAdded(m_lAdded).Unit = lUnit
    m_aAdded(m_lAdded).First = lFirst
    m_aAdded(m_lAdded).Last = lLast
End Sub

'--- the next tokens of a file after lLast, the first ones for 0. False when there are no more
Public Function GetUnitTokens(ByVal lUnit As Long, lFirst As Long, lLast As Long) As Boolean
    Dim lIdx            As Long

    If lLast = 0 Then
        lFirst = 1
        If lUnit > 1 Then
            lFirst = g_aUnits(lUnit - 1).LastToken + 1
        End If
        lLast = g_aUnits(lUnit).LastToken
        If m_lAdded > 0 Then
            If lLast > m_aAdded(m_lAdded).Last Then
                '--- a text that is compiled for a moment comes after them
                lFirst = m_aAdded(m_lAdded).Last + 1
            End If
        End If
        GetUnitTokens = True
    Else
        For lIdx = 1 To m_lAdded
            If m_aAdded(lIdx).Unit = lUnit And m_aAdded(lIdx).First > lFirst And m_aAdded(lIdx).First > lLast Then
                lFirst = m_aAdded(lIdx).First
                lLast = m_aAdded(lIdx).Last
                GetUnitTokens = True
                Exit For
            End If
        Next
    End If
End Function

Public Function GetTokenUnit(ByVal lToken As Long) As Long
    Dim lIdx            As Long

    For lIdx = 1 To m_lAdded
        If lToken >= m_aAdded(lIdx).First And lToken <= m_aAdded(lIdx).Last Then
            GetTokenUnit = m_aAdded(lIdx).Unit
            Exit Function
        End If
    Next
    GetTokenUnit = 1
    Do While GetTokenUnit < g_lUnits
        If lToken <= g_aUnits(GetTokenUnit).LastToken Then
            Exit Do
        End If
        GetTokenUnit = GetTokenUnit + 1
    Loop
End Function

Private Function pvGetRootUnit(ByVal lNode As Long) As Long
    pvGetRootUnit = 1
    Do While pvGetRootUnit < g_lUnits And g_aUnits(pvGetRootUnit).Root <> lNode
        pvGetRootUnit = pvGetRootUnit + 1
    Loop
End Function

'--- a hexadecimal number that no numeric type can have, its value is the text of the digits
Public Function HasLongDigits(ByVal lNode As Long) As Boolean
    If g_uTree.Nodes(lNode).Kind = ucsNodLiteral And g_uTree.Nodes(lNode).DataType = ucsTypLong Then
        HasLongDigits = (VarType(g_uTree.Nodes(lNode).Value) = vbString)
    End If
End Function

'--- False with an error for such a number in a place that does not take bytes
Public Function CheckDigits(ByVal lNode As Long) As Boolean
    CheckDigits = Not HasLongDigits(lNode)
    If Not CheckDigits Then
        ReportError ucsErrInvalidNumber, lNode, Param:="&H" & g_uTree.Nodes(lNode).Value
    End If
End Function

'--- a node that is not in the source, reported at the place of another one
Public Function AddNode(ByVal eKind As UcsNodeEnum, ByVal lPlace As Long) As Long
    Dim uEmpty          As UcsNode

    If g_uTree.NodeCount >= UBound(g_uTree.Nodes) Then
        ReDim Preserve g_uTree.Nodes(0 To 2 * g_uTree.NodeCount + 1) As UcsNode
    End If
    g_uTree.NodeCount = g_uTree.NodeCount + 1
    '--- there can be something left from an expression
    g_uTree.Nodes(g_uTree.NodeCount) = uEmpty
    g_uTree.Nodes(g_uTree.NodeCount).Kind = eKind
    g_uTree.Nodes(g_uTree.NodeCount).Token = g_uTree.Nodes(lPlace).Token
    g_uTree.Nodes(g_uTree.NodeCount).DataType = ucsTypNone
    AddNode = g_uTree.NodeCount
End Function

'--- the node becomes the only child of a new one in its place, returns its new number
Public Function WrapNode(ByVal lNode As Long, ByVal eKind As UcsNodeEnum) As Long
    Dim uEmpty          As UcsNode

    WrapNode = AddNode(eKind, lNode)
    g_uTree.Nodes(WrapNode) = g_uTree.Nodes(lNode)
    g_uTree.Nodes(WrapNode).NextNode = 0
    uEmpty.Kind = eKind
    uEmpty.Token = g_uTree.Nodes(lNode).Token
    uEmpty.NextNode = g_uTree.Nodes(lNode).NextNode
    uEmpty.FirstChild = WrapNode
    uEmpty.LastChild = WrapNode
    uEmpty.DataType = ucsTypNone
    g_uTree.Nodes(lNode) = uEmpty
End Function

'--- the opposite: the first child takes the place of the node
Public Sub UnwrapNode(ByVal lNode As Long)
    Dim lNext           As Long

    lNext = g_uTree.Nodes(lNode).NextNode
    g_uTree.Nodes(lNode) = g_uTree.Nodes(g_uTree.Nodes(lNode).FirstChild)
    g_uTree.Nodes(lNode).NextNode = lNext
End Sub

Public Function GetNodeName(ByVal lNode As Long) As String
    GetNodeName = GetNameText(g_uTree.Nodes(lNode).NameId)
End Function

'--- symbols

Public Function AddSymbol(ByVal eKind As UcsSymbolEnum, ByVal lName As Long, ByVal lNode As Long) As Long
    Dim uEmpty          As UcsSymbolType

    If g_lSymbols = UBound(g_aSymbols) Then
        ReDim Preserve g_aSymbols(1 To 2 * g_lSymbols) As UcsSymbolType
    End If
    g_lSymbols = g_lSymbols + 1
    g_aSymbols(g_lSymbols) = uEmpty
    g_aSymbols(g_lSymbols).Kind = eKind
    g_aSymbols(g_lSymbols).NameId = lName
    g_aSymbols(g_lSymbols).Node = lNode
    g_aSymbols(g_lSymbols).DataType = ucsTypNone
    g_aSymbols(g_lSymbols).Unit = g_lUnit
    g_aSymbols(g_lSymbols).Owner = g_eClass
    g_aSymbols(g_lSymbols).Scope = g_eClass
    If lNode <> 0 Then
        g_uTree.Nodes(lNode).Symbol = g_lSymbols
    End If
    AddSymbol = g_lSymbols
End Function

'--- makes the symbol visible by its name: one table has the names of files and classes, another one the names outside classes
Public Sub LinkSymbol(ByVal lSymbol As Long)
    Dim lName           As Long
    Dim lPlace          As Long

    lName = g_aSymbols(lSymbol).NameId
    If g_aSymbols(lSymbol).Owner = ucsTypNone Then
        pvGrowNames m_aModuleNames, lName
        g_aSymbols(lSymbol).NextSame = m_aModuleNames(lName)
        m_aModuleNames(lName) = lSymbol
    End If
    lPlace = pvGetPlace(lName, g_aSymbols(lSymbol).Unit, g_aSymbols(lSymbol).Owner)
    g_aSymbols(lSymbol).NextHash = m_aHash(lPlace)
    m_aHash(lPlace) = lSymbol
End Sub

'--- a variable of a module or a class that is not declared any more. Its number stays, without a name and a type
Public Sub RemoveVariable(ByVal lSymbol As Long)
    Dim lName           As Long
    Dim uField          As UcsFieldType
    Dim lPlace          As Long
    Dim lOther          As Long

    lName = g_aSymbols(lSymbol).NameId
    If g_aSymbols(lSymbol).Owner = ucsTypNone Then
        lOther = m_aModuleNames(lName)
        If lOther = lSymbol Then
            m_aModuleNames(lName) = g_aSymbols(lSymbol).NextSame
        Else
            Do While g_aSymbols(lOther).NextSame <> lSymbol
                lOther = g_aSymbols(lOther).NextSame
            Loop
            g_aSymbols(lOther).NextSame = g_aSymbols(lSymbol).NextSame
        End If
        g_uOutput.Globals(g_aSymbols(lSymbol).Index).Name = vbNullString
        g_uOutput.Globals(g_aSymbols(lSymbol).Index).DataType = ucsTypNone
    Else
        uField.DataType = ucsTypNone
        g_uOutput.Types(g_aSymbols(lSymbol).Owner).Fields(g_aSymbols(lSymbol).Index) = uField
    End If
    lPlace = pvGetPlace(lName, g_aSymbols(lSymbol).Unit, g_aSymbols(lSymbol).Owner)
    lOther = m_aHash(lPlace)
    If lOther = lSymbol Then
        m_aHash(lPlace) = g_aSymbols(lSymbol).NextHash
    Else
        Do While g_aSymbols(lOther).NextHash <> lSymbol
            lOther = g_aSymbols(lOther).NextHash
        Loop
        g_aSymbols(lOther).NextHash = g_aSymbols(lSymbol).NextHash
    End If
    g_aSymbols(lSymbol).Kind = ucsSymLocal
    g_aSymbols(lSymbol).NameId = 0
    g_aSymbols(lSymbol).Unit = 0
    g_aSymbols(lSymbol).Owner = ucsTypNone
    g_aSymbols(lSymbol).IsPublic = False
End Sub

'--- the unit counts only for a name outside classes
Private Function pvGetPlace(ByVal lName As Long, ByVal lUnit As Long, ByVal eClass As UcsDataTypeEnum) As Long
    If eClass = ucsTypNone Then
        pvGetPlace = (lName + LNG_HASH_FACTOR * (lUnit + 2)) And LNG_HASH_MASK
    Else
        pvGetPlace = (lName + LNG_HASH_FACTOR * eClass) And LNG_HASH_MASK
    End If
End Function

Private Sub pvGrowNames(aNames() As Long, ByVal lName As Long)
    If lName > UBound(aNames) Then
        ReDim Preserve aNames(1 To lName + 1024) As Long
    End If
End Sub

Public Sub InitNames()
    ReDim m_aModuleNames(1 To GetNameCount() + 256) As Long
    ReDim m_aHash(0 To LNG_HASH_MASK) As Long
    ReDim m_aTypeNames(1 To GetNameCount() + 256) As Long
    ReDim m_aLocalNames(1 To GetNameCount() + 256) As Long
    ReDim m_aLinked(1 To 64) As Long
    m_lLinked = 0
    ReDim m_aLibraryMethods(1 To 16) As Long
    m_lLibraryMethods = 0
    ReDim m_aGlobals(1 To 1) As UcsGlobalType
    m_lGlobals = 0
End Sub

Public Sub LinkLocal(ByVal lSymbol As Long)
    pvGrowNames m_aLocalNames, g_aSymbols(lSymbol).NameId
    m_aLocalNames(g_aSymbols(lSymbol).NameId) = lSymbol
    m_lLinked = m_lLinked + 1
    If m_lLinked > UBound(m_aLinked) Then
        ReDim Preserve m_aLinked(1 To 2 * m_lLinked) As Long
    End If
    m_aLinked(m_lLinked) = g_aSymbols(lSymbol).NameId
End Sub

'--- forgets the local names and the symbols from lFirst on
Public Sub RemoveLocals(ByVal lFirst As Long)
    Dim lIdx            As Long
    Dim lName           As Long
    Dim lPlace          As Long

    For lIdx = 1 To m_lLinked
        m_aLocalNames(m_aLinked(lIdx)) = 0
    Next
    m_lLinked = 0
    '--- constants of type libraries, which were found inside the procedure
    For lIdx = g_lSymbols To lFirst Step -1
        lName = g_aSymbols(lIdx).NameId
        If lName > 0 And lName <= UBound(m_aModuleNames) Then
            If m_aModuleNames(lName) = lIdx Then
                m_aModuleNames(lName) = g_aSymbols(lIdx).NextSame
            End If
            lPlace = pvGetPlace(lName, g_aSymbols(lIdx).Unit, g_aSymbols(lIdx).Owner)
            If m_aHash(lPlace) = lIdx Then
                m_aHash(lPlace) = g_aSymbols(lIdx).NextHash
            End If
        End If
    Next
    g_lSymbols = lFirst - 1
End Sub

Public Function FindLocal(ByVal lName As Long) As Long
    If lName > 0 And lName <= UBound(m_aLocalNames) Then
        FindLocal = m_aLocalNames(lName)
    End If
End Function

'--- a member of a class, or with eClass = ucsTypNone a name of a file. An event can have the name of another
'--- member, it is found only when there is no other or with IsEvent
Public Function FindDeclared(ByVal lName As Long, ByVal lUnit As Long, ByVal eClass As UcsDataTypeEnum, Optional ByVal IsEvent As Boolean) As Long
    Dim lOther          As Long

    If lName > 0 Then
        FindDeclared = m_aHash(pvGetPlace(lName, lUnit, eClass))
        Do While FindDeclared <> 0
            If g_aSymbols(FindDeclared).NameId = lName And g_aSymbols(FindDeclared).Owner = eClass Then
                If eClass <> ucsTypNone Or g_aSymbols(FindDeclared).Unit = lUnit Then
                    If g_aSymbols(FindDeclared).IsEvent = IsEvent Then
                        Exit Do
                    End If
                    lOther = FindDeclared
                End If
            End If
            FindDeclared = g_aSymbols(FindDeclared).NextHash
        Loop
        If FindDeclared = 0 Then
            FindDeclared = lOther
        End If
    End If
End Function

'--- the last one with the name outside classes, NextSame leads to the others
Private Function pvGetFirstSame(ByVal lName As Long) As Long
    If lName > 0 And lName <= UBound(m_aModuleNames) Then
        pvGetFirstSame = m_aModuleNames(lName)
    End If
End Function

'--- enums can have constants with the same names, behind the name of the enum it is clear which one it is
Public Function FindEnumMember(ByVal lEnum As Long, ByVal lName As Long) As Long
    Dim lNode           As Long

    If g_aSymbols(lEnum).Kind = ucsSymEnum Then
        lNode = g_uTree.Nodes(g_aSymbols(lEnum).Node).FirstChild
        Do While lNode <> 0
            If g_uTree.Nodes(lNode).NameId = lName Then
                FindEnumMember = g_uTree.Nodes(lNode).Symbol
                Exit Do
            End If
            lNode = g_uTree.Nodes(lNode).NextNode
        Loop
    End If
End Function

'--- locals, the class, the file, the other files and at the end the built-in names. lNode is for the error
Public Function FindSymbol(ByVal lName As Long, ByVal lNode As Long) As Long
    Dim lEvent          As Long
    Dim lNext           As Long
    Dim lFound          As Long
    Dim lUnit           As Long
    Dim lLast           As Long
    Dim eView           As UcsViewEnum
    Dim lRank           As Long
    Dim lBest           As Long
    Dim bAmbiguous      As Boolean

    If g_eQuery = ucsQryNames And lName = g_lQueryName Then
        ListVisibleNames
        Exit Function
    End If
    If Not g_bModuleScope Then
        FindSymbol = FindLocal(lName)
    End If
    If FindSymbol = 0 And g_eClass <> ucsTypNone Then
        FindSymbol = FindDeclared(lName, g_lUnit, g_eClass)
        If FindSymbol <> 0 Then
            If g_aSymbols(FindSymbol).IsEvent Then
                '--- it hides nothing, Timer is the function also in a class with an event Timer
                lEvent = FindSymbol
                FindSymbol = 0
            End If
        End If
    End If
    If FindSymbol = 0 Then
        FindSymbol = FindDeclared(lName, g_lUnit, ucsTypNone)
    End If
    If FindSymbol = 0 Then
        lNext = pvGetFirstSame(lName)
        Do While lNext <> 0
            lFound = lNext
            lNext = g_aSymbols(lFound).NextSame
            lUnit = g_aSymbols(lFound).Unit
            If lUnit <= 0 Or lUnit = g_lUnit Or lUnit = lLast Or Not g_aSymbols(lFound).IsPublic Then
                '--- built in, a file, or not the last one of its file
                lFound = 0
            Else
                eView = GetUnitView(lUnit)
                If eView = ucsVewNone Or (eView = ucsVewTypes And g_aSymbols(lFound).EnumNode = 0) Then
                    lFound = 0
                ElseIf g_aUnits(lUnit).IsRuntime And Not g_aUnits(g_lUnit).IsRuntime Then
                    lFound = 0
                End If
            End If
            If lUnit > 0 Then
                lLast = lUnit
            End If
            If lFound <> 0 Then
                lRank = GetUnitRank(lUnit)
                If FindSymbol <> 0 Then
                    If lRank < lBest Then
                        lFound = 0
                    ElseIf lRank > lBest Then
                        bAmbiguous = False
                    ElseIf g_aSymbols(FindSymbol).Kind = ucsSymGlobal And g_aSymbols(lFound).Kind = ucsSymProcedure And FindTypeSymbol(lName) <> 0 Then
                        '--- as in VB6 a form is found before a procedure with its name
                        lFound = 0
                    ElseIf g_aSymbols(FindSymbol).Kind = ucsSymProcedure And g_aSymbols(lFound).Kind = ucsSymGlobal And FindTypeSymbol(lName) <> 0 Then
                        bAmbiguous = False
                    ElseIf Not pvIsSameDeclare(FindSymbol, lFound) Then
                        bAmbiguous = True
                    End If
                End If
                If lFound <> 0 Then
                    FindSymbol = lFound
                    lBest = lRank
                End If
            End If
        Loop
        If bAmbiguous And lNode <> 0 Then
            ReportError ucsErrAmbiguousName, lNode, Param:=GetNameText(lName)
            FindSymbol = 0
            Exit Function
        End If
    End If
    If FindSymbol = 0 Then
        FindSymbol = FindDeclared(lName, 0, ucsTypNone)
    End If
    If FindSymbol = 0 Then
        FindSymbol = FindUnit(lName)
    End If
    If FindSymbol = 0 Then
        FindSymbol = pvFindLibrarySymbol(lName)
    End If
    If FindSymbol = 0 Then
        FindSymbol = lEvent
    End If
    If FindSymbol = 0 And lNode <> 0 Then
        ReportError ucsErrNotDeclared, lNode, Param:=GetNameText(lName)
    End If
End Function

'--- the same function of a DLL can be declared in several files
Private Function pvIsSameDeclare(ByVal lSymbol As Long, ByVal lOther As Long) As Boolean
    Dim lNode           As Long

    lNode = g_aSymbols(lSymbol).Node
    lOther = g_aSymbols(lOther).Node
    If lNode <> 0 And lOther <> 0 Then
        If g_uTree.Nodes(lNode).Kind = ucsNodDeclare And g_uTree.Nodes(lOther).Kind = ucsNodDeclare Then
            pvIsSameDeclare = (StrComp(g_uTree.Nodes(lNode).Value, g_uTree.Nodes(lOther).Value, vbTextCompare) = 0)
        End If
    End If
End Function

'--- the names of the files themselves are always visible, of another project only that of its first file
Public Function FindUnit(ByVal lName As Long) As Long
    Dim lSymbol         As Long
    Dim lUnit           As Long
    Dim eView           As UcsViewEnum
    Dim eBest           As UcsViewEnum

    lSymbol = pvGetFirstSame(lName)
    Do While lSymbol <> 0
        If g_aSymbols(lSymbol).Unit = -1 Then
            lUnit = g_aSymbols(lSymbol).Index
            eView = GetUnitView(lUnit)
            If eView = ucsVewTypes And Not g_aUnits(lUnit).IsProject Then
                eView = ucsVewNone
            ElseIf eView = ucsVewNone And g_aUnits(lUnit).IsPrefix Then
                eView = ucsVewLibrary
            End If
            If eView > eBest And (g_aUnits(g_lUnit).IsRuntime Or Not g_aUnits(lUnit).IsRuntime) Then
                FindUnit = lSymbol
                eBest = eView
            End If
        End If
        lSymbol = g_aSymbols(lSymbol).NextSame
    Loop
End Function

'--- a name behind that of a file. Behind the name of another project it is a constant of an enum, from any of its files
Public Function FindUnitName(ByVal lName As Long, ByVal lUnit As Long) As Long
    Dim lSymbol         As Long

    FindUnitName = FindDeclared(lName, lUnit, ucsTypNone)
    If Not g_aUnits(lUnit).IsProject Then
        Exit Function
    End If
    If FindUnitName <> 0 And g_aUnits(lUnit).Project <> g_aUnits(g_lUnit).Project And GetUnitView(lUnit) <> ucsVewAll Then
        If g_aSymbols(FindUnitName).EnumNode = 0 Then
            FindUnitName = 0
        End If
    End If
    If FindUnitName = 0 Then
        '--- that of the first file is the last one here
        lSymbol = pvGetFirstSame(lName)
        Do While lSymbol <> 0
            If g_aSymbols(lSymbol).Unit > 0 And g_aSymbols(lSymbol).EnumNode <> 0 And g_aSymbols(lSymbol).IsPublic Then
                If g_aUnits(g_aSymbols(lSymbol).Unit).Project = g_aUnits(lUnit).Project Then
                    FindUnitName = lSymbol
                End If
            End If
            lSymbol = g_aSymbols(lSymbol).NextSame
        Loop
    End If
End Function

'--- what the current file sees of another one without a prefix
Public Function GetUnitView(ByVal lUnit As Long) As UcsViewEnum
    If g_aUnits(lUnit).IsLibrary Then
        If g_aUnits(lUnit).IsShared Then
            GetUnitView = ucsVewLibrary
        End If
    ElseIf Not g_aUnits(g_lUnit).IsLibrary And lUnit <= UBound(m_aViews, 2) Then
        GetUnitView = m_aViews(g_aUnits(g_lUnit).Project, lUnit)
    End If
End Function

'--- the higher number comes first when two files have the same name: the own project, then the others in the order of their
'--- imports, then the library
Public Function GetUnitRank(ByVal lUnit As Long) As Long
    GetUnitRank = LNG_RANK * GetUnitView(lUnit)
    If GetUnitRank = LNG_RANK * ucsVewTypes Then
        GetUnitRank = GetUnitRank - m_aOrders(g_aUnits(g_lUnit).Project, g_aUnits(lUnit).Project)
    End If
End Function

'--- after all files are loaded. A project sees its own files, those it imports itself, and the types of projects that it imports
Public Sub PrepareViews()
    Dim lUnit           As Long
    Dim lNode           As Long
    Dim lOrder          As Long
    Dim lOther          As Long
    Dim lProject        As Long

    ReDim m_aOrders(0 To g_lProjects, 0 To g_lProjects) As Long
    ReDim m_aViews(0 To g_lProjects, 0 To g_lUnits) As UcsViewEnum
    m_aViews(0, 1) = ucsVewAll
    For lUnit = 1 To g_lUnits
        lProject = g_aUnits(lUnit).Project
        If g_aUnits(lUnit).IsProject Then
            m_aViews(lProject, lUnit) = ucsVewAll
        End If
        lNode = g_uTree.Nodes(g_aUnits(lUnit).Root).FirstChild
        Do While lNode <> 0 And Not g_aUnits(lUnit).IsLibrary
            If g_uTree.Nodes(lNode).Kind = ucsNodImport And g_uTree.Nodes(lNode).Index <> 0 And g_uTree.Nodes(lNode).NameId = 0 Then
                If (g_uTree.Nodes(lNode).Flags And ucsFlgProject) = 0 Then
                    m_aViews(lProject, g_uTree.Nodes(lNode).Index) = ucsVewAll
                Else
                    lOrder = lOrder + 1
                    lOther = g_aUnits(g_uTree.Nodes(lNode).Index).Project
                    If m_aOrders(lProject, lOther) = 0 Then
                        m_aOrders(lProject, lOther) = lOrder
                    End If
                    For lOther = 1 To g_lUnits
                        If g_aUnits(lOther).Project = g_aUnits(g_uTree.Nodes(lNode).Index).Project And m_aViews(lProject, lOther) = ucsVewNone Then
                            m_aViews(lProject, lOther) = ucsVewTypes
                        End If
                    Next
                End If
            End If
            lNode = g_uTree.Nodes(lNode).NextNode
        Loop
    Next
End Sub

'--- types

Public Function GetKind(ByVal eType As UcsDataTypeEnum) As UcsTypeKindEnum
    GetKind = GetTypeKind(g_uOutput.Types, eType)
End Function

Public Function GetSlot(ByVal eType As UcsDataTypeEnum) As UcsDataTypeEnum
    GetSlot = GetSlotType(g_uOutput.Types, eType)
End Function

Public Function GetElement(ByVal eType As UcsDataTypeEnum) As UcsDataTypeEnum
    GetElement = ucsTypNone
    If GetKind(eType) = ucsKndArray Then
        GetElement = g_uOutput.Types(eType).ElementType
    End If
End Function

Public Function GetTypeTitle(ByVal eType As UcsDataTypeEnum) As String
    GetTypeTitle = FormatTypeName(g_uOutput.Types, eType)
End Function

'--- True if a value has text inside, which an ANSI function gets in another form
Public Function HasText(ByVal eType As UcsDataTypeEnum) As Boolean
    Dim lIdx            As Long

    Select Case GetKind(eType)
    Case ucsKndNone
        HasText = (eType = ucsTypStr)
    Case ucsKndFixedString
        HasText = True
    Case ucsKndRecord
        For lIdx = 1 To g_uOutput.Types(eType).FieldCount
            If HasText(g_uOutput.Types(eType).Fields(lIdx).DataType) Then
                HasText = True
            End If
        Next
    Case ucsKndArray
        If g_uOutput.Types(eType).DimCount > 0 Then
            HasText = HasText(GetElement(eType))
        End If
    End Select
End Function

'--- only numbers and texts with a fixed length, which can be copied as bytes
Public Function IsPlain(ByVal eType As UcsDataTypeEnum) As Boolean
    Dim lIdx            As Long

    Select Case GetKind(eType)
    Case ucsKndNone
        IsPlain = (eType <> ucsTypStr And eType <> ucsTypVar And eType <> ucsTypObj)
    Case ucsKndFixedString
        IsPlain = True
    Case ucsKndRecord
        IsPlain = True
        For lIdx = 1 To g_uOutput.Types(eType).FieldCount
            If Not IsPlain(g_uOutput.Types(eType).Fields(lIdx).DataType) Then
                IsPlain = False
            End If
        Next
    Case ucsKndArray
        If g_uOutput.Types(eType).DimCount > 0 Then
            IsPlain = IsPlain(GetElement(eType))
        End If
    End Select
End Function

Public Function AddType(ByVal eKind As UcsTypeKindEnum, sName As String) As UcsDataTypeEnum
    AddType = LNG_TYPE_FIRST + g_uOutput.TypeCount
    If AddType > UBound(g_uOutput.Types) Then
        ReDim Preserve g_uOutput.Types(LNG_TYPE_FIRST To LNG_TYPE_FIRST + 2 * g_uOutput.TypeCount) As UcsTypeInfo
        ReDim Preserve m_aTypeData(LNG_TYPE_FIRST To LNG_TYPE_FIRST + 2 * g_uOutput.TypeCount) As UcsTypeDataType
    End If
    g_uOutput.TypeCount = g_uOutput.TypeCount + 1
    With g_uOutput.Types(AddType)
        .Kind = eKind
        .Name = sName
        .File = g_lUnit
        .Path = sName
        If g_eClass <> ucsTypNone Then
            .Path = g_uOutput.Types(g_eClass).Name & "." & sName
        End If
        .ElementType = ucsTypNone
        ReDim .Bounds(0 To 1) As Long
        ReDim .Fields(1 To 8) As UcsFieldType
        ReDim .Methods(1 To 8) As UcsMethodType
        ReDim .Interfaces(1 To 1) As Long
    End With
End Function

'--- arrays, fixed-length strings and external classes are the same type when they are declared the same way
Public Function GetArrayType(ByVal eElement As UcsDataTypeEnum, aBounds() As Long, ByVal lDims As Long) As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim lJdx            As Long

    For lIdx = LNG_TYPE_FIRST To LNG_TYPE_FIRST + g_uOutput.TypeCount - 1
        With g_uOutput.Types(lIdx)
            If .Kind = ucsKndArray And .ElementType = eElement And .DimCount = lDims Then
                For lJdx = 0 To 2 * lDims - 1
                    If .Bounds(lJdx) <> aBounds(lJdx) Then
                        Exit For
                    End If
                Next
                If lJdx = 2 * lDims Then
                    GetArrayType = lIdx
                    Exit Function
                End If
            End If
        End With
    Next
    GetArrayType = AddType(ucsKndArray, vbNullString)
    g_uOutput.Types(GetArrayType).ElementType = eElement
    g_uOutput.Types(GetArrayType).DimCount = lDims
    If lDims > 0 Then
        g_uOutput.Types(GetArrayType).Bounds = aBounds
    End If
End Function

Public Function GetDynamicArray(ByVal eElement As UcsDataTypeEnum) As UcsDataTypeEnum
    Dim aBounds(0 To 1) As Long

    GetDynamicArray = GetArrayType(eElement, aBounds, 0)
End Function

Public Function GetFixedType(ByVal lLength As Long) As UcsDataTypeEnum
    Dim lIdx            As Long

    For lIdx = LNG_TYPE_FIRST To LNG_TYPE_FIRST + g_uOutput.TypeCount - 1
        If g_uOutput.Types(lIdx).Kind = ucsKndFixedString And g_uOutput.Types(lIdx).Length = lLength Then
            GetFixedType = lIdx
            Exit Function
        End If
    Next
    GetFixedType = AddType(ucsKndFixedString, vbNullString)
    g_uOutput.Types(GetFixedType).Length = lLength
    g_uOutput.Types(GetFixedType).Size = 2 * lLength
End Function

Public Function GetExternalType(sName As String) As UcsDataTypeEnum
    Dim lName           As Long
    Dim lType           As Long
    Dim uType           As UcsLibraryType

    lName = InternName(sName)
    pvGrowNames m_aExternals, lName
    If m_aExternals(lName) <> 0 Then
        GetExternalType = m_aExternals(lName)
        Exit Function
    End If
    GetExternalType = AddType(ucsKndExternal, sName)
    m_aExternals(lName) = GetExternalType
    lType = FindTypeByName(sName)
    If lType <> 0 Then
        GetLibraryType lType, uType
        g_uOutput.Types(GetExternalType).ClassId = uType.ClassId
        g_uOutput.Types(GetExternalType).InterfaceId = uType.InterfaceId
        g_uOutput.Types(GetExternalType).IsDirect = uType.IsDirect
    End If
End Function

'--- a UDT of a type library, ucsTypNone if it has something that cannot be used. File is the same for all of them, so
'--- that the debugger finds them after an edit
Public Function GetLibraryRecord(sName As String) As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim lType           As Long
    Dim uField          As UcsLibraryParam
    Dim bKnown          As Boolean
    Dim lOffset         As Long

    For lIdx = LNG_TYPE_FIRST To LNG_TYPE_FIRST + g_uOutput.TypeCount - 1
        If g_uOutput.Types(lIdx).Kind = ucsKndRecord And g_uOutput.Types(lIdx).Name = sName Then
            GetLibraryRecord = lIdx
            If g_uOutput.Types(lIdx).FieldCount = 0 Then
                GetLibraryRecord = ucsTypNone
            End If
            Exit Function
        End If
    Next
    GetLibraryRecord = AddType(ucsKndRecord, sName)
    g_uOutput.Types(GetLibraryRecord).Path = sName
    g_uOutput.Types(GetLibraryRecord).File = 1
    m_aTypeData(GetLibraryRecord).State = ucsStaDone
    lType = FindTypeByName(sName)
    bKnown = (lType <> 0)
    If bKnown Then
        g_uOutput.Types(GetLibraryRecord).Pack = GetLibraryPack(lType)
    End If
    lOffset = -1
    lIdx = 1
    Do While bKnown
        If Not GetLibraryField(lType, lIdx, uField) Then
            Exit Do
        End If
        If g_bX64 Then
            '--- the places in the library are for x86, only a union has two fields at the same one
            bKnown = (uField.Offset > lOffset)
            lOffset = uField.Offset
        Else
            bKnown = pvPadRecord(GetLibraryRecord, uField.Offset)
        End If
        If bKnown Then
            bKnown = pvAddLibraryField(GetLibraryRecord, uField)
        End If
        lIdx = lIdx + 1
    Loop
    If bKnown And Not g_bX64 Then
        bKnown = pvPadRecord(GetLibraryRecord, GetLibrarySize(lType))
        bKnown = (bKnown And g_uOutput.Types(GetLibraryRecord).Size = GetLibrarySize(lType))
    End If
    If Not bKnown Or g_uOutput.Types(GetLibraryRecord).FieldCount = 0 Then
        g_uOutput.Types(GetLibraryRecord).FieldCount = 0
        GetLibraryRecord = ucsTypNone
    End If
End Function

Private Function pvAddLibraryField(ByVal eType As UcsDataTypeEnum, uField As UcsLibraryParam) As Boolean
    Dim eField          As UcsDataTypeEnum
    Dim lField          As Long

    eField = GetLibraryParamType(uField)
    If eField <> ucsTypNone Then
        lField = AddField(eType, InternName(uField.Name), uField.Name, eField, True, False)
        CalcLayout g_uOutput.Types, eType
        pvAddLibraryField = (g_bX64 Or g_uOutput.Types(eType).Fields(lField).Offset = uField.Offset)
    End If
End Function

'--- C aligns some fields to 8 bytes. False if the UDT is larger already, as with a union
Private Function pvPadRecord(ByVal eType As UcsDataTypeEnum, ByVal lSize As Long) As Boolean
    Dim lCount          As Long

    CalcLayout g_uOutput.Types, eType
    lCount = lSize - g_uOutput.Types(eType).Size
    If lCount >= 4 Then
        AddField eType, 0, STR_PADDING & g_uOutput.Types(eType).FieldCount, ucsTypLong, True, False
        pvPadRecord = pvPadRecord(eType, lSize)
    Else
        '--- fewer bytes are for the alignment of the next field
        pvPadRecord = (lCount > -4)
    End If
End Function

'--- the type of the program for a parameter, a result or a field from a type library, ucsTypNone if there is none
Public Function GetLibraryParamType(uParam As UcsLibraryParam) As UcsDataTypeEnum
    Dim aBounds()       As Long

    GetLibraryParamType = uParam.DataType
    If Not uParam.IsKnown Then
        GetLibraryParamType = ucsTypNone
    ElseIf uParam.DataType = ucsTypRec Then
        GetLibraryParamType = GetLibraryRecord(uParam.TypeName)
    ElseIf LenB(uParam.TypeName) <> 0 Then
        GetLibraryParamType = GetExternalType(uParam.TypeName)
    End If
    If GetLibraryParamType <> ucsTypNone And (uParam.Flags And ucsFlgArray) <> 0 Then
        If uParam.DimCount > 0 Then
            aBounds = uParam.Bounds
            GetLibraryParamType = GetArrayType(GetLibraryParamType, aBounds, uParam.DimCount)
        Else
            GetLibraryParamType = GetDynamicArray(GetLibraryParamType)
        End If
    End If
End Function

'--- a method that is called through the table of its interface becomes a Declare without a place in the source. The
'--- object is its first parameter, a function of a DLL is without a type. The result is the node, 0 if it cannot be used
Public Function GetLibraryMethod(ByVal eType As UcsDataTypeEnum, uMember As UcsLibraryMember) As Long
    Dim lName           As Long
    Dim lIdx            As Long
    Dim eResult         As UcsDataTypeEnum
    Dim lParam          As Long
    Dim lLast           As Long
    Dim eParam          As UcsDataTypeEnum

    If eType = ucsTypNone Then
        lName = InternName(uMember.Owner & "." & uMember.Name & IIf(uMember.Kind = ucsMbrLet, " [Let]", vbNullString))
    Else
        lName = InternName(g_uOutput.Types(eType).Name & "." & uMember.Name & IIf(uMember.Kind = ucsMbrGet, " [Get]", IIf(uMember.Kind = ucsMbrLet, " [Let]", IIf(uMember.Kind = ucsMbrSet, " [Set]", vbNullString))))
    End If
    For lIdx = 1 To m_lLibraryMethods
        If g_uTree.Nodes(m_aLibraryMethods(lIdx)).NameId = lName Then
            GetLibraryMethod = m_aLibraryMethods(lIdx)
            Exit Function
        End If
    Next
    eResult = GetLibraryParamType(uMember.Params(UBound(uMember.Params)))
    If eResult = ucsTypNone And uMember.DataType <> ucsTypNone Then
        Exit Function
    End If
    GetLibraryMethod = AddNode(ucsNodDeclare, 0)
    g_uTree.Nodes(GetLibraryMethod).NameId = lName
    g_uTree.Nodes(GetLibraryMethod).DataType = eResult
    If eType = ucsTypNone Then
        g_uTree.Nodes(GetLibraryMethod).Flags = IIf(uMember.IsAnsi, ucsFlgAnsi, 0) Or IIf(uMember.IsCDecl, ucsFlgCDecl, 0)
        g_uTree.Nodes(GetLibraryMethod).Value = IIf(uMember.IsAnsi, "A", vbNullString) & IIf(uMember.IsCDecl, "C", vbNullString) & IIf(uMember.HasStatus, "H", vbNullString) & IIf(uMember.HasResult, IIf(uMember.IsResultFirst, "F", "R"), vbNullString) & "|" & uMember.DllName & "|" & uMember.EntryName
    Else
        g_uTree.Nodes(GetLibraryMethod).Value = IIf(uMember.HasStatus, "MH", "M") & IIf(uMember.HasResult, IIf(uMember.IsResultFirst, "F", "R"), vbNullString) & "|" & uMember.Offset
        lLast = AddNode(ucsNodParameter, 0)
        g_uTree.Nodes(lLast).DataType = eType
        g_uTree.Nodes(lLast).Flags = ucsFlgByVal
        g_uTree.Nodes(GetLibraryMethod).FirstChild = lLast
    End If
    For lIdx = 0 To UBound(uMember.Params) - 1
        eParam = GetLibraryParamType(uMember.Params(lIdx))
        If eParam = ucsTypNone Then
            GetLibraryMethod = 0
            Exit Function
        End If
        lParam = AddNode(ucsNodParameter, 0)
        g_uTree.Nodes(lParam).NameId = InternName(uMember.Params(lIdx).Name)
        g_uTree.Nodes(lParam).DataType = eParam
        g_uTree.Nodes(lParam).Flags = uMember.Params(lIdx).Flags And Not ucsFlgArray
        If uMember.IsAnsi And (uMember.Params(lIdx).Flags And ucsFlgAny) <> 0 Then
            g_uTree.Nodes(lParam).Flags = g_uTree.Nodes(lParam).Flags Or ucsFlgAnsi
        End If
        g_uTree.Nodes(lParam).Value = uMember.Params(lIdx).Value
        If lLast = 0 Then
            g_uTree.Nodes(GetLibraryMethod).FirstChild = lParam
        Else
            g_uTree.Nodes(lLast).NextNode = lParam
        End If
        lLast = lParam
    Next
    pvAddLibraryMethod GetLibraryMethod
End Function

'--- a Declare where parameters As Any are ByVal with these types, ucsTypNone leaves one as it is
Public Function GetTypedDeclare(ByVal lDeclare As Long, aTypes() As UcsDataTypeEnum) As Long
    Dim sName           As String
    Dim lIdx            As Long
    Dim lName           As Long
    Dim aParts()        As String
    Dim lFrom           As Long
    Dim lParam          As Long
    Dim lLast           As Long

    sName = g_uTree.Nodes(lDeclare).Value & "|" & lDeclare
    For lIdx = 0 To UBound(aTypes)
        sName = sName & "," & aTypes(lIdx)
    Next
    lName = InternName(sName)
    For lIdx = 1 To m_lLibraryMethods
        If g_uTree.Nodes(m_aLibraryMethods(lIdx)).NameId = lName Then
            GetTypedDeclare = m_aLibraryMethods(lIdx)
            Exit Function
        End If
    Next
    aParts = Split(g_uTree.Nodes(lDeclare).Value, "|")
    GetTypedDeclare = AddNode(ucsNodDeclare, 0)
    g_uTree.Nodes(GetTypedDeclare).NameId = lName
    g_uTree.Nodes(GetTypedDeclare).DataType = g_uTree.Nodes(lDeclare).DataType
    g_uTree.Nodes(GetTypedDeclare).Flags = g_uTree.Nodes(lDeclare).Flags
    If UBound(aParts) = 1 Then
        g_uTree.Nodes(GetTypedDeclare).Value = IIf((g_uTree.Nodes(lDeclare).Flags And ucsFlgAnsi) <> 0, "A", vbNullString) & IIf((g_uTree.Nodes(lDeclare).Flags And ucsFlgCDecl) <> 0, "C", vbNullString) & "|" & aParts(1) & "|" & aParts(0)
    Else
        g_uTree.Nodes(GetTypedDeclare).Value = g_uTree.Nodes(lDeclare).Value
    End If
    lFrom = g_uTree.Nodes(lDeclare).FirstChild
    For lIdx = 0 To UBound(aTypes)
        lParam = AddNode(ucsNodParameter, 0)
        g_uTree.Nodes(lParam) = g_uTree.Nodes(lFrom)
        g_uTree.Nodes(lParam).NextNode = 0
        If aTypes(lIdx) <> ucsTypNone Then
            g_uTree.Nodes(lParam).DataType = aTypes(lIdx)
            g_uTree.Nodes(lParam).Flags = ucsFlgByVal
        End If
        If lLast = 0 Then
            g_uTree.Nodes(GetTypedDeclare).FirstChild = lParam
        Else
            g_uTree.Nodes(lLast).NextNode = lParam
        End If
        lLast = lParam
        lFrom = g_uTree.Nodes(lFrom).NextNode
    Next
    pvAddLibraryMethod GetTypedDeclare
End Function

'--- the procedure that calls a method through the table of an object that can be one of other code. lNode is its declaration
Public Sub NeedForeign(ByVal eType As UcsDataTypeEnum, ByVal lMethod As Long, ByVal lNode As Long)
    Dim lSlot           As Long
    Dim lForeign        As Long
    Dim lChild          As Long
    Dim lParam          As Long
    Dim lLast           As Long

    With g_uOutput.Types(eType)
        If .Methods(lMethod).Foreign <> 0 Then
            Exit Sub
        End If
        For lSlot = 0 To .SlotCount - 1
            If .Slots(lSlot) = lMethod Then
                Exit For
            End If
        Next
        If lSlot >= .SlotCount Then
            Exit Sub
        End If
        lSlot = .SlotBase + lSlot
    End With
    lForeign = AddNode(ucsNodDeclare, 0)
    g_uTree.Nodes(lForeign).NameId = InternName(g_uOutput.Types(eType).Name & "." & GetNodeName(lNode) & " [Table]")
    g_uTree.Nodes(lForeign).DataType = g_uTree.Nodes(lNode).DataType
    g_uTree.Nodes(lForeign).Value = IIf(g_uTree.Nodes(lNode).DataType <> ucsTypNone, "MHR|", "MH|") & (LNG_DISPATCH_METHODS + lSlot) * GetPointerSize()
    lLast = AddNode(ucsNodParameter, 0)
    g_uTree.Nodes(lLast).DataType = eType
    g_uTree.Nodes(lLast).Flags = ucsFlgByVal
    g_uTree.Nodes(lForeign).FirstChild = lLast
    lChild = g_uTree.Nodes(lNode).FirstChild
    Do While g_uTree.Nodes(lChild).Kind = ucsNodParameter
        lParam = AddNode(ucsNodParameter, 0)
        g_uTree.Nodes(lParam).DataType = g_uTree.Nodes(lChild).DataType
        g_uTree.Nodes(lParam).Flags = g_uTree.Nodes(lChild).Flags And ucsFlgByVal
        g_uTree.Nodes(lLast).NextNode = lParam
        lLast = lParam
        lChild = g_uTree.Nodes(lChild).NextNode
    Loop
    pvAddLibraryMethod lForeign
    g_uOutput.Types(eType).Methods(lMethod).Foreign = g_uTree.Nodes(lForeign).Index
End Sub

Private Sub pvAddLibraryMethod(ByVal lNode As Long)
    AllocProcedure lNode
    m_lLibraryMethods = m_lLibraryMethods + 1
    If m_lLibraryMethods > UBound(m_aLibraryMethods) Then
        ReDim Preserve m_aLibraryMethods(1 To 2 * m_lLibraryMethods) As Long
    End If
    m_aLibraryMethods(m_lLibraryMethods) = lNode
End Sub

'--- the nodes of those that are used, 0 after the last one
Public Function GetUsedMethod(ByVal lIndex As Long) As Long
    If lIndex <= m_lLibraryMethods Then
        GetUsedMethod = m_aLibraryMethods(lIndex)
    End If
End Function

'--- a place for its code, the node keeps the number
Public Function AllocProcedure(ByVal lNode As Long) As Long
    If g_uOutput.ProcedureCount = UBound(g_uOutput.Procedures) Then
        ReDim Preserve g_uOutput.Procedures(1 To 2 * g_uOutput.ProcedureCount) As UcsProcedure
    End If
    g_uOutput.ProcedureCount = g_uOutput.ProcedureCount + 1
    AllocProcedure = g_uOutput.ProcedureCount
    g_uTree.Nodes(lNode).Index = AllocProcedure
End Function

'--- the type of the program for one from a type library
Private Function pvResolveLibraryType(ByVal lNode As Long, ByVal lLibrary As Long, sName As String) As UcsDataTypeEnum
    Dim lType           As Long
    Dim uType           As UcsLibraryType

    pvResolveLibraryType = ucsTypNone
    lType = FindLibraryType(lLibrary, sName)
    If lType <> 0 Then
        GetLibraryType lType, uType
        If uType.IsObject Then
            pvResolveLibraryType = pvFindReplacement(uType.Name)
            If pvResolveLibraryType = ucsTypNone Then
                pvResolveLibraryType = GetExternalType(uType.Name)
            End If
        ElseIf uType.IsRecord Then
            pvResolveLibraryType = GetLibraryRecord(uType.Name)
        Else
            pvResolveLibraryType = uType.DataType
        End If
        If pvResolveLibraryType = ucsTypNone Then
            ReportError ucsErrNotSupported, lNode, Param:=uType.Name
        End If
    End If
End Function

'--- a type library can have another name for a control of an OCX. The program has its own class for it when it imports the file of
'--- the standard library in the place of that OCX
Private Function pvFindReplacement(sName As String) As UcsDataTypeEnum
    Dim lPos            As Long
    Dim sLibrary        As String
    Dim lFound          As Long
    Dim lSymbol         As Long

    pvFindReplacement = ucsTypNone
    lPos = InStr(sName, ".")
    If lPos = 0 Then
        Exit Function
    End If
    sLibrary = Left$(sName, lPos - 1)
    If FindTypeLibrary(sLibrary) <> 0 Then
        Exit Function
    End If
    lFound = InStr(1, STR_CONTROL_LIBRARIES, "|" & sLibrary & "=", vbTextCompare)
    If lFound <> 0 Then
        sLibrary = Mid$(STR_CONTROL_LIBRARIES, lFound + Len(sLibrary) + 2)
        sLibrary = Left$(sLibrary, InStr(sLibrary, "|") - 1)
    End If
    lSymbol = FindSymbol(InternName(sLibrary), 0)
    If lSymbol <> 0 Then
        If g_aSymbols(lSymbol).Kind = ucsSymUnit Then
            If g_aUnits(g_aSymbols(lSymbol).Index).IsLibrary Then
                lSymbol = FindTypeSymbol(InternName(Mid$(sName, lPos + 1)), Unit:=g_aSymbols(lSymbol).Index)
                If lSymbol <> 0 Then
                    pvFindReplacement = g_aSymbols(lSymbol).DataType
                End If
            End If
        End If
    End If
End Function

'--- constants and functions of type libraries become symbols when they are used for the first time
Private Function pvFindLibrarySymbol(ByVal lName As Long) As Long
    Dim vValue          As Variant
    Dim bAppObject      As Boolean

    If FindLibraryConstant(0, vbNullString, GetNameText(lName), vValue) Then
        pvFindLibrarySymbol = AddLibraryConstant(lName, vValue)
    Else
        pvFindLibrarySymbol = AddLibraryFunction(lName, 0, vbNullString)
    End If
    If pvFindLibrarySymbol = 0 And Not g_aUnits(g_lUnit).IsLibrary Then
        pvFindLibrarySymbol = pvAddAppObject(lName)
        bAppObject = True
    End If
    If pvFindLibrarySymbol <> 0 Then
        g_aSymbols(pvFindLibrarySymbol).Unit = 0
        g_aSymbols(pvFindLibrarySymbol).Owner = ucsTypNone
        If g_lProjects = 0 Or bAppObject Then
            '--- another project can have another library with the name
            LinkSymbol pvFindLibrarySymbol
        End If
    End If
End Function

'--- a class with Attribute VB_GlobalNameSpace = True: a variable As New for each project that imports its own
Public Sub AddGlobalClass(ByVal lSymbol As Long)
    Dim lProject        As Long
    Dim lUnit           As Long
    Dim eClass          As UcsDataTypeEnum

    lUnit = g_aSymbols(lSymbol).Unit
    eClass = g_eClass
    g_eClass = ucsTypNone
    For lProject = 0 To UBound(m_aViews, 1)
        If m_aViews(lProject, lUnit) = ucsVewTypes Then
            m_lGlobals = m_lGlobals + 1
            ReDim Preserve m_aGlobals(1 To m_lGlobals) As UcsGlobalType
            m_aGlobals(m_lGlobals).Symbol = lSymbol
            m_aGlobals(m_lGlobals).Project = lProject
            m_aGlobals(m_lGlobals).Variable = AddSymbol(ucsSymGlobal, InternName(Replace(Replace(STR_GLOBAL_OBJECT, "%1", lProject), "%2", lSymbol)), 0)
            With g_aSymbols(m_aGlobals(m_lGlobals).Variable)
                .Unit = 0
                .DataType = g_aSymbols(lSymbol).DataType
                .IsNew = True
                .Index = AddProgramVariable(GetNameText(g_aSymbols(lSymbol).NameId), .DataType)
            End With
            LinkSymbol m_aGlobals(m_lGlobals).Variable
        End If
    Next
    g_eClass = eClass
End Sub

Public Function HasGlobalClasses() As Boolean
    HasGlobalClasses = (m_lGlobals > 0)
End Function

'--- the variable with the object that has such a member, or 0. Unit is the first file of the only project to look in
Public Function FindGlobalObject(ByVal lName As Long, Optional ByVal Unit As Long) As Long
    Dim lIdx            As Long
    Dim lOther          As Long
    Dim lRank           As Long
    Dim lBest           As Long

    For lIdx = 1 To m_lGlobals
        lOther = g_aSymbols(m_aGlobals(lIdx).Symbol).Unit
        If m_aGlobals(lIdx).Project = g_aUnits(g_lUnit).Project And Not g_aUnits(g_lUnit).IsLibrary Then
            lRank = GetUnitRank(lOther)
            If Unit <> 0 Then
                If g_aUnits(lOther).Project <> g_aUnits(Unit).Project Then
                    lRank = 0
                End If
            End If
            If lRank > lBest Then
                If IsPublicMember(FindDeclared(lName, 0, g_aSymbols(m_aGlobals(lIdx).Symbol).DataType)) Then
                    FindGlobalObject = m_aGlobals(lIdx).Variable
                    lBest = lRank
                End If
            End If
        End If
    Next
End Function

'--- the types with global names that the current file sees, for a list of them. ucsTypNone after the last one
Public Function GetGlobalType(ByVal lIndex As Long) As UcsDataTypeEnum
    Dim lIdx            As Long

    GetGlobalType = ucsTypNone
    For lIdx = 1 To m_lGlobals
        If m_aGlobals(lIdx).Project = g_aUnits(g_lUnit).Project And Not g_aUnits(g_lUnit).IsLibrary Then
            lIndex = lIndex - 1
            If lIndex = 0 Then
                GetGlobalType = g_aSymbols(m_aGlobals(lIdx).Symbol).DataType
            End If
        End If
    Next
End Function

'--- a global variable As New of a class whose object is there without a variable, such as DBEngine
Private Function pvAddAppObject(ByVal lName As Long) As Long
    Dim lType           As Long
    Dim uType           As UcsLibraryType
    Dim lFull           As Long

    lType = FindAppObject(GetNameText(lName))
    If lType <> 0 Then
        GetLibraryType lType, uType
        lFull = InternName(uType.Name)
        If lFull <> lName Then
            '--- one variable for the class alone and with its library
            lFull = FindSymbol(lFull, 0)
        Else
            lFull = 0
        End If
        pvAddAppObject = AddSymbol(ucsSymGlobal, lName, 0)
        g_aSymbols(pvAddAppObject).DataType = GetExternalType(uType.Name)
        g_aSymbols(pvAddAppObject).IsNew = True
        If lFull <> 0 Then
            g_aSymbols(pvAddAppObject).Index = g_aSymbols(lFull).Index
        Else
            g_aSymbols(pvAddAppObject).Index = AddProgramVariable(uType.Name, g_aSymbols(pvAddAppObject).DataType)
        End If
    End If
End Function

'--- the number of a new variable outside of procedures
Public Function AddProgramVariable(sName As String, ByVal eType As UcsDataTypeEnum) As Long
    If g_uOutput.GlobalCount > UBound(g_uOutput.Globals) Then
        ReDim Preserve g_uOutput.Globals(0 To 2 * g_uOutput.GlobalCount - 1) As UcsVariable
    End If
    g_uOutput.Globals(g_uOutput.GlobalCount).Name = sName
    g_uOutput.Globals(g_uOutput.GlobalCount).File = g_lUnit
    g_uOutput.Globals(g_uOutput.GlobalCount).DataType = eType
    AddProgramVariable = g_uOutput.GlobalCount
    g_uOutput.GlobalCount = g_uOutput.GlobalCount + 1
End Function

'--- a constant with a value that is already known
Public Function AddLibraryConstant(ByVal lName As Long, vValue As Variant) As Long
    AddLibraryConstant = AddSymbol(ucsSymConstant, lName, 0)
    g_aSymbols(AddLibraryConstant).DataType = GetVariantType(VarType(vValue))
    g_aSymbols(AddLibraryConstant).State = ucsStaDone
    g_aSymbols(AddLibraryConstant).Value = vValue
End Function

'--- a function of a DLL that a module of a type library describes, 0 if there is none that can be used
Public Function AddLibraryFunction(ByVal lName As Long, ByVal lLibrary As Long, sModule As String) As Long
    Dim uMember         As UcsLibraryMember
    Dim lNode           As Long

    If FindModuleFunction(lLibrary, sModule, GetNameText(lName), uMember, Kind:=ucsMbrMethod Or ucsMbrGet) Then
        lNode = GetLibraryMethod(ucsTypNone, uMember)
        If lNode <> 0 Then
            AddLibraryFunction = AddSymbol(ucsSymProcedure, lName, 0)
            g_aSymbols(AddLibraryFunction).Node = lNode
            g_aSymbols(AddLibraryFunction).Index = g_uTree.Nodes(lNode).Index
            g_aSymbols(AddLibraryFunction).Owner = ucsTypNone
        End If
    End If
    If AddLibraryFunction <> 0 And uMember.Kind = ucsMbrGet Then
        If FindModuleFunction(lLibrary, sModule, GetNameText(lName), uMember, Kind:=ucsMbrLet) Then
            lNode = GetLibraryMethod(ucsTypNone, uMember)
            If lNode <> 0 Then
                g_aSymbols(AddLibraryFunction).LetNode = lNode
                g_aSymbols(AddLibraryFunction).LetIndex = g_uTree.Nodes(lNode).Index
            End If
        End If
    End If
End Function

'--- a UDT, a class or an enum
Public Sub LinkType(ByVal lSymbol As Long)
    pvGrowNames m_aTypeNames, g_aSymbols(lSymbol).NameId
    g_aSymbols(lSymbol).NextSame = m_aTypeNames(g_aSymbols(lSymbol).NameId)
    m_aTypeNames(g_aSymbols(lSymbol).NameId) = lSymbol
    If g_aSymbols(lSymbol).Kind = ucsSymType Then
        m_aTypeData(g_aSymbols(lSymbol).DataType).Symbol = lSymbol
        m_aTypeData(g_aSymbols(lSymbol).DataType).Node = g_aSymbols(lSymbol).Node
    End If
End Sub

Public Function FindTypeSymbol(ByVal lName As Long, Optional ByVal Unit As Long) As Long
    Dim lRank           As Long
    Dim lBest           As Long
    Dim lSymbol         As Long

    If lName > 0 And lName <= UBound(m_aTypeNames) Then
        lSymbol = m_aTypeNames(lName)
    End If
    Do While lSymbol <> 0
        lRank = 0
        If Unit <> 0 Then
            If g_aSymbols(lSymbol).Unit = Unit And (g_aSymbols(lSymbol).IsPublic Or Unit = g_lUnit) Then
                lRank = 2
            ElseIf g_aUnits(Unit).IsProject And g_aSymbols(lSymbol).IsPublic Then
                lRank = Abs(g_aUnits(g_aSymbols(lSymbol).Unit).Project = g_aUnits(Unit).Project)
            End If
        ElseIf g_eClass <> ucsTypNone And g_aSymbols(lSymbol).Owner = g_eClass Then
            '--- also in another part of the class
            lRank = LNG_RANK * ucsVewAll + 3
        ElseIf g_aSymbols(lSymbol).Unit = g_lUnit Then
            lRank = LNG_RANK * ucsVewAll + IIf(g_aSymbols(lSymbol).Owner = ucsTypNone, 2, 1)
        ElseIf g_aSymbols(lSymbol).IsPublic Then
            lRank = GetUnitRank(g_aSymbols(lSymbol).Unit)
        End If
        If lRank > lBest Then
            FindTypeSymbol = lSymbol
            lBest = lRank
        End If
        lSymbol = g_aSymbols(lSymbol).NextSame
    Loop
End Function

'--- the type a TypeName node stands for, ucsTypNone after an error
Public Function ResolveType(ByVal lNode As Long) As UcsDataTypeEnum
    Dim lPath           As Long
    Dim vLength         As Variant
    Dim lPrefix         As Long
    Dim lUnit           As Long
    Dim lSymbol         As Long
    Dim lLibrary        As Long
    Dim lErrors         As Long

    lErrors = g_uDiags.Count
    ResolveType = g_uTree.Nodes(lNode).DataType
    lPath = g_uTree.Nodes(lNode).FirstChild
    If ResolveType <> ucsTypNone Or g_uTree.Nodes(lNode).Symbol < 0 Then
        Exit Function
    End If
    g_uTree.Nodes(lNode).Symbol = -1
    If g_uTree.Nodes(lNode).NameId = 0 Then
        If EvaluateNode(lPath, ucsTypLong, vLength) Then
            If vLength < 1 Or vLength > 65535 Then
                ReportError ucsErrConstantFailed, lPath, Param:=GetErrorText(ucsErrOverflow)
            Else
                ResolveType = GetFixedType(vLength)
            End If
        End If
    Else
        If g_uTree.Nodes(lPath).Kind = ucsNodMember Then
            lPrefix = g_uTree.Nodes(g_uTree.Nodes(lPath).FirstChild).NameId
            lSymbol = FindSymbol(lPrefix, 0)
            If FindUnit(lPrefix) <> 0 Then
                '--- a control can have the name of its library
                lSymbol = FindUnit(lPrefix)
            End If
            If lSymbol <> 0 Then
                If g_aSymbols(lSymbol).Kind = ucsSymUnit Then
                    lUnit = g_aSymbols(lSymbol).Index
                    NoteName g_uTree.Nodes(lPath).FirstChild, lSymbol
                End If
            End If
        End If
        lSymbol = 0
        If lPrefix = 0 Or lUnit <> 0 Then
            lSymbol = FindTypeSymbol(g_uTree.Nodes(lNode).NameId, Unit:=lUnit)
        End If
        If lSymbol = 0 And LCase$(GetNodeName(lNode)) = "app" Then
            lSymbol = FindTypeSymbol(InternName(STR_APP_OBJECT))
        End If
        If lSymbol <> 0 Then
            NoteName lPath, lSymbol
            ResolveType = g_aSymbols(lSymbol).DataType
            If IsObjectAlias(ResolveType) Then
                ResolveType = ucsTypObj
            ElseIf FindClassAlias(ResolveType) <> 0 Then
                ResolveType = FindClassAlias(ResolveType)
                If LCase$(GetNodeName(lNode)) <> "i" & LCase$(FormatTypeName(g_uOutput.Types, ResolveType)) Then
                    g_uTree.Nodes(lNode).Flags = g_uTree.Nodes(lNode).Flags Or ucsFlgWithEvents
                End If
            End If
        ElseIf lUnit = 0 Or FindTypeLibrary(GetNameText(lPrefix)) <> 0 Then
            If lPrefix <> 0 Then
                lLibrary = FindTypeLibrary(GetNameText(lPrefix))
            End If
            If LCase$(GetNodeName(lNode)) = "iunknown" And lLibrary = 0 Then
                ResolveType = GetExternalType(STR_IUNKNOWN)
            ElseIf LCase$(GetNodeName(lNode)) = "idispatch" And lLibrary = 0 Then
                ResolveType = ucsTypObj
            ElseIf lPrefix = 0 Or lLibrary <> 0 Then
                ResolveType = pvResolveLibraryType(lNode, lLibrary, GetNodeName(lNode))
            End If
        End If
        If ResolveType = ucsTypNone And lPrefix <> 0 Then
            If InStr(STR_RUNTIME_LIBRARIES, " " & LCase$(GetNameText(lPrefix)) & " ") <> 0 Then
                '--- the rest is in a library that is imported
                lSymbol = FindTypeSymbol(g_uTree.Nodes(lNode).NameId)
                If lSymbol <> 0 Then
                    If g_aUnits(g_aSymbols(lSymbol).Unit).IsLibrary Then
                        NoteName lPath, lSymbol
                        ResolveType = g_aSymbols(lSymbol).DataType
                    End If
                End If
            End If
        End If
        If ResolveType = ucsTypNone And (lPrefix = 0 Or InStr(STR_RUNTIME_LIBRARIES, " " & LCase$(GetNameText(lPrefix)) & " ") <> 0) Then
            Select Case LCase$(GetNodeName(lNode))
            Case "collection"
                ResolveType = GetExternalType("Collection")
            Case "longlong"
                ResolveType = ucsTypPtr
            Case Else
                If InStr(STR_RUNTIME_ENUMS, " " & LCase$(GetNodeName(lNode)) & " ") <> 0 Then
                    ResolveType = ucsTypLong
                End If
            End Select
        End If
        If ResolveType = ucsTypNone And g_uDiags.Count = lErrors Then
            ReportError ucsErrUnknownType, lNode, Param:=GetNodeName(lNode)
        End If
    End If
    g_uTree.Nodes(lNode).DataType = ResolveType
End Function

'--- the type of a variable, a parameter, a field or a function. To be called once for each node
Public Function ResolveDeclared(ByVal lNode As Long) As UcsDataTypeEnum
    Dim aBounds()       As Long
    Dim lDims           As Long

    ResolveDeclared = g_uTree.Nodes(lNode).DataType
    If g_uTree.Nodes(lNode).TypeNode <> 0 Then
        ResolveDeclared = ResolveType(g_uTree.Nodes(lNode).TypeNode)
        If ((g_uTree.Nodes(g_uTree.Nodes(lNode).TypeNode).Flags And Not g_uTree.Nodes(lNode).Flags) And ucsFlgWithEvents) <> 0 Then
            ResolveDeclared = pvGetExtenderType(ResolveDeclared)
        End If
    End If
    If ResolveDeclared <> ucsTypNone And (g_uTree.Nodes(lNode).Flags And ucsFlgArray) <> 0 Then
        ReDim aBounds(0 To 1) As Long
        If Not pvEvaluateBounds(g_uTree.Nodes(lNode).Bounds, aBounds, lDims) Then
            ResolveDeclared = ucsTypNone
        Else
            ResolveDeclared = GetArrayType(ResolveDeclared, aBounds, lDims)
        End If
    End If
    If ResolveDeclared = ucsTypNone Then
        g_bFailed = True
    End If
    g_uTree.Nodes(lNode).DataType = ResolveDeclared
End Function

Private Function pvEvaluateBounds(ByVal lNode As Long, aBounds() As Long, lDims As Long) As Boolean
    Dim lLimit          As Long
    Dim lLast           As Long
    Dim vValue          As Variant

    pvEvaluateBounds = True
    lLimit = g_uTree.Nodes(lNode).FirstChild
    Do While lLimit <> 0
        ReDim Preserve aBounds(0 To 2 * lDims + 1) As Long
        lLast = g_uTree.Nodes(lLimit).LastChild
        aBounds(2 * lDims) = g_aUnits(g_lUnit).BaseIndex
        If lLast <> g_uTree.Nodes(lLimit).FirstChild Then
            If EvaluateNode(g_uTree.Nodes(lLimit).FirstChild, ucsTypLong, vValue) Then
                aBounds(2 * lDims) = vValue
            Else
                pvEvaluateBounds = False
            End If
        End If
        If lLast = 0 Then
            pvEvaluateBounds = False
        ElseIf EvaluateNode(lLast, ucsTypLong, vValue) Then
            aBounds(2 * lDims + 1) = vValue
            If aBounds(2 * lDims + 1) < aBounds(2 * lDims) Then
                ReportError ucsErrConstantFailed, lLast, Param:=GetErrorText(ucsErrSubscript)
                pvEvaluateBounds = False
            End If
        Else
            pvEvaluateBounds = False
        End If
        lDims = lDims + 1
        lLimit = g_uTree.Nodes(lLimit).NextNode
    Loop
End Function

Public Function AddField(ByVal eType As UcsDataTypeEnum, ByVal lName As Long, sName As String, ByVal eField As UcsDataTypeEnum, ByVal bPublic As Boolean, ByVal bNew As Boolean) As Long
    With g_uOutput.Types(eType)
        If .FieldCount = UBound(.Fields) Then
            ReDim Preserve .Fields(1 To 2 * .FieldCount) As UcsFieldType
        End If
        .FieldCount = .FieldCount + 1
        .Fields(.FieldCount).Name = sName
        .Fields(.FieldCount).NameId = lName
        .Fields(.FieldCount).DataType = eField
        .Fields(.FieldCount).IsPublic = bPublic
        .Fields(.FieldCount).IsNew = bNew
        AddField = .FieldCount
    End With
End Function

Public Function AddMethod(ByVal eType As UcsDataTypeEnum, sName As String, ByVal eKind As UcsMemberEnum, ByVal lProcedure As Long, ByVal bPublic As Boolean) As Long
    With g_uOutput.Types(eType)
        If .MethodCount = UBound(.Methods) Then
            ReDim Preserve .Methods(1 To 2 * .MethodCount) As UcsMethodType
        End If
        .MethodCount = .MethodCount + 1
        .Methods(.MethodCount).Name = sName
        .Methods(.MethodCount).Kind = eKind
        .Methods(.MethodCount).Procedure = lProcedure
        .Methods(.MethodCount).IsPublic = bPublic
        AddMethod = .MethodCount
    End With
End Function

'--- False if the class has it already
Public Function AddInterface(ByVal eType As UcsDataTypeEnum, ByVal eInterface As UcsDataTypeEnum) As Boolean
    Dim lIdx            As Long

    With g_uOutput.Types(eType)
        For lIdx = 1 To .InterfaceCount
            If .Interfaces(lIdx) = eInterface Then
                Exit Function
            End If
        Next
        .InterfaceCount = .InterfaceCount + 1
        ReDim Preserve .Interfaces(1 To .InterfaceCount) As Long
        .Interfaces(.InterfaceCount) = eInterface
    End With
    m_aTypeData(eInterface).IsInterface = True
    AddInterface = True
End Function

'--- describes the methods of an interface from a type library for the runtime. False if a class cannot implement it
Public Function PrepareInterface(ByVal eType As UcsDataTypeEnum) As Boolean
    Dim lType           As Long
    Dim lIndex          As Long
    Dim uMember         As UcsLibraryMember

    lType = FindTypeByName(g_uOutput.Types(eType).Name)
    If lType = 0 Then
        Exit Function
    End If
    With g_uOutput.Types(eType)
        .MethodCount = 0
        lIndex = 1
        Do While GetInterfaceMethod(lType, lIndex, uMember, .FirstMethod)
            .MethodCount = lIndex
            ReDim Preserve .Methods(1 To lIndex) As UcsMethodType
            If LenB(uMember.Name) <> 0 Then
                .Methods(lIndex).Name = uMember.Name
                .Methods(lIndex).Kind = uMember.Kind
                .Methods(lIndex).Target = uMember.Id
                .Methods(lIndex).HasStatus = uMember.HasStatus
                .Methods(lIndex).ParamNames = Join(uMember.ParamNames, ",")
            End If
            lIndex = lIndex + 1
        Loop
        If .MethodCount > LNG_MAX_METHODS Then
            .FirstMethod = 0
        End If
        PrepareInterface = (.FirstMethod <> 0)
    End With
End Function

'--- what the callee removes from the stack for one of its methods on x86: the object, the arguments and the address for
'--- the result
Public Sub SetInterfaceArgSize(ByVal eType As UcsDataTypeEnum, ByVal lIndex As Long, uMember As UcsLibraryMember)
    Dim lSize           As Long
    Dim lIdx            As Long

    lSize = LNG_ADDRESS32
    For lIdx = 0 To UBound(uMember.Params) - 1
        lSize = lSize + GetArgumentSize(GetLibraryParamType(uMember.Params(lIdx)), (uMember.Params(lIdx).Flags And (ucsFlgByVal Or ucsFlgBuffer)) = 0)
    Next
    If uMember.HasResult Then
        lSize = lSize + LNG_ADDRESS32
    End If
    g_uOutput.Types(eType).Methods(lIndex).ArgSize = lSize
End Sub

'--- True for a class that others implement
Public Function IsInterface(ByVal eType As UcsDataTypeEnum) As Boolean
    If GetKind(eType) = ucsKndClass Then
        IsInterface = m_aTypeData(eType).IsInterface
    End If
End Function

'--- the name that CreateObject has for a public class of another project, empty for the classes of the program
Public Function GetProgId(ByVal eType As UcsDataTypeEnum) As String
    Dim lUnit           As Long
    Dim lIdx            As Long

    If m_aTypeData(eType).Symbol = 0 Then
        Exit Function
    End If
    With g_aSymbols(m_aTypeData(eType).Symbol)
        lUnit = .Unit
        If lUnit > 0 And .Owner = ucsTypNone And .IsPublic Then
            If g_aUnits(lUnit).IsLibrary Then
                '--- Controls.Add of the standard library knows the names that the OCX has for them
                If InStr(1, STR_CONTROL_FILES, " " & GetNameText(g_aUnits(lUnit).NameId) & " ", vbTextCompare) <> 0 Then
                    GetProgId = GetNameText(g_aUnits(lUnit).NameId) & "." & GetNameText(.NameId)
                End If
            ElseIf g_aUnits(lUnit).Project <> 0 Then
                For lIdx = 1 To g_lUnits
                    If g_aUnits(lIdx).IsProject And g_aUnits(lIdx).Project = g_aUnits(lUnit).Project Then
                        GetProgId = GetNameText(g_aUnits(lIdx).NameId) & "." & GetNameText(.NameId)
                    End If
                Next
            End If
        End If
    End With
End Function

'--- 1 for the classes of the program, more for those of the projects that it imports, 0 for the ones of the library
Public Function GetTypeProject(ByVal eType As UcsDataTypeEnum) As Long
    Dim lUnit           As Long

    If m_aTypeData(eType).Symbol <> 0 Then
        lUnit = g_aSymbols(m_aTypeData(eType).Symbol).Unit
        If lUnit > 0 Then
            If Not g_aUnits(lUnit).IsLibrary Then
                GetTypeProject = g_aUnits(lUnit).Project + 1
            End If
        End If
    End If
End Function

'--- an object of this library type can be a part of an object of the program, see ActiveXDesigner. Its interface leads to the
'--- object of the program only when it is asked for IDispatch
Public Sub SetPartType(ByVal eType As UcsDataTypeEnum)
    If eType >= LNG_TYPE_FIRST Then
        m_aTypeData(eType).IsPart = True
    End If
End Sub

Public Function IsPartType(ByVal eType As UcsDataTypeEnum) As Boolean
    If eType >= LNG_TYPE_FIRST Then
        IsPartType = m_aTypeData(eType).IsPart
    End If
End Function

'--- Attribute VB_Base has the name of the field with the object that adds its members to those of the class. A second one
'--- is for an object from a type library
Public Sub SetBaseName(ByVal eType As UcsDataTypeEnum, ByVal lName As Long)
    If m_aTypeData(eType).BaseName = 0 Then
        m_aTypeData(eType).BaseName = lName
    Else
        m_aTypeData(eType).ObjectName = lName
    End If
End Sub

'--- the interface of COM that a class stands for, from its Attribute VB_InterfaceId
Public Sub SetClassId(ByVal eType As UcsDataTypeEnum, sId As String)
    g_uOutput.Types(eType).ClassId = UCase$(sId)
End Sub

'--- a class can have more members than those that are declared, they are searched when the program runs
Public Sub SetOpenClass(ByVal eType As UcsDataTypeEnum, ByVal bValue As Boolean)
    m_aTypeData(eType).IsOpen = bValue
End Sub

Public Function IsOpenClass(ByVal eType As UcsDataTypeEnum) As Boolean
    IsOpenClass = m_aTypeData(eType).IsOpen
End Function

Public Function FindClassById(sId As String) As UcsDataTypeEnum
    Dim eType           As UcsDataTypeEnum

    FindClassById = ucsTypNone
    For eType = LNG_TYPE_FIRST To LNG_TYPE_FIRST + g_uOutput.TypeCount - 1
        If g_uOutput.Types(eType).Kind = ucsKndClass Then
            If LenB(sId) <> 0 Then
                If g_uOutput.Types(eType).ClassId = UCase$(sId) Then
                    FindClassById = eType
                    Exit For
                End If
            End If
        End If
    Next
End Function

'--- the symbol of this field, 0 if there is none. Before the types of fields are known there is none too
Public Function FindBaseField(ByVal eType As UcsDataTypeEnum) As Long
    FindBaseField = pvFindBase(eType, ucsKndClass)
End Function

'--- the same for the one with an object from a type library
Public Function FindObjectField(ByVal eType As UcsDataTypeEnum) As Long
    FindObjectField = pvFindBase(eType, ucsKndExternal)
End Function

Private Function pvFindBase(ByVal eType As UcsDataTypeEnum, ByVal eKind As UcsTypeKindEnum) As Long
    Dim lIdx            As Long
    Dim lName           As Long
    Dim lSymbol         As Long

    If GetKind(eType) <> ucsKndClass Then
        Exit Function
    End If
    For lIdx = 0 To 1
        lName = IIf(lIdx = 0, m_aTypeData(eType).BaseName, m_aTypeData(eType).ObjectName)
        If lName = 0 Then
            Exit For
        End If
        lSymbol = FindDeclared(lName, 0, eType)
        If lSymbol <> 0 Then
            If g_aSymbols(lSymbol).Kind = ucsSymField And (GetKind(g_aSymbols(lSymbol).DataType) = eKind Or (eKind = ucsKndExternal And g_aSymbols(lSymbol).DataType = ucsTypObj)) And g_aSymbols(lSymbol).DataType <> eType Then
                pvFindBase = lSymbol
                Exit For
            End If
        End If
    Next
End Function

'--- the object from a type library of a class has the member. Names of the class and of its base come before it, those
'--- that this base takes from others come after it
Public Function HasObjectMember(ByVal eType As UcsDataTypeEnum, ByVal lName As Long) As Boolean
    Dim lField          As Long
    Dim lBase           As Long
    Dim uMember         As UcsLibraryMember

    lField = FindObjectField(eType)
    If lField = 0 Then
        Exit Function
    ElseIf g_aSymbols(lField).DataType = ucsTypObj Then
        '--- known only at run time
        Exit Function
    ElseIf IsPublicMember(FindDeclared(lName, 0, eType)) Then
        Exit Function
    End If
    lBase = FindBaseField(eType)
    If lBase <> 0 Then
        If IsBaseMember(FindDeclared(lName, 0, g_aSymbols(lBase).DataType), eType) Then
            Exit Function
        End If
    End If
    HasObjectMember = FindLibraryMember(FindTypeByName(g_uOutput.Types(g_aSymbols(lField).DataType).Name), GetNameText(lName), ucsMbrMethod Or ucsMbrGet Or ucsMbrLet Or ucsMbrSet, uMember)
End Function

'--- a public member with the name in the object of this field, or in the one of its own. 0 if there is none
Public Function FindBaseMember(ByVal eType As UcsDataTypeEnum, ByVal lName As Long) As Long
    Dim eOuter          As UcsDataTypeEnum
    Dim lSymbol         As Long
    Dim lIdx            As Long

    eOuter = eType
    Do While lIdx < LNG_MAX_BASES And FindBaseMember = 0
        lSymbol = FindBaseField(eType)
        If lSymbol = 0 Then
            Exit Do
        End If
        eType = g_aSymbols(lSymbol).DataType
        lSymbol = FindDeclared(lName, 0, eType)
        If IsBaseMember(lSymbol, eOuter) Then
            FindBaseMember = lSymbol
        End If
        lIdx = lIdx + 1
    Loop
End Function

'--- eOuter is the class that has the object with this member. Friend members are seen only by eOuter itself and by the
'--- file that declares them
Public Function IsBaseMember(ByVal lSymbol As Long, ByVal eOuter As UcsDataTypeEnum) As Boolean
    IsBaseMember = IsPublicMember(lSymbol)
    If IsBaseMember And eOuter <> g_eClass Then
        If g_aSymbols(lSymbol).Unit <> g_lUnit Then
            IsBaseMember = Not (pvIsFriend(g_aSymbols(lSymbol).Node) Or pvIsFriend(g_aSymbols(lSymbol).LetNode) Or pvIsFriend(g_aSymbols(lSymbol).SetNode))
        End If
    End If
End Function

Private Function pvIsFriend(ByVal lNode As Long) As Boolean
    If lNode <> 0 Then
        pvIsFriend = (g_uTree.Nodes(lNode).Flags And ucsFlgFriend) <> 0
    End If
End Function

Public Function IsPublicMember(ByVal lSymbol As Long) As Boolean
    If lSymbol <> 0 Then
        IsPublicMember = g_aSymbols(lSymbol).IsPublic And Not g_aSymbols(lSymbol).IsEvent And (g_aSymbols(lSymbol).Kind = ucsSymField Or g_aSymbols(lSymbol).Kind = ucsSymProcedure)
    End If
End Function

'--- True if a value of the first class has one of the second in this field
Public Function HasBaseType(ByVal eType As UcsDataTypeEnum, ByVal eBase As UcsDataTypeEnum) As Boolean
    Dim lSymbol         As Long
    Dim lIdx            As Long

    Do While lIdx < LNG_MAX_BASES And Not HasBaseType
        lSymbol = FindBaseField(eType)
        If lSymbol = 0 Then
            Exit Do
        End If
        eType = g_aSymbols(lSymbol).DataType
        HasBaseType = (eType = eBase)
        lIdx = lIdx + 1
    Loop
End Function

'--- True if Attribute VB_Base is "Object". Variables of this class are for all objects, with members found at run time
Public Function IsObjectAlias(ByVal eType As UcsDataTypeEnum) As Boolean
    If GetKind(eType) = ucsKndClass Then
        If m_aTypeData(eType).BaseName <> 0 Then
            IsObjectAlias = (LCase$(GetNameText(m_aTypeData(eType).BaseName)) = "object")
        End If
    End If
End Function

'--- a class of the standard library
Public Function IsLibraryClass(ByVal eType As UcsDataTypeEnum, sName As String) As Boolean
    If GetKind(eType) = ucsKndClass Then
        If g_aUnits(g_aSymbols(m_aTypeData(eType).Symbol).Unit).IsLibrary Then
            IsLibraryClass = (GetNameText(g_aSymbols(m_aTypeData(eType).Symbol).NameId) = sName)
        End If
    End If
End Function

'--- the class of the same file that Attribute VB_Base names, for a class that is only another name for it. 0 for others
Public Function FindClassAlias(ByVal eType As UcsDataTypeEnum) As UcsDataTypeEnum
    Dim lSymbol         As Long

    If GetKind(eType) = ucsKndClass Then
        If m_aTypeData(eType).BaseName <> 0 Then
            If FindDeclared(m_aTypeData(eType).BaseName, 0, eType) = 0 Then
                lSymbol = FindTypeSymbol(m_aTypeData(eType).BaseName, Unit:=g_aSymbols(m_aTypeData(eType).Symbol).Unit)
                If lSymbol <> 0 Then
                    FindClassAlias = g_aSymbols(lSymbol).DataType
                End If
            End If
        End If
    End If
End Function

'--- a class that is only another name for one gives a variable the whole object, of which it knows some members by itself. The
'--- other class is in ElementType
Private Function pvGetExtenderType(ByVal eType As UcsDataTypeEnum) As UcsDataTypeEnum
    pvGetExtenderType = GetExternalType(STR_EXTENDER)
    g_uOutput.Types(pvGetExtenderType).ElementType = eType
End Function

'--- 0 for any other type
Public Function FindExtenderClass(ByVal eType As UcsDataTypeEnum) As UcsDataTypeEnum
    If GetKind(eType) = ucsKndExternal Then
        If g_uOutput.Types(eType).Name = STR_EXTENDER Then
            FindExtenderClass = g_uOutput.Types(eType).ElementType
        End If
    End If
End Function

'--- the nodes of the events of a class and of the objects that VB_Base names. One name is there only once
Public Function GetClassEvents(ByVal eType As UcsDataTypeEnum) As Collection
    Dim lIdx            As Long
    Dim sNames          As String
    Dim cMembers        As Collection
    Dim vElem           As Variant
    Dim lNode           As Long
    Dim lSymbol         As Long

    Set GetClassEvents = New Collection
    sNames = " "
    For lIdx = 0 To LNG_MAX_BASES
        Set cMembers = GetClassMembers(eType)
        For Each vElem In cMembers
            lNode = vElem
            If g_uTree.Nodes(lNode).Kind = ucsNodEvent And g_uTree.Nodes(lNode).Symbol <> 0 Then
                If InStr(sNames, " " & g_uTree.Nodes(lNode).NameId & " ") = 0 Then
                    sNames = sNames & g_uTree.Nodes(lNode).NameId & " "
                    GetClassEvents.Add lNode
                End If
            End If
        Next
        lSymbol = FindBaseField(eType)
        If lSymbol = 0 Then
            Exit For
        End If
        eType = g_aSymbols(lSymbol).DataType
    Next
End Function

'--- the declaration of a UDT or a class
Public Function GetTypeNode(ByVal eType As UcsDataTypeEnum) As Long
    GetTypeNode = m_aTypeData(eType).Node
End Function

'--- the nodes in all parts of a class
Public Function GetClassMembers(ByVal eType As UcsDataTypeEnum) As Collection
    Dim lPart           As Long
    Dim lNode           As Long

    Set GetClassMembers = New Collection
    lPart = m_aTypeData(eType).Node
    Do While lPart <> 0
        lNode = g_uTree.Nodes(lPart).FirstChild
        Do While lNode <> 0
            GetClassMembers.Add lNode
            lNode = g_uTree.Nodes(lNode).NextNode
        Loop
        lPart = g_uTree.Nodes(lPart).Index
    Loop
End Function

Public Function FindTypeField(ByVal eType As UcsDataTypeEnum, ByVal lName As Long) As Long
    Dim lIdx            As Long

    With g_uOutput.Types(eType)
        For lIdx = 1 To .FieldCount
            If .Fields(lIdx).NameId = lName Then
                FindTypeField = lIdx
                Exit For
            End If
        Next
    End With
End Function

'--- finds the types of the fields of a UDT and their places, first those of the UDTs it contains
Public Sub CompleteRecord(ByVal eType As UcsDataTypeEnum)
    Dim lUnit           As Long
    Dim eClass          As UcsDataTypeEnum
    Dim lField          As Long
    Dim eField          As UcsDataTypeEnum
    Dim eInner          As UcsDataTypeEnum

    If GetKind(eType) <> ucsKndRecord Then
        Exit Sub
    ElseIf m_aTypeData(eType).State = ucsStaBusy Then
        ReportError ucsErrRecursiveType, m_aTypeData(eType).Node, Param:=g_uOutput.Types(eType).Name
        Exit Sub
    ElseIf m_aTypeData(eType).State = ucsStaDone Then
        Exit Sub
    End If
    m_aTypeData(eType).State = ucsStaBusy
    lUnit = g_lUnit
    eClass = g_eClass
    g_lUnit = g_aSymbols(m_aTypeData(eType).Symbol).Unit
    g_eClass = g_aSymbols(m_aTypeData(eType).Symbol).Owner
    lField = g_uTree.Nodes(m_aTypeData(eType).Node).FirstChild
    Do While lField <> 0
        If FindTypeField(eType, g_uTree.Nodes(lField).NameId) <> 0 Then
            ReportError ucsErrAlreadyDeclared, lField, Param:=GetNodeName(lField)
        Else
            eField = ResolveDeclared(lField)
            eInner = eField
            If GetKind(eInner) = ucsKndArray Then
                If g_uOutput.Types(eInner).DimCount > 0 Then
                    eInner = GetElement(eInner)
                End If
            End If
            CompleteRecord eInner
            AddField eType, g_uTree.Nodes(lField).NameId, GetNodeName(lField), eField, True, (g_uTree.Nodes(lField).Flags And ucsFlgNew) <> 0
        End If
        lField = g_uTree.Nodes(lField).NextNode
    Loop
    CalcLayout g_uOutput.Types, eType
    m_aTypeData(eType).State = ucsStaDone
    g_lUnit = lUnit
    g_eClass = eClass
End Sub

'--- for a UDT of the compiler, which has no declaration
Public Sub FinishRecord(ByVal eType As UcsDataTypeEnum)
    CalcLayout g_uOutput.Types, eType
    m_aTypeData(eType).State = ucsStaDone
End Sub

Public Sub CompleteTypes()
    Dim lIdx            As Long

    '--- the number of types grows with the arrays that are found
    lIdx = LNG_TYPE_FIRST
    Do While lIdx < LNG_TYPE_FIRST + g_uOutput.TypeCount
        CompleteRecord lIdx
        lIdx = lIdx + 1
    Loop
End Sub

'--- the default member has the attribute VB_UserMemId = 0, Value of a method symbol keeps the number
Public Function FindDefaultMember(ByVal eType As UcsDataTypeEnum) As Long
    Dim lPart           As Long
    Dim lNode           As Long
    Dim lSymbol         As Long

    If eType >= LNG_TYPE_FIRST Then
        lPart = m_aTypeData(eType).Node
    End If
    Do While lPart <> 0
        lNode = g_uTree.Nodes(lPart).FirstChild
        Do While lNode <> 0
            lSymbol = 0
            Select Case g_uTree.Nodes(lNode).Kind
            Case ucsNodProcedure, ucsNodDeclare, ucsNodVariable
                lSymbol = g_uTree.Nodes(lNode).Symbol
            End Select
            If lSymbol > 0 Then
                If g_aSymbols(lSymbol).Owner = eType And (g_aSymbols(lSymbol).Kind = ucsSymProcedure Or g_aSymbols(lSymbol).Kind = ucsSymField) Then
                    If Not IsEmpty(g_aSymbols(lSymbol).Value) Then
                        If g_aSymbols(lSymbol).Value = 0 Then
                            FindDefaultMember = lSymbol
                            Exit Function
                        End If
                    End If
                End If
            End If
            lNode = g_uTree.Nodes(lNode).NextNode
        Loop
        lPart = g_uTree.Nodes(lPart).Index
    Loop
End Function
