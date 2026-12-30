Attribute VB_Name = "mdRepl"
'=========================================================================
'
' VeryBasic
'
' veb repl: a program that waits in an empty Main, while declarations go
' to its source with live editing and statements run in its call
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

'--- program
Private Const STR_FILE                  As String = "repl.veb"
Private Const STR_START_TEXT            As String = "Sub Main()" & vbCrLf & "End Sub" & vbCrLf
Private Const LNG_START_LINES           As Long = 2
'--- console
Private Const STR_BANNER                As String = "VeryBasic, help shows what can be entered" & vbCrLf
Private Const STR_HELP                  As String = "? <expression>  Prints a value" & vbCrLf & _
                                                    "<statement>     Runs it, such as x = 5 or Beep. For, If and other blocks can" & vbCrLf & _
                                                    "                have many lines" & vbCrLf & _
                                                    "<declaration>   Dim, Const, Sub, Function, Property, Type, Enum, Class, Declare" & vbCrLf & _
                                                    "                and Import. One with the same name replaces the old one" & vbCrLf & _
                                                    "list            Shows all declarations" & vbCrLf & _
                                                    "cancel          Drops a block that is not finished" & vbCrLf & _
                                                    "exit            Ends the program" & vbCrLf
Private Const STR_PROMPT                As String = "> "
Private Const STR_PROMPT_MORE           As String = "... "

Private m_oSession                  As cDebugSession
Private m_uModule                   As UcsModuleType

'--- Key is the name in lower case, for a Property also with Get, Let or Set
Private Type UcsDeclarationType
    Key                 As String
    Name                As String
    Text                As String
End Type

Private Type UcsModuleType
    Items()             As UcsDeclarationType
    Count               As Long
End Type

'=========================================================================
' Functions
'=========================================================================

'--- Source is a file whose declarations can be used from the start
Public Function RunRepl(Optional Source As String) As Long
    Dim bEcho           As Boolean
    Dim sLine           As String
    Dim sText           As String

    g_sProgramFile = GetFullPath(STR_FILE)
    ReDim m_uModule.Items(1 To 16) As UcsDeclarationType
    m_uModule.Count = 0
    If LenB(Source) <> 0 Then
        pvAddDeclaration m_uModule, "import", vbNullString, "Import """ & Source & """"
        If Not pvCheckModule(m_uModule, 1) Then
            RunRepl = 1
            Exit Function
        End If
    End If
    Set m_oSession = New cDebugSession
    m_oSession.EchoPrinted = True
    If Not m_oSession.StartSession(STR_FILE, pvJoinModule(m_uModule), Inline:=True) Then
        WriteErrorOutput "Cannot start the program" & vbCrLf
        Set m_oSession = Nothing
        RunRepl = 1
        Exit Function
    End If
    bEcho = IsInputRedirected()
    WriteOutput STR_BANNER
    Do While m_oSession.State = ucsSesStopped
        WriteOutput IIf(LenB(sText) = 0, STR_PROMPT, STR_PROMPT_MORE)
        If Not ReadInputLine(sLine) Then
            Exit Do
        End If
        If bEcho Then
            WriteOutput sLine & vbCrLf
        End If
        If LCase$(Trim$(sLine)) = "cancel" Then
            sText = vbNullString
        ElseIf LenB(sText) = 0 And LCase$(Trim$(sLine)) = "exit" Then
            Exit Do
        Else
            sText = sText & sLine & vbCrLf
            If Right$(RTrim$(Replace(sLine, vbTab, " ")), 2) <> " _" And CountOpenBlocks(sText) = 0 Then
                pvEnterText sText
                sText = vbNullString
            End If
        End If
    Loop
    If m_oSession.State = ucsSesLost Then
        WriteErrorOutput "The program has stopped unexpectedly" & vbCrLf
    End If
    RunRepl = m_oSession.ExitCode
    m_oSession.EndSession
    Set m_oSession = Nothing
End Function

Private Sub pvEnterText(sText As String)
    Dim sCommand        As String
    Dim sResult         As String

    sCommand = Trim$(Replace(Replace(sText, vbCrLf, " "), vbTab, " "))
    If Left$(sCommand, 1) = "?" Then
        pvEvaluate Mid$(sCommand, 2), IsStatement:=False
    ElseIf LCase$(sCommand) = "help" Then
        WriteOutput STR_HELP
    ElseIf LCase$(sCommand) = "list" Then
        pvListDeclarations
    Else
        sResult = sText
        Do While LenB(sResult) <> 0 And m_oSession.State = ucsSesStopped
            If Not pvEnterStatement(sResult) Then
                Exit Do
            End If
        Loop
    End If
End Sub

Private Sub pvListDeclarations()
    Dim lIdx            As Long

    For lIdx = 1 To m_uModule.Count
        WriteOutput m_uModule.Items(lIdx).Text & vbCrLf
    Next
End Sub

Private Function pvEvaluate(sText As String, ByVal IsStatement As Boolean) As Boolean
    Dim sResult         As String

    pvEvaluate = m_oSession.Evaluate(0, sText, sResult, IsStatement:=IsStatement)
    If Not pvEvaluate Then
        WriteOutput "Error: " & sResult & vbCrLf
    ElseIf Not IsStatement And m_oSession.State = ucsSesStopped Then
        WriteOutput sResult & vbCrLf
    End If
End Function

'--- takes what it has used from the text. After an error the rest does not run
Private Function pvEnterStatement(sText As String) As Boolean
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim lToken          As Long
    Dim lStart          As Long

    ScanSource sText, uTree, uDiags
    Do While uTree.Tokens(lToken + 1).Kind = ucsTokEndOfLine Or uTree.Tokens(lToken + 1).Kind = ucsTokColon
        lToken = lToken + 1
    Loop
    lToken = lToken + 1
    If uTree.Tokens(lToken).Kind = ucsTokEndOfFile Then
        '--- nothing but comments
        sText = vbNullString
        pvEnterStatement = True
        Exit Function
    End If
    lStart = lToken
    Do While pvIsModifier(uTree.Tokens(lToken).NameId)
        lToken = lToken + 1
    Loop
    Select Case uTree.Tokens(lToken).NameId
    Case ucsKwdDim, ucsKwdConst
        pvEnterStatement = pvEnterList(sText, uTree, lStart, lToken + 1)
    Case ucsKwdSub, ucsKwdFunction, ucsKwdProperty, ucsKwdType, ucsKwdEnum, ucsKwdClass, ucsKwdDeclare, ucsKwdImport, ucsKwdOption, ucsKwdImplements
        pvEnterStatement = pvEnterDeclaration(sText, uTree, lToken)
        sText = vbNullString
    Case Else
        If lToken > lStart Then
            pvEnterStatement = pvEnterList(sText, uTree, lStart, lToken)
        Else
            pvEnterStatement = pvEvaluate(sText, IsStatement:=True)
            sText = vbNullString
        End If
    End Select
End Function

Private Function pvIsModifier(ByVal lName As Long) As Boolean
    Select Case lName
    Case ucsKwdPublic, ucsKwdPrivate, ucsKwdFriend, ucsKwdStatic
        pvIsModifier = True
    End Select
End Function

'--- a procedure, a type or anything else that is a single declaration
Private Function pvEnterDeclaration(sText As String, uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    Dim uModule         As UcsModuleType
    Dim sKind           As String
    Dim sName           As String
    Dim sBody           As String

    Select Case uTree.Tokens(lToken).NameId
    Case ucsKwdImport, ucsKwdOption
        sKind = LCase$(sText)
    Case ucsKwdProperty
        lToken = lToken + 1
        sKind = " " & LCase$(GetNameText(uTree.Tokens(lToken).NameId))
        sName = GetNameText(uTree.Tokens(lToken + 1).NameId)
    Case ucsKwdDeclare
        Do While uTree.Tokens(lToken).NameId <> ucsKwdSub And uTree.Tokens(lToken).NameId <> ucsKwdFunction And uTree.Tokens(lToken).Kind > ucsTokColon
            lToken = lToken + 1
        Loop
        sName = GetNameText(uTree.Tokens(lToken + 1).NameId)
    Case Else
        sName = GetNameText(uTree.Tokens(lToken + 1).NameId)
    End Select
    uModule = m_uModule
    sBody = sText
    Do While Right$(sBody, 2) = vbCrLf
        sBody = Left$(sBody, Len(sBody) - 2)
    Loop
    pvAddDeclaration uModule, LCase$(sName) & sKind, sName, sBody
    pvEnterDeclaration = pvApplyModule(uModule, uModule.Count)
End Function

'--- each variable or constant becomes a declaration of its own, and the initial values are assigned after that
Private Function pvEnterList(sText As String, uTree As UcsSyntaxTree, ByVal lStart As Long, ByVal lToken As Long) As Boolean
    Dim uModule         As UcsModuleType
    Dim bConstant       As Boolean
    Dim sPrefix         As String
    Dim lName           As Long
    Dim lEqual          As Long
    Dim lDepth          As Long
    Dim lNext           As Long
    Dim lEnd            As Long
    Dim sAssign         As String

    bConstant = (uTree.Tokens(lToken - 1).NameId = ucsKwdConst)
    sPrefix = Mid$(sText, uTree.Tokens(lStart).Position, uTree.Tokens(lToken).Position - uTree.Tokens(lStart).Position)
    uModule = m_uModule
    Do
        lName = lToken
        If uTree.Tokens(lName).NameId = ucsKwdWithEvents Then
            lName = lName + 1
        End If
        lEqual = 0
        lDepth = 0
        lNext = lToken
        Do While uTree.Tokens(lNext).Kind > ucsTokColon
            Select Case uTree.Tokens(lNext).Kind
            Case ucsTokOpenParen
                lDepth = lDepth + 1
            Case ucsTokCloseParen
                lDepth = lDepth - 1
            Case ucsTokEqual
                If lEqual = 0 And lDepth = 0 And Not bConstant Then
                    lEqual = lNext
                End If
            Case ucsTokComma
                If lDepth = 0 Then
                    Exit Do
                End If
            End Select
            lNext = lNext + 1
        Loop
        lEnd = lNext
        If lEqual > 0 Then
            lEnd = lEqual
            sAssign = sAssign & "[" & GetNameText(uTree.Tokens(lName).NameId) & "] " & pvCutTokens(sText, uTree, lEqual, lNext) & vbCrLf
        End If
        pvAddDeclaration uModule, LCase$(GetNameText(uTree.Tokens(lName).NameId)), GetNameText(uTree.Tokens(lName).NameId), sPrefix & pvCutTokens(sText, uTree, lToken, lEnd)
        lToken = lNext + 1
    Loop While uTree.Tokens(lNext).Kind = ucsTokComma
    sText = Mid$(sText, uTree.Tokens(lNext).Position + uTree.Tokens(lNext).Size)
    If pvApplyModule(uModule, m_uModule.Count + 1) Then
        pvEnterList = True
        If LenB(sAssign) <> 0 Then
            pvEnterList = pvEvaluate(sAssign, IsStatement:=True)
        End If
    End If
End Function

Private Function pvCutTokens(sText As String, uTree As UcsSyntaxTree, ByVal lFirst As Long, ByVal lEnd As Long) As String
    If lEnd > lFirst Then
        pvCutTokens = Mid$(sText, uTree.Tokens(lFirst).Position, uTree.Tokens(lEnd - 1).Position + uTree.Tokens(lEnd - 1).Size - uTree.Tokens(lFirst).Position)
    End If
End Function

'--- instead of the one with the same name, except for the other procedures of a property
Private Sub pvAddDeclaration(uModule As UcsModuleType, sKey As String, sName As String, sText As String)
    Dim lIdx            As Long
    Dim lCount          As Long
    Dim bReplaced       As Boolean

    For lIdx = 1 To uModule.Count
        bReplaced = (uModule.Items(lIdx).Key = sKey)
        If LenB(sName) <> 0 Then
            If StrComp(uModule.Items(lIdx).Name, sName, vbTextCompare) = 0 Then
                bReplaced = bReplaced Or InStr(sKey, " ") = 0 Or InStr(uModule.Items(lIdx).Key, " ") = 0
            End If
        End If
        If Not bReplaced Then
            lCount = lCount + 1
            If lCount <> lIdx Then
                uModule.Items(lCount) = uModule.Items(lIdx)
            End If
        End If
    Next
    If lCount = UBound(uModule.Items) Then
        ReDim Preserve uModule.Items(1 To 2 * lCount) As UcsDeclarationType
    End If
    uModule.Count = lCount + 1
    uModule.Items(uModule.Count).Key = sKey
    uModule.Items(uModule.Count).Name = sName
    uModule.Items(uModule.Count).Text = sText
End Sub

Private Function pvJoinModule(uModule As UcsModuleType) As String
    Dim aParts()        As String
    Dim lIdx            As Long

    ReDim aParts(0 To uModule.Count) As String
    aParts(0) = STR_START_TEXT
    For lIdx = 1 To uModule.Count
        aParts(lIdx) = uModule.Items(lIdx).Text & vbCrLf
    Next
    pvJoinModule = Join(aParts, vbNullString)
End Function

'--- the program gets only what has no errors. Declarations from lFirst on are the new ones
Private Function pvApplyModule(uModule As UcsModuleType, ByVal lFirst As Long) As Boolean
    Dim vElem           As Variant

    If Not pvCheckModule(uModule, lFirst) Then
        Exit Function
    End If
    m_uModule = uModule
    m_oSession.ApplyText pvJoinModule(uModule)
    For Each vElem In m_oSession.GetNotes()
        WriteOutput vElem & vbCrLf
    Next
    pvApplyModule = True
End Function

Private Function pvCheckModule(uModule As UcsModuleType, ByVal lFirst As Long) As Boolean
    Dim oCompiler       As cCompiler
    Dim uDiags          As UcsDiagnostics
    Dim uProgram        As UcsProgram
    Dim lIdx            As Long

    Set oCompiler = New cCompiler
    If oCompiler.CompileText(STR_FILE, pvJoinModule(uModule), Debugging:=True) Then
        pvCheckModule = True
        Exit Function
    End If
    oCompiler.frGetDiagnostics uDiags
    oCompiler.frGetProgram uProgram
    For lIdx = 1 To uDiags.Count
        With uDiags.Items(lIdx)
            If .File > 1 Then
                WriteOutput FormatError(uProgram.Files(.File), .Line, .Column, .Number, .Text) & vbCrLf
            Else
                WriteOutput "Error: " & .Text & vbCrLf
                pvShowPlace uModule, lFirst, .Line - LNG_START_LINES
            End If
        End With
    Next
End Function

'--- the line with an error, if it is not the one that was just entered
Private Sub pvShowPlace(uModule As UcsModuleType, ByVal lFirst As Long, ByVal lLine As Long)
    Dim lIdx            As Long
    Dim aLines()        As String

    For lIdx = 1 To uModule.Count
        SplitLines uModule.Items(lIdx).Text, aLines
        If lLine >= 1 And lLine <= UBound(aLines) Then
            If lIdx < lFirst Or UBound(aLines) > 1 Then
                WriteOutput "    " & Trim$(aLines(lLine)) & vbCrLf
                If UBound(aLines) > 1 And lLine > 1 Then
                    WriteOutput "    in " & Trim$(aLines(1)) & vbCrLf
                End If
            End If
        End If
        lLine = lLine - UBound(aLines)
    Next
End Sub
