Attribute VB_Name = "mdMain"
'=========================================================================
'
' VeryBasic
'
' Command line of veb.exe
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Const PROCESS_HEAP_ENTRY_BUSY      As Long = 4

Private Declare Function CommandLineToArgv Lib "shell32" Alias "CommandLineToArgvW" (ByVal lpCmdLine As LongPtr, pNumArgs As Long) As LongPtr
Private Declare Function GetCommandLine Lib "kernel32" Alias "GetCommandLineW" () As LongPtr
Private Declare Function GetProcessHeaps Lib "kernel32" (ByVal NumberOfHeaps As Long, ByVal lpProcessHeaps As LongPtr) As Long
Private Declare Function HeapWalk Lib "kernel32" (ByVal hHeap As LongPtr, lpEntry As PROCESS_HEAP_ENTRY) As Long
Private Declare Function ImmDisableIME Lib "imm32" (ByVal idThread As Long) As Long
Private Declare Function LocalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenW" (ByVal lpString As LongPtr) As Long
Private Declare Function PathGetArgs Lib "shlwapi" Alias "PathGetArgsW" (ByVal pszPath As LongPtr) As LongPtr
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)

Private Type PROCESS_HEAP_ENTRY
    lpData              As LongPtr
    cbData              As Long
    cbOverhead          As Byte
    iRegionIndex        As Byte
    wFlags              As Integer
    hMem                As LongPtr
    dwReserved(0 To 2)  As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

#If Win64 Then
Private Const STR_PLATFORM              As String = "x64"
#Else
Private Const STR_PLATFORM              As String = "x86"
#End If
'--- help
Private Const STR_USAGE_COMMANDS        As String = "Usage: veb <command> [options] [file]" & vbCrLf & vbCrLf & _
                                                    "Commands:" & vbCrLf & _
                                                    "  run [file] [args]          Runs a program" & vbCrLf & _
                                                    "  debug [file] [args]        Runs a program in the debugger" & vbCrLf & _
                                                    "  ide [file or folder]       Opens a program or a folder in the IDE" & vbCrLf & _
                                                    "  build [file]               Makes an EXE or a DLL" & vbCrLf & _
                                                    "  repl [file]                Runs statements while they are entered" & vbCrLf & _
                                                    "  test [file] [name]         Runs the tests, procedures like Sub TestAdd()" & vbCrLf & _
                                                    "  check [file]               Reports errors and warnings without running" & vbCrLf & _
                                                    "  fmt [files]                Fixes indentation, spaces and the case of names" & vbCrLf & _
                                                    "  new <name>                 Creates a folder with a new program" & vbCrLf & _
                                                    "  import <project> [folder]  Makes .veb files from a VB6 project or group" & vbCrLf & _
                                                    "  res <file>                 Makes a .res file from a list of icons, texts and data" & vbCrLf & _
                                                    "  disasm [file]              Shows the bytecode" & vbCrLf & _
                                                    "  help                       Shows this text" & vbCrLf & _
                                                    "  version                    Shows the version" & vbCrLf & vbCrLf & _
                                                    "Without a file ide opens the last one, repl starts empty and the other commands" & vbCrLf & _
                                                    "use main.veb in the current folder. A test name can be a pattern: Test*Tax" & vbCrLf & vbCrLf
Private Const STR_USAGE_BUILD           As String = "Options of build:" & vbCrLf & _
                                                    "  -o <file>        Sets the name of the new file" & vbCrLf & _
                                                    "  --dll            Makes an ActiveX DLL instead of an EXE" & vbCrLf & _
                                                    "  --windowed       Makes a program without a console" & vbCrLf & _
                                                    "  --x64            Makes a program for 64-bit Windows" & vbCrLf & _
                                                    "  --native         Makes machine code, which is faster than bytecode" & vbCrLf & _
                                                    "  --native vs, --native llvm  The same, optimized by Visual Studio or Clang" & vbCrLf & _
                                                    "  --cc <compiler>  Makes machine code with this C compiler: vs, gcc, clang," & vbCrLf & _
                                                    "                   pelles or a path" & vbCrLf & _
                                                    "  --cc-options <options>  Adds these to the command line of the C compiler," & vbCrLf & _
                                                    "                   for example ""-O2 -march=native""" & vbCrLf & _
                                                    "  --emit-c <file>  Saves the C code of the machine code and makes no program" & vbCrLf & _
                                                    "  --pdb            Makes machine code and a PDB file for debuggers of Windows," & vbCrLf & _
                                                    "                   with the names and the lines of the .veb files" & vbCrLf & _
                                                    "  --unchecked      Makes machine code without checks for the range of whole numbers" & vbCrLf & _
                                                    "                   and for the indexes of arrays" & vbCrLf & _
                                                    "  --uncompressed   Leaves the bytecode in the new file as it is" & vbCrLf & vbCrLf
Private Const STR_USAGE_OPTIONS         As String = "Options of run, debug, repl and test, before the file:" & vbCrLf & _
                                                    "  --x64            Runs it as a program for 64-bit Windows" & vbCrLf & vbCrLf & _
                                                    "Options of debug, before the file:" & vbCrLf & _
                                                    "  --inline         Uses one console for the program and the debugger" & vbCrLf & _
                                                    "  --window         Opens the IDE, which stops at the first statement" & vbCrLf & vbCrLf & _
                                                    "Options of check and disasm:" & vbCrLf & _
                                                    "  --x64            Compiles for x64, warns where a LongPtr goes to a smaller variable" & vbCrLf & vbCrLf & _
                                                    "Options of fmt:" & vbCrLf & _
                                                    "  --check          Only reports the files that would change" & vbCrLf & _
                                                    "  --print          Writes the result to the console and changes no files" & vbCrLf & vbCrLf & _
                                                    "Options of new:" & vbCrLf & _
                                                    "  --dll            Creates an ActiveX DLL" & vbCrLf & vbCrLf & _
                                                    "Options of res:" & vbCrLf & _
                                                    "  -o <file>        Sets the name of the new file" & vbCrLf
Private Const STR_USAGE                 As String = STR_USAGE_COMMANDS & STR_USAGE_BUILD & STR_USAGE_OPTIONS
'--- files
Private Const STR_IDE                   As String = "veb-ide.exe"
Private Const STR_DEFAULT_FILE          As String = "main.veb"
'--- messages
Private Const STR_LEAKS                 As String = "%1 blocks in %2 runs"
Private Const STR_ERR_INTERNAL          As String = "Internal error %1: %2"
Private Const STR_ERR_UNKNOWN_COMMAND   As String = "error: unknown command '%1', see 'veb help'"
Private Const STR_ERR_UNKNOWN_OPTION    As String = "error: unexpected '%1', see 'veb help'"
Private Const STR_ERR_NO_VALUE          As String = "error: a value is missing after '%1'"
'--- leaks
Private Const LNG_LEAK_RUNS             As Long = 20
Private Const LNG_LEAK_SERIES           As Long = 3

Private Enum UcsExitCodeEnum
    ucsExtOk = 0
    ucsExtFailed = 1
    ucsExtUsage = 2
    ucsExtInternal = 3
End Enum

'=========================================================================
' Functions
'=========================================================================

Private Sub Main()
    Dim eExitCode       As UcsExitCodeEnum
    Dim bInIde          As Boolean: Debug.Assert SetTrue(bInIde)

    On Error GoTo EH
    eExitCode = pvRunCommand(pvGetArguments())
QH:
    If Not bInIde Then
        Call ExitProcess(eExitCode)
    End If
    Exit Sub
EH:
    WriteErrorOutput Replace(Replace(STR_ERR_INTERNAL, "%1", Err.Number), "%2", Err.Description) & vbCrLf
    eExitCode = ucsExtInternal
    Resume QH
End Sub

Private Function pvRunCommand(cArgs As Collection) As Long
    Dim sCommand        As String
    Dim bInline         As Boolean
    Dim bWindow         As Boolean
    Dim sFile           As String
    Dim uOptions        As UcsBuildOptions
    Dim bOption         As Boolean
    Dim bPrint          As Boolean
    Dim bPdb            As Boolean
    Dim oService        As cService
    Dim sText           As String

    If cArgs.Count > 0 Then
        sCommand = cArgs.Item(1)
        cArgs.Remove 1
    End If
    Select Case sCommand
    Case "run", "debug", "repl", "test"
        If pvIsFirst(cArgs, "--x64") Then
#If Win64 Then
            cArgs.Remove 1
#Else
            If Not RunOtherPlatform(pvGetCommandLine(), pvRunCommand) Then
                pvRunCommand = ucsExtFailed
            End If
            Exit Function
#End If
        End If
    End Select
    If cArgs.Count > 0 And sCommand = "debug" Then
        Select Case cArgs.Item(1)
        Case "--inline"
            bInline = True
            cArgs.Remove 1
        Case "--window"
            bWindow = True
            cArgs.Remove 1
        End Select
    End If
    If sCommand = "build" Or sCommand = "res" Then
        If Not pvReadBuildOptions(cArgs, uOptions, OnlyOutput:=(sCommand = "res")) Then
            pvRunCommand = ucsExtUsage
            Exit Function
        End If
#If Win64 Then
        If uOptions.IsNative And LenB(uOptions.CodeFile) = 0 And IsBuiltInCompiler(uOptions.Compiler) Then
            If Not RunOtherPlatform(pvGetCommandLine() & " --x64", pvRunCommand) Then
                pvRunCommand = ucsExtFailed
            End If
            Exit Function
        End If
#End If
    End If
    If sCommand = "fmt" Then
        bOption = pvTakeOption(cArgs, "--check")
        bPrint = pvTakeOption(cArgs, "--print")
        If cArgs.Count = 0 Then
            cArgs.Add STR_DEFAULT_FILE
        End If
        If Not FormatFiles(cArgs, CheckOnly:=bOption, PrintOnly:=bPrint) Then
            pvRunCommand = ucsExtFailed
        End If
        Exit Function
    ElseIf sCommand = "ide" Then
        If cArgs.Count = 0 Then
            cArgs.Add vbNullString
        End If
        If Not pvStartIde(cArgs.Item(1), IsDebug:=False) Then
            pvRunCommand = ucsExtFailed
        End If
        Exit Function
    ElseIf sCommand = "new" Then
        bOption = pvTakeOption(cArgs, "--dll")
        If cArgs.Count = 0 Then
            cArgs.Add vbNullString
        End If
        If Not CreateSource(cArgs.Item(1), IsLibrary:=bOption) Then
            pvRunCommand = ucsExtFailed
        End If
        Exit Function
    ElseIf sCommand = "res" Then
        If cArgs.Count = 0 Then
            cArgs.Add vbNullString
        End If
        If Not CompileResources(cArgs.Item(1), uOptions.Output) Then
            pvRunCommand = ucsExtFailed
        End If
        Exit Function
    ElseIf sCommand = "import" Then
        Do While cArgs.Count < 2
            cArgs.Add vbNullString
        Loop
        If Not ImportProject(cArgs.Item(1), cArgs.Item(2)) Then
            pvRunCommand = ucsExtFailed
        End If
        Exit Function
    ElseIf sCommand = "check" Or sCommand = "disasm" Or sCommand = STR_BUILT_IN_COMMAND Then
        bOption = pvTakeOption(cArgs, "--x64")
        bPdb = pvTakeOption(cArgs, "--pdb")
    End If
    sFile = IIf(sCommand = "repl", vbNullString, STR_DEFAULT_FILE)
    If cArgs.Count > 0 Then
        sFile = cArgs.Item(1)
        cArgs.Remove 1
    End If
    g_sProgramFile = GetFullPath(sFile)
    If cArgs.Count > 0 And sCommand = "host" Then
        '--- its first argument is a name for the connection
        g_sProgramFile = cArgs.Item(1)
        cArgs.Remove 1
    End If
    g_sCommand = pvJoinArguments(cArgs)
    Select Case sCommand
    Case "debug"
        If bWindow Then
            If Not pvStartIde(sFile, IsDebug:=True) Then
                pvRunCommand = ucsExtFailed
            End If
        ElseIf Not RunDebugger(sFile, bInline, pvRunCommand) Then
            pvRunCommand = ucsExtFailed
        End If
    Case "host"
        '--- started by the debugger
        If Not RunDebugHost(sFile) Then
            pvRunCommand = ucsExtFailed
        End If
    Case "serve"
        '--- started by the IDE
        g_bUtf8Only = True
        Set oService = New cService
        oService.RunService sFile
    Case "build"
        pvRunCommand = pvBuildFile(sFile, uOptions)
    Case "repl"
        pvRunCommand = RunRepl(sFile)
    Case "test"
        If Not RunTests(sFile, Name:=g_sCommand) Then
            pvRunCommand = ucsExtFailed
        End If
    Case "run", "check", "disasm", "leaks"
        pvRunCommand = pvProcessFile(sCommand, sFile, IsX64:=bOption)
    Case STR_BUILT_IN_COMMAND
        '--- started by another veb.exe for a part of a large program
        If cArgs.Count > 0 Then
            If Not CompileWithBuiltIn(sFile, cArgs.Item(1), IsX64:=bOption, HasLines:=bPdb, sText:=sText) Then
                WriteErrorOutput sText & vbCrLf
                pvRunCommand = ucsExtFailed
            End If
        End If
    Case "help", "--help", "-h"
        WriteOutput STR_USAGE
    Case "version", "--version"
        WriteOutput "veb " & App.Major & "." & App.Minor & "." & App.Revision & ", " & STR_PLATFORM & ", " & GetCompilerName() & vbCrLf
    Case vbNullString
        WriteErrorOutput STR_USAGE
        pvRunCommand = ucsExtUsage
    Case Else
        WriteErrorOutput Replace(STR_ERR_UNKNOWN_COMMAND, "%1", sCommand) & vbCrLf
        pvRunCommand = ucsExtUsage
    End Select
End Function

'--- it is in the folder of this program. The window does not wait for it
Private Function pvStartIde(sFile As String, ByVal IsDebug As Boolean) As Boolean
    Dim sIde            As String
    Dim sArguments      As String

    sIde = App.Path & "\" & STR_IDE
    If LenB(Dir$(sIde)) = 0 Then
        WriteErrorOutput Replace(GetErrorText(ucsErrCannotRead), "%1", sIde) & vbCrLf
        Exit Function
    End If
    If IsDebug Then
        sArguments = " --debug """ & sFile & """ " & g_sCommand
    ElseIf LenB(sFile) <> 0 Then
        sArguments = " """ & sFile & """"
    End If
#If Win64 Then
    sArguments = " --x64" & sArguments
#End If
    Shell """" & sIde & """" & sArguments, vbNormalFocus
    pvStartIde = True
End Function

Private Function pvIsFirst(cArgs As Collection, sOption As String) As Boolean
    If cArgs.Count > 0 Then
        pvIsFirst = (cArgs.Item(1) = sOption)
    End If
End Function

Private Function pvTakeOption(cArgs As Collection, sOption As String) As Boolean
    Dim lIdx            As Long

    For lIdx = cArgs.Count To 1 Step -1
        If cArgs.Item(lIdx) = sOption Then
            cArgs.Remove lIdx
            pvTakeOption = True
        End If
    Next
End Function

'--- takes the options out of the arguments, they can be on both sides of the file
Private Function pvReadBuildOptions(cArgs As Collection, uOptions As UcsBuildOptions, ByVal OnlyOutput As Boolean) As Boolean
    Dim lIdx            As Long

    lIdx = 1
    Do While lIdx <= cArgs.Count
        If Left$(cArgs.Item(lIdx), 1) <> "-" Then
            lIdx = lIdx + 1
        ElseIf OnlyOutput And cArgs.Item(lIdx) <> "-o" Then
            WriteErrorOutput Replace(STR_ERR_UNKNOWN_OPTION, "%1", cArgs.Item(lIdx)) & vbCrLf
            Exit Function
        Else
            Select Case cArgs.Item(lIdx)
            Case "--windowed"
                uOptions.IsWindowed = True
            Case "--dll"
                uOptions.IsLibrary = True
            Case "--native"
                uOptions.IsNative = True
                If lIdx < cArgs.Count Then
                    Select Case LCase$(cArgs.Item(lIdx + 1))
                    Case "vs", "llvm"
                        uOptions.Compiler = LCase$(cArgs.Item(lIdx + 1))
                        cArgs.Remove lIdx + 1
                    End Select
                End If
            Case "--uncompressed"
                uOptions.IsUncompressed = True
            Case "--x64"
                uOptions.IsX64 = True
            Case "--leaks"
                '--- for test\check-leaks.ps1, the program runs many times and looks for memory that is left
                uOptions.IsLeakTest = True
            Case "--memory"
                '--- how veb.exe is made for x64, and the programs with the VM, see build\make-runtime.ps1
                uOptions.HasMemory = True
                uOptions.IsNative = True
            Case "--pdb"
                uOptions.HasPdb = True
                uOptions.IsNative = True
            Case "--progress"
                '--- started by the IDE
                g_bUtf8Only = True
                StartProgress 0
            Case "--unchecked"
                uOptions.IsUnchecked = True
                uOptions.IsNative = True
            Case "-o", "--cc", "--cc-options", "--emit-c"
                If lIdx = cArgs.Count Then
                    WriteErrorOutput Replace(STR_ERR_NO_VALUE, "%1", cArgs.Item(lIdx)) & vbCrLf
                    Exit Function
                End If
                Select Case cArgs.Item(lIdx)
                Case "-o"
                    uOptions.Output = GetFullPath(cArgs.Item(lIdx + 1))
                Case "--cc"
                    uOptions.Compiler = cArgs.Item(lIdx + 1)
                Case "--cc-options"
                    uOptions.Arguments = cArgs.Item(lIdx + 1)
                Case Else
                    uOptions.CodeFile = GetFullPath(cArgs.Item(lIdx + 1))
                End Select
                uOptions.IsNative = uOptions.IsNative Or cArgs.Item(lIdx) <> "-o"
                cArgs.Remove lIdx + 1
            Case Else
                WriteErrorOutput Replace(STR_ERR_UNKNOWN_OPTION, "%1", cArgs.Item(lIdx)) & vbCrLf
                Exit Function
            End Select
            cArgs.Remove lIdx
        End If
    Loop
    If cArgs.Count > 1 Then
        WriteErrorOutput Replace(STR_ERR_UNKNOWN_OPTION, "%1", cArgs.Item(2)) & vbCrLf
        Exit Function
    End If
#If Win64 Then
    uOptions.IsX64 = True
#End If
    uOptions.ShowsCompiler = uOptions.IsNative And Not IsBuiltInCompiler(uOptions.Compiler)
    pvReadBuildOptions = True
End Function

Private Function pvBuildFile(sFile As String, uOptions As UcsBuildOptions) As UcsExitCodeEnum
    Dim oCompiler       As cCompiler
    Dim uDiags          As UcsDiagnostics
    Dim sText           As String

    Set oCompiler = New cCompiler
    If Not oCompiler.CompileFile(sFile, Building:=True, IsLibrary:=uOptions.IsLibrary, IsX64:=uOptions.IsX64, IsNative:=uOptions.IsNative) Then
        oCompiler.frGetDiagnostics uDiags
        PrintDiagnostics oCompiler, uDiags
        pvBuildFile = ucsExtFailed
        Exit Function
    End If
    uOptions.IsLibrary = oCompiler.frIsLibrary
    uOptions.IsWindowed = uOptions.IsWindowed Or (oCompiler.frGetSetting("Windowed") = CStr(True))
    If BuildProgram(oCompiler, uOptions, sText) Then
        WriteOutput sText & vbCrLf
    Else
        WriteErrorOutput sText & vbCrLf
        pvBuildFile = ucsExtFailed
    End If
    EndProgress
End Function

'--- what Command returns in the program
Private Function pvJoinArguments(cArgs As Collection) As String
    Dim vElem           As Variant
    Dim sText           As String

    For Each vElem In cArgs
        sText = vElem
        If InStr(sText, " ") <> 0 Or LenB(sText) = 0 Then
            sText = """" & sText & """"
        End If
        If LenB(pvJoinArguments) <> 0 Then
            sText = " " & sText
        End If
        pvJoinArguments = pvJoinArguments & sText
    Next
End Function

Private Function pvProcessFile(sCommand As String, sFile As String, ByVal IsX64 As Boolean) As UcsExitCodeEnum
    Dim oCompiler       As cCompiler
    Dim uDiags          As UcsDiagnostics
    Dim uProgram        As UcsProgram

    Set oCompiler = New cCompiler
    If Not oCompiler.CompileFile(sFile, IsX64:=IsX64) Then
        oCompiler.frGetDiagnostics uDiags
        PrintDiagnostics oCompiler, uDiags
        pvProcessFile = ucsExtFailed
        Exit Function
    End If
    If sCommand = "check" Then
        oCompiler.frGetWarnings uDiags
        PrintDiagnostics oCompiler, uDiags
    End If
    oCompiler.frGetProgram uProgram
    pvSetTitle oCompiler.frGetSetting("Title")
    Set oCompiler = Nothing
    Select Case sCommand
    Case "run"
        pvProcessFile = pvRunProgram(uProgram)
    Case "disasm"
        WriteOutput FormatProgram(uProgram)
    Case "leaks"
        pvProcessFile = pvFindLeaks(uProgram)
    End Select
End Function

'--- MsgBox shows it when it has no other title
Private Sub pvSetTitle(sTitle As String)
    If LenB(sTitle) <> 0 Then
        App.Title = sTitle
    End If
End Sub

'--- for the tests. A program that releases everything leaves the same number of blocks after each run
Private Function pvFindLeaks(uProgram As UcsProgram) As UcsExitCodeEnum
    Dim lSeries         As Long
    Dim lRun            As Long
    Dim lBefore         As Long
    Dim lAfter          As Long

    '--- the text input of Windows leaves objects of its own when the computer is busy
    Call ImmDisableIME(-1)
    '--- Windows sometimes takes memory for itself once, a leak is there in each series
    For lSeries = 0 To LNG_LEAK_SERIES
        lBefore = lAfter
        For lRun = 1 To LNG_LEAK_RUNS
            pvRunProgram uProgram
        Next
        lAfter = pvCountBlocks()
        If lSeries > 0 And lAfter - lBefore < LNG_LEAK_RUNS Then
            Exit For
        End If
    Next
    If lSeries > LNG_LEAK_SERIES Then
        WriteErrorOutput Replace(Replace(STR_LEAKS, "%1", lAfter - lBefore), "%2", LNG_LEAK_RUNS) & vbCrLf
        pvFindLeaks = ucsExtFailed
    End If
End Function

Private Function pvCountBlocks() As Long
    Dim aHeaps(0 To 63) As LongPtr
    Dim lIdx            As Long
    Dim uEntry          As PROCESS_HEAP_ENTRY

    For lIdx = 0 To GetProcessHeaps(64, VarPtr(aHeaps(0))) - 1
        uEntry.lpData = 0
        Do While HeapWalk(aHeaps(lIdx), uEntry) <> 0
            If (uEntry.wFlags And PROCESS_HEAP_ENTRY_BUSY) <> 0 Then
                pvCountBlocks = pvCountBlocks + 1
            End If
        Loop
    Next
End Function

Private Function pvRunProgram(uProgram As UcsProgram) As Long
    Dim uFault          As UcsFault
    Dim lExitCode       As Long

    If RunProgram(uProgram, uFault, lExitCode) Then
        pvRunProgram = lExitCode
    ElseIf uFault.Number <> ucsErrNone Then
        WriteErrorOutput uFault.Text & vbCrLf
        pvRunProgram = ucsExtFailed
    End If
End Function

Public Sub PrintDiagnostics(oCompiler As cCompiler, uDiags As UcsDiagnostics)
    Dim uProgram        As UcsProgram
    Dim lIdx            As Long

    oCompiler.frGetProgram uProgram
    For lIdx = 1 To uDiags.Count
        With uDiags.Items(lIdx)
            WriteErrorOutput FormatError(uProgram.Files(.File), .Line, .Column, .Number, .Text) & vbCrLf
        End With
    Next
End Sub

Private Function pvGetArguments() As Collection
    Dim sCommandLine    As String
    Dim lpCommandLine   As LongPtr
    Dim lCount          As Long
    Dim lpArgs          As LongPtr
    Dim lIdx            As Long
    Dim lpText          As LongPtr
    Dim sText           As String
    Dim bInIde          As Boolean: Debug.Assert SetTrue(bInIde)

    Set pvGetArguments = New Collection
    If bInIde Then
        sCommandLine = "veb " & Command$
        lpCommandLine = StrPtr(sCommandLine)
    Else
        lpCommandLine = GetCommandLine()
    End If
    lpArgs = CommandLineToArgv(lpCommandLine, lCount)
    If lpArgs = 0 Then
        Exit Function
    End If
    '--- the first one is the program itself
    For lIdx = 1 To lCount - 1
        Call CopyMemory(VarPtr(lpText), lpArgs + lIdx * LenB(lpText), LenB(lpText))
        sText = String$(lstrlen(lpText), 0)
        Call CopyMemory(StrPtr(sText), lpText, LenB(sText))
        pvGetArguments.Add sText
    Next
    Call LocalFree(lpArgs)
End Function

'--- without the name of the program
Private Function pvGetCommandLine() As String
    Dim lpText          As LongPtr
    Dim bInIde          As Boolean: Debug.Assert SetTrue(bInIde)

    If bInIde Then
        pvGetCommandLine = Command$
    Else
        lpText = PathGetArgs(GetCommandLine())
        pvGetCommandLine = String$(lstrlen(lpText), 0)
        Call CopyMemory(StrPtr(pvGetCommandLine), lpText, LenB(pvGetCommandLine))
    End If
End Function

Public Function SetTrue(bValue As Boolean) As Boolean
    bValue = True
    SetTrue = True
End Function
