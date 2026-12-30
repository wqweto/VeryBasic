Attribute VB_Name = "mdCompilers"
'=========================================================================
'
' VeryBasic
'
' Makes an object file from C code, with the C compiler that comes with veb or
' with one that is installed on this computer
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- for CreateFile
Private Const FILE_SHARE_READ               As Long = &H1
Private Const CREATE_ALWAYS                 As Long = 2
Private Const FILE_ATTRIBUTE_NORMAL         As Long = &H80
Private Const GENERIC_WRITE                 As Long = &H40000000
Private Const INVALID_HANDLE_VALUE          As Long = -1
Private Const FILE_ATTRIBUTE_DIRECTORY      As Long = &H10
'--- for CreateProcess
Private Const STARTF_USESTDHANDLES          As Long = &H100
Private Const CREATE_NO_WINDOW              As Long = &H8000000
'--- for WaitForSingleObject
Private Const WAIT_OBJECT_0                 As Long = 0

Private Declare Function BuiltInCompile Lib "veb-tcc-x86" Alias "_veb_tcc_compile@16" (ByVal lpCode As LongPtr, ByVal lpObject As LongPtr, ByVal lpText As LongPtr, ByVal lSize As Long) As Long
Private Declare Function BuiltInCompile64 Lib "veb-tcc-x64" Alias "_veb_tcc_compile@16" (ByVal lpCode As LongPtr, ByVal lpObject As LongPtr, ByVal lpText As LongPtr, ByVal lSize As Long) As Long
Private Declare Function BuiltInCompileFile Lib "veb-tcc-x86" Alias "_veb_tcc_compile_file@16" (ByVal lpFile As LongPtr, ByVal lpObject As LongPtr, ByVal lpText As LongPtr, ByVal lSize As Long) As Long
Private Declare Function BuiltInCompileFile64 Lib "veb-tcc-x64" Alias "_veb_tcc_compile_file@16" (ByVal lpFile As LongPtr, ByVal lpObject As LongPtr, ByVal lpText As LongPtr, ByVal lSize As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function CreateFile Lib "kernel32" Alias "CreateFileW" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, lpSecurityAttributes As SECURITY_ATTRIBUTES, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function CreateProcess Lib "kernel32" Alias "CreateProcessW" (ByVal lpApplicationName As LongPtr, ByVal lpCommandLine As LongPtr, ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, ByVal lpCurrentDirectory As LongPtr, lpStartupInfo As STARTUPINFO, lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As LongPtr) As Long
Private Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileW" (ByVal lpFileName As LongPtr, ByVal lpFindFileData As LongPtr) As LongPtr
Private Declare Function FindNextFile Lib "kernel32" Alias "FindNextFileW" (ByVal hFindFile As LongPtr, ByVal lpFindFileData As LongPtr) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As LongPtr, lpExitCode As Long) As Long
Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesW" (ByVal lpFileName As LongPtr) As Long
Private Declare Function GetModuleFileName Lib "kernel32" Alias "GetModuleFileNameW" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long
Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryW" (ByVal lpLibFileName As LongPtr) As LongPtr
Private Declare Function SetEnvironmentVariable Lib "kernel32" Alias "SetEnvironmentVariableW" (ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As LongPtr, ByVal uExitCode As Long) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, ByVal dwMilliseconds As Long) As Long

Private Type SECURITY_ATTRIBUTES
    nLength             As Long
    lpSecurityDescriptor As LongPtr
    bInheritHandle      As Long
End Type

Private Type STARTUPINFO
    cb                  As Long
    lpReserved          As LongPtr
    lpDesktop           As LongPtr
    lpTitle             As LongPtr
    dwX                 As Long
    dwY                 As Long
    dwXSize             As Long
    dwYSize             As Long
    dwXCountChars       As Long
    dwYCountChars       As Long
    dwFillAttribute     As Long
    dwFlags             As Long
    wShowWindow         As Integer
    cbReserved2         As Integer
    lpReserved2         As LongPtr
    hStdInput           As LongPtr
    hStdOutput          As LongPtr
    hStdError           As LongPtr
End Type

Private Type PROCESS_INFORMATION
    hProcess            As LongPtr
    hThread             As LongPtr
    dwProcessId         As Long
    dwThreadId          As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

'--- errors
Private Const STR_ERR_UNKNOWN           As String = "'%1' is not a C compiler that is known: vs, gcc, clang, pelles, tcc or a path"
Private Const STR_ERR_NOT_INSTALLED     As String = "cannot find the C compiler '%1'. Use --cc with its path"
Private Const STR_ERR_NO_OPTIMIZER      As String = "cannot find Clang or Visual Studio. Use --cc with the path of a C compiler"
Private Const STR_ERR_ARGUMENTS         As String = "the C compiler that comes with veb has no options. Use --optimize, or --cc with another one"
Private Const STR_ERR_NO_LIBRARY        As String = "cannot load '%1', it has to be in the folder Runtime beside veb.exe"
Private Const STR_ERR_CODE              As String = "the C code has errors:"
Private Const STR_ERR_FAILED            As String = "%1 has failed:"
Private Const STR_ERR_TEMPORARY         As String = "a file cannot be written in the folder for temporary files"
'--- built-in compiler
Private Const STR_RUNTIME_FOLDER        As String = "Runtime\"
Private Const STR_BUILT_IN              As String = "tcc"
Private Const STR_BUILT_IN_LIBRARY      As String = "veb-tcc-x86.dll"
Private Const STR_BUILT_IN_LIBRARY64    As String = "veb-tcc-x64.dll"
Private Const LNG_MAX_CODE              As Long = &H2000000
'--- the ones of --optimize, the first that is installed
Public Const STR_OPTIMIZERS             As String = "clang|vs"
'--- times in milliseconds
Private Const LNG_TIMEOUT               As Long = 600000

'--- Places are paths, * is any folder. Without a path the file is searched in PATH
Private Type UcsCompilerType
    Name                As String
    Files               As String
    Arguments           As String
    Places              As String
End Type

'=========================================================================
' Functions
'=========================================================================

'--- the one that comes with veb is a DLL of 32 bits
Public Function IsBuiltInCompiler(sCompiler As String) As Boolean
    IsBuiltInCompiler = (LenB(sCompiler) = 0 Or LCase$(sCompiler) = STR_BUILT_IN)
End Function

'--- Compiler is a name, a path or empty for the one that comes with veb. Clang and GCC make small code, nearly as fast as with
'--- -O2, but for Visual Studio /O1 is much slower. Arguments come after the ones of veb and can change them. Text has the errors
Public Function CompileCode(baCode() As Byte, sCompiler As String, sArguments As String, ByVal bX64 As Boolean, sObject As String, sText As String) As Boolean
    Dim aCompilers()    As UcsCompilerType
    Dim lCompiler       As Long
    Dim sExe            As String
    Dim sFile           As String

    If IsBuiltInCompiler(sCompiler) Then
        If LenB(sArguments) <> 0 Then
            sText = STR_ERR_ARGUMENTS
        Else
            CompileCode = pvRunBuiltIn(baCode, bX64, sObject, sText)
        End If
        Exit Function
    End If
    If bX64 Then
        pvFillCompilers64 aCompilers
    Else
        pvFillCompilers aCompilers
    End If
    lCompiler = pvChooseCompiler(aCompilers, sCompiler, sExe, sText)
    If lCompiler = 0 Then
        Exit Function
    End If
    If Not SaveTemporaryFile(baCode, ".c", sFile, OwnName:=True) Then
        sText = STR_ERR_TEMPORARY
        Exit Function
    End If
    sObject = Left$(sFile, InStrRev(sFile, ".")) & aCompilers(lCompiler).Name & ".obj"
    DeleteTemporaryFile sObject
    CompileCode = RunTool(sExe, Replace(Replace(aCompilers(lCompiler).Arguments, "%1", sFile), "%2", sObject) & IIf(LenB(sArguments) <> 0, " " & sArguments, vbNullString), sObject, sText)
    DeleteTemporaryFile sFile
End Function

'--- a file that comes with veb is beside veb.exe, or where it is when veb runs in another way. Empty when it is missing
'--- the stubs and the C compiler are in a folder beside veb.exe
Public Function FindRuntimeFile(sName As String) As String
    Const LNG_PATH_SIZE As Long = 1000
    Dim sFolder         As String
    Dim vElem           As Variant

    '--- App.Path of VB6 has only the characters of the code page
    sFolder = String$(LNG_PATH_SIZE, 0)
    sFolder = Left$(sFolder, GetModuleFileName(0, StrPtr(sFolder), Len(sFolder)))
    sFolder = Left$(sFolder, InStrRev(sFolder, "\"))
    For Each vElem In Array(sFolder, App.Path & "\", App.Path & "\..\", App.Path & "\..\..\bin\")
        If pvIsFile(vElem & STR_RUNTIME_FOLDER & sName) Then
            FindRuntimeFile = vElem & STR_RUNTIME_FOLDER & sName
            Exit Function
        End If
    Next
End Function

'--- without a window, its messages go to a file. True if it has written Result
Public Function RunTool(sExe As String, sArguments As String, sResult As String, sText As String) As Boolean
    Dim sLog            As String
    Dim uSecurity       As SECURITY_ATTRIBUTES
    Dim hLog            As LongPtr
    Dim uStartup        As STARTUPINFO
    Dim uProcess        As PROCESS_INFORMATION
    Dim sPath           As String
    Dim sCommand        As String
    Dim lExitCode       As Long
    Dim baLog()         As Byte

    sLog = sResult & ".log"
    uSecurity.nLength = LenB(uSecurity)
    uSecurity.bInheritHandle = 1
    hLog = CreateFile(StrPtr(sLog), GENERIC_WRITE, FILE_SHARE_READ, uSecurity, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0)
    If hLog = INVALID_HANDLE_VALUE Then
        sText = STR_ERR_TEMPORARY
        Exit Function
    End If
    uStartup.cb = LenB(uStartup)
    uStartup.dwFlags = STARTF_USESTDHANDLES
    uStartup.hStdOutput = hLog
    uStartup.hStdError = hLog
    sCommand = """" & sExe & """ " & sArguments
    '--- parts of GCC are in other folders, but their libraries are only here
    sPath = Environ$("PATH")
    Call SetEnvironmentVariable(StrPtr("PATH"), StrPtr(Left$(sExe, InStrRev(sExe, "\") - 1) & ";" & sPath))
    lExitCode = -1
    If CreateProcess(StrPtr(sExe), StrPtr(sCommand), 0, 0, 1, CREATE_NO_WINDOW, 0, StrPtr(Left$(sResult, InStrRev(sResult, "\"))), uStartup, uProcess) <> 0 Then
        If WaitForSingleObject(uProcess.hProcess, LNG_TIMEOUT) = WAIT_OBJECT_0 Then
            Call GetExitCodeProcess(uProcess.hProcess, lExitCode)
        Else
            Call TerminateProcess(uProcess.hProcess, 1)
        End If
        Call CloseHandle(uProcess.hThread)
        Call CloseHandle(uProcess.hProcess)
    End If
    Call SetEnvironmentVariable(StrPtr("PATH"), StrPtr(sPath))
    Call CloseHandle(hLog)
    RunTool = (lExitCode = 0 And pvIsFile(sResult))
    If Not RunTool Then
        sText = Replace(STR_ERR_FAILED, "%1", sExe)
        If ReadBinaryFile(sLog, baLog) Then
            If UBound(baLog) >= 0 Then
                sText = sText & vbCrLf & DecodeText(0, baLog, 0, UBound(baLog) + 1)
            End If
        End If
    End If
    DeleteTemporaryFile sLog
End Function

'--- in this process, only the object file is written on the disk, and the code of a large program
Private Function pvRunBuiltIn(baCode() As Byte, ByVal bX64 As Boolean, sObject As String, sText As String) As Boolean
    Dim sLibrary        As String
    Dim sFile           As String
    Dim lSize           As Long
    Dim baText(0 To 8191) As Byte
    Dim lResult         As Long

    '--- once it is loaded from its path, the Declare finds it by its name
    sLibrary = FindRuntimeFile(IIf(bX64, STR_BUILT_IN_LIBRARY64, STR_BUILT_IN_LIBRARY))
    If LenB(sLibrary) <> 0 Then
        If LoadLibrary(StrPtr(sLibrary)) = 0 Then
            sLibrary = vbNullString
        End If
    End If
    If LenB(sLibrary) = 0 Then
        sText = Replace(STR_ERR_NO_LIBRARY, "%1", IIf(bX64, STR_BUILT_IN_LIBRARY64, STR_BUILT_IN_LIBRARY))
        Exit Function
    End If
    sObject = GetTemporaryName(baCode, OwnName:=True) & ".obj"
    If UBound(baCode) > LNG_MAX_CODE Then
        '--- in memory there would be two copies of it
        If Not SaveTemporaryFile(baCode, ".c", sFile, OwnName:=True) Then
            sText = STR_ERR_TEMPORARY
            Exit Function
        End If
        Erase baCode
        If bX64 Then
            lResult = BuiltInCompileFile64(StrPtr(sFile), StrPtr(sObject), VarPtr(baText(0)), UBound(baText) + 1)
        Else
            lResult = BuiltInCompileFile(StrPtr(sFile), StrPtr(sObject), VarPtr(baText(0)), UBound(baText) + 1)
        End If
        DeleteTemporaryFile sFile
    Else
        '--- C code ends with a zero
        lSize = UBound(baCode) + 1
        ReDim Preserve baCode(0 To lSize) As Byte
        If bX64 Then
            lResult = BuiltInCompile64(VarPtr(baCode(0)), StrPtr(sObject), VarPtr(baText(0)), UBound(baText) + 1)
        Else
            lResult = BuiltInCompile(VarPtr(baCode(0)), StrPtr(sObject), VarPtr(baText(0)), UBound(baText) + 1)
        End If
    End If
    pvRunBuiltIn = (lResult = 0)
    If Not pvRunBuiltIn Then
        sText = STR_ERR_CODE & vbCrLf & DecodeText(0, baText, 0, InStrB(baText, ChrB$(0)) - 1)
        DeleteTemporaryFile sObject
    End If
End Function

Private Sub pvFillCompilers(aCompilers() As UcsCompilerType)
    Const STR_GNU       As String = "-c -Os -msse2 -mfpmath=sse -ffreestanding -fno-strict-aliasing -fwrapv -fno-asynchronous-unwind-tables -fno-stack-protector -w -o ""%2"" ""%1"""

    ReDim aCompilers(1 To 5) As UcsCompilerType
    aCompilers(1).Name = "vs"
    aCompilers(1).Files = "cl.exe"
    aCompilers(1).Arguments = "/nologo /c /TC /O2 /GS- /Gs1000000 /W0 /Zl /arch:SSE2 /fp:precise /Fo""%2"" ""%1"""
    aCompilers(1).Places = "%ProgramFiles%\Microsoft Visual Studio\*\*\VC\Tools\MSVC\*\bin\Hostx86\x86|%ProgramFiles(x86)%\Microsoft Visual Studio\*\*\VC\Tools\MSVC\*\bin\Hostx86\x86|" & _
        "%ProgramFiles(x86)%\Microsoft Visual Studio 14.0\VC\bin|%ProgramFiles(x86)%\Microsoft Visual Studio 12.0\VC\bin"
    aCompilers(2).Name = "gcc"
    aCompilers(2).Files = "i686-w64-mingw32-gcc.exe|gcc.exe"
    aCompilers(2).Arguments = "-m32 -mpreferred-stack-boundary=2 " & STR_GNU
    aCompilers(2).Places = "|%SystemDrive%\msys64\mingw32\bin|%SystemDrive%\MinGW\bin|%ProgramFiles%\CodeBlocks\MinGW\bin|%ProgramFiles(x86)%\CodeBlocks\MinGW\bin|%SystemDrive%\msys64\ucrt64\bin|%SystemDrive%\msys64\mingw64\bin|%SystemDrive%\Strawberry\c\bin"
    aCompilers(3).Name = "clang"
    aCompilers(3).Files = "clang.exe"
    aCompilers(3).Arguments = "--target=i686-pc-windows-msvc " & STR_GNU
    aCompilers(3).Places = "|%ProgramFiles%\LLVM\bin|%ProgramFiles(x86)%\LLVM\bin|%ProgramFiles%\Microsoft Visual Studio\*\*\VC\Tools\Llvm\bin|%SystemDrive%\msys64\clang64\bin"
    aCompilers(4).Name = "pelles"
    aCompilers(4).Files = "pocc.exe"
    aCompilers(4).Arguments = "/c /Tx86-coff /Ot /Ze /Zl /fp:precise /Fo""%2"" ""%1"""
    aCompilers(4).Places = "%ProgramFiles%\PellesC\Bin|%ProgramFiles(x86)%\PellesC\Bin"
    '--- only with a path, the name is for the one that comes with veb
    aCompilers(5).Name = STR_BUILT_IN
    aCompilers(5).Files = "i386-win32-tcc.exe|tcc.exe"
    aCompilers(5).Arguments = "-m32 -c -w -o ""%2"" ""%1"""
End Sub

'--- Windows needs the tables for exceptions there, because no function has a frame of its own
Private Sub pvFillCompilers64(aCompilers() As UcsCompilerType)
    Const STR_GNU       As String = "-c -Os -ffreestanding -fno-strict-aliasing -fwrapv -fno-stack-protector -w -o ""%2"" ""%1"""

    pvFillCompilers aCompilers
    aCompilers(1).Arguments = "/nologo /c /TC /O2 /GS- /Gs1000000 /W0 /Zl /fp:precise /Fo""%2"" ""%1"""
    aCompilers(1).Places = "%ProgramFiles%\Microsoft Visual Studio\*\*\VC\Tools\MSVC\*\bin\Hostx86\x64|%ProgramFiles(x86)%\Microsoft Visual Studio\*\*\VC\Tools\MSVC\*\bin\Hostx86\x64|" & _
        "%ProgramFiles(x86)%\Microsoft Visual Studio 14.0\VC\bin\x86_amd64|%ProgramFiles(x86)%\Microsoft Visual Studio 12.0\VC\bin\x86_amd64"
    aCompilers(2).Files = "x86_64-w64-mingw32-gcc.exe|gcc.exe"
    aCompilers(2).Arguments = "-m64 " & STR_GNU
    aCompilers(2).Places = "|%SystemDrive%\msys64\ucrt64\bin|%SystemDrive%\msys64\mingw64\bin|%ProgramFiles%\CodeBlocks\MinGW\bin|%SystemDrive%\Strawberry\c\bin"
    aCompilers(3).Arguments = "--target=x86_64-w64-mingw32 " & STR_GNU
    aCompilers(4).Arguments = "/c /Tx64-coff /Ot /Ze /Zl /fp:precise /Fo""%2"" ""%1"""
    aCompilers(5).Files = "x86_64-win32-tcc.exe|tcc.exe"
    aCompilers(5).Arguments = "-m64 -c -w -o ""%2"" ""%1"""
End Sub

'--- the number of the compiler and its file, 0 when there is none
Private Function pvChooseCompiler(aCompilers() As UcsCompilerType, sCompiler As String, sExe As String, sText As String) As Long
    Dim lIdx            As Long
    Dim sName           As String
    Dim vElem           As Variant

    If InStr(sCompiler, "\") <> 0 Or LCase$(Right$(sCompiler, 4)) = ".exe" Then
        '--- by the name of the file, clang.exe has the letters of cl.exe too
        sExe = GetFullPath(sCompiler)
        sName = LCase$(Mid$(sExe, InStrRev(sExe, "\") + 1))
        For lIdx = UBound(aCompilers) To 1 Step -1
            If InStr(sName, Replace(Split(aCompilers(lIdx).Files, "|")(UBound(Split(aCompilers(lIdx).Files, "|"))), ".exe", vbNullString)) <> 0 Then
                Exit For
            End If
        Next
        If lIdx = 0 Then
            sText = Replace(STR_ERR_UNKNOWN, "%1", sCompiler)
        ElseIf Not pvIsFile(sExe) Then
            sText = Replace(STR_ERR_NOT_INSTALLED, "%1", sCompiler)
            lIdx = 0
        End If
        pvChooseCompiler = lIdx
        Exit Function
    End If
    If sCompiler = STR_OPTIMIZERS Then
        For Each vElem In Split(sCompiler, "|")
            pvChooseCompiler = pvChooseCompiler(aCompilers, CStr(vElem), sExe, sText)
            If pvChooseCompiler <> 0 Then
                Exit Function
            End If
        Next
        sText = STR_ERR_NO_OPTIMIZER
        Exit Function
    End If
    For lIdx = 1 To UBound(aCompilers)
        If LCase$(sCompiler) = aCompilers(lIdx).Name Then
            sExe = pvFindCompiler(aCompilers(lIdx))
            If LenB(sExe) <> 0 Then
                pvChooseCompiler = lIdx
            Else
                sText = Replace(STR_ERR_NOT_INSTALLED, "%1", sCompiler)
            End If
            Exit Function
        End If
    Next
    sText = Replace(STR_ERR_UNKNOWN, "%1", sCompiler)
End Function

Private Function pvIsFile(sFile As String) As Boolean
    '--- all bits are set when there is nothing with this name
    pvIsFile = ((GetFileAttributes(StrPtr(sFile)) And FILE_ATTRIBUTE_DIRECTORY) = 0)
End Function

Private Function pvFindCompiler(uCompiler As UcsCompilerType) As String
    Dim vPlace          As Variant
    Dim vName           As Variant
    Dim cFolders        As Collection
    Dim vFolder         As Variant
    Dim sPath           As String

    For Each vPlace In Split(uCompiler.Places, "|")
        Set cFolders = New Collection
        If LenB(vPlace) = 0 Then
            For Each vFolder In Split(Environ$("PATH"), ";")
                sPath = Replace(vFolder, """", vbNullString)
                If InStr(sPath, ":\") = 2 Then
                    cFolders.Add sPath
                End If
            Next
        Else
            pvFindFolders pvExpandPlace(CStr(vPlace)), cFolders
        End If
        For Each vFolder In cFolders
            For Each vName In Split(uCompiler.Files, "|")
                sPath = vFolder & IIf(Right$(vFolder, 1) = "\", vbNullString, "\") & vName
                If pvIsFile(sPath) Then
                    '--- the highest version when there are several
                    If pvGetVersion(sPath) > pvGetVersion(pvFindCompiler) Or LenB(pvFindCompiler) = 0 Then
                        pvFindCompiler = sPath
                    End If
                End If
            Next
        Next
        If LenB(pvFindCompiler) <> 0 Then
            If InStr(vPlace, "*") = 0 Then
                Exit Function
            End If
        End If
    Next
End Function

'--- the folder of a Visual C++ compiler has its version, like 14.44.35207
Private Function pvGetVersion(sPath As String) As Double
    Dim lPos            As Long
    Dim aParts()        As String

    lPos = InStr(1, sPath, "\MSVC\", vbTextCompare)
    If lPos > 0 Then
        aParts = Split(Split(Mid$(sPath, lPos + 6), "\")(0) & "..", ".")
        pvGetVersion = Val(aParts(0)) * 1000 + Val(aParts(1))
    End If
End Function

Private Function pvExpandPlace(sPlace As String) As String
    Dim aParts()        As String

    aParts = Split(sPlace, "%")
    pvExpandPlace = Environ$(aParts(1)) & aParts(2)
    If LenB(Environ$(aParts(1))) = 0 Then
        pvExpandPlace = vbNullString
    ElseIf Environ$("ProgramW6432") <> vbNullString And aParts(1) = "ProgramFiles" Then
        '--- for a program with 32 bits this name gives the other folder
        pvExpandPlace = Environ$("ProgramW6432") & aParts(2)
    End If
End Function

'--- all folders that match the pattern
Private Sub pvFindFolders(sPattern As String, cFolders As Collection)
    Dim lPos            As Long
    Dim sStart          As String
    Dim sRest           As String
    Dim hFind           As LongPtr
    Dim baData(0 To 591) As Byte
    Dim sName           As String

    lPos = InStr(sPattern, "*")
    If LenB(sPattern) = 0 Then
        Exit Sub
    ElseIf lPos = 0 Then
        cFolders.Add sPattern
        Exit Sub
    End If
    sStart = Left$(sPattern, lPos - 1)
    sRest = Mid$(sPattern, lPos + 1)
    hFind = FindFirstFile(StrPtr(Left$(sPattern, lPos)), VarPtr(baData(0)))
    If hFind = INVALID_HANDLE_VALUE Then
        Exit Sub
    End If
    Do
        If (baData(0) And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then
            '--- the name is after a structure of 44 bytes
            sName = MidB$(baData, 45, 520)
            sName = Left$(sName, InStr(sName, vbNullChar) - 1)
            If Left$(sName, 1) <> "." Then
                pvFindFolders sStart & sName & sRest, cFolders
            End If
        End If
    Loop While FindNextFile(hFind, VarPtr(baData(0))) <> 0
    Call FindClose(hFind)
End Sub
