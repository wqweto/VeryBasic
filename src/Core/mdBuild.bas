Attribute VB_Name = "mdBuild"
'=========================================================================
'
' VeryBasic
'
' Makes an EXE or a DLL from a compiled program and a stub
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

'--- Output is empty for a file beside the source. Compiler is a name or a path of a C compiler, empty for the one that
'--- comes with veb, and Arguments are added to its command line. CodeFile is for the C code, without making a program.
'--- With ShowsCompiler the result names the compiler. HasPdb is for a PDB file beside a native program.
'--- HasMemory is for a program that uses the arrays of g_uMem with addresses, such as the VM, IsLeakTest for one that looks
'--- for memory that is left
Public Type UcsBuildOptions
    Output              As String
    IsLibrary           As Boolean
    IsWindowed          As Boolean
    IsNative            As Boolean
    IsUnchecked         As Boolean
    ShowsCompiler       As Boolean
    IsLeakTest          As Boolean
    HasMemory           As Boolean
    HasPdb              As Boolean
    IsUncompressed      As Boolean
    IsX64               As Boolean
    Compiler            As String
    Arguments           As String
    CodeFile            As String
End Type

'=========================================================================
' API
'=========================================================================

Private Declare Function FindResource Lib "kernel32" Alias "FindResourceW" (ByVal hModule As LongPtr, ByVal lpName As LongPtr, ByVal lpType As LongPtr) As LongPtr
Private Declare Function LoadResource Lib "kernel32" (ByVal hModule As LongPtr, ByVal hResInfo As LongPtr) As LongPtr
Private Declare Function LockResource Lib "kernel32" (ByVal hResData As LongPtr) As LongPtr
Private Declare Function SizeofResource Lib "kernel32" (ByVal hModule As LongPtr, ByVal hResInfo As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)
Private Declare Sub MD5Final Lib "advapi32" (ByVal lpContext As LongPtr)
Private Declare Sub MD5Init Lib "advapi32" (ByVal lpContext As LongPtr)
Private Declare Sub MD5Update Lib "advapi32" (ByVal lpContext As LongPtr, ByVal lpInput As LongPtr, ByVal lSize As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

'--- stubs
Private Const STR_PROGRAM_STUB          As String = "stub-x86.exe"
Private Const STR_LIBRARY_STUB          As String = "stub-x86.dll"
Private Const STR_PROGRAM_STUB64        As String = "stub-x64.exe"
Private Const STR_LIBRARY_STUB64        As String = "stub-x64.dll"
'--- files and resources
Private Const STR_PROGRAM_EXTENSION     As String = ".exe"
Private Const STR_LIBRARY_EXTENSION     As String = ".dll"
Private Const STR_PDB_EXTENSION         As String = ".pdb"
Private Const STR_TYPE_LIBRARY          As String = "TYPELIB"
Private Const STR_COMPILER             As String = "COMPILER"
Private Const STR_COMPILER_MARK         As String = "@compiler:"
Private Const LNG_COMPRESSED_SIZE       As Long = 16384
'--- C code of a large program
Private Const LNG_MAX_CODE              As Long = &H2000000
Private Const LNG_PART_SIZE             As Long = &H800000
Private Const LNG_BUILT_IN_PART_SIZE    As Long = &H4000000
'--- method addresses
Private Const LNG_METHOD_ADDRESSES      As Long = 1024
Private Const LNG_MAX_ADDRESSES         As Long = 65536
'--- errors
Private Const STR_ERR_NO_STUB           As String = "error: cannot find '%1', it has to be in the folder Runtime beside veb.exe"
Private Const STR_ERR_ICON              As String = "error: cannot use '%1' as an icon"
Private Const STR_ERR_MANIFEST          As String = "error: cannot use '%1' as a manifest"
Private Const STR_ERR_RESOURCES         As String = "error: the same resource is more than once in '%1'"
Private Const STR_ERR_RESERVED          As String = "error: '%1' has a resource that the program needs for itself, %2"
Private Const STR_ERR_LINK              As String = "error: cannot link: %1"
Private Const STR_ERR_COMPILER          As String = "error: %1"
Private Const STR_ERR_TEMPORARY         As String = "a file cannot be written in the folder for temporary files"
Private Const STR_ERR_WRITE             As String = "error: cannot write '%1'"
Private Const STR_COMPILED              As String = "Compiled with %1"
Private Const STR_ERR_NO_CLASSES        As String = "error: a DLL needs a class with Attribute VB_Exposed = True"
Private Const STR_ERR_SHARED_TYPE       As String = "error: '%1' uses a type that other programs cannot use, '%2'"
Private Const STR_ERR_TYPE_LIBRARY      As String = "error: cannot make the type library, &H%1"
Private Const STR_SINGLE                As String = "Single"
Private Const STR_ERR_THREADING         As String = "error: ThreadingModel is '%1' but has to be Apartment or Single"
Private Const STR_ERR_ADDRESSES         As String = "error: MaxMethodAddresses is '%1' but has to be from 1 to %2"

Private Type UcsTextBuffer
    Data()              As Byte
    Size                As Long
End Type

'=========================================================================
' Functions
'=========================================================================

'--- after the compiler has finished without errors. Text is the path of the file, or what is wrong
Public Function BuildProgram(oCompiler As cCompiler, uOptions As UcsBuildOptions, sText As String) As Boolean
    Dim uPackage        As UcsPackage
    Dim cFunctions      As Collection
    Dim lCallbacks      As Long
    Dim lBindings       As Long
    Dim sSource         As String
    Dim sExtension      As String
    Dim sStub           As String
    Dim sOutput         As String
    Dim baStub()        As Byte
    Dim sFile           As String
    Dim sLibrary        As String
    Dim lMethods        As Long
    Dim uMessage        As UcsMessage
    Dim baImage()       As Byte

    oCompiler.frGetProgram uPackage.Program
    sSource = GetFullPath(uPackage.Program.Files(1))
    sExtension = IIf(uOptions.IsLibrary, STR_LIBRARY_EXTENSION, STR_PROGRAM_EXTENSION)
    If uOptions.IsX64 Then
        sStub = IIf(uOptions.IsLibrary, STR_LIBRARY_STUB64, STR_PROGRAM_STUB64)
    Else
        sStub = IIf(uOptions.IsLibrary, STR_LIBRARY_STUB, STR_PROGRAM_STUB)
    End If
    sOutput = uOptions.Output
    If LenB(sOutput) = 0 Then
        sOutput = ReplaceExtension(sSource, sExtension)
    ElseIf InStr(Mid$(sOutput, InStrRev(sOutput, "\") + 1), ".") = 0 Then
        sOutput = sOutput & sExtension
    End If
    If Not uOptions.IsNative Then
        If Not ReadBinaryFile(FindRuntimeFile(sStub), baStub) Then
            sText = Replace(STR_ERR_NO_STUB, "%1", sStub)
            Exit Function
        End If
    End If
    InitResources
    sFile = Split(uPackage.Program.ResourceFile & STR_FILE_SEPARATOR, STR_FILE_SEPARATOR)(0)
    If LenB(sFile) <> 0 Then
        If Not AddResourceFile(sFile) Then
            sText = Replace(STR_ERR_RESOURCES, "%1", oCompiler.frGetSetting("ResFile"))
            Exit Function
        End If
        sText = pvFindReserved(uOptions.IsLibrary, LenB(oCompiler.frGetSetting("Icon")) <> 0, LenB(oCompiler.frGetSetting("Manifest")) <> 0)
        If LenB(sText) <> 0 Then
            sText = Replace(Replace(STR_ERR_RESERVED, "%1", oCompiler.frGetSetting("ResFile")), "%2", sText)
            Exit Function
        End If
    End If
    If LenB(oCompiler.frGetSetting("Icon")) <> 0 Then
        If Not AddIconFile(CombinePath(sSource, oCompiler.frGetSetting("Icon"))) Then
            sText = Replace(STR_ERR_ICON, "%1", oCompiler.frGetSetting("Icon"))
            Exit Function
        End If
    ElseIf Not uOptions.IsLibrary And Not HasResourceKind(RT_GROUP_ICON) Then
        AddDefaultIcon
    End If
    If LenB(oCompiler.frGetSetting("Manifest")) <> 0 Then
        If Not AddManifestFile(CombinePath(sSource, oCompiler.frGetSetting("Manifest")), uOptions.IsLibrary) Then
            sText = Replace(STR_ERR_MANIFEST, "%1", oCompiler.frGetSetting("Manifest"))
            Exit Function
        End If
    End If
    AddProjectResources uPackage.Program.ResourceFile
    AddVersionInfo oCompiler.frGetSetting("Version"), uOptions.IsLibrary, pvGetVersionTexts(oCompiler, sOutput)
    uPackage.Title = oCompiler.frGetSetting("Title")
    If LenB(uPackage.Title) = 0 Then
        uPackage.Title = ReplaceExtension(Mid$(sOutput, InStrRev(sOutput, "\") + 1), vbNullString)
    End If
    uPackage.IsWindowed = uOptions.IsWindowed
    InitPdb IIf(uOptions.HasPdb, ReplaceExtension(GetFullPath(sOutput), STR_PDB_EXTENSION), vbNullString), uPackage.Program
    pvShortenFiles uPackage.Program
    StartRuntimeSearch
    pvRemoveUnused uPackage.Program
    Set cFunctions = New Collection
    pvCollectNative uPackage.Program, cFunctions, lCallbacks, lBindings
    If lBindings > 0 And LenB(oCompiler.frGetSetting("MaxMethodAddresses")) <> 0 Then
        lBindings = pvGetAddressCount(oCompiler.frGetSetting("MaxMethodAddresses"))
        If lBindings = 0 Then
            sText = Replace(Replace(STR_ERR_ADDRESSES, "%1", oCompiler.frGetSetting("MaxMethodAddresses")), "%2", LNG_MAX_ADDRESSES)
            Exit Function
        End If
    End If
    If Not pvReadThreading(uPackage, oCompiler.frGetSetting("ThreadingModel"), uOptions.IsNative And Not uOptions.HasMemory, uOptions.IsLibrary) Then
        sText = Replace(STR_ERR_THREADING, "%1", oCompiler.frGetSetting("ThreadingModel"))
        Exit Function
    End If
    lMethods = pvCountMethods(uPackage.Program)
    If uOptions.IsLibrary Then
        sLibrary = Mid$(sOutput, InStrRev(sOutput, "\") + 1)
        If Not pvShareClasses(uPackage, sLibrary, lMethods, sText) Then
            If Not uOptions.HasMemory Then
                Exit Function
            End If
            '--- the part of a DLL with bytecode that is always the same has no classes
            sText = vbNullString
        End If
    End If
    If Not uOptions.IsNative Then
        WritePackage uMessage, uPackage
        If Not uOptions.IsUncompressed And uMessage.Size >= LNG_COMPRESSED_SIZE Then
            ReportProgress "Compressing"
            ReDim Preserve uMessage.Buffer(0 To uMessage.Size - 1) As Byte
            '--- when it fails the program is as good without it
            CompressData uMessage.Buffer, sText
            sText = vbNullString
            uMessage.Size = UBound(uMessage.Buffer) + 1
        End If
        AddResource 0, LNG_PACKAGE_RESOURCE, uMessage.Buffer, uMessage.Size, KindName:=STR_PACKAGE_TYPE
    End If
    If uOptions.IsNative Then
        If Not pvCompileNative(uPackage, uOptions, cFunctions, lBindings, sText) Then
            Exit Function
        ElseIf LenB(uOptions.CodeFile) <> 0 Then
            BuildProgram = True
            Exit Function
        End If
    End If
    If uOptions.IsNative Then
        LinkNative sLibrary, uOptions.IsWindowed, baImage, sText
    Else
        LinkProgram baStub, cFunctions, lCallbacks, lBindings, lMethods, uOptions.IsWindowed, sLibrary, baImage, sText
    End If
    If LenB(sText) <> 0 Then
        sText = Replace(STR_ERR_LINK, "%1", sText)
        Exit Function
    End If
    If oCompiler.frGetSetting("LargeAddressAware") = CStr(True) Then
        SetLargeAddressAware baImage
    End If
    If uOptions.IsNative And oCompiler.frUsesAddresses And Not g_bX64 Then
        SetExecutableData baImage
    End If
    ReportProgress "Writing " & Mid$(sOutput, InStrRev(sOutput, "\") + 1)
    If Not WriteBinaryFile(sOutput, baImage, UBound(baImage) + 1) Then
        sText = Replace(STR_ERR_WRITE, "%1", sOutput)
        Exit Function
    End If
    sText = GetFullPath(sOutput)
    If uOptions.ShowsCompiler Then
        sText = sText & vbCrLf & Replace(STR_COMPILED, "%1", uOptions.Compiler)
    End If
    BuildProgram = True
End Function

'--- the VM runs on one thread, so a DLL with bytecode has to be Single
Private Function pvReadThreading(uPackage As UcsPackage, sModel As String, ByVal bNative As Boolean, ByVal bLibrary As Boolean) As Boolean
    pvReadThreading = (LenB(sModel) = 0 Or LCase$(sModel) = LCase$(STR_SINGLE) Or LCase$(sModel) = LCase$(STR_APARTMENT))
    If bNative And LCase$(sModel) <> LCase$(STR_SINGLE) Then
        If bLibrary Or LenB(sModel) <> 0 Then
            uPackage.ThreadingModel = STR_APARTMENT
        ElseIf pvStartsThreads(uPackage.Program) Then
            uPackage.ThreadingModel = STR_APARTMENT
        End If
    End If
End Function

'--- the program itself, and not its library, calls CreateThread and has a procedure for AddressOf
Private Function pvStartsThreads(uProgram As UcsProgram) As Boolean
    Dim lIdx            As Long
    Dim lPos            As Long
    Dim bCreates        As Boolean
    Dim bHasAddress     As Boolean

    For lIdx = 1 To uProgram.ProcedureCount
        With uProgram.Procedures(lIdx)
            lPos = IIf(.IsLibrary, .CodeSize, 0)
            Do While lPos < .CodeSize
                If .Code(lPos) = ucsOpcProcAddress Then
                    bHasAddress = True
                ElseIf .Code(lPos) = ucsOpcCallNative Then
                    bCreates = bCreates Or IsNativeFunction(CStr(.Constants(.Code(lPos + 1))), "kernel32", "CreateThread")
                End If
                lPos = lPos + 2 + (GetOpcodeOperand(.Code(lPos)) = ucsOpdNone)
            Loop
        End With
    Next
    pvStartsThreads = bCreates And bHasAddress
End Function

'--- what has compiled this program, for veb version
Public Function GetCompilerName() As String
    Dim hResource       As LongPtr
    Dim baName()        As Byte

    GetCompilerName = "Visual Basic 6.0"
    hResource = FindResource(App.hInstance, 1, StrPtr(STR_COMPILER))
    If hResource <> 0 Then
        ReDim baName(0 To SizeofResource(App.hInstance, hResource) - 1) As Byte
        Call CopyMemory(VarPtr(baName(0)), LockResource(LoadResource(App.hInstance, hResource)), UBound(baName) + 1)
        GetCompilerName = StrConv(baName, vbUnicode)
    End If
End Function

Public Function ReplaceExtension(sFile As String, sExtension As String) As String
    ReplaceExtension = sFile
    If InStrRev(sFile, ".") > InStrRev(sFile, "\") + 1 Then
        ReplaceExtension = Left$(sFile, InStrRev(sFile, ".") - 1)
    End If
    ReplaceExtension = ReplaceExtension & sExtension
End Function

'--- the lines as one text for the C compiler, which needs much memory for a large program. So they are released here
Private Sub pvTakeBytes(cLines As Collection, baText() As Byte)
    Dim vElem           As Variant
    Dim lSize           As Long
    Dim baLine()        As Byte
    Dim lPos            As Long

    For Each vElem In cLines
        lSize = lSize + Len(vElem) + 2
    Next
    ReDim baText(0 To lSize - 1) As Byte
    For Each vElem In cLines
        If LenB(vElem) <> 0 Then
            baLine = StrConv(vElem, vbFromUnicode)
            Call CopyMemory(VarPtr(baText(lPos)), VarPtr(baLine(0)), UBound(baLine) + 1)
            lPos = lPos + UBound(baLine) + 1
        End If
        baText(lPos) = ucsChrReturn
        baText(lPos + 1) = ucsChrLineFeed
        lPos = lPos + 2
    Next
    If lPos < lSize Then
        ReDim Preserve baText(0 To lPos - 1) As Byte
    End If
    Set cLines = Nothing
End Sub

'--- a large program in several temporary files, the one with the tables is the first. Other compilers than the one that comes
'--- with veb need much more memory and time for it in one file. VB_PART and VB_PARTS are explained in runtime.h
Private Function pvSaveParts(cLines As Collection, uLayout As UcsNativeLayout, ByVal lPartSize As Long, cFiles As Collection) As Boolean
    Dim uHead           As UcsTextBuffer
    Dim uMain           As UcsTextBuffer
    Dim uPart           As UcsTextBuffer
    Dim lLine           As Long
    Dim lUnit           As Long
    Dim vElem           As Variant
    Dim sMacro          As String
    Dim vFile           As Variant

    Set cFiles = New Collection
    lUnit = 1
    pvSaveParts = True
    For Each vElem In cLines
        lLine = lLine + 1
        If lLine <= uLayout.HeadEnd Then
            pvAddText uHead, CStr(vElem)
        ElseIf lLine <= uLayout.TablesEnd Or lLine > uLayout.UnitsEnd Then
            If uMain.Size = 0 Then
                pvStartText uMain, "#define VB_PARTS", uHead
            End If
            pvAddText uMain, CStr(vElem)
        Else
            If lLine = uLayout.FrameMacro Then
                sMacro = vElem
            ElseIf lUnit <= uLayout.UnitCount Then
                If uLayout.Units(lUnit) = lLine Then
                    lUnit = lUnit + 1
                    If uPart.Size > lPartSize Then
                        pvSaveParts = pvSaveParts And pvSaveText(uPart, cFiles)
                    End If
                End If
            End If
            If uPart.Size = 0 Then
                pvStartText uPart, "#define VB_PART", uHead
                If LenB(sMacro) <> 0 And lLine <> uLayout.FrameMacro Then
                    pvAddText uPart, sMacro
                End If
            End If
            pvAddText uPart, CStr(vElem)
        End If
    Next
    Set cLines = Nothing
    pvSaveParts = pvSaveParts And pvSaveText(uMain, cFiles, IsFirst:=True)
    pvSaveParts = pvSaveParts And pvSaveText(uPart, cFiles)
    If Not pvSaveParts Then
        For Each vFile In cFiles
            DeleteTemporaryFile CStr(vFile)
        Next
    End If
End Function

Private Sub pvStartText(uBuffer As UcsTextBuffer, sLine As String, uHead As UcsTextBuffer)
    pvAddText uBuffer, sLine
    pvReserve uBuffer, uHead.Size
    Call CopyMemory(VarPtr(uBuffer.Data(uBuffer.Size)), VarPtr(uHead.Data(0)), uHead.Size)
    uBuffer.Size = uBuffer.Size + uHead.Size
End Sub

Private Sub pvAddText(uBuffer As UcsTextBuffer, sLine As String)
    Dim baLine()        As Byte

    pvReserve uBuffer, Len(sLine) + 2
    If LenB(sLine) <> 0 Then
        baLine = StrConv(sLine, vbFromUnicode)
        Call CopyMemory(VarPtr(uBuffer.Data(uBuffer.Size)), VarPtr(baLine(0)), UBound(baLine) + 1)
        uBuffer.Size = uBuffer.Size + UBound(baLine) + 1
    End If
    uBuffer.Data(uBuffer.Size) = ucsChrReturn
    uBuffer.Data(uBuffer.Size + 1) = ucsChrLineFeed
    uBuffer.Size = uBuffer.Size + 2
End Sub

Private Sub pvReserve(uBuffer As UcsTextBuffer, ByVal lSize As Long)
    If uBuffer.Size = 0 Then
        ReDim uBuffer.Data(0 To LNG_PART_SIZE + lSize) As Byte
    ElseIf uBuffer.Size + lSize > UBound(uBuffer.Data) + 1 Then
        ReDim Preserve uBuffer.Data(0 To uBuffer.Size + uBuffer.Size \ 2 + lSize) As Byte
    End If
End Sub

'--- the buffer is empty after this
Private Function pvSaveText(uBuffer As UcsTextBuffer, cFiles As Collection, Optional ByVal IsFirst As Boolean) As Boolean
    Dim sFile           As String

    pvSaveText = True
    If uBuffer.Size > 0 Then
        ReDim Preserve uBuffer.Data(0 To uBuffer.Size - 1) As Byte
        pvSaveText = SaveTemporaryFile(uBuffer.Data, ".c", sFile, OwnName:=True)
        If pvSaveText Then
            If IsFirst And cFiles.Count > 0 Then
                cFiles.Add sFile, Before:=1
            Else
                cFiles.Add sFile
            End If
        End If
        Erase uBuffer.Data
        uBuffer.Size = 0
    End If
End Function

Private Function pvIsLargeCode(cLines As Collection) As Boolean
    Dim vElem           As Variant
    Dim lSize           As Long

    For Each vElem In cLines
        lSize = lSize + Len(vElem) + 2
        If lSize > LNG_MAX_CODE Then
            pvIsLargeCode = True
            Exit Function
        End If
    Next
End Function

'--- C code for the program, which a compiler turns into object files for the linker
Private Function pvCompileNative(uPackage As UcsPackage, uOptions As UcsBuildOptions, cFunctions As Collection, ByVal lBindings As Long, sText As String) As Boolean
    Dim cLines          As Collection
    Dim uLayout         As UcsNativeLayout
    Dim baCode()        As Byte
    Dim cFiles          As Collection
    Dim cObjects        As Collection
    Dim sObject         As String
    Dim bCompiled       As Boolean
    Dim vElem           As Variant
    Dim lCount          As Long

    Set cLines = New Collection
    ShareNativeClasses uPackage
    GenerateNativeCode uPackage.Program, cLines, uLayout, Unchecked:=uOptions.IsUnchecked, IsWindowed:=uPackage.IsWindowed, IsLibrary:=uOptions.IsLibrary, HasMemory:=uOptions.HasMemory, PoolSize:=IIf(lBindings = LNG_METHOD_ADDRESSES, 0, lBindings), FindLeaks:=uOptions.IsLeakTest, HasLines:=HasPdb()
    If LenB(uOptions.CodeFile) = 0 And CanCompileFiles(uOptions.Compiler) Then
        If pvIsLargeCode(cLines) Then
            '--- TCC cannot leave out the functions of the runtime that a part does not use
            If Not pvSaveParts(cLines, uLayout, IIf(IsBuiltInCompiler(uOptions.Compiler), LNG_BUILT_IN_PART_SIZE, LNG_PART_SIZE), cFiles) Then
                sText = Replace(STR_ERR_COMPILER, "%1", STR_ERR_TEMPORARY)
                Exit Function
            End If
        End If
    End If
    If cFiles Is Nothing Then
        pvTakeBytes cLines, baCode
    End If
    If LenB(uOptions.CodeFile) <> 0 Then
        pvCompileNative = WriteBinaryFile(uOptions.CodeFile, baCode, UBound(baCode) + 1)
        sText = IIf(pvCompileNative, uOptions.CodeFile, Replace(STR_ERR_WRITE, "%1", uOptions.CodeFile))
        Exit Function
    End If
    AddKnownFunction "kernel32", "GetProcAddress"
    AddKnownFunction "kernel32", "LoadLibraryA"
    AddKnownFunction "kernel32", "TlsAlloc"
    AddKnownFunction "kernel32", "TlsFree"
    AddKnownFunction "kernel32", "TlsSetValue"
    AddFunctionLinks cFunctions
    If cFiles Is Nothing Then
        bCompiled = CompileCode(baCode, uOptions.Compiler, uOptions.Arguments, uOptions.IsX64, sObject, sText)
        Set cObjects = New Collection
        cObjects.Add sObject
    Else
        bCompiled = CompileFiles(cFiles, uOptions.Compiler, uOptions.Arguments, uOptions.IsX64, cObjects, sText)
    End If
    If bCompiled Then
        sObject = cObjects.Item(1)
        uOptions.Compiler = pvAddCompilerName(sObject)
        pvCompileNative = True
        For Each vElem In cObjects
            If vElem <> sObject And pvCompileNative Then
                pvCompileNative = AddObjectFile(CStr(vElem), sText, IsPart:=True)
                lCount = lCount + 1
                ReportProgress "Linking", Share:=0.4 * lCount / cObjects.Count
            End If
        Next
        If pvCompileNative Then
            pvCompileNative = AddNativeObject(sObject, STR_NATIVE_START, sText)
        End If
        For Each vElem In cObjects
            DeleteTemporaryFile CStr(vElem)
        Next
        If Not pvCompileNative Then
            sText = Replace(STR_ERR_LINK, "%1", sText)
        End If
    Else
        sText = Replace(STR_ERR_COMPILER, "%1", sText)
    End If
End Function

'--- the text of runtime.h with the name and the version, as a resource. Two of the versions are one number
Private Function pvAddCompilerName(sObject As String) As String
    Dim baObject()      As Byte
    Dim lPos            As Long
    Dim sName           As String
    Dim aParts()        As String

    If Not ReadBinaryFile(sObject, baObject) Then
        Exit Function
    End If
    lPos = InStrB(baObject, StrConv(STR_COMPILER_MARK, vbFromUnicode))
    If lPos = 0 Then
        Exit Function
    End If
    lPos = lPos + Len(STR_COMPILER_MARK)
    sName = StrConv(MidB$(baObject, lPos, InStrB(lPos, baObject, ChrB$(0)) - lPos), vbUnicode)
    aParts = Split(sName, " ")
    If sName Like "Visual C++ #########*" Then
        sName = "Visual C++ " & Left$(aParts(2), 2) & "." & Mid$(aParts(2), 3, 2) & "." & Mid$(aParts(2), 5)
    ElseIf sName Like "TinyCC ###" Then
        sName = "TinyCC 0." & Mid$(sName, 8, 1) & "." & Mid$(sName, 9)
    End If
    pvAddCompilerName = sName
    baObject = StrConv(sName, vbFromUnicode)
    If Not HasResource(0, 1, KindName:=STR_COMPILER) Then
        AddResource 0, 1, baObject, UBound(baObject) + 1, KindName:=STR_COMPILER
    End If
End Function

'--- a resource from the file of the user with a place that is taken
Private Function pvFindReserved(ByVal bLibrary As Boolean, ByVal bIcon As Boolean, ByVal bManifest As Boolean) As String
    If HasResource(0, LNG_PACKAGE_RESOURCE, KindName:=STR_PACKAGE_TYPE) Then
        pvFindReserved = STR_PACKAGE_TYPE
    ElseIf bLibrary And HasResource(0, 1, KindName:=STR_TYPE_LIBRARY) Then
        pvFindReserved = STR_TYPE_LIBRARY
    ElseIf bIcon And HasResource(RT_GROUP_ICON, 1) Then
        pvFindReserved = "icon 1"
    ElseIf bManifest And HasResourceKind(RT_MANIFEST) Then
        pvFindReserved = "manifest"
    End If
End Function

'--- names and values, one after the other
Private Function pvGetVersionTexts(oCompiler As cCompiler, sOutput As String) As Collection
    Dim vElem           As Variant
    Dim sValue          As String

    Set pvGetVersionTexts = New Collection
    For Each vElem In Array("Comments", "CompanyName", "FileDescription", "FileVersion", "InternalName", "LegalCopyright", "LegalTrademarks", "OriginalFilename", "ProductName", "ProductVersion")
        Select Case vElem
        Case "FileDescription"
            sValue = oCompiler.frGetSetting("FileDescription")
            If LenB(sValue) = 0 Then
                sValue = oCompiler.frGetSetting("Title")
            End If
        Case "FileVersion", "ProductVersion"
            sValue = oCompiler.frGetSetting("Version")
        Case "InternalName"
            sValue = ReplaceExtension(Mid$(sOutput, InStrRev(sOutput, "\") + 1), vbNullString)
        Case "OriginalFilename"
            sValue = Mid$(sOutput, InStrRev(sOutput, "\") + 1)
        Case Else
            sValue = oCompiler.frGetSetting(CStr(vElem))
        End Select
        If LenB(sValue) <> 0 Then
            pvGetVersionTexts.Add vElem
            pvGetVersionTexts.Add sValue
        End If
    Next
End Function

'--- error messages show the files without the folder of the first one
Private Sub pvShortenFiles(uProgram As UcsProgram)
    Dim sFolder         As String
    Dim lIdx            As Long
    Dim sFile           As String

    sFolder = GetFullPath(uProgram.Files(1))
    sFolder = Left$(sFolder, InStrRev(sFolder, "\"))
    For lIdx = 1 To UBound(uProgram.Files)
        If Not IsLibraryFile(uProgram.Files(lIdx)) Then
            sFile = GetFullPath(uProgram.Files(lIdx))
            If StrComp(Left$(sFile, Len(sFolder)), sFolder, vbTextCompare) = 0 Then
                uProgram.Files(lIdx) = Mid$(sFile, Len(sFolder) + 1)
            Else
                uProgram.Files(lIdx) = Mid$(sFile, InStrRev(sFile, "\") + 1)
            End If
        End If
    Next
End Sub

'--- procedures of the standard library that the program does not reach become empty, with the same numbers
Private Sub pvRemoveUnused(uProgram As UcsProgram)
    Dim baUsed()        As Byte
    Dim aWaiting()      As Long
    Dim lWaiting        As Long
    Dim lIdx            As Long
    Dim lType           As Long
    Dim uEmpty          As UcsProcedure

    ReDim baUsed(0 To uProgram.ProcedureCount) As Byte
    ReDim aWaiting(0 To uProgram.ProcedureCount) As Long
    For lIdx = 1 To uProgram.ProcedureCount
        If Not uProgram.Procedures(lIdx).IsLibrary Or lIdx = uProgram.StartProcedure Then
            pvUseProcedure lIdx, baUsed, aWaiting, lWaiting
        End If
    Next
    pvUseProcedure FindReportProcedure(uProgram), baUsed, aWaiting, lWaiting
    pvUseProcedure FindRegisterProcedure(uProgram), baUsed, aWaiting, lWaiting
    For lType = LNG_TYPE_FIRST To UBound(uProgram.Types)
        For lIdx = 1 To uProgram.Types(lType).MethodCount
            pvUseProcedure uProgram.Types(lType).Methods(lIdx).Procedure, baUsed, aWaiting, lWaiting
            pvUseProcedure uProgram.Types(lType).Methods(lIdx).Foreign, baUsed, aWaiting, lWaiting
        Next
        pvUseProcedure uProgram.Types(lType).Initialize, baUsed, aWaiting, lWaiting
        pvUseProcedure uProgram.Types(lType).Terminate, baUsed, aWaiting, lWaiting
    Next
    Do While lWaiting > 0
        lWaiting = lWaiting - 1
        pvUseCalled uProgram, uProgram.Procedures(aWaiting(lWaiting)), baUsed, aWaiting, lWaiting
    Loop
    uEmpty.ResultSlot = -1
    ReDim uEmpty.Code(0 To 0) As Long
    For lIdx = 1 To uProgram.ProcedureCount
        If baUsed(lIdx) = 0 Then
            uProgram.Procedures(lIdx) = uEmpty
        Else
            pvClearNames uProgram.Procedures(lIdx)
        End If
    Next
End Sub

Private Sub pvUseProcedure(ByVal lProcedure As Long, baUsed() As Byte, aWaiting() As Long, lWaiting As Long)
    If lProcedure > 0 And lProcedure <= UBound(baUsed) Then
        If baUsed(lProcedure) = 0 Then
            baUsed(lProcedure) = 1
            aWaiting(lWaiting) = lProcedure
            lWaiting = lWaiting + 1
        End If
    End If
End Sub

Private Sub pvUseCalled(uProgram As UcsProgram, uProcedure As UcsProcedure, baUsed() As Byte, aWaiting() As Long, lWaiting As Long)
    Dim lPos            As Long
    Dim vElem           As Variant

    Do While lPos < uProcedure.CodeSize
        For Each vElem In FindInstructionProcedures(uProgram, uProcedure.Code(lPos))
            pvUseProcedure CLng(vElem), baUsed, aWaiting, lWaiting
        Next
        Select Case GetOpcodeOperand(uProcedure.Code(lPos))
        Case ucsOpdNone
            lPos = lPos + 1
        Case ucsOpdBuiltin
            pvUseProcedure FindRuntimeProcedure(uProgram, uProcedure.Code(lPos + 1)), baUsed, aWaiting, lWaiting
            lPos = lPos + 2
        Case ucsOpdProc
            pvUseProcedure uProcedure.Code(lPos + 1), baUsed, aWaiting, lWaiting
            lPos = lPos + 2
        Case Else
            lPos = lPos + 2
        End Select
    Loop
End Sub

'--- those of the parameters are needed for calls by name
Private Sub pvClearNames(uProcedure As UcsProcedure)
    Dim lIdx            As Long

    For lIdx = uProcedure.ParamCount To uProcedure.LocalCount - 1
        uProcedure.Locals(lIdx).Name = vbNullString
    Next
End Sub

'--- 0 if the text is not such a number
Private Function pvGetAddressCount(sText As String) As Long
    If Len(sText) <= Len(CStr(LNG_MAX_ADDRESSES)) And Not sText Like "*[!0-9]*" Then
        pvGetAddressCount = CLng(sText)
        If pvGetAddressCount > LNG_MAX_ADDRESSES Then
            pvGetAddressCount = 0
        End If
    End If
End Function

'--- functions of object files get their numbers, and the procedures used with AddressOf are counted. How many addresses
'--- methods need is not known, because each object has its own
Private Sub pvCollectNative(uProgram As UcsProgram, cFunctions As Collection, lCallbacks As Long, lBindings As Long)
    Dim baCallbacks()   As Byte
    Dim lIdx            As Long
    Dim lPos            As Long

    ReDim baCallbacks(0 To uProgram.ProcedureCount) As Byte
    For lIdx = 1 To uProgram.ProcedureCount
        lPos = 0
        With uProgram.Procedures(lIdx)
            Do While lPos < .CodeSize
                If .Code(lPos) = ucsOpcProcAddress Then
                    lCallbacks = lCallbacks + 1 - baCallbacks(.Code(lPos + 1))
                    baCallbacks(.Code(lPos + 1)) = 1
                ElseIf .Code(lPos) = ucsOpcMethodAddress Then
                    lBindings = LNG_METHOD_ADDRESSES
                ElseIf .Code(lPos) = ucsOpcCallNative Then
                    .Constants(.Code(lPos + 1)) = pvNumberFunction(CStr(.Constants(.Code(lPos + 1))), cFunctions)
                End If
                lPos = lPos + 2 + (GetOpcodeOperand(.Code(lPos)) = ucsOpdNone)
            Loop
        End With
    Next
End Sub

'--- the largest number of methods in an interface that a class implements
Private Function pvCountMethods(uProgram As UcsProgram) As Long
    Dim lIdx            As Long

    For lIdx = LNG_TYPE_FIRST To UBound(uProgram.Types)
        If uProgram.Types(lIdx).ObjectField <> 0 And pvCountMethods < LNG_DEFAULT_METHODS Then
            '--- see AddDefaultMethods
            pvCountMethods = LNG_DEFAULT_METHODS
        End If
        If uProgram.Types(lIdx).SlotCount > 0 And pvCountMethods < LNG_DEFAULT_METHODS + uProgram.Types(lIdx).SlotCount Then
            '--- see PrepareTables
            pvCountMethods = LNG_DEFAULT_METHODS + uProgram.Types(lIdx).SlotCount
        End If
        If uProgram.Types(lIdx).FirstMethod <> 0 And uProgram.Types(lIdx).MethodCount > pvCountMethods Then
            pvCountMethods = uProgram.Types(lIdx).MethodCount
        End If
    Next
End Function

'--- the text of a call is described in mdNative.AddNativeCall
Private Function pvNumberFunction(sCall As String, cFunctions As Collection) As String
    Dim aParts()        As String
    Dim lIdx            As Long
    Dim vElem           As Variant

    aParts = Split(sCall, "|")
    If aParts(3) = STR_LINKED_LIBRARY Then
        For Each vElem In cFunctions
            If vElem = aParts(2) Then
                Exit For
            End If
            lIdx = lIdx + 1
        Next
        If lIdx = cFunctions.Count Then
            cFunctions.Add aParts(2)
        End If
        aParts(2) = lIdx
    End If
    pvNumberFunction = Join(aParts, "|")
End Function

'--- the classes that other programs can use, and a type library with them. Methods is the largest number of methods in a
'--- class or in an interface
Private Function pvShareClasses(uPackage As UcsPackage, sLibrary As String, lMethods As Long, sText As String) As Boolean
    Dim lIdx            As Long
    Dim sFile           As String
    Dim baData()        As Byte
    Dim hResult         As Long

    uPackage.LibraryName = pvGetLibraryName(ReplaceExtension(sLibrary, vbNullString))
    uPackage.LibraryId = pvMakeGuid(uPackage.LibraryName)
    ReDim uPackage.Classes(0 To UBound(uPackage.Program.Types)) As UcsSharedClassType
    For lIdx = LNG_TYPE_FIRST To UBound(uPackage.Program.Types)
        If uPackage.Program.Types(lIdx).Kind = ucsKndClass And uPackage.Program.Types(lIdx).IsExposed Then
            uPackage.ClassCount = uPackage.ClassCount + 1
            pvAddSharedClass uPackage, uPackage.Classes(uPackage.ClassCount), lIdx
            If uPackage.Classes(uPackage.ClassCount).MemberCount > lMethods Then
                lMethods = uPackage.Classes(uPackage.ClassCount).MemberCount
            End If
        End If
    Next
    If uPackage.ClassCount = 0 Then
        sText = STR_ERR_NO_CLASSES
        Exit Function
    End If
    For lIdx = 1 To uPackage.ClassCount
        If Not pvDescribeClass(uPackage, lIdx, sText) Then
            Exit Function
        End If
    Next
    '--- the name of the output keeps two builds at the same time apart
    baData = sLibrary & uPackage.LibraryId & Timer
    If SaveTemporaryFile(baData, ".tlb", sFile, OwnName:=True) Then
        hResult = SaveTypeLibrary(uPackage, sFile)
        If hResult = 0 And ReadBinaryFile(sFile, baData) Then
            AddResource 0, 1, baData, UBound(baData) + 1, KindName:=STR_TYPE_LIBRARY
            pvShareClasses = True
        End If
        DeleteTemporaryFile sFile
    End If
    If Not pvShareClasses Then
        sText = Replace(STR_ERR_TYPE_LIBRARY, "%1", Hex$(hResult))
    End If
End Function

'--- the name of a library follows the same rules as other names
Private Function pvGetLibraryName(sName As String) As String
    Dim lIdx            As Long

    pvGetLibraryName = sName
    For lIdx = 1 To Len(sName)
        If Not Mid$(sName, lIdx, 1) Like "[0-9A-Za-z_]" Then
            Mid$(pvGetLibraryName, lIdx, 1) = "_"
        End If
    Next
    If Not pvGetLibraryName Like "[A-Za-z]*" Then
        pvGetLibraryName = "Lib" & pvGetLibraryName
    End If
End Function

Private Sub pvAddSharedClass(uPackage As UcsPackage, uClass As UcsSharedClassType, ByVal lType As Long)
    Dim lIdx            As Long
    Dim lMember         As Long
    Dim lFirst          As Long
    Dim eSlot           As UcsDataTypeEnum

    With uPackage.Program.Types(lType)
        uClass.DataType = lType
        uClass.Name = .Name
        uClass.IsCreatable = Not .IsNotCreatable
        uClass.ClassId = pvMakeGuid(uPackage.LibraryName & "." & .Name)
        For lIdx = 1 To .MethodCount
            If .Methods(lIdx).IsPublic Then
                '--- both parts of a property have the same number
                For lFirst = 1 To lIdx - 1
                    If .Methods(lFirst).IsPublic Then
                        If StrComp(.Methods(lFirst).Name, .Methods(lIdx).Name, vbTextCompare) = 0 Then
                            Exit For
                        End If
                    End If
                Next
                lMember = lFirst
                If .Methods(lIdx).IsEnumerator Then
                    lMember = DISPID_NEWENUM
                ElseIf .Methods(lIdx).IsDefault Or .Methods(lFirst).IsDefault Then
                    lMember = 0
                End If
                pvAddSharedMember uClass, lMember, lIdx, .Methods(lIdx).Kind
            End If
        Next
        For lIdx = 1 To .FieldCount
            If .Fields(lIdx).IsPublic Then
                lMember = LNG_FIELD_ID + lIdx
                eSlot = GetSlotType(uPackage.Program.Types, .Fields(lIdx).DataType)
                pvAddSharedMember uClass, lMember, lMember, ucsMbrGet
                If eSlot <> ucsTypObj Then
                    pvAddSharedMember uClass, lMember, lMember, ucsMbrLet
                End If
                If eSlot = ucsTypObj Or eSlot = ucsTypVar Then
                    pvAddSharedMember uClass, lMember, lMember, ucsMbrSet
                End If
            End If
        Next
    End With
End Sub

Private Sub pvAddSharedMember(uClass As UcsSharedClassType, ByVal lMember As Long, ByVal lTarget As Long, ByVal eKind As UcsMemberEnum)
    ReDim Preserve uClass.Members(0 To uClass.MemberCount) As Long
    ReDim Preserve uClass.Targets(0 To uClass.MemberCount) As Long
    ReDim Preserve uClass.Kinds(0 To uClass.MemberCount) As UcsMemberEnum
    uClass.Members(uClass.MemberCount) = lMember
    uClass.Targets(uClass.MemberCount) = lTarget
    uClass.Kinds(uClass.MemberCount) = eKind
    uClass.MemberCount = uClass.MemberCount + 1
End Sub

'--- the id of its interface changes with any change of the methods, so programs that were compiled with the old ones
'--- do not call the wrong method
Private Function pvDescribeClass(uPackage As UcsPackage, ByVal lClass As Long, sText As String) As Boolean
    Dim sMembers        As String
    Dim lSlot           As Long
    Dim uMember         As UcsProcedure
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum

    sMembers = uPackage.LibraryName & "." & uPackage.Classes(lClass).Name
    If uPackage.Classes(lClass).MemberCount = 0 Then
        '--- the id of the class itself is made from the name alone
        sMembers = sMembers & "|"
    End If
    For lSlot = 0 To uPackage.Classes(lClass).MemberCount - 1
        GetSharedMember uPackage, lClass, lSlot, uMember
        sMembers = sMembers & "|" & uPackage.Classes(lClass).Members(lSlot) & " " & uPackage.Classes(lClass).Kinds(lSlot) & " " & uMember.Name
        For lIdx = 0 To UBound(uMember.Locals)
            eType = uMember.Locals(lIdx).DataType
            If lIdx < uMember.ParamCount Or lIdx = uMember.ResultSlot Then
                If Not pvIsSharedType(uPackage, eType) Then
                    sText = Replace(Replace(STR_ERR_SHARED_TYPE, "%1", uPackage.Classes(lClass).Name & "." & uMember.Name), "%2", FormatTypeName(uPackage.Program.Types, eType))
                    Exit Function
                End If
                sMembers = sMembers & "," & FormatTypeName(uPackage.Program.Types, eType) & Abs(uMember.Locals(lIdx).IsByRef) & Abs(uMember.Locals(lIdx).IsOptional) & Abs(uMember.Locals(lIdx).IsParamArray)
            End If
        Next
    Next
    uPackage.Classes(lClass).InterfaceId = pvMakeGuid(sMembers)
    pvDescribeClass = True
End Function

Private Function pvIsSharedType(uPackage As UcsPackage, ByVal eType As UcsDataTypeEnum) As Boolean
    Select Case GetSlotType(uPackage.Program.Types, eType)
    Case ucsTypRec
        pvIsSharedType = False
    Case ucsTypArr
        pvIsSharedType = (uPackage.Program.Types(eType).DimCount = 0)
        If pvIsSharedType Then
            pvIsSharedType = pvIsSharedType(uPackage, uPackage.Program.Types(eType).ElementType)
        End If
    Case Else
        pvIsSharedType = True
    End Select
End Function

'--- the same text gives the same GUID on any computer
Private Function pvMakeGuid(sText As String) As String
    Const LNG_STATE     As Long = 88
    Const LNG_HASH      As Long = 16
    Dim baContext(0 To LNG_STATE + LNG_HASH - 1) As Byte
    Dim sUpper          As String
    Dim lIdx            As Long
    Dim sHex            As String

    sUpper = UCase$(sText)
    Call MD5Init(VarPtr(baContext(0)))
    Call MD5Update(VarPtr(baContext(0)), StrPtr(sUpper), LenB(sUpper))
    Call MD5Final(VarPtr(baContext(0)))
    '--- the result is after the state
    For lIdx = LNG_STATE To LNG_STATE + LNG_HASH - 1
        sHex = sHex & Right$("0" & Hex$(baContext(lIdx)), 2)
    Next
    '--- the version and the variant of a GUID made from a name
    Mid$(sHex, 13, 1) = "3"
    Mid$(sHex, 17, 1) = Mid$("89AB", (baContext(LNG_STATE + 8) And 3) + 1, 1)
    pvMakeGuid = "{" & Left$(sHex, 8) & "-" & Mid$(sHex, 9, 4) & "-" & Mid$(sHex, 13, 4) & "-" & Mid$(sHex, 17, 4) & "-" & Mid$(sHex, 21) & "}"
End Function
