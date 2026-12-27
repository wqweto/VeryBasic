Attribute VB_Name = "mdBuild"
'=========================================================================
'
' VeryBasic
'
' Makes an EXE from a compiled program and a stub
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

'--- Output is empty for a file beside the source
Public Type UcsBuildOptions
    Output              As String
    IsLibrary           As Boolean
    IsWindowed          As Boolean
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_PROGRAM_STUB          As String = "stub.exe"
Private Const STR_PROGRAM_EXTENSION     As String = ".exe"
Private Const STR_ERR_NO_STUB           As String = "error: cannot find '%1', it has to be beside veb.exe"
Private Const STR_ERR_ICON              As String = "error: cannot use '%1' as an icon"
Private Const STR_ERR_LINK              As String = "error: cannot link: %1"
Private Const STR_ERR_WRITE             As String = "error: cannot write '%1'"

'=========================================================================
' Functions
'=========================================================================

'--- after the compiler has finished without errors. Text is the path of the file, or what is wrong
Public Function BuildProgram(oCompiler As cCompiler, uOptions As UcsBuildOptions, sText As String) As Boolean
    Dim uPackage        As UcsPackage
    Dim cFunctions      As Collection
    Dim lCallbacks      As Long
    Dim sSource         As String
    Dim sOutput         As String
    Dim baStub()        As Byte
    Dim uMessage        As UcsMessage
    Dim baImage()       As Byte

    oCompiler.frGetProgram uPackage.Program
    sSource = GetFullPath(uPackage.Program.Files(1))
    sOutput = uOptions.Output
    If LenB(sOutput) = 0 Then
        sOutput = pvReplaceExtension(sSource, STR_PROGRAM_EXTENSION)
    ElseIf InStr(Mid$(sOutput, InStrRev(sOutput, "\") + 1), ".") = 0 Then
        sOutput = sOutput & STR_PROGRAM_EXTENSION
    End If
    If Not pvReadStub(STR_PROGRAM_STUB, baStub) Then
        sText = Replace(STR_ERR_NO_STUB, "%1", STR_PROGRAM_STUB)
        Exit Function
    End If
    InitResources
    If LenB(oCompiler.frGetSetting("Icon")) <> 0 Then
        If Not AddIconFile(CombinePath(sSource, oCompiler.frGetSetting("Icon"))) Then
            sText = Replace(STR_ERR_ICON, "%1", oCompiler.frGetSetting("Icon"))
            Exit Function
        End If
    End If
    AddVersionInfo oCompiler.frGetSetting("Version"), uOptions.IsLibrary, pvGetVersionTexts(oCompiler, sOutput)
    uPackage.Title = oCompiler.frGetSetting("Title")
    If LenB(uPackage.Title) = 0 Then
        uPackage.Title = pvReplaceExtension(Mid$(sOutput, InStrRev(sOutput, "\") + 1), vbNullString)
    End If
    uPackage.IsWindowed = uOptions.IsWindowed
    pvShortenFiles uPackage.Program
    pvRemoveUnused uPackage.Program
    Set cFunctions = New Collection
    pvCollectNative uPackage.Program, cFunctions, lCallbacks
    WritePackage uMessage, uPackage
    AddResource RT_RCDATA, LNG_PACKAGE_RESOURCE, uMessage.Buffer, uMessage.Size
    If Not LinkProgram(baStub, cFunctions, lCallbacks, uOptions.IsWindowed, baImage, sText) Then
        sText = Replace(STR_ERR_LINK, "%1", sText)
        Exit Function
    End If
    If Not WriteBinaryFile(sOutput, baImage, UBound(baImage) + 1) Then
        sText = Replace(STR_ERR_WRITE, "%1", sOutput)
        Exit Function
    End If
    sText = GetFullPath(sOutput)
    BuildProgram = True
End Function

Private Function pvReplaceExtension(sFile As String, sExtension As String) As String
    pvReplaceExtension = sFile
    If InStrRev(sFile, ".") > InStrRev(sFile, "\") + 1 Then
        pvReplaceExtension = Left$(sFile, InStrRev(sFile, ".") - 1)
    End If
    pvReplaceExtension = pvReplaceExtension & sExtension
End Function

'--- beside veb.exe, or where it is when veb runs in another way
Private Function pvReadStub(sName As String, baStub() As Byte) As Boolean
    Dim vElem           As Variant

    For Each vElem In Array("\", "\..\", "\..\..\bin\")
        If ReadBinaryFile(App.Path & vElem & sName, baStub) Then
            pvReadStub = True
            Exit Function
        End If
    Next
End Function

'--- names and values, one after the other
Private Function pvGetVersionTexts(oCompiler As cCompiler, sOutput As String) As Collection
    Dim vElem           As Variant
    Dim sValue          As String

    Set pvGetVersionTexts = New Collection
    For Each vElem In Array("Comments", "CompanyName", "FileDescription", "FileVersion", "InternalName", "LegalCopyright", "OriginalFilename", "ProductName", "ProductVersion")
        Select Case vElem
        Case "FileDescription"
            sValue = oCompiler.frGetSetting("Title")
        Case "FileVersion", "ProductVersion"
            sValue = oCompiler.frGetSetting("Version")
        Case "InternalName"
            sValue = pvReplaceExtension(Mid$(sOutput, InStrRev(sOutput, "\") + 1), vbNullString)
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
    For lType = LNG_TYPE_FIRST To UBound(uProgram.Types)
        For lIdx = 1 To uProgram.Types(lType).MethodCount
            pvUseProcedure uProgram.Types(lType).Methods(lIdx).Procedure, baUsed, aWaiting, lWaiting
        Next
        pvUseProcedure uProgram.Types(lType).Initialize, baUsed, aWaiting, lWaiting
        pvUseProcedure uProgram.Types(lType).Terminate, baUsed, aWaiting, lWaiting
    Next
    Do While lWaiting > 0
        lWaiting = lWaiting - 1
        pvUseCalled uProgram.Procedures(aWaiting(lWaiting)), baUsed, aWaiting, lWaiting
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

Private Sub pvUseCalled(uProcedure As UcsProcedure, baUsed() As Byte, aWaiting() As Long, lWaiting As Long)
    Dim lPos            As Long

    Do While lPos < uProcedure.CodeSize
        Select Case GetOpcodeOperand(uProcedure.Code(lPos))
        Case ucsOpdNone
            lPos = lPos + 1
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

'--- functions of object files get their numbers, and the procedures used with AddressOf are counted
Private Sub pvCollectNative(uProgram As UcsProgram, cFunctions As Collection, lCallbacks As Long)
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
                ElseIf .Code(lPos) = ucsOpcCallNative Then
                    .Constants(.Code(lPos + 1)) = pvNumberFunction(CStr(.Constants(.Code(lPos + 1))), cFunctions)
                End If
                lPos = lPos + 2 + (GetOpcodeOperand(.Code(lPos)) = ucsOpdNone)
            Loop
        End With
    Next
End Sub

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
