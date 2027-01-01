Attribute VB_Name = "mdProjectImport"
'=========================================================================
'
' VeryBasic
'
' veb import: makes .veb files from a VB6 project or a group of projects. What
' cannot be converted is listed, the rest is found by compiling the result
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Function CreateDirectory Lib "kernel32" Alias "CreateDirectoryW" (ByVal lpPathName As LongPtr, ByVal lpSecurityAttributes As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

'--- files
Private Const STR_START_FILE            As String = "main"
Private Const STR_OTHER_START           As String = "start"
Private Const STR_START_PROJECT         As String = "startupproject"
Private Const STR_GROUP                 As String = ".vbg"
Private Const STR_EXTENSION             As String = ".veb"
Private Const STR_DESIGNER              As String = ".designer"
Private Const STR_FORMS                 As String = "std\Forms.veb"
Private Const STR_MDI_FORM              As String = "Begin VB.MDIForm "
Private Const STR_OLE_CONTROL           As String = "Begin VB.OLE "
Private Const STR_OLE_FILE              As String = "std\OleContainer.veb"
Private Const STR_MDI_CHILD             As String = "MDIChild "
Private Const LNG_MAX_NAME              As Long = 64
'--- libraries
Private Const STR_CONTROLS              As String = "Import ""std\%1.veb"""
Private Const STR_CONTROL_FILES         As String = "|comctl32.ocx=ComctlLib|mscomctl.ocx=ComctlLib|comct232.ocx=MSComCtl2|mscomct2.ocx=MSComCtl2|comdlg32.ocx=MSComDlg|richtx32.ocx=RichTextLib|"
Private Const STR_LIBRARY_NAMES         As String = "|comctllib=ComctlLib|mscomctllib=ComctlLib|comctl2=MSComCtl2|mscomctl2=MSComCtl2|richtextlib=RichTextLib|"
Private Const STR_CONSTANTS             As String = "|lvw|tvw|tbr|sbr|img|tab|sld|prg|cdl|rtf|cc2|dtp|mvw|fsb|"
Private Const STR_STDOLE                As String = "{00020430-0000-0000-C000-000000000046}"
Private Const STR_CONTROL_LIBRARIES     As String = "ComctlLib MSComCtl2 RichTextLib MSComDlg"
Private Const STR_FORM_MEMBERS          As String = " borderstyle clipcontrols controlbox currentx currenty drawmode drawstyle drawwidth fillcolor fillstyle forecolor hasdc hdc image keypreview maxbutton minbutton palette palettemode scalemode showintaskbar "
'--- source
Private Const STR_RUNTIME               As String = """msvbvm60"""
Private Const STR_RUNTIME_OLD           As String = """msvbvm50*"""
Private Const STR_TYPE_LIBRARY          As String = ".tlb"
Private Const STR_NO_VBA7               As String = "#If Win64 = 0 Then" & vbCrLf & "#Const VBA7 = 0" & vbCrLf & "#End If" & vbCrLf
Private Const STR_CREATE_WORDS          As String = "CreateObject( CLSIDFromProgID( Controls.Add( Licenses.Add"
Private Const STR_DEF_WORDS             As String = "defbool defbyte defint deflng defcur defsng defdbl defdate defstr defobj defvar"
Private Const STR_DEF_TYPES             As String = "Boolean Byte Integer Long Currency Single Double Date String Object Variant"
'--- subclassing code
Private Const STR_CALL_PROC             As String = "CallWindowProc"
Private Const STR_OBJECT_ADDRESS        As String = "ObjPtr("
Private Const STR_WINDOW_FUNCTIONS      As String = "GetWindowLong|SetWindowLong"
'--- messages
Private Const STR_IMPORTED              As String = "%1 created, source files: %2"
Private Const STR_DECLARED              As String = "%1: declared variables: %2"
Private Const STR_PROBLEMS              As String = "Places to change: %1"
Private Const STR_NOT_IMPORTED          As String = "%1: not imported, %2"
Private Const STR_REASON_OCX            As String = "its controls are not registered on this computer"
Private Const STR_REASON_PROJECT        As String = "the project cannot be read"
Private Const STR_REASON_UNUSED         As String = "the program does not use this project"
Private Const STR_REASON_READ           As String = "the file cannot be read"
Private Const STR_REASON_RESOURCE       As String = "it is not a 32-bit resource file"
'--- errors
Private Const STR_ERR_NO_PROJECT        As String = "error: a project is missing, for example 'veb import shop.vbp'"
Private Const STR_ERR_NO_START          As String = "error: %1 has no project that can be read"
Private Const STR_ERR_READ              As String = "error: cannot read %1"
Private Const STR_ERR_WRITE             As String = "error: cannot write %1"
Private Const STR_ERR_CREATE            As String = "error: cannot create %1"

'--- edits
Private m_aEdits()                  As UcsEditType
Private m_lEdits                    As Long
'--- group of projects
Private m_aMembers()                As UcsMemberType
Private m_lMembers                  As Long

Private Enum UcsMemberEnum
    ucsMemFound
    ucsMemUsed
    ucsMemReady
End Enum

'--- a project of the group. Output is the name of the file that VB6 makes from it
Private Type UcsMemberType
    File                As String
    Name                As String
    Output              As String
    Text                As String
    State               As UcsMemberEnum
End Type

'--- Names are those of the files in the folder of the project, Files all of the program. Projects has the name of each project
'--- that it uses and its number in the group, as in FindPair. IsImported is set for these projects
Private Type UcsProjectType
    File                As String
    Name                As String
    Folder              As String
    Settings            As Collection
    Sources             As Collection
    Libraries           As Collection
    LibraryFiles        As Collection
    Notes               As Collection
    Names               As Collection
    Files               As Collection
    Conditions          As String
    ResourceFile        As String
    StartFile           As String
    Projects            As String
    Named               As String
    Texts               As Collection
    Imports             As String
    StartModule         As String
    StartForm           As String
    MdiForm             As String
    FirstForm           As String
    ClassNames          As String
    TypeNames           As String
    Members             As String
    HasStartup          As Boolean
    HasForms            As Boolean
    UsesForms           As Boolean
    Controls            As String
    ControlLibraries    As String
    ControlFiles        As Collection
    IsLibrary           As Boolean
    IsImported          As Boolean
    HasMain             As Boolean
    IsNamed             As Boolean
    IsConsole           As Boolean
    IsLargeAddress      As Boolean
End Type

'--- a part of the source that is replaced, with Size 0 the text is only added
Private Type UcsEditType
    Position            As Long
    Size                As Long
    Text                As String
End Type

'=========================================================================
' Functions
'=========================================================================

'--- True if the new program compiles. Without a folder it gets the name of the project. The projects that it uses go to folders
'--- in its own
Public Function ImportProject(sProject As String, sFolder As String) As Boolean
    Dim uProject        As UcsProjectType
    Dim sText           As String
    Dim vElem           As Variant
    Dim lMember         As Long

    If LenB(sProject) = 0 Then
        WriteErrorOutput STR_ERR_NO_PROJECT & vbCrLf
        Exit Function
    End If
    If Not pvReadSource(GetFullPath(sProject), sText) Then
        WriteErrorOutput Replace(STR_ERR_READ, "%1", sProject) & vbCrLf
        Exit Function
    End If
    uProject.Folder = sFolder
    If LenB(sFolder) = 0 Then
        uProject.Folder = pvGetBaseName(sProject)
    End If
    uProject.StartFile = STR_START_FILE
    Set uProject.Notes = New Collection
    Set uProject.Files = New Collection
    Set uProject.Texts = New Collection
    m_lMembers = 0
    If LCase$(Right$(sProject, Len(STR_GROUP))) = STR_GROUP Then
        lMember = pvReadGroup(uProject, GetFullPath(sProject), sText)
        If lMember = 0 Then
            WriteErrorOutput Replace(STR_ERR_NO_START, "%1", sProject) & vbCrLf
            Exit Function
        End If
    Else
        lMember = pvAddMember(GetFullPath(sProject), sText)
    End If
    If Not pvImportMember(uProject, lMember) Then
        Exit Function
    End If
    WriteOutput Replace(Replace(STR_IMPORTED, "%1", uProject.Folder & "\" & uProject.StartFile & STR_EXTENSION), "%2", uProject.Files.Count - pvCountImported()) & vbCrLf
    For lMember = 1 To m_lMembers
        If m_aMembers(lMember).State = ucsMemFound Then
            pvAddNote uProject, Mid$(m_aMembers(lMember).File, InStrRev(m_aMembers(lMember).File, "\") + 1), STR_REASON_UNUSED
        End If
    Next
    For Each vElem In uProject.Notes
        WriteOutput vElem & vbCrLf
    Next
    ImportProject = pvCheckResult(uProject)
End Function

Private Function pvImportMember(uProject As UcsProjectType, ByVal lMember As Long) As Boolean
    Dim sText           As String
    Dim vElem           As Variant

    m_aMembers(lMember).State = ucsMemUsed
    uProject.File = m_aMembers(lMember).File
    '--- a copy, because the references can add members
    sText = m_aMembers(lMember).Text
    pvReadProject uProject, sText
    If CreateDirectory(StrPtr(GetFullPath(uProject.Folder)), 0) = 0 Then
        WriteErrorOutput Replace(STR_ERR_CREATE, "%1", uProject.Folder) & vbCrLf
        Exit Function
    End If
    For Each vElem In uProject.ControlFiles
        If Not pvWriteFile(uProject, CStr(vElem(0)), CStr(vElem(1))) Then
            Exit Function
        End If
    Next
    For Each vElem In uProject.Sources
        If Not pvImportSource(uProject, CStr(vElem)) Then
            Exit Function
        End If
    Next
    If Not pvImportUsed(uProject) Then
        Exit Function
    ElseIf Not uProject.IsImported Then
        Do While pvFindNamed(uProject)
            If Not pvImportUsed(uProject) Then
                Exit Function
            End If
        Loop
    End If
    If Not pvImportResources(uProject) Then
        Exit Function
    End If
    If Not pvCopyLibraries(uProject) Then
        Exit Function
    End If
    pvImportMember = pvWriteFile(uProject, uProject.StartFile, pvGetStartText(uProject))
    m_aMembers(lMember).State = ucsMemReady
End Function

'--- the projects that this one uses. All of them are in folders next to each other in that of the program
Private Function pvImportUsed(uProject As UcsProjectType) As Boolean
    Dim uOther          As UcsProjectType
    Dim uEmpty          As UcsProjectType
    Dim vElem           As Variant
    Dim lMember         As Long
    Dim sRoot           As String

    sRoot = uProject.Folder
    If uProject.IsImported Then
        sRoot = Left$(sRoot, InStrRev(sRoot, "\") - 1)
    End If
    For Each vElem In Split(uProject.Projects, "|")
        If LenB(vElem) <> 0 Then
            lMember = Split(vElem, "=")(1)
            If m_aMembers(lMember).State = ucsMemFound Then
                uOther = uEmpty
                uOther.IsImported = True
                uOther.StartFile = m_aMembers(lMember).Name
                uOther.Folder = sRoot & "\" & m_aMembers(lMember).Name
                Set uOther.Notes = uProject.Notes
                Set uOther.Files = uProject.Files
                Set uOther.Texts = uProject.Texts
                If Not pvImportMember(uOther, lMember) Then
                    Exit Function
                End If
            End If
        End If
    Next
    pvImportUsed = True
End Function

Private Function pvCountImported() As Long
    Dim lIdx            As Long

    For lIdx = 1 To m_lMembers
        If m_aMembers(lIdx).State = ucsMemReady Then
            pvCountImported = pvCountImported + 1
        End If
    Next
End Function

'--- group of projects

'--- returns the one that starts, or the first EXE when the group does not say which one it is
Private Function pvReadGroup(uProject As UcsProjectType, sFile As String, sText As String) As Long
    Dim vElem           As Variant
    Dim lPos            As Long
    Dim sName           As String
    Dim sPath           As String
    Dim sProject        As String
    Dim lMember         As Long

    For Each vElem In Split(Replace(sText, vbCr, vbNullString), vbLf)
        lPos = InStr(vElem, "=")
        sName = LCase$(Trim$(Split(vElem & "=", "=")(0)))
        If lPos > 0 And (sName = "project" Or sName = STR_START_PROJECT) Then
            sPath = Trim$(Replace(Mid$(vElem, lPos + 1), """", vbNullString))
            If Not pvReadSource(CombinePath(sFile, sPath), sProject) Then
                pvAddNote uProject, sPath, STR_REASON_PROJECT
            Else
                lMember = pvAddMember(GetFullPath(CombinePath(sFile, sPath)), sProject)
                If sName = STR_START_PROJECT Then
                    pvReadGroup = lMember
                End If
            End If
        End If
    Next
    For lMember = 1 To m_lMembers
        If pvReadGroup = 0 Then
            If LCase$(pvFindSetting(m_aMembers(lMember).Text, "Type")) = "exe" Then
                pvReadGroup = lMember
            End If
        End If
    Next
    If pvReadGroup = 0 And m_lMembers > 0 Then
        pvReadGroup = 1
    End If
End Function

Private Function pvAddMember(sFile As String, sText As String) As Long
    For pvAddMember = 1 To m_lMembers
        If StrComp(m_aMembers(pvAddMember).File, sFile, vbTextCompare) = 0 Then
            Exit Function
        End If
    Next
    m_lMembers = pvAddMember
    ReDim Preserve m_aMembers(1 To m_lMembers) As UcsMemberType
    With m_aMembers(m_lMembers)
        .File = sFile
        .Text = sText
        .State = ucsMemFound
        .Name = pvFindSetting(sText, "Name")
        If LenB(.Name) = 0 Then
            .Name = pvGetBaseName(sFile)
        End If
        .Output = LCase$(pvFindSetting(sText, "ExeName32"))
    End With
End Function

'--- the value in a line of the project file
Private Function pvFindSetting(sText As String, sName As String) As String
    Dim vElem           As Variant

    For Each vElem In Split(Replace(sText, vbCr, vbNullString), vbLf)
        If StrComp(Left$(vElem, Len(sName) + 1), sName & "=", vbTextCompare) = 0 Then
            pvFindSetting = Trim$(Replace(Mid$(vElem, Len(sName) + 2), """", vbNullString))
            Exit Function
        End If
    Next
End Function

'--- True if the file is a project that can be used, or was made by VB6 from one of the group
Private Function pvAddProject(uProject As UcsProjectType, sFile As String, ByVal IsProject As Boolean) As Boolean
    Dim lMember         As Long
    Dim sText           As String
    Dim sName           As String

    If IsProject Then
        If Not pvReadSource(CombinePath(uProject.File, sFile), sText) Then
            pvAddNote uProject, sFile, STR_REASON_PROJECT
            Exit Function
        End If
        lMember = pvAddMember(GetFullPath(CombinePath(uProject.File, sFile)), sText)
    Else
        sName = LCase$(Mid$(sFile, InStrRev(sFile, "\") + 1))
        For lMember = m_lMembers To 1 Step -1
            If LenB(sName) <> 0 And (sName = m_aMembers(lMember).Output Or pvGetBaseName(sName) = LCase$(m_aMembers(lMember).Name)) Then
                Exit For
            End If
        Next
    End If
    If lMember > 0 Then
        pvAddProject = pvUseMember(uProject, lMember)
    End If
End Function

'--- False for the project itself and for one that uses it
Private Function pvUseMember(uProject As UcsProjectType, ByVal lMember As Long) As Boolean
    Dim sPair           As String

    If m_aMembers(lMember).State <> ucsMemUsed Then
        sPair = LCase$(m_aMembers(lMember).Name) & "=" & lMember & "|"
        If InStr(uProject.Projects, "|" & sPair) = 0 Then
            uProject.Projects = uProject.Projects & sPair
        End If
        pvUseMember = True
    End If
End Function

'--- when the reference is to a file of another computer, the name of the project is still in the forms and declarations
Private Sub pvFindProjects(uProject As UcsProjectType)
    Dim vElem           As Variant
    Dim sText           As String
    Dim lMember         As Long
    Dim sNames          As String
    Dim sFound          As String

    If m_lMembers < 2 Then
        Exit Sub
    End If
    sNames = "|"
    For lMember = 1 To m_lMembers
        If StrComp(m_aMembers(lMember).Name, uProject.Name, vbTextCompare) <> 0 Then
            sNames = sNames & LCase$(m_aMembers(lMember).Name) & "|"
        End If
    Next
    For Each vElem In uProject.Sources
        If pvReadSource(CombinePath(uProject.File, CStr(vElem)), sText) Then
            sFound = pvFindQualifiers(sText, sNames)
            For lMember = 1 To m_lMembers
                If InStr(sFound, "|" & LCase$(m_aMembers(lMember).Name) & "|") <> 0 Then
                    pvUseMember uProject, lMember
                End If
            Next
        End If
    Next
End Sub

'--- those of the names that have a space before them and a dot after them, all in small letters
Private Function pvFindQualifiers(sText As String, sNames As String) As String
    Dim aChars()        As Integer
    Dim lIdx            As Long
    Dim lStart          As Long
    Dim sName           As String

    pvFindQualifiers = "|"
    If LenB(sText) = 0 Then
        Exit Function
    End If
    ReDim aChars(1 To Len(sText)) As Integer
    Call CopyMemory(VarPtr(aChars(1)), StrPtr(sText), LenB(sText))
    lStart = 1
    For lIdx = 1 To UBound(aChars)
        Select Case aChars(lIdx)
        Case ucsChrDot
            If lStart > 1 And lStart < lIdx Then
                If aChars(lStart - 1) = ucsChrSpace Then
                    sName = LCase$(Mid$(sText, lStart, lIdx - lStart)) & "|"
                    If InStr(sNames, "|" & sName) <> 0 And InStr(pvFindQualifiers, "|" & sName) = 0 Then
                        pvFindQualifiers = pvFindQualifiers & sName
                    End If
                End If
            End If
            lStart = lIdx + 1
        Case ucsChrUpperA To ucsChrUpperZ, ucsChrLowerA To ucsChrLowerZ, ucsChr0 To ucsChr9, ucsChrUnderscore, Is < 0, Is > ucsChrDelete
            '--- a part of the name
        Case Else
            lStart = lIdx + 1
        End Select
    Next
End Function

'--- a program that creates objects by name can need every library of the group, the names are often made of constants. The
'--- program imports them for all other projects, so that nobody sees their types without the name of the project
Private Function pvFindNamed(uProject As UcsProjectType) As Boolean
    Dim lMember         As Long

    For lMember = 1 To m_lMembers
        If m_aMembers(lMember).State = ucsMemFound Then
            If LCase$(pvFindSetting(m_aMembers(lMember).Text, "Type")) <> "exe" Then
                If pvCreatesByName(uProject) Then
                    pvFindNamed = pvUseMember(uProject, lMember)
                    uProject.Named = uProject.Named & " " & lMember & " "
                End If
                Exit Function
            End If
        End If
    Next
End Function

Private Function pvCreatesByName(uProject As UcsProjectType) As Boolean
    Dim vElem           As Variant
    Dim vWord           As Variant
    Dim sText           As String

    For Each vElem In uProject.Texts
        If pvReadSource(CStr(vElem), sText) Then
            sText = LCase$(sText)
            For Each vWord In Split(LCase$(STR_CREATE_WORDS), " ")
                If InStr(sText, vWord) <> 0 Then
                    pvCreatesByName = True
                    Exit Function
                End If
            Next
        End If
    Next
End Function

'--- project file

Private Sub pvReadProject(uProject As UcsProjectType, sText As String)
    Dim vElem           As Variant
    Dim sLine           As String
    Dim lPos            As Long

    Set uProject.Settings = New Collection
    Set uProject.Sources = New Collection
    Set uProject.Libraries = New Collection
    Set uProject.LibraryFiles = New Collection
    Set uProject.Names = New Collection
    Set uProject.ControlFiles = New Collection
    uProject.ControlLibraries = "|"
    uProject.Projects = "|"
    pvAddName uProject, uProject.StartFile
    For Each vElem In Split(Replace(sText, vbCr, vbNullString), vbLf)
        sLine = vElem
        lPos = InStr(sLine, "=")
        If lPos > 0 Then
            pvReadSetting uProject, Trim$(Left$(sLine, lPos - 1)), Trim$(Mid$(sLine, lPos + 1))
        End If
    Next
    pvReadClassNames uProject
    pvFindProjects uProject
End Sub

'--- of forms, controls and classes, between spaces. A class called Main needs another name for the first file of the program
Private Sub pvReadClassNames(uProject As UcsProjectType)
    Dim vElem           As Variant
    Dim sText           As String
    Dim lPos            As Long
    Dim bUsesLongLong   As Boolean

    uProject.ClassNames = " "
    uProject.TypeNames = " "
    For Each vElem In uProject.Sources
        If LCase$(Right$(vElem, 4)) = ".bas" Then
            If pvReadSource(CombinePath(uProject.File, CStr(vElem)), sText) Then
                pvReadTypeNames uProject, sText
                If Not bUsesLongLong Then
                    bUsesLongLong = pvUsesLongLong(uProject.Conditions & sText)
                End If
            End If
        Else
            If pvReadSource(CombinePath(uProject.File, CStr(vElem)), sText) Then
                If Not bUsesLongLong Then
                    bUsesLongLong = pvUsesLongLong(uProject.Conditions & sText)
                End If
                lPos = InStr(1, sText, "Attribute VB_Name", vbTextCompare)
                If lPos <> 0 Then
                    uProject.ClassNames = uProject.ClassNames & LCase$(Split(Mid$(sText, lPos, LNG_MAX_NAME + Len(vElem)) & """""", """")(1)) & " "
                End If
            End If
        End If
    Next
    If bUsesLongLong Then
        uProject.Conditions = uProject.Conditions & STR_NO_VBA7
    End If
    If uProject.StartFile = STR_START_FILE And InStr(uProject.ClassNames, " " & STR_START_FILE & " ") <> 0 Then
        uProject.StartFile = STR_OTHER_START
        pvRemoveName uProject.Names, STR_START_FILE
        pvRemoveName uProject.Files, STR_START_FILE
        pvAddName uProject, uProject.StartFile
    End If
End Sub

'--- what the program compiles for VBA 7 needs LongLong, so for x86 it has to be compiled as VB6 does it
Private Function pvUsesLongLong(sText As String) As Boolean
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim lIdx            As Long

    If InStr(1, sText, "VBA7", vbTextCompare) = 0 Then
        Exit Function
    ElseIf InStr(1, sText, "LongLong", vbTextCompare) = 0 Then
        Exit Function
    End If
    ScanSource sText, uTree, uDiags
    ApplyConditions uTree, uDiags, 1
    For lIdx = 1 To uTree.TokenCount
        If uTree.Tokens(lIdx).Kind = ucsTokName Then
            If StrComp(GetNameText(uTree.Tokens(lIdx).NameId), "LongLong", vbTextCompare) = 0 Then
                pvUsesLongLong = True
                Exit For
            End If
        End If
    Next
End Function

'--- public UDTs, one of them can have the name of a control
Private Sub pvReadTypeNames(uProject As UcsProjectType, sText As String)
    Dim vElem           As Variant
    Dim aWords()        As String

    For Each vElem In Filter(Split(sText, vbLf), "Type ", Compare:=vbTextCompare)
        aWords = Split(Trim$(Replace(Replace(vElem, vbCr, vbNullString), vbTab, " ")) & "   ", " ")
        If LCase$(aWords(0)) = "public" Then
            aWords(0) = aWords(1)
            aWords(1) = aWords(2)
        End If
        If LCase$(aWords(0)) = "type" And LenB(aWords(1)) <> 0 Then
            uProject.TypeNames = uProject.TypeNames & LCase$(aWords(1)) & " "
        End If
    Next
End Sub

Private Sub pvReadSetting(uProject As UcsProjectType, sName As String, sValue As String)
    Dim sText           As String
    Dim sId             As String

    sText = sValue
    If Len(sText) >= 2 And Left$(sText, 1) = """" And Right$(sText, 1) = """" Then
        sText = Mid$(sText, 2, Len(sText) - 2)
    End If
    Select Case LCase$(sName)
    Case "type"
        uProject.IsLibrary = (LCase$(sText) = "oledll" Or LCase$(sText) = "control")
    Case "name"
        uProject.Name = sText
    Case "module", "class"
        uProject.Sources.Add Trim$(Mid$(sText, InStr(sText, ";") + 1))
    Case "form", "usercontrol", "propertypage", "userdocument"
        uProject.Sources.Add sText
        uProject.HasForms = True
    Case "designer"
        If Not pvReadSource(CombinePath(uProject.File, sText), sId) Then
            pvAddNote uProject, sText, STR_REASON_READ
        Else
            uProject.Sources.Add sText
        End If
    Case "object"
        sId = Split(sText & "#", "#")(0)
        sText = Trim$(Mid$(sText, InStr(sText, ";") + 1))
        If UCase$(Left$(sText, 3)) = "*\A" Then
            pvAddProject uProject, Mid$(sText, 4), IsProject:=True
        ElseIf Not pvAddProject(uProject, sText, IsProject:=False) Then
            pvAddControls uProject, sId, sText, FindPair(STR_CONTROL_FILES, Mid$(sText, InStrRev(sText, "\") + 1))
        End If
    Case "resfile32"
        uProject.ResourceFile = CombinePath(uProject.File, sText)
    Case "reference"
        pvReadReference uProject, sText
    Case "startup"
        uProject.HasStartup = True
        uProject.HasMain = (LCase$(sText) = "sub main")
        If LCase$(sText) <> "sub main" And Left$(sText, 1) <> "(" And LenB(sText) <> 0 Then
            uProject.StartForm = sText
        End If
    Case "condcomp"
        uProject.Conditions = pvGetConditions(sText)
    Case "linkswitches"
        uProject.IsConsole = InStr(1, sText, "/SUBSYSTEM:CONSOLE", vbTextCompare) <> 0
        uProject.IsLargeAddress = InStr(1, sText, "/LARGEADDRESSAWARE", vbTextCompare) <> 0
    Case "title", "majorver", "minorver", "revisionver", "versioncomments", "versioncompanyname", "versionlegalcopyright", "versionlegaltrademarks", "versionproductname", "threadingmodel"
        uProject.Settings.Add Array(LCase$(sName), Replace(sText, """""", """"))
    End Select
End Sub

'--- a file of the standard library that stands for an OCX, or a file with classes that use the OCX itself
Private Sub pvAddControls(uProject As UcsProjectType, sId As String, sFile As String, sLibrary As String)
    Dim sName           As String
    Dim sText           As String
    Dim sImport         As String

    If LenB(sLibrary) = 0 Then
        If Not sId Like "{*}" Then
            pvAddNote uProject, sFile, STR_REASON_OCX
            Exit Sub
        End If
        pvAddLibrary uProject, sId, vbNullString, sFile
        If Not ImportControls(sId, sFile, uProject.File, sName, sText) Then
            pvAddNote uProject, sFile, STR_REASON_OCX
            Exit Sub
        End If
        uProject.ControlFiles.Add Array(pvGetUniqueName(uProject, sName), sText)
        '--- forms can have the name of the library with Ctl and without it
        uProject.ControlLibraries = uProject.ControlLibraries & LCase$(sName) & "=" & sName & "|"
        If LCase$(Right$(sName, 3)) = "ctl" Then
            uProject.ControlLibraries = uProject.ControlLibraries & LCase$(Left$(sName, Len(sName) - 3)) & "=" & sName & "|"
        End If
        uProject.Controls = uProject.Controls & "Import """ & sName & STR_EXTENSION & """" & vbCrLf
        Exit Sub
    End If
    sImport = Replace(STR_CONTROLS, "%1", sLibrary) & vbCrLf
    If InStr(uProject.Controls, sImport) = 0 Then
        uProject.Controls = uProject.Controls & sImport
    End If
End Sub

'--- *\G{id}#version#language#file#name is a type library, *\Afile a project
Private Sub pvReadReference(uProject As UcsProjectType, sText As String)
    Dim aParts()        As String
    Dim sId             As String
    Dim sLibrary        As String

    If UCase$(Left$(sText, 3)) <> "*\G" Then
        pvAddProject uProject, Mid$(sText, 4), IsProject:=True
        Exit Sub
    End If
    aParts = Split(Mid$(sText, 4) & "####", "#")
    sId = aParts(0)
    sLibrary = FindPair(STR_CONTROL_FILES, Mid$(aParts(3), InStrRev(aParts(3), "\") + 1))
    If pvAddProject(uProject, aParts(3), IsProject:=False) Then
        '--- made from a project of the group
    ElseIf LenB(sLibrary) <> 0 Then
        pvAddControls uProject, sId, aParts(3), sLibrary
    ElseIf UCase$(sId) <> STR_STDOLE Then
        pvAddLibrary uProject, sId, aParts(1), aParts(4), File:=pvFindLibraryFile(uProject, sId, aParts(1), aParts(3))
    End If
End Sub

'--- the file that the project names, when the library is not registered or its own .tlb file is another one. Empty otherwise
Private Function pvFindLibraryFile(uProject As UcsProjectType, sId As String, sVersion As String, sPath As String) As String
    Dim sFile           As String
    Dim sRegistered     As String
    Dim baFile()        As Byte
    Dim baOther()       As Byte
    Dim sFound          As String

    sFile = GetFullPath(CombinePath(uProject.File, sPath))
    If Not ReadBinaryFile(sFile, baFile) Then
        Exit Function
    End If
    sRegistered = FindRegisteredFile(sId, sVersion)
    If LCase$(Right$(sFile, 4)) <> STR_TYPE_LIBRARY Then
        If LenB(sRegistered) = 0 Then
            sFound = sFile
        End If
    ElseIf StrComp(sFile, sRegistered, vbTextCompare) <> 0 Then
        sFound = sFile
        If LenB(sRegistered) <> 0 Then
            If ReadBinaryFile(sRegistered, baOther) Then
                If CStr(baFile) = CStr(baOther) Then
                    sFound = vbNullString
                End If
            End If
        End If
    End If
    If LenB(sFound) <> 0 Then
        If HasLibraryId(sFound, sId) Then
            pvFindLibraryFile = sFound
        End If
    End If
End Function

Private Sub pvAddLibrary(uProject As UcsProjectType, sId As String, sVersion As String, sTitle As String, Optional File As String)
    Dim sImport         As String
    Dim vElem           As Variant

    sImport = "Import Library """ & IIf(LenB(File) <> 0, File, sId)
    For Each vElem In uProject.Libraries
        If InStr(1, vElem, sImport, vbTextCompare) <> 0 Then
            Exit Sub
        End If
    Next
    uProject.Libraries.Add "'--- " & sTitle & vbCrLf & sImport & IIf(LenB(sVersion) <> 0 And LenB(File) = 0, "#" & sVersion, vbNullString) & """"
    If LCase$(Right$(File, 4)) = STR_TYPE_LIBRARY Then
        uProject.LibraryFiles.Add File
    End If
End Sub

'--- "DEMO = 1 : LEVEL = 2" becomes a line for each constant
Private Function pvGetConditions(sText As String) As String
    Dim vElem           As Variant

    For Each vElem In Split(sText, ":")
        If InStr(vElem, "=") <> 0 Then
            pvGetConditions = pvGetConditions & "#Const " & Trim$(vElem) & vbCrLf
        End If
    Next
End Function

Private Sub pvAddNote(uProject As UcsProjectType, sName As String, sReason As String)
    uProject.Notes.Add Replace(Replace(STR_NOT_IMPORTED, "%1", sName), "%2", sReason)
End Sub

Private Function pvGetSetting(uProject As UcsProjectType, sName As String) As String
    Dim vElem           As Variant

    For Each vElem In uProject.Settings
        If vElem(0) = sName Then
            pvGetSetting = vElem(1)
        End If
    Next
End Function

Private Function pvGetStartText(uProject As UcsProjectType) As String
    Dim sText           As String
    Dim vElem           As Variant

    pvAddAttribute sText, "Title", pvGetSetting(uProject, "title")
    pvAddAttribute sText, "Version", Val(pvGetSetting(uProject, "majorver")) & "." & Val(pvGetSetting(uProject, "minorver")) & "." & Val(pvGetSetting(uProject, "revisionver"))
    pvAddAttribute sText, "Comments", pvGetSetting(uProject, "versioncomments")
    pvAddAttribute sText, "CompanyName", pvGetSetting(uProject, "versioncompanyname")
    pvAddAttribute sText, "FileDescription", pvGetSetting(uProject, "versionfiledescription")
    pvAddAttribute sText, "LegalCopyright", pvGetSetting(uProject, "versionlegalcopyright")
    pvAddAttribute sText, "LegalTrademarks", pvGetSetting(uProject, "versionlegaltrademarks")
    pvAddAttribute sText, "ProductName", pvGetSetting(uProject, "versionproductname")
    pvAddAttribute sText, "ResFile", uProject.ResourceFile
    If uProject.IsNamed And Not uProject.IsLibrary And Not uProject.IsImported Then
        pvAddAttribute sText, "ProjectName", uProject.Name
    End If
    If uProject.IsLibrary Then
        pvAddAttribute sText, "Type", "DLL"
        If pvGetSetting(uProject, "threadingmodel") = "0" Then
            pvAddAttribute sText, "ThreadingModel", "Single"
        End If
    ElseIf Not uProject.IsConsole Then
        sText = sText & "Attribute App.Windowed = True" & vbCrLf
    End If
    If uProject.IsLargeAddress Then
        sText = sText & "Attribute App.LargeAddressAware = True" & vbCrLf
    End If
    sText = sText & vbCrLf
    For Each vElem In uProject.Libraries
        sText = sText & vElem & vbCrLf
    Next
    If uProject.HasForms Or uProject.UsesForms Then
        sText = sText & "Import """ & STR_FORMS & """" & vbCrLf
    End If
    sText = sText & uProject.Controls & pvGetProjectImports(uProject) & uProject.Imports
    If Not uProject.HasStartup And LenB(uProject.StartModule) = 0 And Not uProject.IsLibrary And Not uProject.IsImported Then
        '--- older versions of VB start with the first form and do not write it
        uProject.StartForm = uProject.FirstForm
    End If
    If uProject.IsImported Then
        If uProject.HasMain And LenB(uProject.StartModule) <> 0 Then
            sText = sText & vbCrLf & "Public Sub Main()" & vbCrLf & "    " & pvGetMainCall(uProject) & vbCrLf & "End Sub" & vbCrLf
        End If
    ElseIf LenB(uProject.StartForm) <> 0 Then
        sText = sText & vbCrLf & QuoteName(uProject.StartForm) & ".Show" & vbCrLf
    ElseIf LenB(uProject.StartModule) <> 0 Then
        sText = sText & vbCrLf & pvGetMainCall(uProject) & vbCrLf
    ElseIf Not uProject.IsLibrary Then
        '--- only other programs use it
        sText = sText & vbCrLf & "Public Sub Main()" & vbCrLf & "End Sub" & vbCrLf
    End If
    If uProject.HasForms And LenB(uProject.StartForm & uProject.StartModule) <> 0 And Not uProject.IsImported Then
        '--- as long as there are forms
        sText = sText & "RunForms" & vbCrLf
    End If
    pvGetStartText = sText
End Function

'--- the first file of a project has its name, which is also the prefix of its types
Private Function pvGetProjectImports(uProject As UcsProjectType) As String
    Dim vElem           As Variant
    Dim sName           As String

    For Each vElem In Split(uProject.Projects, "|")
        If LenB(vElem) <> 0 Then
            sName = m_aMembers(Split(vElem, "=")(1)).Name
            pvGetProjectImports = pvGetProjectImports & "Import Project """ & IIf(uProject.IsImported, "..\", vbNullString) & sName & "\" & sName & STR_EXTENSION & """" & _
                IIf(InStr(uProject.Named, " " & Split(vElem, "=")(1) & " ") <> 0, " As " & sName, vbNullString) & vbCrLf
        End If
    Next
End Function

'--- the program has its own copies of the .tlb files
Private Function pvCopyLibraries(uProject As UcsProjectType) As Boolean
    Dim vElem           As Variant
    Dim vLibrary        As Variant
    Dim sName           As String
    Dim baFile()        As Byte
    Dim cLibraries      As Collection

    For Each vElem In uProject.LibraryFiles
        sName = Mid$(vElem, InStrRev(vElem, "\") + 1)
        If Not ReadBinaryFile(CStr(vElem), baFile) Then
            '--- the compiler says that it is missing
        ElseIf Not WriteBinaryFile(uProject.Folder & "\" & sName, baFile, UBound(baFile) + 1) Then
            WriteErrorOutput Replace(STR_ERR_WRITE, "%1", uProject.Folder & "\" & sName) & vbCrLf
            Exit Function
        End If
        Set cLibraries = New Collection
        For Each vLibrary In uProject.Libraries
            cLibraries.Add Replace(vLibrary, """" & vElem & """", """" & sName & """")
        Next
        Set uProject.Libraries = cLibraries
    Next
    pvCopyLibraries = True
End Function

Private Sub pvAddAttribute(sText As String, sName As String, sValue As String)
    If LenB(sValue) <> 0 Then
        sText = sText & "Attribute App." & sName & " = """ & Replace(sValue, """", """""") & """" & vbCrLf
    End If
End Sub

'--- the file is copied as it is. What cannot be used is left out of the start file
Private Function pvImportResources(uProject As UcsProjectType) As Boolean
    Dim sSource         As String
    Dim baFile()        As Byte
    Dim aItems()        As UcsResource
    Dim lCount          As Long

    pvImportResources = True
    sSource = uProject.ResourceFile
    uProject.ResourceFile = vbNullString
    If LenB(sSource) = 0 Then
        Exit Function
    ElseIf Not ReadBinaryFile(sSource, baFile) Then
        pvAddNote uProject, Mid$(sSource, InStrRev(sSource, "\") + 1), STR_REASON_READ
    ElseIf Not ReadResourceFile(sSource, aItems, lCount) Then
        pvAddNote uProject, Mid$(sSource, InStrRev(sSource, "\") + 1), STR_REASON_RESOURCE
    Else
        uProject.ResourceFile = Mid$(sSource, InStrRev(sSource, "\") + 1)
        If Not WriteBinaryFile(uProject.Folder & "\" & uProject.ResourceFile, baFile, UBound(baFile) + 1) Then
            WriteErrorOutput Replace(STR_ERR_WRITE, "%1", uProject.Folder & "\" & uProject.ResourceFile) & vbCrLf
            pvImportResources = False
        End If
    End If
End Function

'--- source files

Private Function pvImportSource(uProject As UcsProjectType, sSource As String) As Boolean
    Dim sText           As String
    Dim sName           As String
    Dim sStart          As String
    Dim sClass          As String
    Dim cLibraries      As Collection
    Dim sDesigner       As String
    Dim vElem           As Variant
    Dim sHeader         As String
    Dim lPos            As Long
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics

    If Not pvReadSource(CombinePath(uProject.File, sSource), sText) Then
        pvAddNote uProject, sSource, STR_REASON_READ
        pvImportSource = True
        Exit Function
    End If
    uProject.Texts.Add CombinePath(uProject.File, sSource)
    sName = pvGetUniqueName(uProject, pvGetBaseName(sSource))
    sClass = pvRemoveHeader(sText, sStart)
    If sStart Like "*Begin VB.*Form *" Then
        If InStr(1, sText, "Attribute VB_PredeclaredId", vbTextCompare) = 0 Then
            '--- VB4 does not write that the name of a form is a variable too
            lPos = InStr(sText, vbCrLf) + 1
            sText = Left$(sText, lPos) & "Attribute VB_PredeclaredId = True" & vbCrLf & Mid$(sText, lPos + 1)
            lPos = 0
        End If
        If LenB(uProject.FirstForm) = 0 Then
            uProject.FirstForm = sClass
        End If
    End If
    ScanSource sText, uTree, uDiags
    If LenB(sStart) <> 0 Then
        Set cLibraries = New Collection
        sDesigner = ImportDesigner(sStart, CombinePath(uProject.File, sSource), sClass, uProject.Name, uProject.ControlLibraries, uProject.Projects, pvGetMembers(uTree), cLibraries, uProject.Notes, Frame:=pvFindMdiForm(uProject, sStart), ClassNames:=uProject.ClassNames & uProject.TypeNames)
        For Each vElem In cLibraries
            pvAddLibrary uProject, CStr(vElem(0)), CStr(vElem(1)), CStr(vElem(2))
        Next
        If InStr(sStart, STR_OLE_CONTROL) <> 0 And InStr(uProject.Controls, STR_OLE_FILE) = 0 Then
            uProject.Controls = uProject.Controls & "Import """ & STR_OLE_FILE & """" & vbCrLf
        End If
    End If
    If InStr(1, sText, """" & uProject.Name & ".", vbTextCompare) <> 0 Then
        '--- it can be the name of a class for Controls.Add
        uProject.IsNamed = True
    End If
    pvFixWords uProject, uTree, sText, sHeader, IsClass:=LenB(sClass) <> 0, HasDesigner:=LenB(sDesigner) <> 0
    pvFixWindowFunctions sText
    If LenB(sClass) <> 0 Then
        If Right$(sText, 2) <> vbCrLf And LenB(sText) <> 0 Then
            sText = sText & vbCrLf
        End If
        sText = "Class " & sClass & vbCrLf & sText & "End Class" & vbCrLf
    End If
    sHeader = sHeader & uProject.Conditions
    If LenB(sDesigner) <> 0 Then
        If Not pvWriteFile(uProject, sName & STR_DESIGNER, FormatSource(sDesigner)) Then
            Exit Function
        End If
        sHeader = sHeader & "Import """ & sName & STR_DESIGNER & STR_EXTENSION & """" & vbCrLf
    End If
    If LCase$(Left$(sText, 17)) = "attribute vb_name" Then
        lPos = InStr(sText, vbCrLf) + 1
    End If
    sText = Left$(sText, lPos) & sHeader & Mid$(sText, lPos + 1)
    pvAddTypes sText, uTree, uDiags
    If LenB(sClass) = 0 Then
        pvFindMain uProject, uTree, sText, sName
    ElseIf uDiags.Count = 0 Then
        sText = FormatSource(sText)
    End If
    uProject.Imports = uProject.Imports & "Import """ & sName & STR_EXTENSION & """" & vbCrLf
    pvImportSource = pvWriteFile(uProject, sName, sText)
End Function

'--- files from repositories can have the line breaks of other systems
Private Function pvReadSource(sFile As String, sText As String) As Boolean
    pvReadSource = ReadSourceFile(sFile, sText)
    If InStr(sText, vbCr) = 0 Then
        sText = Replace(sText, vbLf, vbCrLf)
    End If
End Function

'--- older subclassing classes call the previous procedure of the window themselves. The A functions return its address only for
'--- ANSI windows, and all windows here are Unicode
Private Sub pvFixWindowFunctions(sText As String)
    Dim vElem           As Variant

    If InStr(1, sText, STR_CALL_PROC, vbTextCompare) = 0 And InStr(1, sText, STR_OBJECT_ADDRESS, vbTextCompare) <> 0 Then
        For Each vElem In Split(STR_WINDOW_FUNCTIONS, "|")
            sText = Replace(sText, """" & vElem & "A""", """" & vElem & "W""")
        Next
    End If
End Sub

'--- the name of the MDI form of the project, empty when the form with this header is not one of its children
Private Function pvFindMdiForm(uProject As UcsProjectType, sHeader As String) As String
    Dim vElem           As Variant
    Dim sText           As String
    Dim lPos            As Long

    If Not pvIsMdiChild(sHeader) Then
        Exit Function
    End If
    If LenB(uProject.MdiForm) = 0 Then
        For Each vElem In uProject.Sources
            If LCase$(Right$(vElem, 4)) = ".frm" Then
                If pvReadSource(CombinePath(uProject.File, CStr(vElem)), sText) Then
                    lPos = InStr(sText, STR_MDI_FORM)
                    If lPos <> 0 Then
                        uProject.MdiForm = Split(Replace(Trim$(Mid$(sText, lPos + Len(STR_MDI_FORM), LNG_MAX_NAME)), vbCr, " "), " ")(0)
                        Exit For
                    End If
                End If
            End If
        Next
    End If
    pvFindMdiForm = uProject.MdiForm
End Function

Private Function pvIsMdiChild(sHeader As String) As Boolean
    Dim lPos            As Long

    lPos = InStr(1, sHeader, STR_MDI_CHILD, vbTextCompare)
    If lPos <> 0 Then
        pvIsMdiChild = (Val(Mid$(sHeader, InStr(lPos, sHeader, "=") + 1, LNG_MAX_NAME)) <> 0)
    End If
End Function

'--- the names after the words of a declaration, in small letters
Private Function pvGetMembers(uTree As UcsSyntaxTree) As String
    Dim lIdx            As Long
    Dim bEnum           As Boolean
    Dim bMember         As Boolean

    pvGetMembers = " "
    For lIdx = 2 To uTree.TokenCount
        If uTree.Tokens(lIdx).Kind = ucsTokName And uTree.Tokens(IIf(lIdx < uTree.TokenCount, lIdx + 1, lIdx)).Kind <> ucsTokDot Then
            Select Case LCase$(GetNameText(uTree.Tokens(lIdx - 1).NameId))
            Case "function", "sub", "get", "let", "set", "public", "private", "withevents", "dim"
                bMember = True
            Case Else
                '--- the constants of an Enum are names of the class too
                bMember = (bEnum And uTree.Tokens(lIdx - 1).Kind = ucsTokEndOfLine)
            End Select
            If bMember Then
                If InStr(pvGetMembers, " " & LCase$(GetNameText(uTree.Tokens(lIdx).NameId)) & " ") = 0 Then
                    pvGetMembers = pvGetMembers & LCase$(GetNameText(uTree.Tokens(lIdx).NameId)) & " "
                End If
            End If
        ElseIf pvIsAfter(uTree, lIdx, ucsKwdEnum) Then
            bEnum = True
        ElseIf pvIsAfter(uTree, lIdx, ucsKwdEnd) Then
            bEnum = False
        End If
        If uTree.Tokens(lIdx).Kind = ucsTokName And pvIsAfter(uTree, lIdx, ucsKwdEnum) Then
            bEnum = True
        End If
    Next
End Function

'--- the lines before the attributes of a class. Returns its name, or nothing for a module
Private Function pvRemoveHeader(sText As String, sStart As String) As String
    Dim lPos            As Long
    Dim lEnd            As Long

    If UCase$(Left$(sText, 8)) <> "VERSION " Then
        Exit Function
    End If
    lPos = InStr(1, sText, "Attribute VB_Name", vbTextCompare)
    If lPos = 0 Then
        Exit Function
    End If
    sStart = Left$(sText, lPos - 1)
    sText = Mid$(sText, lPos)
    lPos = InStr(sText, """")
    lEnd = InStr(lPos + 1, sText, """")
    pvRemoveHeader = Mid$(sText, lPos + 1, lEnd - lPos - 1)
End Function

'--- words that mean something else in VeryBasic. In a class the options move before it
Private Sub pvFixWords(uProject As UcsProjectType, uTree As UcsSyntaxTree, sText As String, sHeader As String, ByVal IsClass As Boolean, ByVal HasDesigner As Boolean)
    Dim sReturns        As String
    Dim lIdx            As Long
    Dim bFirst          As Boolean
    Dim bDeclares       As Boolean
    Dim lGlobal         As Long
    Dim sLibrary        As String
    Dim lDataObject     As Long
    Dim lProject        As Long
    Dim lEnd            As Long

    lGlobal = InternName("Global")
    lDataObject = InternName("DataObject")
    lProject = InternName(uProject.Name)
    sReturns = pvFindReturns(uTree)
    m_lEdits = 0
    bFirst = True
    For lIdx = 1 To uTree.TokenCount
        With uTree.Tokens(lIdx)
            sLibrary = vbNullString
            If .Kind = ucsTokName Then
                If pvIsQualified(uTree, lIdx, 0) Then
                    sLibrary = FindPair(STR_LIBRARY_NAMES, GetNameText(.NameId))
                End If
            End If
            If .Kind = ucsTokKeyword Then
                Select Case .NameId
                Case ucsKwdClass, ucsKwdImport
                    '--- ordinary names in VB6
                    pvAddEdit .Position, .Size, "[" & Mid$(sText, .Position, .Size) & "]"
                Case ucsKwdDeclare
                    bDeclares = True
                Case ucsKwdOption
                    If bFirst And IsClass Then
                        lEnd = pvFindEndOfLine(uTree, lIdx)
                        sHeader = sHeader & Mid$(sText, .Position, uTree.Tokens(lEnd).Position - .Position) & vbCrLf
                        pvAddEdit .Position, uTree.Tokens(lEnd).Position + uTree.Tokens(lEnd).Size - .Position, vbNullString
                    End If
                End Select
            ElseIf .NameId = lGlobal And bFirst And Not pvIsField(uTree, lIdx) Then
                pvAddEdit .Position, .Size, "Public"
            ElseIf .Kind = ucsTokName And InStr(sReturns, " " & lIdx & " ") <> 0 Then
                '--- Return without GoSub
                pvAddEdit .Position, .Size, "Error 3"
            ElseIf HasDesigner And .Kind = ucsTokName And pvIsClassEvent(uTree, lIdx) Then
                '--- VB6 never calls it in a form or a control, and the designer part has its own one
                pvAddEdit .Position, .Size, "Unused_" & Mid$(sText, .Position, .Size)
            ElseIf LenB(sLibrary) <> 0 And pvIsQualified(uTree, lIdx, lDataObject) Then
                '--- the same type as for the other controls
                pvAddEdit .Position, uTree.Tokens(lIdx + 2).Position - .Position, vbNullString
            ElseIf LenB(sLibrary) <> 0 And StrComp(sLibrary, GetNameText(.NameId), vbTextCompare) <> 0 Then
                pvAddEdit .Position, .Size, sLibrary
            ElseIf .NameId = lProject And pvIsTypeName(uTree, lIdx) And pvIsQualified(uTree, lIdx, 0) Then
                '--- the project is not a library here
                pvAddEdit .Position, uTree.Tokens(lIdx + 2).Position - .Position, vbNullString
            ElseIf .Kind = ucsTokLiteral And bDeclares Then
                If LCase$(Mid$(sText, .Position, .Size)) Like STR_RUNTIME_OLD Then
                    '--- the runtime of VB5 is not on new systems, that of VB6 is
                    pvAddEdit .Position, .Size, STR_RUNTIME
                End If
            End If
            bFirst = (.Kind = ucsTokEndOfLine Or .Kind = ucsTokColon)
        End With
    Next
    sText = pvApplyEdits(sText)
    If bDeclares Then
        sHeader = sHeader & "Option Declare Ansi" & vbCrLf
    End If
End Sub

'--- the numbers of the tokens, between spaces, in procedures without GoSub. VB6 has an error there when it runs
Private Function pvFindReturns(uTree As UcsSyntaxTree) As String
    Dim lIdx            As Long
    Dim sFound          As String
    Dim bGoSub          As Boolean

    pvFindReturns = " "
    For lIdx = 2 To uTree.TokenCount - 1
        With uTree.Tokens(lIdx)
            If .Kind = ucsTokName Then
                Select Case LCase$(GetNameText(.NameId))
                Case "gosub"
                    bGoSub = True
                Case "return"
                    If pvIsStatementStart(uTree, lIdx) And uTree.Tokens(lIdx + 1).Kind <= ucsTokColon Then
                        sFound = sFound & lIdx & " "
                    End If
                End Select
            ElseIf .Kind = ucsTokKeyword And .NameId = ucsKwdEnd Then
                Select Case uTree.Tokens(lIdx + 1).NameId
                Case ucsKwdSub, ucsKwdFunction, ucsKwdProperty
                    If Not bGoSub Then
                        pvFindReturns = pvFindReturns & sFound
                    End If
                    bGoSub = False
                    sFound = vbNullString
                End Select
            End If
        End With
    Next
End Function

Private Function pvIsClassEvent(uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    If lToken > 1 Then
        If pvIsAfter(uTree, lToken, ucsKwdSub) Then
            Select Case LCase$(GetNameText(uTree.Tokens(lToken).NameId))
            Case "class_initialize", "class_terminate"
                pvIsClassEvent = True
            End Select
        End If
    End If
End Function

'--- True for a name with a dot and another one after it, of any kind when lName is 0
Private Function pvIsQualified(uTree As UcsSyntaxTree, ByVal lToken As Long, ByVal lName As Long) As Boolean
    If lToken + 2 <= uTree.TokenCount Then
        If uTree.Tokens(lToken + 1).Kind = ucsTokDot And uTree.Tokens(lToken + 2).Kind = ucsTokName Then
            pvIsQualified = (lName = 0 Or uTree.Tokens(lToken + 2).NameId = lName)
        End If
    End If
End Function

'--- a name with a type after it, in a UDT
Private Function pvIsField(uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    If lToken >= uTree.TokenCount Then
        Exit Function
    ElseIf uTree.Tokens(lToken + 1).Kind = ucsTokKeyword Then
        pvIsField = (uTree.Tokens(lToken + 1).NameId = ucsKwdAs)
    Else
        pvIsField = (uTree.Tokens(lToken + 1).Kind = ucsTokOpenParen)
    End If
End Function

'--- True after As, New, Is and Implements
Private Function pvIsTypeName(uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    If lToken > 1 Then
        If uTree.Tokens(lToken - 1).Kind = ucsTokKeyword Then
            Select Case uTree.Tokens(lToken - 1).NameId
            Case ucsKwdAs, ucsKwdNew, ucsKwdIs, ucsKwdImplements
                pvIsTypeName = True
            End Select
        End If
    End If
End Function

Private Function pvFindEndOfLine(uTree As UcsSyntaxTree, ByVal lToken As Long) As Long
    pvFindEndOfLine = lToken
    Do While uTree.Tokens(pvFindEndOfLine).Kind <> ucsTokEndOfLine And uTree.Tokens(pvFindEndOfLine).Kind <> ucsTokEndOfFile
        pvFindEndOfLine = pvFindEndOfLine + 1
    Loop
End Function

'--- adds the types that VB6 takes from DefInt and the others, or Variant. The parser finds one in each line at a time. The tree
'--- and the errors are those of the new text
Private Sub pvAddTypes(sText As String, uTree As UcsSyntaxTree, uDiags As UcsDiagnostics)
    Dim uEmpty          As UcsDiagnostics
    Dim bHasTypes       As Boolean
    Dim aTypes()        As String
    Dim lToken          As Long
    Dim lIdx            As Long
    Dim sPrefix         As String
    Dim sName           As String

    sPrefix = Left$(GetErrorText(ucsErrMissingType), InStr(GetErrorText(ucsErrMissingType), "%1") - 1)
    Do
        uDiags = uEmpty
        ParseSource sText, uTree, uDiags
        SortDiagnostics uDiags
        m_lEdits = 0
        lToken = 1
        For lIdx = 1 To uDiags.Count
            If uDiags.Items(lIdx).Number = ucsErrMissingType Then
                If Not bHasTypes Then
                    aTypes = pvGetDefaultTypes(sText)
                    bHasTypes = True
                End If
                Do While pvIsTokenBefore(uTree.Tokens(lToken), uDiags.Items(lIdx))
                    lToken = lToken + 1
                Loop
                sName = Mid$(uDiags.Items(lIdx).Text, Len(sPrefix) + 1)
                With uTree.Tokens(lToken - 1)
                    pvAddEdit .Position + .Size, 0, " As " & pvGetDefaultType(aTypes, sName)
                End With
            End If
        Next
        If m_lEdits = 0 Then
            Exit Do
        End If
        sText = pvApplyEdits(sText)
    Loop
End Sub

Private Function pvIsTokenBefore(uToken As UcsToken, uDiag As UcsDiagnostic) As Boolean
    pvIsTokenBefore = uToken.Line < uDiag.Line Or (uToken.Line = uDiag.Line And uToken.Column < uDiag.Column)
End Function

'--- the type for each first letter, from A
Private Function pvGetDefaultTypes(sText As String) As String()
    Dim aTypes(0 To ucsChrUpperZ - ucsChrUpperA) As String
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim lIdx            As Long
    Dim lKind           As Long
    Dim lFirst          As Long
    Dim lLast           As Long

    For lIdx = 0 To UBound(aTypes)
        aTypes(lIdx) = "Variant"
    Next
    ScanSource sText, uTree, uDiags
    lKind = -1
    For lIdx = 1 To uTree.TokenCount
        With uTree.Tokens(lIdx)
            Select Case .Kind
            Case ucsTokEndOfLine, ucsTokColon
                lKind = -1
            Case ucsTokName
                If lKind < 0 Then
                    lKind = pvFindWord(STR_DEF_WORDS, LCase$(GetNameText(.NameId)))
                    If lKind < 0 Then
                        lIdx = pvFindEndOfLine(uTree, lIdx)
                    End If
                Else
                    lLast = Asc(UCase$(GetNameText(.NameId))) - ucsChrUpperA
                    lFirst = lLast
                    If uTree.Tokens(lIdx - 1).Kind = ucsTokMinus Then
                        lFirst = Asc(UCase$(GetNameText(uTree.Tokens(lIdx - 2).NameId))) - ucsChrUpperA
                    End If
                    For lFirst = lFirst To lLast
                        If lFirst >= 0 And lFirst <= UBound(aTypes) Then
                            aTypes(lFirst) = Split(STR_DEF_TYPES, " ")(lKind)
                        End If
                    Next
                End If
            Case Else
                If lKind < 0 Then
                    lIdx = pvFindEndOfLine(uTree, lIdx)
                End If
            End Select
        End With
    Next
    pvGetDefaultTypes = aTypes
End Function

Private Function pvFindWord(sWords As String, sWord As String) As Long
    Dim vElem           As Variant
    Dim lIdx            As Long

    pvFindWord = -1
    For Each vElem In Split(sWords, " ")
        If vElem = sWord Then
            pvFindWord = lIdx
            Exit Function
        End If
        lIdx = lIdx + 1
    Next
End Function

Private Function pvGetDefaultType(aTypes() As String, sName As String) As String
    pvGetDefaultType = "Variant"
    If UCase$(sName) Like "[A-Z]*" Then
        pvGetDefaultType = aTypes(Asc(UCase$(sName)) - ucsChrUpperA)
    End If
End Function

'--- Main is called from the start file, so it cannot be private
Private Sub pvFindMain(uProject As UcsProjectType, uTree As UcsSyntaxTree, sText As String, sName As String)
    Dim lNode           As Long
    Dim lToken          As Long

    lNode = uTree.Nodes(uTree.Root).FirstChild
    Do While lNode <> 0
        If uTree.Nodes(lNode).Kind = ucsNodProcedure Then
            If uTree.Nodes(lNode).NameId = InternName("Main") Then
                uProject.StartModule = pvGetModuleName(uTree, sName)
                lToken = uTree.Nodes(lNode).Token
                m_lEdits = 0
                Do While lToken > 1
                    lToken = lToken - 1
                    With uTree.Tokens(lToken)
                        If .Kind <> ucsTokKeyword Then
                            Exit Do
                        ElseIf .NameId = ucsKwdPrivate Then
                            pvAddEdit .Position, .Size, "Public"
                        End If
                    End With
                Loop
                sText = pvApplyEdits(sText)
                Exit Do
            End If
        End If
        lNode = uTree.Nodes(lNode).NextNode
    Loop
End Sub

'--- from Attribute VB_Name, which can differ from the name of the file
Private Function pvGetModuleName(uTree As UcsSyntaxTree, sName As String) As String
    Dim lNode           As Long

    pvGetModuleName = sName
    lNode = uTree.Nodes(uTree.Root).FirstChild
    Do While lNode <> 0
        If uTree.Nodes(lNode).Kind = ucsNodAttribute Then
            If LCase$(GetNameText(uTree.Nodes(lNode).NameId)) = "vb_name" Then
                pvGetModuleName = uTree.Nodes(uTree.Nodes(lNode).LastChild).Value
                Exit Function
            End If
        End If
        lNode = uTree.Nodes(lNode).NextNode
    Loop
End Function

'--- edits are added in the order of the source

Private Sub pvAddEdit(ByVal lPosition As Long, ByVal lSize As Long, sText As String)
    m_lEdits = m_lEdits + 1
    If m_lEdits = 1 Then
        ReDim m_aEdits(1 To 16) As UcsEditType
    ElseIf m_lEdits > UBound(m_aEdits) Then
        ReDim Preserve m_aEdits(1 To 2 * m_lEdits) As UcsEditType
    End If
    m_aEdits(m_lEdits).Position = lPosition
    m_aEdits(m_lEdits).Size = lSize
    m_aEdits(m_lEdits).Text = sText
End Sub

Private Function pvApplyEdits(sText As String) As String
    Dim aParts()        As String
    Dim lIdx            As Long
    Dim lPos            As Long

    ReDim aParts(0 To 2 * m_lEdits) As String
    lPos = 1
    For lIdx = 1 To m_lEdits
        With m_aEdits(lIdx)
            aParts(2 * lIdx - 2) = Mid$(sText, lPos, .Position - lPos)
            aParts(2 * lIdx - 1) = .Text
            lPos = .Position + .Size
        End With
    Next
    aParts(2 * m_lEdits) = Mid$(sText, lPos)
    pvApplyEdits = Join(aParts, vbNullString)
    m_lEdits = 0
End Function

'--- files

Private Function pvWriteFile(uProject As UcsProjectType, sName As String, sText As String) As Boolean
    Dim sFile           As String

    sFile = uProject.Folder & "\" & sName & STR_EXTENSION
    pvWriteFile = WriteSourceFile(GetFullPath(sFile), sText)
    If Not pvWriteFile Then
        WriteErrorOutput Replace(STR_ERR_WRITE, "%1", sFile) & vbCrLf
    End If
End Function

Private Function pvGetBaseName(sFile As String) As String
    pvGetBaseName = Mid$(sFile, InStrRev(sFile, "\") + 1)
    If InStrRev(pvGetBaseName, ".") > 1 Then
        pvGetBaseName = Left$(pvGetBaseName, InStrRev(pvGetBaseName, ".") - 1)
    End If
End Function

'--- all new files are in one folder. Windows can give a short name with ~ to another of them
Private Function pvGetUniqueName(uProject As UcsProjectType, ByVal sName As String) As String
    Dim lCount          As Long

    lCount = 1
    sName = Replace(sName, "~", "_")
    pvGetUniqueName = sName
    Do While pvHasName(uProject.Names, pvGetUniqueName)
        lCount = lCount + 1
        pvGetUniqueName = sName & lCount
    Loop
    pvAddName uProject, pvGetUniqueName
End Function

Private Sub pvAddName(uProject As UcsProjectType, sName As String)
    uProject.Names.Add sName
    uProject.Files.Add IIf(uProject.IsImported, uProject.StartFile & "\", vbNullString) & sName
End Sub

'--- a module can have the name of the library object that has the forms
Private Function pvGetMainCall(uProject As UcsProjectType) As String
    If LCase$(uProject.StartModule) <> "global" Then
        pvGetMainCall = QuoteName(uProject.StartModule) & "."
    End If
    pvGetMainCall = pvGetMainCall & "Main"
End Function

Private Sub pvRemoveName(cNames As Collection, sName As String)
    Dim lIdx            As Long

    For lIdx = cNames.Count To 1 Step -1
        If cNames.Item(lIdx) = sName Then
            cNames.Remove lIdx
        End If
    Next
End Sub

Private Function pvHasName(cNames As Collection, sName As String) As Boolean
    Dim vElem           As Variant

    For Each vElem In cNames
        If StrComp(vElem, sName, vbTextCompare) = 0 Then
            pvHasName = True
            Exit Function
        End If
    Next
End Function

'--- each compile can find more variables without a declaration, a statement shows only the first one
Private Function pvCheckResult(uProject As UcsProjectType) As Boolean
    Const LNG_MAX_PASSES As Long = 20
    Dim oCompiler       As cCompiler
    Dim uDiags          As UcsDiagnostics
    Dim lPass           As Long
    Dim cDeclared       As Collection
    Dim vElem           As Variant

    Set cDeclared = New Collection
    For lPass = 1 To LNG_MAX_PASSES
        Set oCompiler = New cCompiler
        pvCheckResult = oCompiler.CompileFile(uProject.Folder & "\" & uProject.StartFile & STR_EXTENSION)
        If pvCheckResult Then
            Exit For
        End If
        oCompiler.frGetDiagnostics uDiags
        If lPass = 1 And Not uProject.HasForms Then
            pvTryForms uProject, oCompiler, uDiags, pvCheckResult
            If pvCheckResult Then
                Exit For
            End If
        End If
        If Not pvDeclareVariables(uProject, oCompiler, uDiags, cDeclared) Then
            Exit For
        End If
    Next
    For Each vElem In uProject.Files
        pvPrintDeclared CStr(vElem), cDeclared
    Next
    If Not pvCheckResult Then
        PrintDiagnostics oCompiler, uDiags
        WriteOutput Replace(STR_PROBLEMS, "%1", uDiags.Count) & vbCrLf
    End If
End Function

'--- a project without forms can still use pictures, the screen or constants of keys
Private Sub pvTryForms(uProject As UcsProjectType, oCompiler As cCompiler, uDiags As UcsDiagnostics, IsCompiled As Boolean)
    Dim oOther          As cCompiler
    Dim uOther          As UcsDiagnostics

    uProject.UsesForms = True
    If pvWriteFile(uProject, uProject.StartFile, pvGetStartText(uProject)) Then
        Set oOther = New cCompiler
        IsCompiled = oOther.CompileFile(uProject.Folder & "\" & uProject.StartFile & STR_EXTENSION)
        oOther.frGetDiagnostics uOther
        If IsCompiled Or uOther.Count < uDiags.Count Then
            Set oCompiler = oOther
            uDiags = uOther
        Else
            uProject.UsesForms = False
            pvWriteFile uProject, uProject.StartFile, pvGetStartText(uProject)
        End If
    End If
End Sub

'--- variables that VB6 allows without Option Explicit

Private Sub pvPrintDeclared(sName As String, cDeclared As Collection)
    Dim cNames          As Collection
    Dim vElem           As Variant

    Set cNames = New Collection
    For Each vElem In cDeclared
        If Left$(vElem, Len(sName) + 1) = sName & "/" Then
            If Not pvHasName(cNames, Mid$(vElem, Len(sName) + 2)) Then
                cNames.Add Mid$(vElem, Len(sName) + 2)
            End If
        End If
    Next
    If cNames.Count > 0 Then
        WriteOutput Replace(Replace(STR_DECLARED, "%1", sName & STR_EXTENSION), "%2", ConcatCollection(cNames, ", ")) & vbCrLf
    End If
End Sub

'--- in all files with such errors, True if something is declared
Private Function pvDeclareVariables(uProject As UcsProjectType, oCompiler As cCompiler, uDiags As UcsDiagnostics, cDeclared As Collection) As Boolean
    Dim uProgram        As UcsProgram
    Dim uFound          As UcsDiagnostics
    Dim uEmpty          As UcsDiagnostics
    Dim vElem           As Variant
    Dim sFile           As String
    Dim sText           As String
    Dim lIdx            As Long
    Dim bMissing        As Boolean

    oCompiler.frGetProgram uProgram
    For Each vElem In uProject.Files
        sFile = GetFullPath(uProject.Folder & "\" & vElem & STR_EXTENSION)
        uFound = uEmpty
        ReDim uFound.Items(0 To uDiags.Count) As UcsDiagnostic
        For lIdx = 1 To uDiags.Count
            If uDiags.Items(lIdx).Number = ucsErrNoField And LenB(uProject.Members) = 0 Then
                pvReadMembers uProject
            End If
            Select Case uDiags.Items(lIdx).Number
            Case ucsErrNotDeclared, ucsErrNotVariable, ucsErrReadOnly, ucsErrLoopVariable, ucsErrNoField
                If StrComp(GetFullPath(uProgram.Files(uDiags.Items(lIdx).File)), sFile, vbTextCompare) = 0 Then
                    uFound.Count = uFound.Count + 1
                    uFound.Items(uFound.Count) = uDiags.Items(lIdx)
                End If
            Case ucsErrNoLibrary
                bMissing = True
            End Select
        Next
        If uFound.Count > 0 Then
            If pvReadSource(sFile, sText) Then
                If pvDeclareInFile(uProject, sText, CStr(vElem), uFound, cDeclared, HasObjects:=Not bMissing) Then
                    pvDeclareVariables = pvWriteFile(uProject, CStr(vElem), sText)
                End If
            End If
        End If
    Next
End Function

Private Function pvDeclareInFile(uProject As UcsProjectType, sText As String, sFile As String, uFound As UcsDiagnostics, cDeclared As Collection, ByVal HasObjects As Boolean) As Boolean
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim aTypes()        As String
    Dim cNames          As Collection
    Dim lIdx            As Long
    Dim lToken          As Long
    Dim lNode           As Long
    Dim lLast           As Long
    Dim sName           As String
    Dim bExplicit       As Boolean
    Dim bDeclare        As Boolean
    Dim lBefore         As Long
    Dim lName           As Long

    lBefore = cDeclared.Count
    ParseSource sText, uTree, uDiags
    If uDiags.Count > 0 Then
        Exit Function
    End If
    bExplicit = pvIsExplicit(uTree)
    aTypes = pvGetDefaultTypes(sText)
    SortDiagnostics uFound
    lToken = 1
    For lIdx = 1 To uFound.Count
        Do While pvIsTokenBefore(uTree.Tokens(lToken), uFound.Items(lIdx))
            lToken = lToken + 1
        Loop
        lNode = pvFindProcedure(uTree, uTree.Nodes(uTree.Root).FirstChild, lToken)
        bDeclare = (lNode <> 0)
        If uFound.Items(lIdx).Number = ucsErrNoField Then
            If bDeclare And Not bExplicit And lToken > 3 Then
                bDeclare = pvIsOtherName(uProject, uTree, lNode, lToken - 2, sText)
            Else
                bDeclare = False
            End If
            If bDeclare Then
                '--- the name before the dot
                lToken = lToken - 2
            End If
        ElseIf uFound.Items(lIdx).Number <> ucsErrNotDeclared And bDeclare Then
            '--- a name that VB6 does not have there, such as Index of a form
            bDeclare = uTree.Tokens(lToken + 1).Kind = ucsTokEqual And (pvIsStatementStart(uTree, lToken) Or pvIsAfter(uTree, lToken, ucsKwdSet) Or pvIsAfter(uTree, lToken, ucsKwdFor))
            If uFound.Items(lIdx).Number = ucsErrNotVariable And Not bExplicit And Not pvIsStatementStart(uTree, lToken) Then
                '--- a name of a class or a file where a value is needed
                bDeclare = True
            End If
            For lName = 1 To lBefore
                '--- the declaration did not help
                If cDeclared.Item(lName) = sFile & "/" & GetNameText(uTree.Tokens(lToken).NameId) Then
                    bDeclare = False
                End If
            Next
        End If
        If bDeclare Then
            bDeclare = pvIsVariable(uProject, uTree, lToken, HasObjects:=HasObjects) And (Not bExplicit Or pvIsReDim(uTree, lToken))
        End If
        If bDeclare Then
            If lNode <> lLast Then
                Set cNames = New Collection
                lLast = lNode
            End If
            sName = GetNameText(uTree.Tokens(lToken).NameId)
            If Not pvHasName(cNames, sName) Then
                cNames.Add sName
                cDeclared.Add sFile & "/" & sName
                With uTree.Tokens(pvFindEndOfLine(uTree, uTree.Nodes(lNode).Token))
                    pvAddEdit .Position, 0, vbCrLf & pvGetDeclaration(uTree, lToken, aTypes)
                End With
            End If
        End If
    Next
    If m_lEdits > 0 Then
        sText = pvApplyEdits(sText)
        pvDeclareInFile = True
    End If
End Function

'--- a variable without a declaration can have the name of a class, of a file, or of what an MDI form does not have
Private Function pvIsOtherName(uProject As UcsProjectType, uTree As UcsSyntaxTree, ByVal lProcedure As Long, ByVal lToken As Long, sText As String) As Boolean
    Dim sName           As String
    Dim vElem           As Variant
    Dim sOther          As String
    Dim lIdx            As Long

    If uTree.Tokens(lToken).Kind <> ucsTokName Or uTree.Tokens(lToken + 1).Kind <> ucsTokDot Or uTree.Tokens(lToken - 1).Kind = ucsTokDot Then
        Exit Function
    End If
    sName = LCase$(GetNameText(uTree.Tokens(lToken).NameId))
    pvIsOtherName = (InStr(uProject.ClassNames, " " & sName & " ") <> 0)
    If Not pvIsOtherName Then
        For Each vElem In uProject.Sources
            If LCase$(Right$(vElem, 4)) <> ".bas" And LCase$(pvGetBaseName(CStr(vElem))) = sName Then
                pvIsOtherName = True
            End If
        Next
    End If
    If Not pvIsOtherName And InStr(STR_FORM_MEMBERS, " " & sName & " ") <> 0 Then
        pvIsOtherName = (InStr(1, sText, "Attribute VB_Name = """ & uProject.MdiForm & """", vbTextCompare) <> 0 And LenB(uProject.MdiForm) <> 0)
    End If
    If Not pvIsOtherName Then
        For Each vElem In Split(STR_CONTROL_LIBRARIES)
            If InStr(1, uProject.Controls, vElem & STR_EXTENSION, vbTextCompare) <> 0 Then
                GetLibraryText CStr(vElem), sOther
                If InStr(1, sOther, vbCrLf & "Public Class " & sName & vbCrLf, vbTextCompare) <> 0 Then
                    pvIsOtherName = True
                End If
            End If
        Next
    End If
    If pvIsOtherName Then
        '--- but not one that is declared
        For lIdx = uTree.Nodes(lProcedure).Token To uTree.Nodes(lProcedure).EndToken
            If uTree.Tokens(lIdx).NameId = uTree.Tokens(lToken).NameId And pvIsAfter(uTree, lIdx + 2, ucsKwdAs) Then
                pvIsOtherName = False
                Exit Function
            End If
        Next
        pvIsOtherName = (InStr(uProject.Members, " " & sName & " ") = 0)
    End If
End Function

'--- what all files declare. ParseSource starts the list of names again, so no other tree can be in use
Private Sub pvReadMembers(uProject As UcsProjectType)
    Dim vElem           As Variant
    Dim sText           As String
    Dim uTree           As UcsSyntaxTree
    Dim uEmpty          As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim cMembers        As Collection

    Set cMembers = New Collection
    For Each vElem In uProject.Files
        If pvReadSource(GetFullPath(uProject.Folder & "\" & vElem & STR_EXTENSION), sText) Then
            uTree = uEmpty
            ParseSource sText, uTree, uDiags
            cMembers.Add pvGetMembers(uTree)
        End If
    Next
    uProject.Members = ConcatCollection(cMembers, " ")
End Sub

Private Function pvGetDeclaration(uTree As UcsSyntaxTree, ByVal lToken As Long, aTypes() As String) As String
    Dim sName           As String
    Dim sType           As String

    sName = GetNameText(uTree.Tokens(lToken).NameId)
    sType = pvGetDefaultType(aTypes, sName)
    If uTree.Tokens(lToken).DataType <> ucsTypNone Then
        sType = GetTypeText(uTree.Tokens(lToken).DataType)
    End If
    pvGetDeclaration = "    Dim " & IIf(uTree.Tokens(lToken).IsBracketed, "[" & sName & "]", sName) & IIf(pvIsReDim(uTree, lToken), "()", vbNullString) & " As " & sType
End Function

Private Function pvIsExplicit(uTree As UcsSyntaxTree) As Boolean
    Dim lIdx            As Long

    For lIdx = 2 To uTree.TokenCount
        If uTree.Tokens(lIdx).Kind = ucsTokName And uTree.Tokens(lIdx - 1).Kind = ucsTokKeyword And uTree.Tokens(lIdx - 1).NameId = ucsKwdOption Then
            If LCase$(GetNameText(uTree.Tokens(lIdx).NameId)) = "explicit" Then
                pvIsExplicit = True
                Exit For
            End If
        End If
    Next
End Function

'--- the procedure with the token, also in a class. The first node of a file has the code outside procedures
Private Function pvFindProcedure(uTree As UcsSyntaxTree, ByVal lNode As Long, ByVal lToken As Long) As Long
    Do While lNode <> 0 And pvFindProcedure = 0
        If uTree.Nodes(lNode).Token <= lToken And uTree.Nodes(lNode).EndToken >= lToken Then
            If uTree.Nodes(lNode).Kind = ucsNodProcedure And lNode <> uTree.Nodes(uTree.Root).FirstChild Then
                pvFindProcedure = lNode
            ElseIf uTree.Nodes(lNode).Kind = ucsNodClass Then
                pvFindProcedure = pvFindProcedure(uTree, uTree.Nodes(lNode).FirstChild, lToken)
            End If
        End If
        lNode = uTree.Nodes(lNode).NextNode
    Loop
End Function

'--- not a procedure, an object, a constant of a library or a control that is left out
Private Function pvIsVariable(uProject As UcsProjectType, uTree As UcsSyntaxTree, ByVal lToken As Long, ByVal HasObjects As Boolean) As Boolean
    Dim sName           As String
    Dim bConstant       As Boolean
    Dim lIdx            As Long
    Dim sText           As String
    Dim vElem           As Variant

    If uTree.Tokens(lToken).Kind <> ucsTokName Then
        Exit Function
    End If
    sName = GetNameText(uTree.Tokens(lToken).NameId)
    '--- with all libraries the constants are known
    bConstant = Not HasObjects And uTree.Tokens(lToken + 1).Kind <> ucsTokDot And uTree.Tokens(lToken + 1).Kind <> ucsTokBang And Not pvIsReDim(uTree, lToken)
    For lIdx = 2 To 3
        If bConstant And InStr(STR_CONSTANTS, "|" & Left$(sName, lIdx) & "|") > 0 Then
            If Mid$(sName, lIdx + 1, 1) Like "[A-Z]" Then
                Exit Function
            End If
        End If
    Next
    If LCase$(Left$(sName, 2)) = "vb" Then
        '--- a constant that is known when the program uses forms
        GetLibraryText Mid$(STR_FORMS, 5, Len(STR_FORMS) - 8), sText
        If InStr(1, sText, " " & sName & " = ", vbTextCompare) > 0 Then
            Exit Function
        End If
    End If
    For Each vElem In uProject.Notes
        If InStr(1, vElem, " control " & sName & " is left out", vbTextCompare) > 0 Then
            Exit Function
        End If
    Next
    If pvIsReDim(uTree, lToken) Then
        pvIsVariable = True
        Exit Function
    End If
    Select Case uTree.Tokens(lToken + 1).Kind
    Case ucsTokOpenParen
        Exit Function
    Case ucsTokDot, ucsTokBang
        '--- it can be from a library that is not found
        pvIsVariable = HasObjects
        Exit Function
    End Select
    '--- a statement that starts with the name and has no equal sign is a call
    pvIsVariable = True
    If pvIsStatementStart(uTree, lToken) Then
        pvIsVariable = (uTree.Tokens(lToken + 1).Kind = ucsTokEqual)
    ElseIf pvIsAfter(uTree, lToken, ucsKwdCall) Then
        pvIsVariable = False
    End If
End Function

Private Function pvIsStatementStart(uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    With uTree.Tokens(lToken - 1)
        Select Case .Kind
        Case ucsTokEndOfLine, ucsTokColon
            pvIsStatementStart = True
        Case ucsTokKeyword
            pvIsStatementStart = (.NameId = ucsKwdThen Or .NameId = ucsKwdElse)
        End Select
    End With
End Function

Private Function pvIsAfter(uTree As UcsSyntaxTree, ByVal lToken As Long, ByVal lKeyword As Long) As Boolean
    pvIsAfter = (uTree.Tokens(lToken - 1).Kind = ucsTokKeyword And uTree.Tokens(lToken - 1).NameId = lKeyword)
End Function

'--- True for each array of the statement
Private Function pvIsReDim(uTree As UcsSyntaxTree, ByVal lToken As Long) As Boolean
    Dim lIdx            As Long
    Dim lDepth          As Long

    If uTree.Tokens(lToken - 1).Kind <> ucsTokKeyword And uTree.Tokens(lToken - 1).Kind <> ucsTokComma Then
        Exit Function
    End If
    For lIdx = lToken - 1 To 1 Step -1
        Select Case uTree.Tokens(lIdx).Kind
        Case ucsTokEndOfLine, ucsTokColon
            Exit For
        Case ucsTokCloseParen
            lDepth = lDepth + 1
        Case ucsTokOpenParen
            lDepth = lDepth - 1
            If lDepth < 0 Then
                Exit For
            End If
        Case ucsTokKeyword
            If uTree.Tokens(lIdx).NameId = ucsKwdReDim Then
                pvIsReDim = True
                Exit For
            End If
        End Select
    Next
End Function
