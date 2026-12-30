Attribute VB_Name = "mdFormImport"
'=========================================================================
'
' VeryBasic
'
' veb import: makes the designer part of a form or a user control from the
' start of its .frm or .ctl file and from the .frx file
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

'--- libraries
Private Const STR_LIBRARIES             As String = "|vb=forms|comctllib=comctllib|mscomctllib=comctllib|comctl2=mscomctl2|mscomctl2=mscomctl2|mscomdlg=mscomdlg|richtextlib=richtextlib|"
Private Const STR_LIBRARY_FILES         As String = "forms comctllib mscomctl2 mscomdlg richtextlib"
Private Const STR_LIBRARY_ENUMS         As String = " alignment appearance arrows format orientation startofweek "
Private Const STR_ITEMS                 As String = "|panels=Panels Panel|tabs=Tabs Tab|images=ListImages ListImage|columnheader=ColumnHeaders ColumnHeader|buttons=Buttons Button|buttonmenus=ButtonMenus ButtonMenu|"
'--- properties
Private Const STR_RENAMED               As String = "|allowreorder=AllowColumnReorder|button.imageindex=Image|button.imagekey=Image|colhdricons=ColumnHeaderIcons|tab.imageindex=Image|tab.imagekey=Image|columnheader.imageindex=Icon|columnheader.imagekey=Icon|currentdate=Value|readonly=Locked|"
Private Const STR_IMAGE_LISTS           As String = " imagelist hotimagelist disabledimagelist icons smallicons columnheadericons "
Private Const STR_HIMETRIC              As String = " buttonheight buttonwidth indentation minwidth tabfixedheight tabfixedwidth "
Private Const STR_NO_PLACE              As String = " commondialog imagelist timer "
Private Const STR_IGNORED               As String = " _extentx _extenty _version alignable buddydispid clipbehavior controlcontainer controltype datafield dataformat datamember datasource defaultcancel dragicon dragmode editatdesigntime edgesupport forwardfocus fullheight fullwidth hitbehavior imagevartype imemode invisibleatruntime linkitem linkmode linktimeout linktopic lockcontrols maskcolor moveable negotiate negotiatemenus negotiateposition numbuttonmenus numbuttons numitems origbottom origleft origright origtop palette palettemode propertypages public righttoleft subitemindex textsave toolboxbitmap usemaskcolor whatsthisbutton whatsthishelp windowlist windowless "
Private Const STR_EXTENDER              As String = " align cancel causesvalidation default helpcontextid tabindex tabstop tag tooltiptext visible whatsthishelpid "
Private Const STR_SCALE                 As String = " scaleheight scaleleft scalemode scaletop scalewidth "
'--- written code
Private Const STR_HEADER                As String = "'--- made by veb import from %1"
Private Const STR_INDENT                As String = "    "
Private Const STR_BASE_PREFIX           As String = "Base"
Private Const STR_LINE_BREAK            As String = " & vbCrLf"
Private Const LNG_BYTES_IN_LINE         As Long = 40
Private Const LNG_TEXT_IN_LINE          As Long = 200
'--- notes
Private Const STR_PLACE                 As String = "%1(%2): %3"
Private Const STR_NO_CONTROL            As String = "%1 is not supported, the control %2 is left out"
Private Const STR_NO_PROPERTY           As String = "%1 of %2 is not supported"
Private Const STR_NO_DATA               As String = "the value of %1 cannot be read from %2"
Private Const STR_NO_REPORT             As String = "%1 is left out, ActiveReports cannot read it or is not registered on this computer"
'--- pictures
Private Const LNG_PICTURE_ID            As Long = &HE35204
Private Const LNG_PICTURE_HEADER        As Long = 12
Private Const LNG_PICTURE_SIGNATURE     As Long = &H746C
'--- fonts
Private Const STR_FONT_ID               As String = "{0BE35203-8F91-11CE-9DE3-00AA004BB851}"
Private Const LNG_FONT_ID               As Long = &HE35203
Private Const LNG_FONT_HEADER           As Long = 31
Private Const LNG_FONT_SCALE            As Long = 10000
Private Const LNG_WEIGHT_NORMAL         As Long = 400
Private Const LNG_WEIGHT_BOLD           As Long = 700
'--- other data
Private Const LNG_CONTROL_HEADER        As Long = 28
Private Const LNG_ARRAY_ID              As Long = &HE87400
Private Const LNG_ARRAY_BYTES           As Long = &H10011
Private Const LNG_ARRAY_HEADER          As Long = 32
Private Const LNG_LONG_TEXT             As Long = 255
Private Const LNG_NO_INDEX              As Long = -1
Private Const LNG_FIXED_DIALOG          As Long = 3
'--- units
Private Const LNG_TWIPS_PER_INCH        As Long = 1440
Private Const LNG_HIMETRIC_PER_INCH     As Long = 2540

'--- source
Private m_sFile                     As String
Private m_sProject                  As String
Private m_sProjects                 As String
Private m_sDataFile                 As String
Private m_baData()                  As Byte
'--- controls
Private m_aControls()               As UcsControlType
Private m_lControls                 As Long
Private m_aProperties()             As UcsPropertyType
Private m_lProperties               As Long
'--- library
Private m_sBase                     As String
Private m_sBaseName                 As String
Private m_sControls                 As String
Private m_sMembers                  As String
'--- result
Private m_cCode                     As Collection
Private m_cConstants                As Collection
Private m_cNotes                    As Collection

Private Enum UcsPicturePartEnum
    ucsPicSignature = 4
    ucsPicSize = 8
End Enum

Private Enum UcsArrayPlaceEnum
    ucsArrClass = 4
    ucsArrType = 20
    ucsArrCount = 24
End Enum

Private Enum UcsFontPartEnum
    ucsFnpClass = 4
    ucsFnpCharset = 21
    ucsFnpStyle = 23
    ucsFnpWeight = 24
    ucsFnpSize = 26
End Enum

Private Enum UcsFontStyleEnum
    ucsFnsItalic = 2
    ucsFnsUnderline = 4
    ucsFnsStrikethrough = 8
End Enum

Private Type UcsControlType
    Library             As String
    ClassName           As String
    Name                As String
    Line                As Long
    Parent              As Long
    Index               As Long
    IsUser              As Boolean
    IsHosted            As Boolean
    IsMissing           As Boolean
End Type

'--- Value is as in the file. Group is the path of the property that it is a part of. IsOwn is for a property of the control
'--- with the same name as one that the form gives
Private Type UcsPropertyType
    Control             As Long
    Group               As String
    GroupId             As String
    Name                As String
    Value               As String
    Comment             As String
    IsOwn               As Boolean
    Line                As Long
End Type

'=========================================================================
' Functions
'=========================================================================

'--- sHeader is the file up to its first Attribute, sControls has the libraries whose controls have classes, as in FindPair, and
'--- sProjects the other projects with controls. sMembers has the names of the members in the code, between spaces. Returns the
'--- text of the designer part, empty for other files
Public Function ImportDesigner(sHeader As String, sFile As String, sClass As String, sProject As String, sControls As String, sProjects As String, sMembers As String, cNotes As Collection) As String
    pvParseHeader sHeader
    If m_lControls = 0 Then
        Exit Function
    End If
    m_sBase = m_aControls(1).ClassName
    m_sFile = sFile
    Set m_cNotes = cNotes
    If StrComp(m_sBase, STR_REPORT_CLASS, vbTextCompare) = 0 Then
        ImportDesigner = pvImportReport(sClass, sMembers)
        Exit Function
    ElseIf m_sBase <> "Form" And m_sBase <> "UserControl" Then
        pvAddNote m_aControls(1).Line, STR_NO_CONTROL, m_aControls(1).Library & "." & m_sBase, m_aControls(1).Name
        Exit Function
    End If
    m_sBaseName = IIf(InStr(sMembers, " " & LCase$(m_sBase) & " ") <> 0, STR_BASE_PREFIX, vbNullString) & m_sBase
    pvReadLibrary
    m_sProject = LCase$(sProject)
    m_sControls = sControls
    m_sProjects = sProjects
    m_sDataFile = vbNullString
    Set m_cCode = New Collection
    Set m_cConstants = New Collection
    pvFindMissing
    pvAddTaskbar
    pvWriteProperties 1
    pvWriteChildren 1
    pvWriteControlNames
    ImportDesigner = pvGetDesignerText(sClass)
    Set m_cNotes = Nothing
    Set m_cCode = Nothing
    Set m_cConstants = Nothing
    Erase m_baData
End Function

'--- a report of ActiveReports: its own data and a variable for each section and control in it
Private Function pvImportReport(sClass As String, sMembers As String) As String
    Dim lIdx            As Long
    Dim lData           As Long
    Dim lOffset         As Long
    Dim lSize           As Long
    Dim baData()        As Byte
    Dim lByte           As Long
    Dim cExtents        As Collection
    Dim cMembers        As Collection
    Dim sConstant       As String
    Dim cLines          As Collection
    Dim vElem           As Variant
    Dim sSection        As String

    m_sBase = "ActiveReport"
    m_sDataFile = vbNullString
    Set m_cConstants = New Collection
    Set cExtents = New Collection
    For lIdx = 1 To m_lProperties
        With m_aProperties(lIdx)
            Select Case LCase$(.Name)
            Case "sectiondata"
                If pvIsData(.Value) Then
                    If pvFindData(lIdx, lOffset) Then
                        lData = lIdx
                    End If
                End If
            Case "_extentx", "_extenty"
                cExtents.Add Array(.Name, CLng(Val(.Value)))
            End Select
        End With
    Next
    If lData = 0 Then
        Exit Function
    End If
    '--- the first number is the size of the rest
    lSize = pvReadNumber(lOffset, 4) + 4
    If lOffset + lSize > UBound(m_baData) + 1 Then
        lSize = UBound(m_baData) + 1 - lOffset
    End If
    ReDim baData(0 To lSize - 1) As Byte
    For lByte = 0 To lSize - 1
        baData(lByte) = m_baData(lOffset + lByte)
    Next
    If Not ReadReportMembers(baData, cExtents, cMembers) Then
        pvAddNote m_aControls(1).Line, STR_NO_REPORT, m_aControls(1).Name, vbNullString
        Exit Function
    End If
    sConstant = pvAddBytes(lData, lOffset, lSize)
    Set cLines = New Collection
    cLines.Add Replace(STR_HEADER, "%1", pvGetFileName(m_sFile))
    cLines.Add "Option Explicit"
    cLines.Add vbNullString
    cLines.Add "Import ""std\ActiveX.veb"""
    cLines.Add vbNullString
    cLines.Add "Partial Class " & sClass
    cLines.Add STR_INDENT & "Private Designer    As ActiveXDesigner"
    cLines.Add STR_INDENT & "Attribute VB_Base = ""Designer"""
    cLines.Add STR_INDENT & "Private WithEvents " & pvPad(m_sBase, 17) & "As " & STR_REPORT_PREFIX & m_sBase
    cLines.Add STR_INDENT & "Attribute VB_Base = """ & m_sBase & """"
    For Each vElem In cMembers
        cLines.Add STR_INDENT & "Public " & pvPad(IIf(LenB(vElem(0)) = 0, "WithEvents ", vbNullString) & QuoteName(CStr(vElem(1))), 29) & "As " & vElem(2)
    Next
    cLines.Add m_cConstants.Item(1)
    cLines.Add vbNullString
    cLines.Add STR_INDENT & "Private Sub Class_Initialize()"
    cLines.Add STR_INDENT & STR_INDENT & "Set Designer = New ActiveXDesigner"
    cLines.Add STR_INDENT & STR_INDENT & "Set " & m_sBase & " = Designer.CreateDesigner(Me, """ & STR_REPORT_CLASS & """" & GetLicense(STR_REPORT_CLASS) & ")"
    For Each vElem In cExtents
        cLines.Add STR_INDENT & STR_INDENT & "Designer.StoreProperty """ & vElem(0) & """, " & vElem(1)
    Next
    cLines.Add STR_INDENT & STR_INDENT & "Designer.StoreData ""SectionData"", " & sConstant
    cLines.Add STR_INDENT & STR_INDENT & "Designer.LoadDesigner"
    For Each vElem In cMembers
        If LenB(vElem(0)) = 0 Then
            If LenB(sSection) <> 0 Then
                cLines.Add STR_INDENT & STR_INDENT & "End With"
            End If
            sSection = vElem(1)
            cLines.Add STR_INDENT & STR_INDENT & "Set " & QuoteName(sSection) & " = " & m_sBase & ".Sections(""" & sSection & """)"
            cLines.Add STR_INDENT & STR_INDENT & "With " & QuoteName(sSection) & ".Controls"
        Else
            cLines.Add STR_INDENT & STR_INDENT & STR_INDENT & "Set " & QuoteName(CStr(vElem(1))) & " = .Item(""" & vElem(1) & """)"
        End If
    Next
    If LenB(sSection) <> 0 Then
        cLines.Add STR_INDENT & STR_INDENT & "End With"
    End If
    If InStr(sMembers, " activereport_initialize ") <> 0 Then
        cLines.Add STR_INDENT & STR_INDENT & "ActiveReport_Initialize"
    End If
    cLines.Add STR_INDENT & "End Sub"
    cLines.Add vbNullString
    cLines.Add STR_INDENT & "Private Sub Class_Terminate()"
    If InStr(sMembers, " activereport_terminate ") <> 0 Then
        cLines.Add STR_INDENT & STR_INDENT & "ActiveReport_Terminate"
    End If
    cLines.Add STR_INDENT & STR_INDENT & "Designer.UnloadDesigner"
    cLines.Add STR_INDENT & STR_INDENT & "Set " & m_sBase & " = Nothing"
    cLines.Add STR_INDENT & "End Sub"
    cLines.Add "End Class"
    cLines.Add vbNullString
    pvImportReport = ConcatCollection(cLines, vbCrLf)
    Set m_cConstants = Nothing
    Erase m_baData
End Function

'--- the second part of |name=second|
Public Function FindPair(sPairs As String, ByVal sName As String) As String
    Dim lPos            As Long

    lPos = InStr(sPairs, "|" & LCase$(sName) & "=")
    If lPos <> 0 Then
        lPos = lPos + Len(sName) + 2
        FindPair = Mid$(sPairs, lPos, InStr(lPos, sPairs, "|") - lPos)
    End If
End Function

Private Function pvGetDesignerText(sClass As String) As String
    Dim cLines          As Collection
    Dim vElem           As Variant
    Dim lIdx            As Long
    Dim sNames          As String

    Set cLines = New Collection
    cLines.Add Replace(STR_HEADER, "%1", pvGetFileName(m_sFile))
    cLines.Add "Option Explicit"
    cLines.Add vbNullString
    cLines.Add "Partial Class " & sClass
    cLines.Add STR_INDENT & "Private WithEvents " & pvPad(m_sBaseName, 17) & "As " & m_sBase
    cLines.Add STR_INDENT & "Attribute VB_Base = """ & m_sBaseName & """"
    sNames = "|"
    For lIdx = 2 To m_lControls
        With m_aControls(lIdx)
            If Not .IsMissing Then
                If InStr(sNames, "|" & LCase$(.Name) & "|") = 0 Then
                    sNames = sNames & LCase$(.Name) & "|"
                    cLines.Add STR_INDENT & "Public WithEvents " & pvPad(QuoteName(.Name) & IIf(.Index <> LNG_NO_INDEX, "()", vbNullString), 18) & "As " & .ClassName
                End If
            End If
        End With
    Next
    For Each vElem In m_cConstants
        cLines.Add vElem
    Next
    cLines.Add vbNullString
    cLines.Add STR_INDENT & "Private Sub Class_Initialize()"
    cLines.Add STR_INDENT & STR_INDENT & "Set " & m_sBaseName & " = New " & m_sBase
    cLines.Add STR_INDENT & STR_INDENT & m_sBaseName & ".Attach Me"
    cLines.Add STR_INDENT & "End Sub"
    cLines.Add vbNullString
    cLines.Add STR_INDENT & "Private Sub Class_Terminate()"
    cLines.Add STR_INDENT & STR_INDENT & m_sBaseName & ".Detach"
    cLines.Add STR_INDENT & "End Sub"
    cLines.Add vbNullString
    cLines.Add STR_INDENT & "Private Sub " & m_sBase & "_CreateControls()"
    For Each vElem In m_cCode
        cLines.Add STR_INDENT & STR_INDENT & vElem
    Next
    cLines.Add STR_INDENT & "End Sub"
    cLines.Add "End Class"
    cLines.Add vbNullString
    pvGetDesignerText = ConcatCollection(cLines, vbCrLf)
End Function

Private Function pvPad(sText As String, ByVal lSize As Long) As String
    pvPad = sText & Space$(IIf(Len(sText) < lSize, lSize - Len(sText), 1))
End Function

Private Function pvGetFileName(sFile As String) As String
    pvGetFileName = Mid$(sFile, InStrRev(sFile, "\") + 1)
End Function

'--- a name that is a word of the language needs brackets
Public Function QuoteName(sName As String) As String
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics

    ScanSource sName, uTree, uDiags
    QuoteName = sName
    If uTree.Tokens(1).Kind = ucsTokKeyword Then
        QuoteName = "[" & sName & "]"
    End If
End Function

Private Sub pvAddCode(ByVal lIndent As Long, sText As String)
    m_cCode.Add Space$(lIndent * Len(STR_INDENT)) & sText
End Sub

Private Sub pvAddNote(ByVal lLine As Long, sText As String, sFirst As String, sSecond As String)
    m_cNotes.Add Replace(Replace(Replace(STR_PLACE, "%1", pvGetFileName(m_sFile)), "%2", lLine), "%3", Replace(Replace(sText, "%1", sFirst), "%2", sSecond))
End Sub

'--- the start of the file

Private Sub pvParseHeader(sHeader As String)
    Dim vElem           As Variant
    Dim sLine           As String
    Dim lLine           As Long
    Dim lCurrent        As Long
    Dim cGroups         As Collection
    Dim aParts()        As String
    Dim lPos            As Long

    m_lControls = 0
    m_lProperties = 0
    ReDim m_aControls(1 To 16) As UcsControlType
    ReDim m_aProperties(1 To 64) As UcsPropertyType
    Set cGroups = New Collection
    For Each vElem In Split(Replace(sHeader, vbCr, vbNullString), vbLf)
        lLine = lLine + 1
        sLine = Trim$(Replace(vElem, vbTab, " "))
        lPos = InStr(sLine, "=")
        If Left$(sLine, 6) = "Begin " Then
            aParts = Split(Trim$(Mid$(sLine, 7)) & "  ", " ")
            m_lControls = m_lControls + 1
            If m_lControls > UBound(m_aControls) Then
                ReDim Preserve m_aControls(1 To 2 * m_lControls) As UcsControlType
            End If
            With m_aControls(m_lControls)
                .Library = Left$(aParts(0), InStr(aParts(0) & ".", ".") - 1)
                .ClassName = Mid$(aParts(0), InStr(aParts(0), ".") + 1)
                .Name = aParts(1)
                .Line = lLine
                .Parent = lCurrent
                .Index = LNG_NO_INDEX
            End With
            lCurrent = m_lControls
        ElseIf sLine = "End" And lCurrent <> 0 Then
            lCurrent = m_aControls(lCurrent).Parent
        ElseIf Left$(sLine, 14) = "BeginProperty " Then
            aParts = Split(Trim$(Mid$(sLine, 15)) & "  ", " ")
            If cGroups.Count > 0 Then
                aParts(0) = Split(cGroups.Item(cGroups.Count), "|")(0) & "." & aParts(0)
            End If
            cGroups.Add aParts(0) & "|" & aParts(1)
        ElseIf sLine = "EndProperty" Then
            If cGroups.Count > 0 Then
                cGroups.Remove cGroups.Count
            End If
        ElseIf lPos > 0 And lCurrent <> 0 Then
            If cGroups.Count > 0 Then
                aParts = Split(cGroups.Item(cGroups.Count), "|")
            Else
                aParts = Split("|", "|")
            End If
            pvAddProperty lCurrent, aParts(0), aParts(1), Trim$(Left$(sLine, lPos - 1)), Trim$(Mid$(sLine, lPos + 1)), lLine
        End If
    Next
End Sub

Private Sub pvAddProperty(ByVal lControl As Long, sGroup As String, sGroupId As String, sName As String, sValue As String, ByVal lLine As Long)
    Dim lEnd            As Long
    Dim lIdx            As Long

    '--- the comment is after a text or a number
    lEnd = 1
    If Left$(sValue, 1) = """" Or Left$(sValue, 2) = "$""" Then
        lEnd = InStr(sValue, """")
        Do
            lEnd = InStr(lEnd + 1, sValue, """")
            If lEnd = 0 Then
                lEnd = Len(sValue)
                Exit Do
            ElseIf Mid$(sValue, lEnd + 1, 1) <> """" Then
                Exit Do
            End If
            lEnd = lEnd + 1
        Loop
    End If
    lEnd = InStr(lEnd, sValue & "'", "'")
    For lIdx = m_lProperties To 1 Step -1
        '--- a control that wrote a property twice reads the first one
        If m_aProperties(lIdx).Control <> lControl Then
            Exit For
        ElseIf LenB(sGroup & m_aProperties(lIdx).Group) = 0 And LCase$(m_aProperties(lIdx).Name) = LCase$(sName) Then
            Exit Sub
        End If
    Next
    m_lProperties = m_lProperties + 1
    If m_lProperties > UBound(m_aProperties) Then
        ReDim Preserve m_aProperties(1 To 2 * m_lProperties) As UcsPropertyType
    End If
    With m_aProperties(m_lProperties)
        .Control = lControl
        .Group = sGroup
        .GroupId = sGroupId
        .Name = Replace(sName, "Object.", vbNullString)
        .IsOwn = (.Name <> sName)
        .Value = RTrim$(Left$(sValue, lEnd - 1))
        .Comment = Trim$(Mid$(sValue, lEnd + 1))
        .Line = lLine
        If .Value Like "*#,#*" And Not .Value Like "*[!0-9,eE+-]*" Then
            '--- some controls write a number as it is in the regional settings
            .Value = Replace(.Value, ",", ".")
        End If
        If LCase$(sName) = "index" And LenB(sGroup) = 0 Then
            m_aControls(lControl).Index = Val(sValue)
        End If
    End With
End Sub

'--- VB6 writes ShowInTaskbar for a dialog only when it is off, here that is what a dialog has until it is set
Private Sub pvAddTaskbar()
    Dim lIdx            As Long
    Dim bDialog         As Boolean

    For lIdx = 1 To m_lProperties
        If m_aProperties(lIdx).Control = 1 And LenB(m_aProperties(lIdx).Group) = 0 Then
            Select Case LCase$(m_aProperties(lIdx).Name)
            Case "showintaskbar"
                Exit Sub
            Case "borderstyle"
                bDialog = (Val(m_aProperties(lIdx).Value) >= LNG_FIXED_DIALOG)
            End Select
        End If
    Next
    If bDialog Then
        pvAddProperty 1, vbNullString, vbNullString, "ShowInTaskbar", "-1  'True", m_aControls(1).Line
    End If
End Sub

'--- controls of classes that are not there, with everything on them
Private Sub pvFindMissing()
    Dim lIdx            As Long

    For lIdx = 2 To m_lControls
        With m_aControls(lIdx)
            .IsHosted = (LenB(FindPair(m_sControls, .Library)) <> 0)
            .IsUser = (LCase$(.Library) = m_sProject Or .IsHosted)
            If .IsHosted Then
                .ClassName = FindPair(m_sControls, .Library) & "." & .ClassName
            ElseIf LenB(FindPair(m_sProjects, .Library)) <> 0 Then
                .IsUser = True
                .ClassName = .Library & "." & .ClassName
            End If
            If m_aControls(.Parent).IsMissing Then
                .IsMissing = True
            ElseIf Not .IsUser And InStr(m_sMembers, "|" & LCase$(.ClassName) & ".library=" & FindPair(STR_LIBRARIES, .Library) & "|") = 0 Then
                .IsMissing = True
                pvAddNote .Line, STR_NO_CONTROL, .Library & "." & .ClassName, .Name
            End If
        End With
    Next
End Sub

'--- what the library has

Private Sub pvReadLibrary()
    Dim vFile           As Variant
    Dim sText           As String
    Dim vElem           As Variant
    Dim sLine           As String
    Dim cMembers        As Collection
    Dim sClass          As String
    Dim sField          As String
    Dim aParts()        As String

    If LenB(m_sMembers) <> 0 Then
        Exit Sub
    End If
    Set cMembers = New Collection
    cMembers.Add vbNullString
    For Each vFile In Split(STR_LIBRARY_FILES, " ")
        GetLibraryText CStr(vFile), sText
        For Each vElem In Split(LCase$(sText), vbCrLf)
            sLine = Trim$(vElem)
            If sLine Like "p* class *" Then
                sClass = Mid$(sLine, InStr(sLine, " class ") + 7)
                sField = vbNullString
            ElseIf sLine Like "private * as *" Then
                sField = Mid$(sLine, InStr(sLine, " as ") + 4)
            ElseIf sLine Like "attribute vb_base = *" Then
                cMembers.Add sClass & ".base=" & sField
                cMembers.Add sClass & ".library=" & vFile
            ElseIf sLine Like "public property let *" Or sLine Like "public property set *" Then
                aParts = Split(Replace(sLine, "(", " "), " ")
                cMembers.Add sClass & "." & aParts(3) & "=" & aParts(2)
            End If
        Next
    Next
    cMembers.Add vbNullString
    m_sMembers = ConcatCollection(cMembers, "|")
End Sub

'--- let or set, empty if the class and its bases do not have the property
Private Function pvFindProperty(ByVal sClass As String, sName As String) As String
    Dim lPos            As Long

    Do While LenB(sClass) <> 0
        lPos = InStr(m_sMembers, "|" & sClass & "." & LCase$(sName) & "=")
        If lPos <> 0 Then
            lPos = InStr(lPos, m_sMembers, "=")
            pvFindProperty = Mid$(m_sMembers, lPos + 1, 3)
            Exit Function
        End If
        lPos = InStr(m_sMembers, "|" & sClass & ".base=")
        If lPos = 0 Then
            Exit Do
        End If
        lPos = InStr(lPos, m_sMembers, "=")
        sClass = Mid$(m_sMembers, lPos + 1, InStr(lPos, m_sMembers, "|") - lPos - 1)
    Loop
End Function

'--- code

'--- places are in twips in the file, except those of lines. So the scale of the container is set after its controls
Private Sub pvWriteChildren(ByVal lParent As Long)
    Dim lIdx            As Long
    Dim sParent         As String

    For lIdx = lParent + 1 To m_lControls
        If m_aControls(lIdx).Parent = lParent And Not m_aControls(lIdx).IsMissing Then
            pvWriteNewControl lIdx
            pvWriteProperties lIdx
            pvWriteChildren lIdx
        End If
    Next
    sParent = pvGetVariable(lParent)
    pvWriteScale lParent, sParent
    For lIdx = 1 To m_lProperties
        With m_aProperties(lIdx)
            If m_aControls(.Control).Parent = lParent And m_aControls(.Control).ClassName = "Line" And .Name Like "[XY][12]" Then
                pvAddCode 0, pvGetVariable(.Control) & "." & .Name & " = " & .Value
            End If
        End With
    Next
End Sub

Private Function pvGetVariable(ByVal lControl As Long) As String
    With m_aControls(lControl)
        If lControl = 1 Then
            pvGetVariable = m_sBaseName
        Else
            pvGetVariable = QuoteName(.Name)
            If .Index <> LNG_NO_INDEX Then
                pvGetVariable = pvGetVariable & "(" & .Index & ")"
            End If
        End If
    End With
End Function

Private Sub pvWriteNewControl(ByVal lControl As Long)
    Dim lIdx            As Long
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim bFound          As Boolean
    Dim sText           As String

    With m_aControls(lControl)
        If .Index <> LNG_NO_INDEX Then
            lFirst = .Index
            lLast = .Index
            For lIdx = 2 To m_lControls
                If Not m_aControls(lIdx).IsMissing Then
                    If LCase$(m_aControls(lIdx).Name) = LCase$(.Name) Then
                        bFound = bFound Or lIdx < lControl
                        If m_aControls(lIdx).Index < lFirst Then
                            lFirst = m_aControls(lIdx).Index
                        ElseIf m_aControls(lIdx).Index > lLast Then
                            lLast = m_aControls(lIdx).Index
                        End If
                    End If
                End If
            Next
            If Not bFound Then
                pvAddCode 0, "ReDim " & QuoteName(.Name) & "(" & lFirst & " To " & lLast & ") As " & .ClassName
            End If
        End If
        sText = "Set " & pvGetVariable(lControl) & " = " & m_sBaseName & ".AddControl(New " & .ClassName & ", """ & .Name & """"
        If .Parent <> 1 Then
            sText = sText & ", " & pvGetVariable(.Parent)
        End If
        If .Index <> LNG_NO_INDEX Then
            sText = sText & ", Index:=" & .Index
        End If
        pvAddCode 0, sText & ")"
    End With
End Sub

Private Sub pvWriteProperties(ByVal lControl As Long)
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim sGroup          As String
    Dim sText           As String

    '--- With is left out if there is nothing in it
    pvAddCode 0, "With " & pvGetVariable(lControl)
    lCount = m_cCode.Count
    For lIdx = 1 To m_lProperties
        If m_aProperties(lIdx).Control = lControl Then
            With m_aProperties(lIdx)
                If LenB(.Group) = 0 Then
                    pvWriteProperty lIdx
                ElseIf .Group <> sGroup Then
                    If UCase$(.GroupId) = STR_FONT_ID Or .Group = "Font" Then
                        pvWriteObject lControl, .Group, pvGetFont(lIdx), .Line
                    ElseIf LenB(pvFindItems(Split(.Group, ".")(0))) <> 0 And Not m_aControls(lControl).IsUser Then
                        '--- the lists of an item are written with it
                        If UBound(Split(.Group, ".")) = 1 Or InStr(.Group, "(") <> 0 Then
                            pvWriteItem lIdx, 1
                        End If
                    ElseIf InStr(.Group, ".") = 0 Then
                        pvAddNote .Line, STR_NO_PROPERTY, .Group, m_aControls(lControl).ClassName
                    End If
                End If
                sGroup = .Group
            End With
        End If
    Next
    pvWritePlace lControl
    If m_cCode.Count = lCount Then
        m_cCode.Remove lCount
    ElseIf m_cCode.Count = lCount + 1 And InStr(m_cCode.Item(m_cCode.Count), vbCrLf) = 0 Then
        '--- a single property needs no block
        sText = Trim$(m_cCode.Item(m_cCode.Count))
        m_cCode.Remove lCount + 1
        m_cCode.Remove lCount
        If Left$(sText, 5) = "Set ." Then
            pvAddCode 0, "Set " & pvGetVariable(lControl) & Mid$(sText, 5)
        Else
            pvAddCode 0, pvGetVariable(lControl) & sText
        End If
    Else
        pvAddCode 0, "End With"
    End If
End Sub

'--- the collection and the class of its items, the name of a group can be ColumnHeader(1)
Private Function pvFindItems(ByVal sGroup As String) As String
    pvFindItems = FindPair(STR_ITEMS, Split(sGroup, "(")(0))
End Function

'--- a panel, a tab or an image, from the first line of its block
Private Sub pvWriteItem(ByVal lFirst As Long, ByVal lIndent As Long)
    Dim aGroup()        As String
    Dim aNames()        As String
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim sGroup          As String

    aGroup = Split(m_aProperties(lFirst).Group, ".")
    aNames = Split(pvFindItems(aGroup(UBound(aGroup) + (UBound(aGroup) > 0))), " ")
    pvAddCode lIndent, "With ." & aNames(0) & ".Add"
    lCount = m_cCode.Count
    For lIdx = lFirst To m_lProperties
        With m_aProperties(lIdx)
            If .Control <> m_aProperties(lFirst).Control Or .Group <> m_aProperties(lFirst).Group Then
                Exit For
            End If
            pvRename lIdx, LCase$(aNames(1)) & "."
            If .Value = """""" Or InStr(STR_IGNORED, " " & LCase$(.Name) & " ") <> 0 Then
                '--- not needed
            ElseIf LenB(pvFindProperty(LCase$(aNames(1)), .Name)) = 0 Then
                pvAddNote .Line, STR_NO_PROPERTY, .Name, aNames(1)
            Else
                If LCase$(.Name) = "width" Or InStr(STR_HIMETRIC, " " & LCase$(.Name) & " ") <> 0 Then
                    .Value = pvGetTwips(.Value)
                End If
                pvWriteValue lIdx, "." & .Name & " = ", Indent:=lIndent + 1
            End If
        End With
    Next
    '--- the items of its own lists are after it
    For lIdx = lIdx To m_lProperties
        With m_aProperties(lIdx)
            If .Control <> m_aProperties(lFirst).Control Or InStr(.Group, m_aProperties(lFirst).Group & ".") <> 1 Then
                Exit For
            ElseIf .Group <> sGroup Then
                sGroup = .Group
                If UBound(Split(sGroup, ".")) = UBound(aGroup) + 2 Then
                    pvWriteItem lIdx, lIndent + 1
                End If
            End If
        End With
    Next
    If m_cCode.Count = lCount Then
        m_cCode.Remove lCount
        pvAddCode lIndent, "." & aNames(0) & ".Add"
    Else
        pvAddCode lIndent, "End With"
    End If
End Sub

Private Sub pvRename(ByVal lProperty As Long, sPrefix As String)
    Dim sName           As String

    sName = FindPair(STR_RENAMED, sPrefix & m_aProperties(lProperty).Name)
    If LenB(sName) <> 0 Then
        m_aProperties(lProperty).Name = sName
    End If
End Sub

Private Function pvGetTwips(sHimetric As String) As String
    pvGetTwips = CStr(CLng(Val(sHimetric) * LNG_TWIPS_PER_INCH / LNG_HIMETRIC_PER_INCH))
End Function

'--- the other control can be after the one that uses it
Private Sub pvWriteControlNames()
    Dim lIdx            As Long
    Dim sTarget         As String

    For lIdx = 1 To m_lProperties
        With m_aProperties(lIdx)
            If LenB(.Group) = 0 And Len(.Value) > 2 And Not m_aControls(.Control).IsMissing And Not m_aControls(.Control).IsUser Then
                sTarget = pvGetVariable(.Control) & "." & .Name & " = "
                If InStr(STR_IMAGE_LISTS, " " & LCase$(.Name) & " ") <> 0 Then
                    If pvHasControl(Replace(.Value, """", vbNullString)) Then
                        pvAddCode 0, "Set " & sTarget & QuoteName(Replace(.Value, """", vbNullString))
                    End If
                ElseIf LCase$(.Name) = "buddycontrol" Then
                    pvAddCode 0, sTarget & pvAddIndex(.Value, .Control)
                End If
            End If
        End With
    Next
End Sub

'--- an ImageList can be left from another form, VB6 ignores it
Private Function pvHasControl(sName As String) As Boolean
    Dim lIdx            As Long

    For lIdx = 2 To m_lControls
        If Not m_aControls(lIdx).IsMissing Then
            If LCase$(m_aControls(lIdx).Name) = LCase$(sName) Then
                pvHasControl = True
                Exit Function
            End If
        End If
    Next
End Function

'--- "Name(Index)" for an element of a control array
Private Function pvAddIndex(sName As String, ByVal lControl As Long) As String
    Dim lIdx            As Long

    pvAddIndex = sName
    If InStr(sName, "(") <> 0 Then
        Exit Function
    End If
    For lIdx = 1 To m_lProperties
        If m_aProperties(lIdx).Control = lControl Then
            If LCase$(m_aProperties(lIdx).Name) = "buddyindex" Then
                pvAddIndex = Left$(sName, Len(sName) - 1) & "(" & m_aProperties(lIdx).Value & ")"""
            End If
        End If
    Next
End Function

'--- after the other properties, because some of them change the size
Private Sub pvWritePlace(ByVal lControl As Long)
    Dim lIdx            As Long
    Dim aPlace(0 To 3)  As String
    Dim lPos            As Long

    If lControl = 1 Or InStr(STR_NO_PLACE, " " & LCase$(m_aControls(lControl).ClassName) & " ") <> 0 Then
        Exit Sub
    End If
    For lIdx = 1 To m_lProperties
        With m_aProperties(lIdx)
            If .Control = lControl And LenB(.Group) = 0 Then
                lPos = InStr("left|top|width|height", LCase$(.Name))
                If lPos > 0 Then
                    If InStr("|left|top|width|height|", "|" & LCase$(.Name) & "|") <> 0 Then
                        aPlace(Switch(lPos = 1, 0, lPos = 6, 1, lPos = 10, 2, True, 3)) = .Value
                    End If
                End If
            End If
        End With
    Next
    If LenB(aPlace(0)) <> 0 And LenB(aPlace(1)) <> 0 Then
        If LenB(aPlace(2)) = 0 Or LenB(aPlace(3)) = 0 Then
            pvAddCode 1, ".Move " & aPlace(0) & ", " & aPlace(1)
        Else
            pvAddCode 1, ".Move " & Join(aPlace, ", ")
        End If
    End If
End Sub

Private Sub pvWriteScale(ByVal lControl As Long, sVariable As String)
    Dim lIdx            As Long
    Dim sMode           As String
    Dim bUser           As Boolean

    For lIdx = 1 To m_lProperties
        With m_aProperties(lIdx)
            If .Control = lControl Then
                If LCase$(.Name) = "scalemode" Then
                    sMode = .Value
                    bUser = (Val(sMode) = 0)
                    If Not bUser Then
                        pvAddCode 0, sVariable & ".ScaleMode = " & sMode & pvGetComment(lIdx)
                    End If
                End If
            End If
        End With
    Next
    For lIdx = 1 To m_lProperties
        With m_aProperties(lIdx)
            If .Control = lControl And bUser Then
                If LCase$(.Name) <> "scalemode" Then
                    If InStr(STR_SCALE, " " & LCase$(.Name) & " ") <> 0 Then
                        pvAddCode 0, sVariable & "." & .Name & " = " & .Value
                    End If
                End If
            End If
        End With
    Next
End Sub

Private Function pvGetComment(ByVal lProperty As Long) As String
    If LenB(m_aProperties(lProperty).Comment) <> 0 Then
        pvGetComment = " '" & m_aProperties(lProperty).Comment
    End If
End Function

Private Sub pvWriteProperty(ByVal lProperty As Long)
    Dim lControl        As Long
    Dim sName           As String
    Dim sClass          As String

    lControl = m_aProperties(lProperty).Control
    If Not m_aControls(lControl).IsUser Then
        pvRename lProperty, vbNullString
    End If
    sName = " " & LCase$(m_aProperties(lProperty).Name) & " "
    sClass = LCase$(m_aControls(lControl).ClassName)
    If InStr(" index left top width height ", sName) <> 0 And lControl <> 1 And Not m_aProperties(lProperty).IsOwn Then
        '--- written with the control
    ElseIf m_aControls(lControl).IsHosted And (sName = " _extentx " Or sName = " _extenty ") Then
        '--- the size that the control wrote, it gets the one of the form anyway
    ElseIf m_aControls(lControl).IsHosted And (InStr(STR_EXTENDER, sName) = 0 Or m_aProperties(lProperty).IsOwn) Then
        pvWriteValue lProperty, ".StoreProperty """ & m_aProperties(lProperty).Name & """, "
    ElseIf InStr(STR_SCALE, sName) <> 0 And (lControl = 1 Or sClass = "picturebox") Then
        '--- written after the controls on it
    ElseIf lControl = 1 And m_sBase = "UserControl" And InStr(" clientleft clienttop ", sName) <> 0 Then
        '--- the form has the place of a control
    ElseIf sClass = "line" And sName Like " [xy][12] " Then
        '--- also
    ElseIf sName = " list " Then
        pvWriteList lProperty
    ElseIf sName = " itemdata " Then
        '--- written after the list
    ElseIf (InStr(STR_IMAGE_LISTS, sName) <> 0 Or sName = " buddycontrol ") And Not m_aControls(lControl).IsUser Then
        '--- written after all controls
    ElseIf InStr(" buddyindex buddyproperty ", sName) <> 0 And sClass = "updown" Then
        '--- the index is written with BuddyControl, the property is a number that only the OCX knows
    ElseIf m_aControls(lControl).IsUser And InStr(STR_EXTENDER, sName) = 0 Then
        If InStr(STR_IGNORED, sName) = 0 Then
            pvWriteValue lProperty, ".StoreProperty """ & m_aProperties(lProperty).Name & """, "
        End If
    ElseIf LenB(pvFindProperty(IIf(m_aControls(lControl).IsUser, "usercontrol", sClass), Trim$(sName))) = 0 Then
        If InStr(STR_IGNORED, sName) = 0 Then
            pvAddNote m_aProperties(lProperty).Line, STR_NO_PROPERTY, m_aProperties(lProperty).Name, m_aControls(lControl).ClassName
        End If
    Else
        If InStr(STR_HIMETRIC, sName) <> 0 Then
            m_aProperties(lProperty).Value = pvGetTwips(m_aProperties(lProperty).Value)
        ElseIf InStr(STR_LIBRARY_ENUMS, sName) <> 0 And Val(m_aProperties(lProperty).Value) > &HFFFF& Then
            m_aProperties(lProperty).Value = CStr(CLng(Val(m_aProperties(lProperty).Value)) And &HFFFF&)
        End If
        pvWriteValue lProperty, "." & m_aProperties(lProperty).Name & " = "
    End If
End Sub

'--- sTarget is the statement up to the value
Private Sub pvWriteValue(ByVal lProperty As Long, sTarget As String, Optional ByVal Indent As Long = 1)
    Dim sText           As String
    Dim lOffset         As Long
    Dim lSize           As Long

    With m_aProperties(lProperty)
        If pvIsData(.Value) Then
            If Not pvFindData(lProperty, lOffset) Then
                Exit Sub
            ElseIf Left$(.Value, 1) = "$" Then
                '--- a text whose size has 4 bytes
                If pvDecodeText(lOffset + 4, pvReadNumber(lOffset, 4), sText) Then
                    pvAddCode Indent, sTarget & pvGetTextConstant(sText)
                Else
                    pvAddNote .Line, STR_NO_DATA, .Name, m_sDataFile
                End If
            ElseIf m_aControls(.Control).IsHosted Then
                '--- the control reads it itself, the size is in front
                lSize = pvReadNumber(lOffset, 4)
                If lOffset + 4 + lSize <= UBound(m_baData) + 1 Then
                    pvAddCode Indent, Replace(sTarget, ".StoreProperty ", ".StoreData ") & pvAddBytes(lProperty, lOffset, 4 + lSize)
                Else
                    pvAddNote .Line, STR_NO_DATA, .Name, m_sDataFile
                End If
            ElseIf pvIsPicture(lOffset, lSize) Then
                If lSize > 0 Then
                    sText = "MakePicture(" & pvAddBytes(lProperty, lOffset + LNG_PICTURE_HEADER, lSize) & ")"
                    If Left$(sTarget, 1) = "." And Right$(sTarget, 3) = " = " Then
                        sTarget = "Set " & sTarget
                    End If
                    pvAddCode Indent, sTarget & sText
                End If
            ElseIf pvIsByteArray(lOffset, lSize) Then
                pvAddCode Indent, sTarget & pvAddBytes(lProperty, lOffset + LNG_ARRAY_HEADER, lSize)
            ElseIf pvReadFont(lOffset, sText) Then
                pvAddCode Indent, sTarget & sText
            ElseIf pvReadText(lOffset, sText) Then
                pvAddCode Indent, sTarget & pvGetTextConstant(sText)
            Else
                pvAddNote .Line, STR_NO_DATA, .Name, m_sDataFile
            End If
        ElseIf Left$(.Value, 1) = """" Then
            pvAddCode Indent, sTarget & .Value
        ElseIf LCase$(.Name) = "shortcut" Then
            pvAddCode Indent, sTarget & """" & .Value & """"
        ElseIf .Comment = "True" Or .Comment = "False" Then
            pvAddCode Indent, sTarget & .Comment
        Else
            pvAddCode Indent, sTarget & .Value & pvGetComment(lProperty)
        End If
    End With
End Sub

Private Sub pvWriteObject(ByVal lControl As Long, sName As String, sText As String, ByVal lLine As Long)
    If m_aControls(lControl).IsUser Then
        pvAddCode 1, ".StoreProperty """ & sName & """, " & sText
    ElseIf pvFindProperty(LCase$(m_aControls(lControl).ClassName), sName) = "set" Then
        pvAddCode 1, "Set ." & sName & " = " & sText
    Else
        pvAddNote lLine, STR_NO_PROPERTY, sName, m_aControls(lControl).ClassName
    End If
End Sub

'--- from the first line of the block
Private Function pvGetFont(ByVal lProperty As Long) As String
    Dim lIdx            As Long
    Dim sOptions        As String
    Dim sName           As String
    Dim sSize           As String

    For lIdx = lProperty To m_lProperties
        If m_aProperties(lIdx).Control <> m_aProperties(lProperty).Control Or m_aProperties(lIdx).Group <> m_aProperties(lProperty).Group Then
            Exit For
        End If
        With m_aProperties(lIdx)
            Select Case LCase$(.Name)
            Case "name"
                sName = .Value
            Case "size"
                sSize = .Value
            Case "charset"
                If Val(.Value) <> 0 Then
                    sOptions = sOptions & ", Charset:=" & .Value
                End If
            Case "weight"
                If Val(.Value) = LNG_WEIGHT_BOLD Then
                    sOptions = sOptions & ", Bold:=True"
                ElseIf Val(.Value) <> LNG_WEIGHT_NORMAL Then
                    sOptions = sOptions & ", Weight:=" & .Value
                End If
            Case "underline", "italic", "strikethrough"
                If Val(.Value) <> 0 Then
                    sOptions = sOptions & ", " & .Name & ":=True"
                End If
            End Select
        End With
    Next
    pvGetFont = "MakeFont(" & sName & ", " & sSize & sOptions & ")"
End Function

'--- the .frx file

Private Function pvIsData(sValue As String) As Boolean
    pvIsData = (Left$(sValue, 1) = """" Or Left$(sValue, 2) = "$""") And sValue Like "*"":[0-9A-F]*" And Right$(sValue, 1) <> """"
End Function

Private Function pvFindData(ByVal lProperty As Long, lOffset As Long) As Boolean
    Dim sFile           As String

    With m_aProperties(lProperty)
        sFile = Replace(Mid$(.Value, InStr(.Value, """") + 1), """" & Mid$(.Value, InStrRev(.Value, ":")), vbNullString)
        lOffset = Val("&H" & Mid$(.Value, InStrRev(.Value, ":") + 1) & "&")
        pvFindData = (sFile = m_sDataFile)
        If Not pvFindData Then
            m_sDataFile = sFile
            pvFindData = ReadBinaryFile(CombinePath(m_sFile, sFile), m_baData)
            If Not pvFindData Then
                ReDim m_baData(0 To 0) As Byte
            End If
        End If
        pvFindData = pvFindData And lOffset < UBound(m_baData)
        If Not pvFindData Then
            pvAddNote .Line, STR_NO_DATA, .Name, m_sDataFile
        End If
    End With
End Function

Private Function pvReadNumber(ByVal lOffset As Long, ByVal lSize As Long) As Long
    Dim lIdx            As Long

    For lIdx = lSize - 1 To 0 Step -1
        If lOffset + lIdx <= UBound(m_baData) And pvReadNumber < &H800000 Then
            pvReadNumber = pvReadNumber * &H100 + m_baData(lOffset + lIdx)
        End If
    Next
End Function

'--- the size of everything, a signature and the size of the picture
Private Function pvIsPicture(lOffset As Long, lSize As Long) As Boolean
    If lOffset + LNG_CONTROL_HEADER <= UBound(m_baData) + 1 Then
        If pvReadNumber(lOffset + ucsPicSignature, 3) = LNG_PICTURE_ID And pvReadNumber(lOffset + LNG_CONTROL_HEADER - LNG_PICTURE_HEADER + ucsPicSignature, 4) = LNG_PICTURE_SIGNATURE Then
            '--- of an ActiveX control, with the class of the picture in front
            lOffset = lOffset + LNG_CONTROL_HEADER - LNG_PICTURE_HEADER
        End If
    End If
    If lOffset + LNG_PICTURE_HEADER <= UBound(m_baData) + 1 Then
        lSize = pvReadNumber(lOffset + ucsPicSize, 4)
        pvIsPicture = (pvReadNumber(lOffset + ucsPicSignature, 4) = LNG_PICTURE_SIGNATURE And lOffset + LNG_PICTURE_HEADER + lSize <= UBound(m_baData) + 1)
    End If
End Function

'--- a property of a user control with bytes. The size of everything, the class of arrays, the type and the number of
'--- dimensions, the number of elements and the lowest index
Private Function pvIsByteArray(ByVal lOffset As Long, lSize As Long) As Boolean
    If lOffset + LNG_ARRAY_HEADER < UBound(m_baData) + 1 Then
        If pvReadNumber(lOffset + ucsArrClass, 3) = LNG_ARRAY_ID And pvReadNumber(lOffset + ucsArrType, 4) = LNG_ARRAY_BYTES Then
            lSize = pvReadNumber(lOffset + ucsArrCount, 4)
            pvIsByteArray = (lSize > 0 And lOffset + LNG_ARRAY_HEADER + lSize <= UBound(m_baData) + 1)
        End If
    End If
End Function

'--- a property of a user control. The size of everything, the class, a version, the character set, the style, the
'--- weight, the size in 1/10000 of a point and the name
Private Function pvReadFont(ByVal lOffset As Long, sText As String) As Boolean
    Dim lStyle          As Long
    Dim lWeight         As Long
    Dim sName           As String

    If lOffset + LNG_FONT_HEADER <= UBound(m_baData) + 1 Then
        If pvReadNumber(lOffset + ucsFnpClass, 3) = LNG_FONT_ID Then
            pvReadFont = pvReadText(lOffset + LNG_FONT_HEADER - 1, sName)
        End If
    End If
    If pvReadFont Then
        lStyle = m_baData(lOffset + ucsFnpStyle)
        lWeight = pvReadNumber(lOffset + ucsFnpWeight, 2)
        sText = "MakeFont(" & pvGetTextConstant(sName) & ", " & Trim$(Str$(pvReadNumber(lOffset + ucsFnpSize, 4) / LNG_FONT_SCALE))
        If pvReadNumber(lOffset + ucsFnpCharset, 2) <> 0 Then
            sText = sText & ", Charset:=" & pvReadNumber(lOffset + ucsFnpCharset, 2)
        End If
        If lWeight = LNG_WEIGHT_BOLD Then
            sText = sText & ", Bold:=True"
        ElseIf lWeight <> LNG_WEIGHT_NORMAL Then
            sText = sText & ", Weight:=" & lWeight
        End If
        If (lStyle And ucsFnsItalic) <> 0 Then
            sText = sText & ", Italic:=True"
        End If
        If (lStyle And ucsFnsUnderline) <> 0 Then
            sText = sText & ", Underline:=True"
        End If
        If (lStyle And ucsFnsStrikethrough) <> 0 Then
            sText = sText & ", Strikethrough:=True"
        End If
        sText = sText & ")"
    End If
End Function

'--- a long text has a 255 before its size
Private Function pvReadText(ByVal lOffset As Long, sText As String) As Boolean
    Dim lSize           As Long

    lSize = m_baData(lOffset)
    lOffset = lOffset + 1
    If lSize = LNG_LONG_TEXT Then
        lSize = pvReadNumber(lOffset, 2)
        lOffset = lOffset + 2
    End If
    pvReadText = pvDecodeText(lOffset, lSize, sText)
End Function

Private Function pvDecodeText(ByVal lOffset As Long, ByVal lSize As Long, sText As String) As Boolean
    If lOffset + lSize <= UBound(m_baData) + 1 Then
        sText = vbNullString
        If lSize > 0 Then
            sText = DecodeText(0, m_baData, lOffset, lSize)
        End If
        pvDecodeText = True
    End If
End Function

'--- the number of items, the size of the longest one, then each with its size. Those of ItemData are texts too
Private Sub pvWriteList(ByVal lProperty As Long)
    Dim lOffset         As Long
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lSize           As Long
    Dim sText           As String
    Dim bList           As Boolean
    Dim lItemData       As Long

    If Not pvIsData(m_aProperties(lProperty).Value) Then
        Exit Sub
    ElseIf Not pvFindData(lProperty, lOffset) Then
        Exit Sub
    End If
    bList = (LCase$(m_aProperties(lProperty).Name) = "list")
    If bList Then
        lItemData = pvFindItemData(m_aProperties(lProperty).Control)
    End If
    lCount = pvReadNumber(lOffset, 2)
    lOffset = lOffset + 4
    For lIdx = 0 To lCount - 1
        lSize = pvReadNumber(lOffset, 2)
        If Not pvDecodeText(lOffset + 2, lSize, sText) Then
            pvAddNote m_aProperties(lProperty).Line, STR_NO_DATA, m_aProperties(lProperty).Name, m_sDataFile
            Exit For
        ElseIf bList Then
            pvAddCode 1, ".AddItem " & pvGetTextConstant(sText)
        ElseIf Val(sText) <> 0 Then
            pvAddCode 1, ".ItemData(" & lIdx & ") = " & Val(sText)
        End If
        lOffset = lOffset + 2 + lSize
    Next
    If lItemData <> 0 Then
        pvWriteList lItemData
    End If
End Sub

Private Function pvFindItemData(ByVal lControl As Long) As Long
    Dim lIdx            As Long

    For lIdx = 1 To m_lProperties
        If m_aProperties(lIdx).Control = lControl Then
            If LCase$(m_aProperties(lIdx).Name) = "itemdata" Then
                pvFindItemData = lIdx
            End If
        End If
    Next
End Function

Private Function pvGetTextConstant(ByVal sText As String) As String
    Dim cParts          As Collection
    Dim vElem           As Variant
    Dim sPart           As String
    Dim lLine           As Long

    Set cParts = New Collection
    For Each vElem In Split(Replace(sText, vbCrLf, vbLf), vbLf)
        lLine = lLine + 1
        If lLine > 1 Then
            cParts.Add "vbCrLf"
        End If
        sPart = vElem
        Do While LenB(sPart) <> 0
            cParts.Add """" & Replace(Left$(sPart, LNG_TEXT_IN_LINE), """", """""") & """"
            sPart = Mid$(sPart, LNG_TEXT_IN_LINE + 1)
        Loop
    Next
    If cParts.Count = 0 Then
        cParts.Add """"""
    End If
    pvGetTextConstant = Replace(ConcatCollection(cParts, " & _" & vbCrLf & Space$(16)), " & _" & vbCrLf & Space$(16) & "vbCrLf", STR_LINE_BREAK)
End Function

'--- a constant with the bytes, its name is returned
Private Function pvAddBytes(ByVal lProperty As Long, ByVal lOffset As Long, ByVal lSize As Long) As String
    Dim cLines          As Collection
    Dim lIdx            As Long
    Dim lCount          As Long
    Dim sDigits         As String
    Dim lByte           As Long

    With m_aControls(m_aProperties(lProperty).Control)
        pvAddBytes = IIf(m_aProperties(lProperty).Control = 1, m_sBase, .Name) & IIf(.Index = LNG_NO_INDEX, vbNullString, "_" & .Index & "_") & "_" & Mid$(m_aProperties(lProperty).Group & "_", InStr(m_aProperties(lProperty).Group, ".") + 1) & Replace(Replace(m_aProperties(lProperty).Name, "(", "_"), ")", vbNullString)
    End With
    Set cLines = New Collection
    cLines.Add STR_INDENT & "Private Const " & pvAddBytes & "() As Byte = Array( _"
    For lIdx = 0 To lSize - 1 Step LNG_BYTES_IN_LINE
        lCount = LNG_BYTES_IN_LINE
        If lCount > lSize - lIdx Then
            lCount = lSize - lIdx
        End If
        sDigits = String$(2 * lCount, "0")
        For lByte = 0 To lCount - 1
            Mid$(sDigits, 2 * lByte + 1, 2) = Right$("0" & Hex$(m_baData(lOffset + lIdx + lByte)), 2)
        Next
        cLines.Add STR_INDENT & STR_INDENT & "&H" & sDigits & IIf(lIdx + lCount < lSize, ", _", ")")
    Next
    m_cConstants.Add ConcatCollection(cLines, vbCrLf)
End Function
