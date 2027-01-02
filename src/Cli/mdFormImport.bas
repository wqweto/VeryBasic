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
Private Const STR_LIBRARIES             As String = "|vb=forms|comctllib=comctllib|mscomctllib=comctllib|comctl2=mscomctl2|mscomctl2=mscomctl2|mscomdlg=mscomdlg|olecontainer=olecontainer|richtextlib=richtextlib|"
Private Const STR_LIBRARY_UNITS         As String = "|forms=VB|comctllib=ComctlLib|mscomctl2=MSComCtl2|mscomdlg=MSComDlg|olecontainer=OleContainer|richtextlib=RichTextLib|"
Private Const STR_PICTURES              As String = " icon picture mouseicon dragicon maskpicture palette disabledpicture downpicture "
Private Const STR_LIBRARY_FILES         As String = "forms comctllib mscomctl2 mscomdlg olecontainer richtextlib"
Private Const STR_OLE_LIBRARY           As String = "OleContainer"
Private Const STR_LIBRARY_ENUMS         As String = " alignment appearance arrows format orientation startofweek "
Private Const STR_BASES                 As String = " Form MDIForm PropertyPage UserControl UserDocument "
Private Const STR_ITEMS                 As String = "|panels=Panels Panel|tabs=Tabs Tab|images=ListImages ListImage|columnheader=ColumnHeaders ColumnHeader|buttons=Buttons Button|buttonmenus=ButtonMenus ButtonMenu|"
'--- properties
Private Const STR_RENAMED               As String = "|allowreorder=AllowColumnReorder|button.imageindex=Image|button.imagekey=Image|colhdricons=ColumnHeaderIcons|tab.imageindex=Image|tab.imagekey=Image|columnheader.imageindex=Icon|columnheader.imagekey=Icon|currentdate=Value|readonly=Locked|"
Private Const STR_IMAGE_LISTS           As String = " imagelist hotimagelist disabledimagelist icons smallicons columnheadericons "
Private Const STR_HIMETRIC              As String = " buttonheight buttonwidth indentation minwidth tabfixedheight tabfixedwidth "
Private Const STR_NO_PLACE              As String = " commondialog imagelist timer "
Private Const STR_IGNORED               As String = " _extentx _extenty _version alignable buddydispid controlcontainer controltype datafield dataformat datamember datasource dragicon dragmode editatdesigntime edgesupport forwardfocus fullheight fullwidth imagevartype imemode invisibleatruntime linkitem linkmode linktimeout linktopic lockcontrols maskcolor moveable negotiate negotiatemenus negotiateposition numbuttonmenus numbuttons numitems origbottom origleft origright origtop palette palettemode propertypages public righttoleft subitemindex textsave toolboxbitmap usemaskcolor whatsthisbutton whatsthishelp "
Private Const STR_EXTENDER              As String = " align cancel causesvalidation default helpcontextid tabindex tabstop tag tooltiptext visible whatsthishelpid "
Private Const STR_SCALE                 As String = " scaleheight scaleleft scalemode scaletop scalewidth "
'--- designers. A class that only another program can use has the name of this program. The properties are those of the form
Private Const STR_HOSTS                 As String = "|{17016cee-e118-11d0-94b8-00a0c91110ed}=Internet Information Server|{90290ccd-f27d-11d0-8031-00c04fb6c701}=Internet Explorer|"
Private Const STR_WINDOW                As String = "Designer"
Private Const STR_WINDOW_PROPERTIES     As String = " borderstyle caption clientheight clientleft clienttop clientwidth controlbox icon keypreview linktopic maxbutton mdichild minbutton moveable scaleheight scalewidth showintaskbar startupposition visible windowstate "
Private Const STR_WINDOW_EVENTS         As String = "Activate=Activate() Deactivate=Deactivate() Resize=Resize() QueryClose=QueryUnload(Cancel_As_Integer,_UnloadMode_As_Integer)"
Private Const LNG_BINDING_NAME          As Long = 8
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
Private Const STR_NO_DESIGNER           As String = "%1 is left out, its designer %2 cannot read it or is not registered on this computer"
Private Const STR_NO_EVENTS             As String = "events of %1 are not supported, %2_%3 is not called"
Private Const STR_NEEDS_HOST            As String = "%1 is left out, it works only inside of %2"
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
Private m_sFrame                    As String
Private m_sClassNames               As String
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
'--- text of the designer part, empty for other files. cLibraries gets the ones that it needs. Frame is the MDI form of the project
Public Function ImportDesigner(sHeader As String, sFile As String, sClass As String, sProject As String, sControls As String, sProjects As String, sMembers As String, cLibraries As Collection, cNotes As Collection, Optional Frame As String, Optional ClassNames As String) As String
    m_sFrame = Frame
    m_sClassNames = ClassNames
    pvParseHeader sHeader
    If m_lControls = 0 Then
        Exit Function
    End If
    m_sBase = m_aControls(1).ClassName
    m_sFile = sFile
    Set m_cNotes = cNotes
    If m_sBase Like "{*}" Then
        ImportDesigner = pvImportObject(sClass, sMembers, cLibraries)
        Exit Function
    ElseIf InStr(STR_BASES, " " & m_sBase & " ") = 0 Then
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

'--- an ActiveX designer: what its object loads, the members that the user has added, and a form when it is not invisible
Private Function pvImportObject(sClass As String, sMembers As String, cLibraries As Collection) As String
    Dim sId             As String
    Dim lIdx            As Long
    Dim uDesigner       As UcsDesignerType
    Dim sLicense        As String
    Dim sSource         As String
    Dim cLines          As Collection
    Dim vElem           As Variant
    Dim bEvents         As Boolean
    Dim cStart          As Collection
    Dim cWindow         As Collection

    sId = m_sBase
    If LenB(FindPair(STR_HOSTS, sId)) <> 0 Then
        pvAddNote m_aControls(1).Line, STR_NEEDS_HOST, m_aControls(1).Name, FindPair(STR_HOSTS, sId)
        Exit Function
    End If
    m_sDataFile = vbNullString
    Set m_cConstants = New Collection
    Set m_cCode = New Collection
    ClearDesignerValues
    For lIdx = 1 To m_lProperties
        pvAddDesignerValue lIdx
    Next
    If Not ReadDesigner(sId, uDesigner) Then
        pvAddNote m_aControls(1).Line, STR_NO_DESIGNER, m_aControls(1).Name, sId
        Exit Function
    End If
    For Each vElem In uDesigner.Libraries
        cLibraries.Add vElem
    Next
    m_sBase = pvGetDesignerName(uDesigner, sMembers)
    m_sBaseName = STR_WINDOW
    sLicense = GetLicense(uDesigner.ClassId)
    '--- the window keeps only its own properties
    sSource = pvGetDataSource()
    pvAddState uDesigner.State
    Set cStart = New Collection
    Set cLines = New Collection
    cLines.Add Replace(STR_HEADER, "%1", pvGetFileName(m_sFile))
    cLines.Add "Option Explicit"
    cLines.Add vbNullString
    cLines.Add "Import ""std\ActiveX.veb"""
    cLines.Add vbNullString
    cLines.Add "Partial Class " & sClass
    If uDesigner.IsVisible Then
        cLines.Add STR_INDENT & "Private WithEvents Designer         As ActiveXDesignerForm"
    Else
        cLines.Add STR_INDENT & "Private Designer    As ActiveXDesigner"
    End If
    cLines.Add STR_INDENT & "Attribute VB_Base = ""Designer"""
    If LenB(uDesigner.TypeText) <> 0 Then
        cLines.Add STR_INDENT & "Private " & IIf(uDesigner.HasEvents, "WithEvents ", vbNullString) & pvPad(m_sBase, 17) & "As " & uDesigner.TypeText
    Else
        '--- only for its interfaces, all of its members are written below
        cLines.Add STR_INDENT & "Private " & pvPad(m_sBase, 28) & "As IUnknown"
        pvNoteEvents sMembers
    End If
    cLines.Add STR_INDENT & "Attribute VB_Base = """ & m_sBase & """"
    For Each vElem In uDesigner.Members
        If vElem(2) = INVOKE_PROPERTYGET And LenB(vElem(3)) = 0 And InStr(vElem(1), ".") <> 0 Then
            '--- a variable can have events, and its members need no search by name
            bEvents = (InStr(sMembers, " " & LCase$(vElem(0)) & "_") <> 0)
            If bEvents Or uDesigner.IsOwnClass Then
                cLines.Add STR_INDENT & "Public " & pvPad(IIf(bEvents, "WithEvents ", vbNullString) & QuoteName(CStr(vElem(0))), 29) & "As " & vElem(1)
                cStart.Add "Set " & QuoteName(CStr(vElem(0))) & " = Designer.CallMember(""" & vElem(0) & """, VbGet)"
            End If
        End If
    Next
    Set cWindow = New Collection
    If uDesigner.IsVisible Then
        pvWriteWindow sMembers, cWindow
    End If
    For Each vElem In m_cConstants
        cLines.Add vElem
    Next
    For Each vElem In uDesigner.Members
        If Not (vElem(2) = INVOKE_PROPERTYGET And LenB(vElem(3)) = 0 And InStr(vElem(1), ".") <> 0 And (InStr(sMembers, " " & LCase$(vElem(0)) & "_") <> 0 Or uDesigner.IsOwnClass)) Then
            pvWriteDesignerMember vElem, cLines
        End If
    Next
    cLines.Add vbNullString
    cLines.Add STR_INDENT & "Private Sub Class_Initialize()"
    cLines.Add STR_INDENT & STR_INDENT & "Set Designer = New ActiveXDesigner" & IIf(uDesigner.IsVisible, "Form", vbNullString)
    cLines.Add STR_INDENT & STR_INDENT & "Set " & m_sBase & " = Designer.CreateDesigner(Me, """ & uDesigner.ClassId & """, " & m_sBase & "_State" & sLicense & ")"
    For Each vElem In cStart
        cLines.Add STR_INDENT & STR_INDENT & vElem
    Next
    cLines.Add STR_INDENT & STR_INDENT & "Designer.ReleaseOwner Me"
    If uDesigner.IsVisible Then
        cLines.Add STR_INDENT & STR_INDENT & STR_WINDOW & ".Attach Me"
    End If
    If LenB(sSource) <> 0 Then
        cLines.Add STR_INDENT & STR_INDENT & "Set " & m_sBase & ".DataSource = " & sSource
    End If
    If InStr(sMembers, " " & LCase$(m_sBase) & "_initialize ") <> 0 Then
        cLines.Add STR_INDENT & STR_INDENT & m_sBase & "_Initialize"
    End If
    cLines.Add STR_INDENT & "End Sub"
    cLines.Add vbNullString
    cLines.Add STR_INDENT & "Private Sub Class_Terminate()"
    If InStr(sMembers, " " & LCase$(m_sBase) & "_terminate ") <> 0 Then
        cLines.Add STR_INDENT & STR_INDENT & m_sBase & "_Terminate"
    End If
    If uDesigner.IsVisible Then
        cLines.Add STR_INDENT & STR_INDENT & STR_WINDOW & ".Detach"
    End If
    cLines.Add STR_INDENT & STR_INDENT & "Designer.UnloadDesigner"
    cLines.Add STR_INDENT & STR_INDENT & "Set " & m_sBase & " = Nothing"
    cLines.Add STR_INDENT & "End Sub"
    For Each vElem In cWindow
        cLines.Add vElem
    Next
    cLines.Add "End Class"
    cLines.Add vbNullString
    pvImportObject = ConcatCollection(cLines, vbCrLf)
    Set m_cConstants = Nothing
    Set m_cCode = Nothing
    Erase m_baData
End Function

'--- the procedures for events of an object that has no type
Private Sub pvNoteEvents(sMembers As String)
    Dim vElem           As Variant
    Dim sName           As String

    For Each vElem In Filter(Split(sMembers, " "), LCase$(m_sBase) & "_")
        sName = Mid$(vElem, Len(m_sBase) + 2)
        If Left$(vElem, Len(m_sBase) + 1) = LCase$(m_sBase) & "_" And sName <> "initialize" And sName <> "terminate" Then
            pvAddNote m_aControls(1).Line, Replace(STR_NO_EVENTS, "%3", sName), m_aControls(1).Name, m_sBase
        End If
    Next
End Sub

'--- a property of the designer itself or of an object inside of it. Those of the form are for the window
Private Sub pvAddDesignerValue(ByVal lProperty As Long)
    Dim lOffset         As Long
    Dim lSize           As Long
    Dim baData()        As Byte
    Dim lIdx            As Long
    Dim lPos            As Long
    Dim sGroup          As String
    Dim sText           As String

    With m_aProperties(lProperty)
        If LenB(.Group) <> 0 Then
            lPos = InStrRev(.Group, ".")
            If lPos > 0 Then
                sGroup = "." & Left$(.Group, lPos - 1)
            End If
            AddDesignerValue sGroup, Mid$(.Group, lPos + 1), ucsDsvGroup, .GroupId
            sGroup = "." & .Group
        ElseIf LCase$(.Name) = "bindings" Or (Not .IsOwn And InStr(STR_WINDOW_PROPERTIES, " " & LCase$(.Name) & " ") <> 0) Then
            Exit Sub
        End If
        If Not pvIsData(.Value) Then
            If Left$(.Value, 1) = """" Then
                AddDesignerValue sGroup, .Name, ucsDsvValue, Replace(Mid$(.Value, 2, Len(.Value) - 2), """""", """")
            ElseIf Left$(.Value, 2) = "&H" Then
                AddDesignerValue sGroup, .Name, ucsDsvValue, CLng(.Value)
            ElseIf Val(.Value) = Int(Val(.Value)) And Abs(Val(.Value)) < 2147483648# Then
                AddDesignerValue sGroup, .Name, ucsDsvValue, CLng(Val(.Value))
            Else
                AddDesignerValue sGroup, .Name, ucsDsvValue, Val(.Value)
            End If
        ElseIf pvFindData(lProperty, lOffset) Then
            If Left$(.Value, 1) = "$" Then
                If pvReadText(lOffset, sText) Then
                    AddDesignerValue sGroup, .Name, ucsDsvValue, sText
                End If
                Exit Sub
            End If
            '--- the first number is the size of the rest
            lSize = pvReadNumber(lOffset, 4) + 4
            If lOffset + lSize > UBound(m_baData) + 1 Then
                lSize = UBound(m_baData) + 1 - lOffset
            End If
            ReDim baData(0 To lSize - 1) As Byte
            For lIdx = 0 To lSize - 1
                baData(lIdx) = m_baData(lOffset + lIdx)
            Next
            AddDesignerValue sGroup, .Name, ucsDsvData, baData
        End If
    End With
End Sub

'--- the name in front of the events, which is that of the class or of its registration
Private Function pvGetDesignerName(uDesigner As UcsDesignerType, sMembers As String) As String
    Dim vElem           As Variant

    For Each vElem In uDesigner.Names
        If LenB(pvGetDesignerName) = 0 Or InStr(sMembers, " " & LCase$(vElem) & "_") <> 0 Then
            pvGetDesignerName = vElem
        End If
    Next
End Function

'--- another designer that this one shows, as DataSource in the properties
Private Function pvGetDataSource() As String
    Dim lIdx            As Long
    Dim lOffset         As Long

    For lIdx = 1 To m_lProperties
        If LenB(m_aProperties(lIdx).Group) = 0 And LCase$(m_aProperties(lIdx).Name) = "bindings" Then
            If pvFindData(lIdx, lOffset) Then
                Call pvDecodeText(lOffset + LNG_BINDING_NAME + 1, m_baData(lOffset + LNG_BINDING_NAME), pvGetDataSource)
            End If
        End If
    Next
End Function

Private Sub pvAddState(baState() As Byte)
    Dim cLines          As Collection

    Set cLines = New Collection
    cLines.Add STR_INDENT & "Private Const " & m_sBase & "_State() As Byte = Array( _"
    pvAddDigits baState, 0, UBound(baState) + 1, cLines
    m_cConstants.Add ConcatCollection(cLines, vbCrLf)
End Sub

'--- the elements of an array of bytes, up to its closing parenthesis
Private Sub pvAddDigits(baData() As Byte, ByVal lOffset As Long, ByVal lSize As Long, cLines As Collection)
    Static aDigits(0 To 255) As String
    Dim lIdx            As Long
    Dim lCount          As Long
    Dim sDigits         As String
    Dim lByte           As Long

    If LenB(aDigits(0)) = 0 Then
        For lIdx = 0 To 255
            aDigits(lIdx) = Right$("0" & Hex$(lIdx), 2)
        Next
    End If
    For lIdx = 0 To lSize - 1 Step LNG_BYTES_IN_LINE
        lCount = LNG_BYTES_IN_LINE
        If lCount > lSize - lIdx Then
            lCount = lSize - lIdx
        End If
        sDigits = String$(2 * lCount, "0")
        For lByte = 0 To lCount - 1
            Mid$(sDigits, 2 * lByte + 1, 2) = aDigits(baData(lOffset + lIdx + lByte))
        Next
        cLines.Add STR_INDENT & STR_INDENT & "&H" & sDigits & IIf(lIdx + lCount < lSize, ", _", ")")
    Next
End Sub

'--- a member that only the object at run time has, called by its name. A parameter with a question mark can be left out
Private Sub pvWriteDesignerMember(vMember As Variant, cLines As Collection)
    Dim vElem           As Variant
    Dim sParams         As String
    Dim sArguments      As String
    Dim sKind           As String
    Dim sCall           As String

    If LenB(vMember(3)) <> 0 Then
        For Each vElem In Split(vMember(3), "|")
            sParams = sParams & ", " & IIf(Left$(vElem, 1) = "?", "Optional ", vbNullString) & QuoteName(Replace(vElem, "?", vbNullString)) & " As Variant"
            sArguments = sArguments & ", " & QuoteName(Replace(vElem, "?", vbNullString))
        Next
    End If
    sCall = "Designer.CallMember(""" & vMember(0) & """, " & IIf(vMember(2) = INVOKE_FUNC, "VbMethod", "VbGet") & sArguments & ")"
    sKind = IIf(vMember(2) = INVOKE_FUNC, IIf(LenB(vMember(1)) <> 0, "Function", "Sub"), "Property")
    cLines.Add vbNullString
    cLines.Add STR_INDENT & "Public " & sKind & IIf(sKind = "Property", " Get ", " ") & QuoteName(CStr(vMember(0))) & "(" & Mid$(sParams, 3) & ")" & IIf(LenB(vMember(1)) <> 0, " As " & vMember(1), vbNullString)
    If LenB(vMember(1)) = 0 Then
        cLines.Add STR_INDENT & STR_INDENT & "Designer.RunMember """ & vMember(0) & """" & sArguments
    Else
        cLines.Add STR_INDENT & STR_INDENT & IIf(vMember(1) <> "Variant", "Set ", vbNullString) & QuoteName(CStr(vMember(0))) & " = " & sCall
    End If
    cLines.Add STR_INDENT & "End " & sKind
End Sub

'--- the form around the designer: its properties and the events that the code of the designer has
Private Sub pvWriteWindow(sMembers As String, cLines As Collection)
    Dim lIdx            As Long
    Dim vElem           As Variant
    Dim sEvent          As String
    Dim sName           As String
    Dim sParams         As String

    pvReadLibrary
    m_aControls(1).ClassName = "Form"
    For lIdx = m_lProperties To 1 Step -1
        If LenB(m_aProperties(lIdx).Group) <> 0 Or m_aProperties(lIdx).IsOwn Or InStr(STR_WINDOW_PROPERTIES, " " & LCase$(m_aProperties(lIdx).Name) & " ") = 0 Then
            m_aProperties(lIdx) = m_aProperties(m_lProperties)
            m_lProperties = m_lProperties - 1
        End If
    Next
    vElem = m_sBase
    m_sBase = "Form"
    pvWriteProperties 1
    m_sBase = vElem
    cLines.Add vbNullString
    cLines.Add STR_INDENT & "Private Sub " & STR_WINDOW & "_CreateControls()"
    For Each vElem In m_cCode
        cLines.Add STR_INDENT & STR_INDENT & vElem
    Next
    cLines.Add STR_INDENT & "End Sub"
    For Each vElem In Split(STR_WINDOW_EVENTS, " ")
        sEvent = Left$(vElem, InStr(vElem, "=") - 1)
        sName = Mid$(vElem, Len(sEvent) + 2, InStr(vElem, "(") - Len(sEvent) - 2)
        sParams = Replace(Replace(Mid$(vElem, InStr(vElem, "(") + 1), ")", vbNullString), "_", " ")
        If InStr(sMembers, " " & LCase$(m_sBase & "_" & sEvent) & " ") <> 0 Then
            cLines.Add vbNullString
            cLines.Add STR_INDENT & "Private Sub " & STR_WINDOW & "_" & sName & "(" & sParams & ")"
            cLines.Add STR_INDENT & STR_INDENT & RTrim$(m_sBase & "_" & sEvent & " " & Replace(sParams, " As Integer", vbNullString))
            cLines.Add STR_INDENT & "End Sub"
        End If
    Next
End Sub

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
    Dim sAccess         As String

    '--- only the code of a control sees the controls in it
    sAccess = IIf(m_sBase = "Form" Or m_sBase = "MDIForm", "Public", "Private")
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
                    cLines.Add STR_INDENT & sAccess & " WithEvents " & pvPad(QuoteName(.Name) & IIf(.Index <> LNG_NO_INDEX, "()", vbNullString), 18) & "As " & pvGetTypeName(lIdx)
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
    If LenB(m_sFrame) <> 0 Then
        cLines.Add vbNullString
        cLines.Add STR_INDENT & "Private Sub " & m_sBase & "_GetMDIForm(Frame As Object)"
        cLines.Add STR_INDENT & STR_INDENT & "Set Frame = " & QuoteName(m_sFrame)
        cLines.Add STR_INDENT & "End Sub"
    End If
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
    QuoteName = sName
    Select Case InternName(sName)
    Case ucsKwdObject, ucsKwdStep
        '--- keywords only in some places
    Case Is < ucsKwdMax
        QuoteName = "[" & sName & "]"
    End Select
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
                If .Library = "VB" And .ClassName = "OLE" Then
                    .Library = STR_OLE_LIBRARY
                End If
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

'--- the program can have a class with the name of one of the library
Private Function pvGetTypeName(ByVal lControl As Long) As String
    With m_aControls(lControl)
        pvGetTypeName = .ClassName
        If Not .IsUser And InStr(m_sClassNames, " " & LCase$(.ClassName) & " ") <> 0 Then
            pvGetTypeName = FindPair(STR_LIBRARY_UNITS, FindPair(STR_LIBRARIES, .Library)) & "." & .ClassName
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
                pvAddCode 0, "ReDim " & QuoteName(.Name) & "(" & lFirst & " To " & lLast & ") As " & pvGetTypeName(lControl)
            End If
        End If
        sText = "Set " & pvGetVariable(lControl) & " = " & m_sBaseName & ".AddControl(New " & pvGetTypeName(lControl) & ", """ & .Name & """"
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
                ElseIf .Group = "DataFormat" And Not m_aControls(lControl).IsHosted Then
                    If LCase$(.Name) = "format" And .Value <> """""" Then
                        pvAddCode 1, ".DataFormat = " & .Value
                    End If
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
                ElseIf LCase$(.Name) = "datasource" Then
                    If pvHasControl(Replace(.Value, """", vbNullString)) Then
                        pvAddCode 0, "Set " & sTarget & QuoteName(Replace(.Value, """", vbNullString))
                    End If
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

'--- what the control has written comes after the size. Such a property can have the name of one of the container, which VB6 then
'--- does not have for this control
Private Function pvIsOwn(ByVal lProperty As Long) As Boolean
    Dim lIdx            As Long

    pvIsOwn = m_aProperties(lProperty).IsOwn
    For lIdx = lProperty - 1 To 1 Step -1
        If pvIsOwn Or m_aProperties(lIdx).Control <> m_aProperties(lProperty).Control Then
            Exit For
        End If
        pvIsOwn = (LenB(m_aProperties(lIdx).Group) = 0 And LCase$(m_aProperties(lIdx).Name) = "_extentx")
    Next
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
    ElseIf m_aControls(lControl).IsHosted And (InStr(STR_EXTENDER, sName) = 0 Or pvIsOwn(lProperty)) Then
        pvWriteValue lProperty, ".StoreProperty """ & m_aProperties(lProperty).Name & """, "
    ElseIf InStr(STR_SCALE, sName) <> 0 And (lControl = 1 Or sClass = "picturebox") Then
        '--- written after the controls on it
    ElseIf lControl = 1 And (m_sBase = "UserControl" Or m_sBase = "UserDocument") And InStr(" clientleft clienttop ", sName) <> 0 Then
        '--- the form has the place of a control
    ElseIf sClass = "line" And sName Like " [xy][12] " Then
        '--- also
    ElseIf sName = " list " Then
        pvWriteList lProperty
    ElseIf sName = " itemdata " Then
        '--- written after the list
    ElseIf InStr(STR_PICTURES, sName) <> 0 And m_aProperties(lProperty).Value = "0" Then
        '--- there is none
    ElseIf sName = " linktopic " And lControl = 1 And Not pvIsSource() Then
        '--- every form has one, but only a source needs it
    ElseIf sName = " propertypages " Then
        '--- only a designer opens them
    ElseIf sName = " oleobjectblob " And sClass = "ole" Then
        pvWriteValue lProperty, vbNullString
    ElseIf sName = " datasource " And Not m_aControls(lControl).IsHosted Then
        '--- written after all controls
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

'--- LinkMode of the form
Private Function pvIsSource() As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_lProperties
        If m_aProperties(lIdx).Control = 1 And LCase$(m_aProperties(lIdx).Name) = "linkmode" Then
            pvIsSource = (Val(m_aProperties(lIdx).Value) <> 0)
        End If
    Next
End Function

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
            ElseIf LCase$(.Name) = "oleobjectblob" Then
                '--- the size of the header and that of the document
                lSize = pvReadNumber(lOffset + 2, 4)
                If lSize > 0 And lOffset + pvReadNumber(lOffset, 2) + lSize <= UBound(m_baData) + 1 Then
                    pvAddCode Indent, ".StoreDocument " & pvAddBytes(lProperty, lOffset + pvReadNumber(lOffset, 2), lSize)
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

    With m_aControls(m_aProperties(lProperty).Control)
        pvAddBytes = IIf(m_aProperties(lProperty).Control = 1, m_sBase, .Name) & IIf(.Index = LNG_NO_INDEX, vbNullString, "_" & .Index & "_") & "_" & Mid$(m_aProperties(lProperty).Group & "_", InStr(m_aProperties(lProperty).Group, ".") + 1) & Replace(Replace(Replace(m_aProperties(lProperty).Name, "(", "_"), ")", vbNullString), ":", "_")
    End With
    Set cLines = New Collection
    cLines.Add STR_INDENT & "Private Const " & pvAddBytes & "() As Byte = Array( _"
    pvAddDigits m_baData, lOffset, lSize, cLines
    m_cConstants.Add ConcatCollection(cLines, vbCrLf)
End Function
