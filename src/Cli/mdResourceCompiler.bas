Attribute VB_Name = "mdResourceCompiler"
'=========================================================================
'
' VeryBasic
'
' veb res makes a .res file from a source file that has only lines like
' Attribute Res.Icon(1) = "shop.ico"
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

'--- file
Private Const STR_EXTENSION             As String = ".res"
Private Const STR_ERR_NO_FILE           As String = "error: a file is missing, for example 'veb res resources.veb'"
Private Const STR_ERR_WRITE             As String = "error: cannot write %1"
'--- resources
Private Const LNG_LANGUAGE              As Long = 1033
Private Const LNG_STRINGS               As Long = 16
Private Const LNG_MAX_STRING            As Long = 65535
Private Const LNG_BITMAP_HEADER         As Long = 14

Private m_sFile                     As String
Private m_uTree                     As UcsSyntaxTree
Private m_uDiags                    As UcsDiagnostics
Private m_lLanguage                 As Long
Private m_aTexts()                  As UcsTextType
Private m_lTexts                    As Long
Private m_cTexts                    As Collection

Private Type UcsTextType
    Id                  As Long
    Language            As Long
    Text                As String
    IsDone              As Boolean
End Type

'=========================================================================
' Functions
'=========================================================================

'--- without a name for the new file it has the name of the source
Public Function CompileResources(sFile As String, sOutput As String) As Boolean
    Dim sText           As String
    Dim lNode           As Long
    Dim lIdx            As Long
    Dim sResult         As String

    If LenB(sFile) = 0 Then
        WriteErrorOutput STR_ERR_NO_FILE & vbCrLf
        Exit Function
    End If
    m_sFile = GetFullPath(sFile)
    m_uDiags.Count = 0
    m_lLanguage = LNG_LANGUAGE
    m_lTexts = 0
    Set m_cTexts = New Collection
    ReDim m_aTexts(1 To 64) As UcsTextType
    InitResources
    If Not ReadSourceFile(m_sFile, sText) Then
        AddDiagnostic m_uDiags, ucsErrCannotRead, 1, 1, Param:=sFile
    Else
        ParseSource sText, m_uTree, m_uDiags
    End If
    If m_uDiags.Count = 0 Then
        lNode = m_uTree.Nodes(m_uTree.Root).FirstChild
        '--- the first one has the code outside procedures
        If m_uTree.Nodes(m_uTree.Nodes(lNode).FirstChild).FirstChild <> 0 Then
            pvReport ucsErrOnlyResources, m_uTree.Nodes(m_uTree.Nodes(lNode).FirstChild).FirstChild
        End If
        lNode = m_uTree.Nodes(lNode).NextNode
        Do While lNode <> 0
            pvReadResource lNode
            lNode = m_uTree.Nodes(lNode).NextNode
        Loop
        pvAddTexts
    End If
    If m_uDiags.Count > 0 Then
        SortDiagnostics m_uDiags
        For lIdx = 1 To m_uDiags.Count
            With m_uDiags.Items(lIdx)
                WriteErrorOutput FormatError(sFile, .Line, .Column, .Number, .Text) & vbCrLf
            End With
        Next
        Exit Function
    End If
    sResult = sOutput
    If LenB(sResult) = 0 Then
        sResult = ReplaceExtension(m_sFile, STR_EXTENSION)
    End If
    If Not HasSameResources(sResult) Then
        If Not WriteResourceFile(sResult) Then
            WriteErrorOutput Replace(STR_ERR_WRITE, "%1", sResult) & vbCrLf
            Exit Function
        End If
    End If
    WriteOutput sResult & vbCrLf
    CompileResources = True
End Function

Private Sub pvReadResource(ByVal lNode As Long)
    Dim lPath           As Long
    Dim lArgument       As Long
    Dim sName           As String
    Dim uItem           As UcsResource
    Dim lCount          As Long
    Dim vId             As Variant
    Dim vKind           As Variant
    Dim vValue          As Variant

    lPath = m_uTree.Nodes(lNode).FirstChild
    If m_uTree.Nodes(lNode).Kind = ucsNodAttribute Then
        If m_uTree.Nodes(lPath).Kind = ucsNodCall Then
            lPath = m_uTree.Nodes(lPath).FirstChild
            lArgument = m_uTree.Nodes(lPath).NextNode
        End If
    End If
    If m_uTree.Nodes(lNode).Kind <> ucsNodAttribute Or m_uTree.Nodes(lPath).Kind <> ucsNodMember Then
        pvReport ucsErrOnlyResources, lNode
        Exit Sub
    ElseIf LCase$(pvGetName(m_uTree.Nodes(lPath).FirstChild)) <> "res" Then
        pvReport ucsErrOnlyResources, lNode
        Exit Sub
    End If
    sName = pvGetName(lPath)
    Do While lArgument <> 0
        lCount = lCount + 1
        If Not pvGetConstant(lArgument, vValue) Then
            Exit Sub
        End If
        If lCount = 1 Then
            vId = vValue
        Else
            vKind = vValue
        End If
        lArgument = m_uTree.Nodes(lArgument).NextNode
    Loop
    If Not pvGetConstant(m_uTree.Nodes(m_uTree.Nodes(lNode).FirstChild).NextNode, vValue) Then
        Exit Sub
    End If
    uItem.Language = m_lLanguage
    Select Case LCase$(sName)
    Case "language"
        If pvCheckCount(lNode, lCount, Minimum:=0, Maximum:=0) Then
            If pvIsNumber(lNode, vValue, Minimum:=0) Then
                m_lLanguage = vValue
            End If
        End If
    Case "string"
        If pvCheckCount(lNode, lCount, Minimum:=1, Maximum:=1) Then
            If pvIsNumber(lNode, vId, Minimum:=0) Then
                pvAddText lNode, CLng(vId), CStr(vValue)
            End If
        End If
    Case "bitmap", "cursor", "icon"
        If pvCheckCount(lNode, lCount, Minimum:=1, Maximum:=1) Then
            uItem.Kind = Switch(LCase$(sName) = "bitmap", RT_BITMAP, LCase$(sName) = "cursor", RT_GROUP_CURSOR, True, RT_GROUP_ICON)
            pvAddFile lNode, uItem, vId, CStr(vValue), IsCompressed:=False
        End If
    Case "data", "compresseddata"
        If pvCheckCount(lNode, lCount, Minimum:=1, Maximum:=2) Then
            uItem.Kind = RT_RCDATA
            If lCount = 2 Then
                If Not pvSetIdentifier(lNode, vKind, uItem.Kind, uItem.KindName) Then
                    Exit Sub
                End If
            End If
            pvAddFile lNode, uItem, vId, CStr(vValue), IsCompressed:=(LCase$(sName) = "compresseddata")
        End If
    Case Else
        pvReport ucsErrNoField, lPath, Param:=sName
    End Select
End Sub

'--- the type of the resource decides what is taken from the file
Private Sub pvAddFile(ByVal lNode As Long, uItem As UcsResource, vId As Variant, sValue As String, ByVal IsCompressed As Boolean)
    Dim sPath           As String
    Dim baFile()        As Byte
    Dim sText           As String
    Dim uData           As UcsMessage
    Dim bResult         As Boolean

    If Not pvSetIdentifier(lNode, vId, uItem.Id, uItem.IdName) Then
        Exit Sub
    End If
    sPath = CombinePath(m_sFile, sValue)
    If Not ReadBinaryFile(sPath, baFile) Then
        pvReport ucsErrCannotRead, lNode, Param:=sValue
        Exit Sub
    End If
    If IsCompressed Then
        If Not CompressData(baFile, sText) Then
            pvReport ucsErrNotCompressed, lNode, Param:="'" & sValue & "', " & sText
            Exit Sub
        End If
    End If
    Select Case IIf(LenB(uItem.KindName) = 0, uItem.Kind, 0)
    Case RT_GROUP_ICON, RT_GROUP_CURSOR
        bResult = ReadPictureFile(sPath, uItem)
    Case RT_BITMAP
        '--- the resource has no BITMAPFILEHEADER
        If UBound(baFile) > LNG_BITMAP_HEADER Then
            bResult = (baFile(0) = Asc("B") And baFile(1) = Asc("M"))
        End If
        If bResult Then
            ClearMessage uData
            AddBytes uData, VarPtr(baFile(LNG_BITMAP_HEADER)), UBound(baFile) + 1 - LNG_BITMAP_HEADER
            uItem.Data = uData.Buffer
            uItem.Size = uData.Size
        End If
    Case Else
        bResult = True
        uItem.Data = baFile
        uItem.Size = UBound(baFile) + 1
    End Select
    If Not bResult Then
        pvReport ucsErrNoPictureFile, lNode, Param:=sValue
    ElseIf Not AddResourceItem(uItem) Then
        pvReport ucsErrAlreadyDeclared, lNode, Param:=CStr(vId)
    End If
End Sub

'--- strings

Private Sub pvAddText(ByVal lNode As Long, ByVal lId As Long, sText As String)
    Dim sKey            As String

    If Len(sText) > LNG_MAX_STRING Then
        pvReport ucsErrConstantFailed, lNode, Param:=GetErrorText(ucsErrOverflow)
        Exit Sub
    End If
    sKey = "#" & lId & "|" & m_lLanguage
    If SearchCollection(m_cTexts, sKey) Then
        pvReport ucsErrAlreadyDeclared, lNode, Param:=CStr(lId)
        Exit Sub
    End If
    m_cTexts.Add True, sKey
    m_lTexts = m_lTexts + 1
    If m_lTexts > UBound(m_aTexts) Then
        ReDim Preserve m_aTexts(1 To 2 * m_lTexts) As UcsTextType
    End If
    m_aTexts(m_lTexts).Id = lId
    m_aTexts(m_lTexts).Language = m_lLanguage
    m_aTexts(m_lTexts).Text = sText
    m_aTexts(m_lTexts).IsDone = False
End Sub

'--- 16 of them are one resource
Private Sub pvAddTexts()
    Dim lIdx            As Long
    Dim uItem           As UcsResource
    Dim aBlock()        As String
    Dim lJdx            As Long
    Dim uData           As UcsMessage

    For lIdx = 1 To m_lTexts
        If Not m_aTexts(lIdx).IsDone Then
            uItem.Kind = RT_STRING
            uItem.Id = m_aTexts(lIdx).Id \ LNG_STRINGS + 1
            uItem.Language = m_aTexts(lIdx).Language
            ReDim aBlock(0 To LNG_STRINGS - 1) As String
            For lJdx = lIdx To m_lTexts
                If m_aTexts(lJdx).Id \ LNG_STRINGS + 1 = uItem.Id And m_aTexts(lJdx).Language = uItem.Language Then
                    aBlock(m_aTexts(lJdx).Id Mod LNG_STRINGS) = m_aTexts(lJdx).Text
                    m_aTexts(lJdx).IsDone = True
                End If
            Next
            ClearMessage uData
            For lJdx = 0 To LNG_STRINGS - 1
                AddWord uData, Len(aBlock(lJdx))
                AddBytes uData, StrPtr(aBlock(lJdx)), LenB(aBlock(lJdx))
            Next
            uItem.Data = uData.Buffer
            uItem.Size = uData.Size
            If Not AddResourceItem(uItem) Then
                '--- the same block came as Res.Data with the type of strings
                AddDiagnostic m_uDiags, ucsErrAlreadyDeclared, 1, 1, Param:=CStr(m_aTexts(lIdx).Id)
            End If
        End If
    Next
End Sub

'--- values

'--- a literal, a constant of the language, or some of them joined with &
Private Function pvGetConstant(ByVal lNode As Long, vValue As Variant) As Boolean
    Dim lIdx            As Long
    Dim uConstant       As UcsConstantType
    Dim vRight          As Variant

    If lNode <> 0 Then
        Select Case m_uTree.Nodes(lNode).Kind
        Case ucsNodLiteral
            vValue = m_uTree.Nodes(lNode).Value
            pvGetConstant = True
        Case ucsNodName
            For lIdx = 1 To GetConstantCount()
                GetConstant lIdx, uConstant
                If StrComp(uConstant.Name, pvGetName(lNode), vbTextCompare) = 0 Then
                    vValue = uConstant.Value
                    pvGetConstant = True
                    Exit For
                End If
            Next
        Case ucsNodBinary
            If m_uTree.Nodes(lNode).Operator = ucsOprConcat Then
                If Not pvGetConstant(m_uTree.Nodes(lNode).FirstChild, vValue) Then
                    Exit Function
                ElseIf Not pvGetConstant(m_uTree.Nodes(lNode).LastChild, vRight) Then
                    Exit Function
                End If
                vValue = vValue & vRight
                pvGetConstant = True
            End If
        End Select
    End If
    If Not pvGetConstant Then
        pvReport ucsErrNotConstant, lNode
    End If
End Function

Private Function pvCheckCount(ByVal lNode As Long, ByVal lCount As Long, ByVal Minimum As Long, ByVal Maximum As Long) As Boolean
    pvCheckCount = (lCount >= Minimum And lCount <= Maximum)
    If Not pvCheckCount Then
        pvReport ucsErrArgumentCount, lNode, Param:="Res." & pvGetName(lNode)
    End If
End Function

'--- all numbers in a resource file have 16 bits
Private Function pvIsNumber(ByVal lNode As Long, vValue As Variant, ByVal Minimum As Long) As Boolean
    Select Case VarType(vValue)
    Case vbInteger, vbLong
        pvIsNumber = (vValue >= Minimum And vValue <= &HFFFF&)
    End Select
    If Not pvIsNumber Then
        pvReport ucsErrInvalidNumber, lNode, Param:=CStr(vValue)
    End If
End Function

'--- a String is a name, in upper case as Windows looks for it
Private Function pvSetIdentifier(ByVal lNode As Long, vValue As Variant, lId As Long, sName As String) As Boolean
    If VarType(vValue) = vbString Then
        sName = UCase$(vValue)
        lId = 0
        pvSetIdentifier = (LenB(sName) <> 0)
        If Not pvSetIdentifier Then
            pvReport ucsErrExpected, lNode, Param:="name"
        End If
    ElseIf pvIsNumber(lNode, vValue, Minimum:=1) Then
        lId = vValue
        pvSetIdentifier = True
    End If
End Function

Private Function pvGetName(ByVal lNode As Long) As String
    pvGetName = GetNameText(m_uTree.Nodes(lNode).NameId)
End Function

Private Sub pvReport(ByVal eNumber As UcsErrorEnum, ByVal lNode As Long, Optional Param As String)
    With m_uTree.Tokens(m_uTree.Nodes(lNode).Token)
        AddDiagnostic m_uDiags, eNumber, .Line, .Column, Param:=Param
    End With
End Sub
