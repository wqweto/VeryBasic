Attribute VB_Name = "mdBrowser"
'=========================================================================
'
' VeryBasic
'
' What the user sees of a type library: its types, their members with the
' types of the parameters, and the texts that describe them
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public types
'=========================================================================

'--- Kind is library, class, interface, enum, type, module or alias, and for members procedure, property, event, constant
'--- or field
Public Type UcsBrowserItem
    Kind                As String
    Name                As String
    Text                As String
    Help                As String
    IsHidden            As Boolean
End Type

'=========================================================================
' API
'=========================================================================

'--- flags
Private Const TYPEFLAG_FRESTRICTED          As Long = &H200
Private Const VARFLAG_FHIDDEN               As Long = &H40
'--- types of values
Private Const VT_ERROR                      As Long = 10
Private Const VT_I1                         As Long = 16
Private Const VT_UI2                        As Long = 18
Private Const VT_UI4                        As Long = 19
Private Const VT_I8                         As Long = 20
Private Const VT_UI8                        As Long = 21
Private Const VT_INT                        As Long = 22
Private Const VT_UINT                       As Long = 23
Private Const VT_VOID                       As Long = 24
Private Const VT_HRESULT                    As Long = 25
Private Const VT_PTR                        As Long = 26
Private Const VT_SAFEARRAY                  As Long = 27
Private Const VT_CARRAY                     As Long = 28
Private Const VT_USERDEFINED                As Long = 29
Private Const VT_LPSTR                      As Long = 30
Private Const VT_LPWSTR                     As Long = 31
Private Const VT_INT_PTR                    As Long = 37
Private Const VT_UINT_PTR                   As Long = 38

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)
Private Declare Function VariantCopy Lib "oleaut32" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_MAX_NAMES             As Long = 64
Private Const LNG_PARAM_ARRAY           As Long = -1
Private Const STR_LONG_PTR              As String = "LONG_PTR"
Private Const STR_ANY                   As String = "Any"
Private Const LNG_BUCKETS               As Long = 1024
Private Const LNG_HASH_FACTOR           As Long = 31

'--- list
Private m_aItems()                  As UcsBrowserItem
Private m_aKinds()                  As Long
Private m_lItems                    As Long
Private m_aFirst(0 To LNG_BUCKETS - 1) As Long
Private m_aNext()                   As Long

'=========================================================================
' Functions
'=========================================================================

'--- the libraries that the program imports
Public Sub ListBrowserLibraries(aItems() As UcsBrowserItem, lCount As Long)
    Dim lIdx            As Long
    Dim sName           As String
    Dim pLibrary        As ITypeLib
    Dim sText           As String

    pvStartList
    lIdx = 1
    Do While GetImportedLibrary(lIdx, sName, pLibrary)
        If Not pLibrary Is Nothing Then
            If pvFindItem(sName) = 0 Then
                pvAddItem "library", sName, False
                sText = vbNullString
                pLibrary.GetDocumentation -1, sName, VarPtr(sText), 0, 0
                m_aItems(m_lItems).Help = sText
            End If
        End If
        lIdx = lIdx + 1
    Loop
    pvEndList aItems, lCount
End Sub

'--- False if there is no such library in the program
Public Function ListBrowserTypes(sLibrary As String, aItems() As UcsBrowserItem, lCount As Long) As Boolean
    Dim pLibrary        As ITypeLib
    Dim lIdx            As Long
    Dim uAttr           As TYPEATTR
    Dim sName           As String
    Dim sText           As String

    pvStartList
    Set pLibrary = pvFindLibrary(sLibrary)
    If Not pLibrary Is Nothing Then
        ListBrowserTypes = True
        For lIdx = 0 To pLibrary.GetTypeInfoCount - 1
            sText = vbNullString
            pLibrary.GetDocumentation lIdx, sName, VarPtr(sText), 0, 0
            If pvFindItem(sName) = 0 Then
                pvReadAttributes pLibrary.GetTypeInfo(lIdx), uAttr
                pvAddItem pvGetTypeKind(uAttr.typekind), sName, (uAttr.wTypeFlags And (TYPEFLAG_FHIDDEN Or TYPEFLAG_FRESTRICTED)) <> 0
                m_aItems(m_lItems).Help = sText
            End If
        Next
    End If
    pvEndList aItems, lCount
End Function

Private Function pvGetTypeKind(ByVal eKind As TYPEKIND) As String
    Select Case eKind
    Case TKIND_ENUM
        pvGetTypeKind = "enum"
    Case TKIND_RECORD, TKIND_UNION
        pvGetTypeKind = "type"
    Case TKIND_MODULE
        pvGetTypeKind = "module"
    Case TKIND_COCLASS
        pvGetTypeKind = "class"
    Case TKIND_ALIAS
        pvGetTypeKind = "alias"
    Case Else
        pvGetTypeKind = "interface"
    End Select
End Function

'--- a class has the members of its interface and its events
Public Function ListBrowserMembers(sLibrary As String, sType As String, aItems() As UcsBrowserItem, lCount As Long) As Boolean
    Dim pInfo           As ITypeInfo
    Dim uAttr           As TYPEATTR
    Dim lpAttr          As LongPtr

    pvStartList
    Set pInfo = pvFindInfo(sLibrary, sType)
    If Not pInfo Is Nothing Then
        ListBrowserMembers = True
        lpAttr = pInfo.GetTypeAttr
        Call CopyMemory(VarPtr(uAttr), lpAttr, LenB(uAttr))
        If uAttr.typekind = TKIND_ALIAS Then
            pvAddItem "alias", sType, False
            m_aItems(1).Text = sType & " = " & pvGetTypeText(pInfo, uAttr.tdescAlias)
        End If
        pInfo.ReleaseTypeAttr lpAttr
        If uAttr.typekind = TKIND_COCLASS Then
            pvAddClass pInfo, uAttr
        ElseIf uAttr.typekind <> TKIND_ALIAS Then
            pvAddMembers pInfo, IsEvent:=False
        End If
        pvFinishProperties
    End If
    pvEndList aItems, lCount
End Function

Private Sub pvAddClass(ByVal pInfo As ITypeInfo, uAttr As TYPEATTR)
    Dim lIdx            As Long
    Dim lFlags          As Long
    Dim pMembers        As ITypeInfo
    Dim pEvents         As ITypeInfo

    For lIdx = 0 To uAttr.cImplTypes - 1
        lFlags = pInfo.GetImplTypeFlags(lIdx)
        If (lFlags And IMPLTYPEFLAG_FSOURCE) = 0 Then
            If pMembers Is Nothing Or (lFlags And IMPLTYPEFLAG_FDEFAULT) <> 0 Then
                Set pMembers = pvFindBase(pInfo, lIdx)
            End If
        ElseIf pEvents Is Nothing Or (lFlags And IMPLTYPEFLAG_FDEFAULT) <> 0 Then
            Set pEvents = pvFindBase(pInfo, lIdx)
        End If
    Next
    If Not pMembers Is Nothing Then
        pvAddMembers pMembers, IsEvent:=False
    End If
    If Not pEvents Is Nothing Then
        pvAddMembers pEvents, IsEvent:=True
    End If
End Sub

'--- those of the interfaces that it extends too, without IUnknown and IDispatch
Private Sub pvAddMembers(ByVal pInfo As ITypeInfo, ByVal IsEvent As Boolean)
    Dim uAttr           As TYPEATTR
    Dim pBase           As ITypeInfo
    Dim lIdx            As Long
    Dim sName           As String

    pvReadAttributes pInfo, uAttr
    If uAttr.typekind = TKIND_INTERFACE And (uAttr.wTypeFlags And TYPEFLAG_FDUAL) <> 0 Then
        '--- as IDispatch sees it, with results in place of the last parameters
        Set pInfo = pvFindBase(pInfo, -1)
        pvReadAttributes pInfo, uAttr
    End If
    For lIdx = 0 To uAttr.cFuncs - 1
        pvAddFunction pInfo, lIdx, IsEvent
    Next
    For lIdx = 0 To uAttr.cVars - 1
        pvAddVariable pInfo, lIdx, uAttr.typekind = TKIND_RECORD Or uAttr.typekind = TKIND_UNION
    Next
    If uAttr.typekind = TKIND_INTERFACE And uAttr.cImplTypes > 0 Then
        Set pBase = pvFindBase(pInfo, 0)
        If Not pBase Is Nothing Then
            pBase.GetDocumentation -1, sName, 0, 0, 0
            If sName <> "IUnknown" And sName <> "IDispatch" Then
                pvAddMembers pBase, IsEvent
            End If
        End If
    End If
End Sub

'--- the procedures of a property are one item
Private Sub pvAddFunction(ByVal pInfo As ITypeInfo, ByVal lIndex As Long, ByVal IsEvent As Boolean)
    Dim lpDesc          As LongPtr
    Dim uDesc           As FUNCDESC
    Dim sName           As String
    Dim sHelp           As String
    Dim lItem           As Long
    Dim sText           As String

    If pInfo.GetFuncDesc(lIndex, lpDesc) <> 0 Then
        Exit Sub
    End If
    Call CopyMemory(VarPtr(uDesc), lpDesc, LenB(uDesc))
    If (uDesc.wFuncFlags And FUNCFLAG_FRESTRICTED) = 0 Then
        pInfo.GetDocumentation uDesc.memid, sName, VarPtr(sHelp), 0, 0
        sText = pvGetFunctionText(pInfo, uDesc)
        If uDesc.invkind <> ucsMbrMethod Then
            lItem = pvFindItem(sName)
        End If
        If lItem = 0 Then
            pvAddItem IIf(IsEvent, "event", IIf(uDesc.invkind = ucsMbrMethod, "procedure", "property")), sName, (uDesc.wFuncFlags And FUNCFLAG_FHIDDEN) <> 0
            lItem = m_lItems
            m_aItems(lItem).Text = sText
            m_aItems(lItem).Help = sHelp
        ElseIf uDesc.invkind = ucsMbrGet Then
            m_aItems(lItem).Text = sText
        End If
        If m_aItems(lItem).Kind = "procedure" Or IsEvent Then
            m_aItems(lItem).Text = IIf(IsEvent, "Event ", IIf(pvHasResult(pInfo, uDesc), "Function ", "Sub ")) & sText
        Else
            m_aKinds(lItem) = m_aKinds(lItem) Or uDesc.invkind
        End If
    End If
    pInfo.ReleaseFuncDesc lpDesc
End Sub

Private Sub pvAddVariable(ByVal pInfo As ITypeInfo, ByVal lIndex As Long, ByVal IsField As Boolean)
    Dim lpDesc          As LongPtr
    Dim uDesc           As VARDESC
    Dim sName           As String
    Dim sHelp           As String

    If pInfo.GetVarDesc(lIndex, lpDesc) <> 0 Then
        Exit Sub
    End If
    Call CopyMemory(VarPtr(uDesc), lpDesc, LenB(uDesc))
    pInfo.GetDocumentation uDesc.memid, sName, VarPtr(sHelp), 0, 0
    pvAddItem IIf(uDesc.varkind = VAR_CONST, "constant", IIf(IsField, "field", "property")), sName, (uDesc.wVarFlags And VARFLAG_FHIDDEN) <> 0
    m_aItems(m_lItems).Text = pvGetVariableText(pInfo, uDesc, sName)
    m_aItems(m_lItems).Help = sHelp
    If m_aItems(m_lItems).Kind = "property" Then
        m_aKinds(m_lItems) = ucsMbrGet Or IIf((uDesc.wVarFlags And VARFLAG_FREADONLY) = 0, ucsMbrLet, 0)
    End If
    pInfo.ReleaseVarDesc lpDesc
End Sub

Private Sub pvFinishProperties()
    Dim lIdx            As Long

    For lIdx = 1 To m_lItems
        If m_aItems(lIdx).Kind = "property" Then
            m_aItems(lIdx).Text = "Property " & m_aItems(lIdx).Text
            If m_aKinds(lIdx) = ucsMbrGet Then
                m_aItems(lIdx).Text = m_aItems(lIdx).Text & ", read-only"
            ElseIf (m_aKinds(lIdx) And ucsMbrGet) = 0 Then
                m_aItems(lIdx).Text = m_aItems(lIdx).Text & ", write-only"
            End If
        End If
    Next
End Sub

'--- the next type or member after this place whose name has the text. Places are in the order of the lists. False after the
'--- last one, all libraries are searched when none is given
Public Function FindBrowserText(ByVal sOnly As String, sText As String, sLibrary As String, sType As String, sMember As String) As Boolean
    Dim aLibraries()    As UcsBrowserItem
    Dim lLibraries      As Long
    Dim aTypes()        As UcsBrowserItem
    Dim lTypes          As Long
    Dim lLibrary        As Long
    Dim lIdx            As Long
    Dim bAfter          As Boolean

    bAfter = (LenB(sLibrary) = 0)
    ListBrowserLibraries aLibraries, lLibraries
    For lLibrary = 1 To lLibraries
        If (LenB(sOnly) = 0 Or StrComp(sOnly, aLibraries(lLibrary).Name, vbTextCompare) = 0) And (bAfter Or StrComp(sLibrary, aLibraries(lLibrary).Name, vbTextCompare) = 0) Then
            ListBrowserTypes aLibraries(lLibrary).Name, aTypes, lTypes
            For lIdx = 1 To lTypes
                If bAfter Or LenB(sType) = 0 Then
                    bAfter = True
                    sMember = vbNullString
                    FindBrowserText = (InStr(1, aTypes(lIdx).Name, sText, vbTextCompare) > 0)
                End If
                If Not FindBrowserText And (bAfter Or StrComp(sType, aTypes(lIdx).Name, vbTextCompare) = 0) Then
                    FindBrowserText = pvFindMember(aLibraries(lLibrary).Name, aTypes(lIdx).Name, sText, sMember)
                    bAfter = True
                End If
                If FindBrowserText Then
                    sLibrary = aLibraries(lLibrary).Name
                    sType = aTypes(lIdx).Name
                    Exit Function
                End If
            Next
            bAfter = True
        End If
    Next
End Function

Private Function pvFindMember(sLibrary As String, sType As String, sText As String, sMember As String) As Boolean
    Dim aItems()        As UcsBrowserItem
    Dim lCount          As Long
    Dim lIdx            As Long

    If pvHasName(pvFindInfo(sLibrary, sType), sText) Then
        ListBrowserMembers sLibrary, sType, aItems, lCount
        For lIdx = 1 To lCount
            If InStr(1, aItems(lIdx).Name, sText, vbTextCompare) > 0 And (LenB(sMember) = 0 Or StrComp(aItems(lIdx).Name, sMember, vbTextCompare) > 0) Then
                sMember = aItems(lIdx).Name
                pvFindMember = True
                Exit For
            End If
        Next
    End If
End Function

'--- faster than to make the texts of all members
Private Function pvHasName(ByVal pInfo As ITypeInfo, sText As String) As Boolean
    Dim uAttr           As TYPEATTR
    Dim lIdx            As Long
    Dim lpDesc          As LongPtr
    Dim uFunction       As FUNCDESC
    Dim uVariable       As VARDESC
    Dim sName           As String
    Dim pBase           As ITypeInfo

    If pInfo Is Nothing Then
        Exit Function
    End If
    pvReadAttributes pInfo, uAttr
    For lIdx = 0 To uAttr.cFuncs - 1
        If pInfo.GetFuncDesc(lIdx, lpDesc) = 0 Then
            Call CopyMemory(VarPtr(uFunction), lpDesc, LenB(uFunction))
            pInfo.GetNames uFunction.memid, sName, 1
            pInfo.ReleaseFuncDesc lpDesc
            pvHasName = pvHasName Or InStr(1, sName, sText, vbTextCompare) > 0
        End If
    Next
    For lIdx = 0 To uAttr.cVars - 1
        If pInfo.GetVarDesc(lIdx, lpDesc) = 0 Then
            Call CopyMemory(VarPtr(uVariable), lpDesc, LenB(uVariable))
            pInfo.GetNames uVariable.memid, sName, 1
            pInfo.ReleaseVarDesc lpDesc
            pvHasName = pvHasName Or InStr(1, sName, sText, vbTextCompare) > 0
        End If
    Next
    For lIdx = 0 To uAttr.cImplTypes - 1
        If Not pvHasName Then
            Set pBase = pvFindBase(pInfo, lIdx)
            If Not pBase Is Nothing Then
                pvHasName = pvHasName(pBase, sText)
            End If
        End If
    Next
End Function

'--- a member without the word before its name, for the editor. A variable has a negative index, -1 is the first one
Public Function GetMemberText(ByVal pInfo As ITypeInfo, ByVal lIndex As Long) As String
    Dim lpDesc          As LongPtr
    Dim uFunction       As FUNCDESC
    Dim uVariable       As VARDESC
    Dim sName           As String

    If lIndex >= 0 Then
        If pInfo.GetFuncDesc(lIndex, lpDesc) = 0 Then
            Call CopyMemory(VarPtr(uFunction), lpDesc, LenB(uFunction))
            GetMemberText = pvGetFunctionText(pInfo, uFunction)
            pInfo.ReleaseFuncDesc lpDesc
        End If
    ElseIf pInfo.GetVarDesc(-1 - lIndex, lpDesc) = 0 Then
        Call CopyMemory(VarPtr(uVariable), lpDesc, LenB(uVariable))
        pInfo.GetNames uVariable.memid, sName, 1
        GetMemberText = pvGetVariableText(pInfo, uVariable, sName)
        pInfo.ReleaseVarDesc lpDesc
    End If
End Function

'--- a function of a module, by its name. Empty if there is none
Public Function GetLibraryFunctionText(sName As String) As String
    Dim sPlace          As String
    Dim sMember         As String
    Dim aItems()        As UcsBrowserItem
    Dim lCount          As Long
    Dim lIdx            As Long

    If FindLibraryPlace(sName, sPlace, sMember) And LenB(sMember) <> 0 Then
        ListBrowserMembers CStr(Split(sPlace, ".")(0)), CStr(Split(sPlace, ".")(1)), aItems, lCount
        For lIdx = 1 To lCount
            If StrComp(aItems(lIdx).Name, sMember, vbTextCompare) = 0 Then
                GetLibraryFunctionText = aItems(lIdx).Text
                Exit For
            End If
        Next
    End If
End Function

'--- texts

Private Function pvGetFunctionText(ByVal pInfo As ITypeInfo, uDesc As FUNCDESC) As String
    Dim aNames(0 To LNG_MAX_NAMES - 1) As String
    Dim lNames          As Long
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim uParam          As ELEMDESC
    Dim sParam          As String
    Dim sResult         As String

    lNames = pInfo.GetNames(uDesc.memid, aNames(0), LNG_MAX_NAMES)
    lCount = uDesc.cParams
    If uDesc.elemdescFunc.tdesc.vt <> VT_HRESULT And uDesc.elemdescFunc.tdesc.vt <> VT_VOID Then
        sResult = pvGetTypeText(pInfo, uDesc.elemdescFunc.tdesc)
    ElseIf lCount > 0 Then
        uParam = pvReadParam(uDesc, lCount - 1)
        If uDesc.invkind = ucsMbrLet Or uDesc.invkind = ucsMbrSet Or (uParam.wParamFlags And PARAMFLAG_FRETVAL) <> 0 Then
            '--- the value of a property is not one of its parameters
            sResult = pvGetTypeText(pInfo, uParam.tdesc)
            lCount = lCount - 1
        End If
    End If
    For lIdx = 0 To lCount - 1
        uParam = pvReadParam(uDesc, lIdx)
        If lIdx + 1 < lNames Then
            sParam = aNames(lIdx + 1)
        Else
            sParam = "Param" & (lIdx + 1)
        End If
        sParam = pvGetTypedName(sParam, pvGetTypeText(pInfo, uParam.tdesc))
        If uDesc.cParamsOpt = LNG_PARAM_ARRAY And lIdx = lCount - 1 Then
            sParam = "ParamArray " & sParam
        ElseIf (uParam.wParamFlags And (PARAMFLAG_FOPT Or PARAMFLAG_FHASDEFAULT)) <> 0 Or (uDesc.cParamsOpt > 0 And lIdx >= uDesc.cParams - uDesc.cParamsOpt) Then
            sParam = "[" & sParam & pvGetDefaultText(uParam) & "]"
        End If
        pvGetFunctionText = pvGetFunctionText & IIf(lIdx > 0, ", ", vbNullString) & sParam
    Next
    If uDesc.invkind = ucsMbrMethod Or LenB(pvGetFunctionText) <> 0 Then
        pvGetFunctionText = "(" & pvGetFunctionText & ")"
    End If
    pvGetFunctionText = aNames(0) & pvGetFunctionText
    If LenB(sResult) <> 0 Then
        pvGetFunctionText = pvGetFunctionText & " As " & sResult
    End If
End Function

Private Function pvHasResult(ByVal pInfo As ITypeInfo, uDesc As FUNCDESC) As Boolean
    Dim uParam          As ELEMDESC

    pvHasResult = (uDesc.elemdescFunc.tdesc.vt <> VT_HRESULT And uDesc.elemdescFunc.tdesc.vt <> VT_VOID)
    If Not pvHasResult And uDesc.cParams > 0 Then
        uParam = pvReadParam(uDesc, uDesc.cParams - 1)
        pvHasResult = ((uParam.wParamFlags And PARAMFLAG_FRETVAL) <> 0)
    End If
End Function

Private Function pvGetVariableText(ByVal pInfo As ITypeInfo, uDesc As VARDESC, sName As String) As String
    Dim vValue          As Variant

    If uDesc.varkind = VAR_CONST Then
        Call VariantCopy(VarPtr(vValue), uDesc.lpvarValue)
        pvGetVariableText = "Const " & sName & " = " & pvGetValueText(vValue)
        If VarType(vValue) = vbLong Or VarType(vValue) = vbInteger Then
            pvGetVariableText = pvGetVariableText & " (&H" & Hex$(vValue) & ")"
        End If
    Else
        pvGetVariableText = pvGetTypedName(sName, pvGetTypeText(pInfo, uDesc.elemdescVar.tdesc))
    End If
End Function

'--- an array has its parentheses after the name
Private Function pvGetTypedName(sName As String, sType As String) As String
    If Right$(sType, 2) = "()" Then
        pvGetTypedName = sName & "() As " & Left$(sType, Len(sType) - 2)
    Else
        pvGetTypedName = sName & " As " & sType
    End If
End Function

Private Function pvGetDefaultText(uParam As ELEMDESC) As String
    Dim uDefault        As PARAMDESCEX
    Dim vValue          As Variant

    If (uParam.wParamFlags And PARAMFLAG_FHASDEFAULT) <> 0 Then
        Call VariantCopy(VarPtr(vValue), uParam.lpparamdescex + VarPtr(uDefault.varDefaultValue) - VarPtr(uDefault))
        pvGetDefaultText = pvGetValueText(vValue)
        If LenB(pvGetDefaultText) <> 0 Then
            pvGetDefaultText = " = " & pvGetDefaultText
        End If
    End If
End Function

Private Function pvGetValueText(vValue As Variant) As String
    Select Case VarType(vValue)
    Case vbString
        pvGetValueText = """" & Replace(vValue, """", """""") & """"
    Case vbBoolean
        pvGetValueText = IIf(vValue, "True", "False")
    Case vbDate
        pvGetValueText = "#" & vValue & "#"
    Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbByte
        pvGetValueText = Trim$(Str$(vValue))
    End Select
End Function

'--- as VB6 shows it. Parameters are by reference in most libraries, so addresses are not shown
Private Function pvGetTypeText(ByVal pInfo As ITypeInfo, uDesc As TYPEDESC) As String
    Dim pOther          As ITypeInfo
    Dim hReference      As Long
    Dim sName           As String

    Select Case uDesc.vt
    Case VT_PTR
        pvGetTypeText = pvGetTypeText(pInfo, pvReadType(uDesc.lptdesc))
        If LenB(pvGetTypeText) = 0 Then
            pvGetTypeText = STR_ANY
        End If
    Case VT_USERDEFINED
        Call CopyMemory(VarPtr(hReference), VarPtr(uDesc.lptdesc), LenB(hReference))
        If pInfo.GetRefTypeInfo(hReference, pOther) = 0 Then
            pOther.GetDocumentation -1, sName, 0, 0, 0
        End If
        Select Case sName
        Case STR_LONG_PTR
            pvGetTypeText = "LongPtr"
        Case "IDispatch"
            pvGetTypeText = "Object"
        Case Else
            pvGetTypeText = sName
        End Select
    Case VT_SAFEARRAY, VT_CARRAY
        '--- the description of a C array starts with the type of its elements
        pvGetTypeText = pvGetTypeText(pInfo, pvReadType(uDesc.lptdesc)) & "()"
    Case VT_VOID
        '--- nothing, or Any after an address
    Case VT_LPSTR, VT_LPWSTR, vbString
        pvGetTypeText = "String"
    Case vbInteger, VT_UI2
        pvGetTypeText = "Integer"
    Case vbLong, VT_UI4, VT_INT, VT_UINT, VT_ERROR, VT_HRESULT
        pvGetTypeText = "Long"
    Case vbSingle
        pvGetTypeText = "Single"
    Case vbDouble
        pvGetTypeText = "Double"
    Case vbCurrency, VT_I8, VT_UI8
        pvGetTypeText = "Currency"
    Case vbDate
        pvGetTypeText = "Date"
    Case vbObject
        pvGetTypeText = "Object"
    Case vbBoolean
        pvGetTypeText = "Boolean"
    Case vbDataObject
        pvGetTypeText = STR_IUNKNOWN
    Case vbByte, VT_I1
        pvGetTypeText = "Byte"
    Case VT_INT_PTR, VT_UINT_PTR
        pvGetTypeText = "LongPtr"
    Case Else
        pvGetTypeText = "Variant"
    End Select
End Function

Private Function pvReadType(ByVal lpDesc As LongPtr) As TYPEDESC
    Call CopyMemory(VarPtr(pvReadType), lpDesc, LenB(pvReadType))
End Function

Private Function pvReadParam(uDesc As FUNCDESC, ByVal lIndex As Long) As ELEMDESC
    Call CopyMemory(VarPtr(pvReadParam), uDesc.lprgelemdescParam + lIndex * LenB(pvReadParam), LenB(pvReadParam))
End Function

'--- types

Private Function pvFindLibrary(sName As String) As ITypeLib
    Dim lIdx            As Long
    Dim sFound          As String
    Dim pLibrary        As ITypeLib

    lIdx = 1
    Do While GetImportedLibrary(lIdx, sFound, pLibrary)
        If StrComp(sFound, sName, vbTextCompare) = 0 Then
            Set pvFindLibrary = pLibrary
            Exit Do
        End If
        lIdx = lIdx + 1
    Loop
End Function

Private Function pvFindInfo(sLibrary As String, sType As String) As ITypeInfo
    Dim pLibrary        As ITypeLib
    Dim lIdx            As Long
    Dim sName           As String

    Set pLibrary = pvFindLibrary(sLibrary)
    If Not pLibrary Is Nothing Then
        For lIdx = 0 To pLibrary.GetTypeInfoCount - 1
            pLibrary.GetDocumentation lIdx, sName, 0, 0, 0
            If StrComp(sName, sType, vbTextCompare) = 0 Then
                Set pvFindInfo = pLibrary.GetTypeInfo(lIdx)
                Exit For
            End If
        Next
    End If
End Function

'--- an interface of a class, or what an interface extends. -1 is the other view of one with IDispatch
Private Function pvFindBase(ByVal pInfo As ITypeInfo, ByVal lIndex As Long) As ITypeInfo
    Dim hReference      As Long
    Dim pBase           As ITypeInfo

    If pInfo.GetRefTypeOfImplType(lIndex, hReference) = 0 Then
        If pInfo.GetRefTypeInfo(hReference, pBase) = 0 Then
            Set pvFindBase = pBase
        End If
    End If
End Function

Private Sub pvReadAttributes(ByVal pInfo As ITypeInfo, uAttr As TYPEATTR)
    Dim lpAttr          As LongPtr

    lpAttr = pInfo.GetTypeAttr
    Call CopyMemory(VarPtr(uAttr), lpAttr, LenB(uAttr))
    pInfo.ReleaseTypeAttr lpAttr
End Sub

'--- the list

Private Sub pvStartList()
    m_lItems = 0
    ReDim m_aItems(1 To 64) As UcsBrowserItem
    ReDim m_aKinds(1 To 64) As Long
    ReDim m_aNext(1 To 64) As Long
    Erase m_aFirst
End Sub

Private Sub pvAddItem(sKind As String, sName As String, ByVal bHidden As Boolean)
    Dim uEmpty          As UcsBrowserItem
    Dim lBucket         As Long

    m_lItems = m_lItems + 1
    If m_lItems > UBound(m_aItems) Then
        ReDim Preserve m_aItems(1 To 2 * m_lItems) As UcsBrowserItem
        ReDim Preserve m_aKinds(1 To 2 * m_lItems) As Long
        ReDim Preserve m_aNext(1 To 2 * m_lItems) As Long
    End If
    m_aItems(m_lItems) = uEmpty
    m_aKinds(m_lItems) = 0
    m_aItems(m_lItems).Kind = sKind
    m_aItems(m_lItems).Name = sName
    m_aItems(m_lItems).IsHidden = bHidden
    lBucket = pvGetBucket(sName)
    m_aNext(m_lItems) = m_aFirst(lBucket)
    m_aFirst(lBucket) = m_lItems
End Sub

Private Function pvFindItem(sName As String) As Long
    pvFindItem = m_aFirst(pvGetBucket(sName))
    Do While pvFindItem <> 0
        If StrComp(m_aItems(pvFindItem).Name, sName, vbTextCompare) = 0 Then
            Exit Do
        End If
        pvFindItem = m_aNext(pvFindItem)
    Loop
End Function

Private Function pvGetBucket(sName As String) As Long
    Dim sLower          As String
    Dim lIdx            As Long

    sLower = LCase$(sName)
    For lIdx = 1 To Len(sLower)
        pvGetBucket = (pvGetBucket * LNG_HASH_FACTOR + AscW(Mid$(sLower, lIdx, 1))) And (LNG_BUCKETS - 1)
    Next
End Function

'--- sorted by name
Private Sub pvEndList(aItems() As UcsBrowserItem, lCount As Long)
    Dim lStep           As Long
    Dim lIdx            As Long
    Dim lJdx            As Long
    Dim uItem           As UcsBrowserItem

    lStep = m_lItems \ 2
    Do While lStep > 0
        For lIdx = lStep + 1 To m_lItems
            uItem = m_aItems(lIdx)
            lJdx = lIdx
            Do While lJdx > lStep
                If StrComp(m_aItems(lJdx - lStep).Name, uItem.Name, vbTextCompare) <= 0 Then
                    Exit Do
                End If
                m_aItems(lJdx) = m_aItems(lJdx - lStep)
                lJdx = lJdx - lStep
            Loop
            m_aItems(lJdx) = uItem
        Next
        lStep = lStep \ 2
    Loop
    aItems = m_aItems
    lCount = m_lItems
End Sub
