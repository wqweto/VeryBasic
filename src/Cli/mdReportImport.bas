Attribute VB_Name = "mdReportImport"
'=========================================================================
'
' VeryBasic
'
' veb import: the sections and controls of a report of ActiveReports. Only
' ActiveReports itself knows the format of its data, so it has to read them
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Const S_OK                          As Long = 0
Private Const E_NOTIMPL                     As Long = &H80004001
Private Const E_NOINTERFACE                 As Long = &H80004002
Private Const E_INVALIDARG                  As Long = &H80070057
Private Const CLSCTX_SERVER                 As Long = 5
Private Const GMEM_MOVEABLE                 As Long = 2

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (lpDst As Any, lpSrc As Any, ByVal ByteLength As LongPtr)
Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenW" (ByVal lpString As LongPtr) As Long
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, pclsid As UUID) As Long
Private Declare Function CoGetClassObject Lib "ole32" (rclsid As UUID, ByVal dwClsContext As Long, ByVal pvReserved As LongPtr, riid As UUID, ppv As IClassFactory2) As Long
Private Declare Function CreateStreamOnHGlobal Lib "ole32" (ByVal hGlobal As LongPtr, ByVal fDeleteOnRelease As Long, ppstm As IUnknown) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

'--- report
Public Const STR_REPORT_CLASS           As String = "{82282820-C017-11D0-A87C-00A0C90F29FC}"
Public Const STR_REPORT_LIBRARY         As String = "{82282823-C017-11D0-A87C-00A0C90F29FC}"
Public Const STR_REPORT_PREFIX          As String = "DDActiveReports."
Private Const STR_REPORT_TYPES          As String = " Section Label Field Image Line DataControl DAODataControl RDODataControl SubReport OLE CheckBox Shape PageBreak RichEdit "
'--- interfaces
Private Const STR_IID_ICLASSFACTORY2    As String = "{B196B28F-BAB4-101A-B69C-00AA00341D07}"
Private Const STR_IID_IUNKNOWN          As String = "{00000000-0000-0000-C000-000000000046}"
'--- data
Private Const LNG_RECORD_HEADER         As Long = 20
Private Const LNG_VALUE_OFFSET          As Long = 8

Private m_aMethods(0 To 4)          As LongPtr
Private m_lpBag                     As LongPtr
Private m_baData()                  As Byte
Private m_cValues                   As Collection

'=========================================================================
' Functions
'=========================================================================

'--- baData is what stands in the file next to the report, cValues has the names and the numbers of its other properties. Each
'--- of cMembers has the section, which is empty for a section itself, the name and the type
Public Function ReadReportMembers(baData() As Byte, cValues As Collection, cMembers As Collection) As Boolean
    Dim oObject         As IUnknown
    Dim pPersist        As IPersistPropertyBag
    Dim pBag            As IPropertyBag
    Dim lpBag           As LongPtr
    Dim lpNull          As LongPtr
    Dim hResult         As Long

    Set cMembers = New Collection
    Set oObject = pvCreateReport()
    If oObject Is Nothing Or UBound(baData) < LNG_RECORD_HEADER Then
        Exit Function
    End If
    m_baData = baData
    Set m_cValues = cValues
    pvInitBag
    lpBag = VarPtr(m_lpBag)
    Set pPersist = oObject
    Call CopyMemory(pBag, lpBag, LenB(lpBag))
    hResult = pPersist.Load(pBag, 0)
    Call CopyMemory(pBag, lpNull, LenB(lpNull))
    Erase m_baData
    Set m_cValues = Nothing
    If hResult >= 0 Then
        pvReadMembers oObject, cMembers
        ReadReportMembers = True
    End If
End Function

Private Function pvCreateReport() As IUnknown
    Dim uClass          As UUID
    Dim uFactory        As UUID
    Dim uUnknown        As UUID
    Dim pFactory        As IClassFactory2
    Dim sKey            As String
    Dim lpObject        As LongPtr

    Call CLSIDFromString(StrPtr(STR_REPORT_CLASS), uClass)
    Call CLSIDFromString(StrPtr(STR_IID_ICLASSFACTORY2), uFactory)
    Call CLSIDFromString(StrPtr(STR_IID_IUNKNOWN), uUnknown)
    If CoGetClassObject(uClass, CLSCTX_SERVER, 0, uFactory, pFactory) = S_OK Then
        If pFactory.RequestLicKey(0, sKey) = S_OK Then
            If pFactory.CreateInstanceLic(0, 0, uUnknown, sKey, VarPtr(lpObject)) = S_OK Then
                Call CopyMemory(pvCreateReport, lpObject, LenB(lpObject))
            End If
        End If
    End If
End Function

Private Sub pvReadMembers(oReport As Object, cMembers As Collection)
    Dim vSection        As Variant
    Dim vControl        As Variant

    For Each vSection In oReport.Sections
        cMembers.Add Array(vbNullString, CStr(vSection.Name), STR_REPORT_PREFIX & "Section")
        For Each vControl In vSection.Controls
            cMembers.Add Array(CStr(vSection.Name), CStr(vControl.Name), pvGetTypeText(TypeName(vControl)))
        Next
    Next
End Sub

'--- a control of another library is only an object
Private Function pvGetTypeText(sType As String) As String
    pvGetTypeText = "Object"
    If InStr(1, STR_REPORT_TYPES, " " & sType & " ", vbTextCompare) <> 0 Then
        pvGetTypeText = STR_REPORT_PREFIX & sType
    End If
End Function

'--- IPropertyBag, whose methods return a number that a class of VB6 cannot return

Private Sub pvInitBag()
    If m_lpBag = 0 Then
        m_aMethods(0) = pvGetAddress(AddressOf pvBagQueryInterface)
        m_aMethods(1) = pvGetAddress(AddressOf pvBagAddRef)
        m_aMethods(2) = pvGetAddress(AddressOf pvBagRelease)
        m_aMethods(3) = pvGetAddress(AddressOf pvBagRead)
        m_aMethods(4) = pvGetAddress(AddressOf pvBagWrite)
        m_lpBag = VarPtr(m_aMethods(0))
    End If
End Sub

Private Function pvGetAddress(ByVal lpFunction As LongPtr) As LongPtr
    pvGetAddress = lpFunction
End Function

Private Function pvBagQueryInterface(ByVal lpThis As LongPtr, ByVal lpIid As LongPtr, lpObject As LongPtr) As Long
    lpObject = 0
    pvBagQueryInterface = E_NOINTERFACE
End Function

Private Function pvBagAddRef(ByVal lpThis As LongPtr) As Long
    pvBagAddRef = 1
End Function

Private Function pvBagRelease(ByVal lpThis As LongPtr) As Long
    pvBagRelease = 1
End Function

'--- the report gives an object that reads its data itself
Private Function pvBagRead(ByVal lpThis As LongPtr, ByVal lpName As LongPtr, ByVal lpValue As LongPtr, ByVal lpLog As LongPtr) As Long
    Dim sName           As String
    Dim nType           As Integer
    Dim vElem           As Variant
    Dim lValue          As Long
    Dim lpObject        As LongPtr
    Dim lpNull          As LongPtr
    Dim oObject         As IUnknown

    pvBagRead = E_INVALIDARG
    sName = String$(lstrlen(lpName), 0)
    Call CopyMemory(ByVal StrPtr(sName), ByVal lpName, LenB(sName))
    Call CopyMemory(nType, ByVal lpValue, LenB(nType))
    If nType = vbLong Then
        For Each vElem In m_cValues
            If StrComp(vElem(0), sName, vbTextCompare) = 0 Then
                lValue = vElem(1)
                Call CopyMemory(ByVal lpValue + LNG_VALUE_OFFSET, lValue, LenB(lValue))
                pvBagRead = S_OK
            End If
        Next
    ElseIf nType = vbDataObject And LCase$(sName) = "sectiondata" Then
        Call CopyMemory(lpObject, ByVal lpValue + LNG_VALUE_OFFSET, LenB(lpObject))
        If lpObject <> 0 Then
            Call CopyMemory(oObject, lpObject, LenB(lpObject))
            pvBagRead = pvLoadObject(oObject)
            Call CopyMemory(oObject, lpNull, LenB(lpNull))
        End If
    End If
End Function

Private Function pvBagWrite(ByVal lpThis As LongPtr, ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long
    pvBagWrite = E_NOTIMPL
End Function

Private Function pvLoadObject(oObject As IUnknown) As Long
    Dim lSize           As Long
    Dim hMemory         As LongPtr
    Dim oStream         As IUnknown
    Dim pStream         As IPersistStream
    Dim pInit           As IPersistStreamInit

    lSize = UBound(m_baData) + 1 - LNG_RECORD_HEADER
    hMemory = GlobalAlloc(GMEM_MOVEABLE, lSize)
    Call CopyMemory(ByVal GlobalLock(hMemory), m_baData(LNG_RECORD_HEADER), lSize)
    Call GlobalUnlock(hMemory)
    '--- the stream frees the memory
    Call CreateStreamOnHGlobal(hMemory, 1, oStream)
    pvLoadObject = E_NOINTERFACE
    If TypeOf oObject Is IPersistStream Then
        Set pStream = oObject
        pvLoadObject = pStream.Load(oStream)
    ElseIf TypeOf oObject Is IPersistStreamInit Then
        Set pInit = oObject
        pvLoadObject = pInit.Load(oStream)
    End If
End Function
