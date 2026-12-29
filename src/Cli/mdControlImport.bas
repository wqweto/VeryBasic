Attribute VB_Name = "mdControlImport"
'=========================================================================
'
' VeryBasic
'
' veb import: makes a file with a class for each ActiveX control of an OCX.
' The class has the members of the control and those that a form gives to it
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Const CLSCTX_SERVER                 As Long = 5

Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, pclsid As UUID) As Long
Private Declare Function CoGetClassObject Lib "ole32" (rclsid As UUID, ByVal dwClsContext As Long, ByVal pvReserved As LongPtr, riid As UUID, ppv As IClassFactory2) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_IID_ICLASSFACTORY2    As String = "{B196B28F-BAB4-101A-B69C-00AA00341D07}"
Private Const STR_HEADER                As String = "'--- made by veb import for %1"
Private Const STR_INDENT                As String = "    "

'=========================================================================
' Functions
'=========================================================================

'--- sName is the name of the library as forms use it, which is the name of the file too. False if it has no controls or
'--- is not registered
Public Function ImportControls(sId As String, sFile As String, sProject As String, sName As String, sText As String) As Boolean
    Dim cNames          As Collection
    Dim cIds            As Collection
    Dim cLines          As Collection
    Dim lIdx            As Long

    If Not GetLibraryControls(sId, sProject, sName, cNames, cIds) Then
        Exit Function
    End If
    Set cLines = New Collection
    cLines.Add Replace(STR_HEADER, "%1", sFile)
    cLines.Add "Option Explicit"
    cLines.Add vbNullString
    cLines.Add "Import ""std\ActiveX.veb"""
    cLines.Add "Import Library """ & sId & """ As " & sName & "_Library"
    For lIdx = 1 To cNames.Count
        cLines.Add vbNullString
        cLines.Add "Public Class " & cNames.Item(lIdx)
        cLines.Add STR_INDENT & "Private Host        As ActiveXHost"
        cLines.Add STR_INDENT & "Attribute VB_Base = ""Host"""
        cLines.Add STR_INDENT & "Public Object       As " & sName & "_Library." & cNames.Item(lIdx)
        cLines.Add STR_INDENT & "Attribute VB_Base = ""Object"""
        cLines.Add vbNullString
        cLines.Add STR_INDENT & "Private Sub Class_Initialize()"
        cLines.Add STR_INDENT & STR_INDENT & "Set Host = New ActiveXHost"
        cLines.Add STR_INDENT & STR_INDENT & "Set Object = Host.CreateControl(""" & cIds.Item(lIdx) & """" & pvGetLicense(cIds.Item(lIdx)) & ")"
        cLines.Add STR_INDENT & "End Sub"
        cLines.Add "End Class"
    Next
    cLines.Add vbNullString
    sText = ConcatCollection(cLines, vbCrLf)
    ImportControls = True
End Function

'--- VB6 puts the license key in the program that it makes, here it is an argument
Private Function pvGetLicense(ByVal sClass As String) As String
    Dim uClass          As UUID
    Dim uFactory        As UUID
    Dim pFactory        As IClassFactory2
    Dim sKey            As String

    Call CLSIDFromString(StrPtr(sClass), uClass)
    Call CLSIDFromString(StrPtr(STR_IID_ICLASSFACTORY2), uFactory)
    If CoGetClassObject(uClass, CLSCTX_SERVER, 0, uFactory, pFactory) = 0 Then
        If pFactory.RequestLicKey(0, sKey) = 0 And LenB(sKey) <> 0 Then
            pvGetLicense = ", """ & Replace(sKey, """", """""") & """"
        End If
    End If
End Function
