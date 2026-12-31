Attribute VB_Name = "mdAddin"
Option Explicit

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function ArrPtr Lib "msvbvm60" Alias "VarPtr" (Ptr() As Any) As Long
Private Declare Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As Long, ByVal oVft As Long, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, prgvt As Any, prgpvarg As Any, pvargResult As Variant) As Long

'--- as a host does it, by the place of the method
Private Function CallHost(ByVal pAddin As IDTExtensibility2, ByVal lMethod As Long, ParamArray aArguments() As Variant) As Long
    Dim aTypes(0 To 7) As Integer
    Dim aPlaces(0 To 7) As Long
    Dim vArguments As Variant
    Dim vResult As Variant
    Dim lIdx As Long

    vArguments = aArguments
    For lIdx = 0 To UBound(vArguments)
        aTypes(lIdx) = VarType(vArguments(lIdx))
        aPlaces(lIdx) = VarPtr(vArguments(lIdx))
    Next
    DispCallFunc ObjPtr(pAddin), lMethod * 4, 4, vbLong, UBound(vArguments) + 1, aTypes(0), aPlaces(0), vResult
    CallHost = vResult
End Function

Sub Main()
    Dim lpCustom As Long
    Dim oConnect As Connect
    Dim pAddin As IDTExtensibility2
    Dim aCustom() As Variant

    On Error GoTo EH
    ReDim aCustom(1 To 3) As Variant
    Set oConnect = New Connect
    Log TypeName(oConnect)
    Set pAddin = oConnect
    CopyMemory lpCustom, ByVal ArrPtr(aCustom), 4
    Log "result " & CallHost(pAddin, 7, 0&, CLng(ext_cm_Startup), ObjPtr(oConnect), VarPtr(lpCustom))
    Log "result " & CallHost(pAddin, 8, CLng(ext_dm_UserClosed), VarPtr(lpCustom))
    Set pAddin = Nothing
    Set oConnect = Nothing
    Log "done"
    Exit Sub
EH:
    Log "error " & Err.Number & " " & Err.Description
End Sub