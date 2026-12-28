Attribute VB_Name = "mdStubPackage"
'=========================================================================
'
' VeryBasic
'
' Finds the parts of the file that 'veb build' has added to the stub
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Function FindResource Lib "kernel32" Alias "FindResourceW" (ByVal hModule As LongPtr, ByVal lpName As LongPtr, ByVal lpType As LongPtr) As LongPtr
Private Declare Function LoadResource Lib "kernel32" (ByVal hModule As LongPtr, ByVal hResInfo As LongPtr) As LongPtr
Private Declare Function LockResource Lib "kernel32" (ByVal hResData As LongPtr) As LongPtr
Private Declare Function SizeofResource Lib "kernel32" (ByVal hModule As LongPtr, ByVal hResInfo As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Functions
'=========================================================================

'--- False if there is none
Public Function LoadPackage(uPackage As UcsPackage) As Boolean
    Dim hResource       As LongPtr
    Dim uMessage        As UcsMessage

    hResource = FindResource(App.hInstance, LNG_PACKAGE_RESOURCE, StrPtr(STR_PACKAGE_TYPE))
    If hResource = 0 Then
        Exit Function
    End If
    uMessage.Size = SizeofResource(App.hInstance, hResource)
    If uMessage.Size > 0 Then
        ReDim uMessage.Buffer(0 To uMessage.Size - 1) As Byte
        Call CopyMemory(VarPtr(uMessage.Buffer(0)), LockResource(LoadResource(App.hInstance, hResource)), uMessage.Size)
        If ExpandData(uMessage.Buffer) Then
            uMessage.Size = UBound(uMessage.Buffer) + 1
            LoadPackage = ReadPackage(uMessage, uPackage)
        End If
    End If
End Function

'--- the address of a section of this file, 0 if there is none
Public Function FindFileSection(sName As String) As LongPtr
    Dim lpHeader        As LongPtr
    Dim lCount          As Long
    Dim lpSection       As LongPtr
    Dim lIdx            As Long
    Dim baName(0 To 7)  As Byte
    Dim lOffset         As Long

    Call CopyMemory(VarPtr(lOffset), App.hInstance + &H3C, 4)
    lpHeader = App.hInstance + lOffset
    Call CopyMemory(VarPtr(lCount), lpHeader + 6, 2)
    Call CopyMemory(VarPtr(lOffset), lpHeader + 20, 2)
    lpSection = lpHeader + 24 + (lOffset And &HFFFF&)
    For lIdx = 1 To lCount
        Call CopyMemory(VarPtr(baName(0)), lpSection, 8)
        If Left$(StrConv(baName, vbUnicode), Len(sName) + 1) = sName & vbNullChar Then
            Call CopyMemory(VarPtr(lOffset), lpSection + 12, 4)
            FindFileSection = App.hInstance + lOffset
            Exit Function
        End If
        lpSection = lpSection + 40
    Next
End Function
