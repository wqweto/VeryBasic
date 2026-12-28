Attribute VB_Name = "mdLibraryFiles"
'=========================================================================
'
' VeryBasic
'
' The files of the standard library. They are resources of veb.exe, listed
' in library.veb
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_FILE_NAMES            As Long = 1
Private Const LNG_RCDATA                As Long = 10

'=========================================================================
' Functions
'=========================================================================

'--- the name is without a folder, and without an extension if that is .veb
Public Function GetLibraryText(sName As String, sText As String) As Boolean
    Dim baFile()        As Byte

    sText = vbNullString
    If InStr(1, " " & LoadResString(LNG_FILE_NAMES) & " ", " " & sName & " ", vbTextCompare) <> 0 Then
        baFile = LoadResData(UCase$(sName), LNG_RCDATA)
        '--- LoadResData of VB6 does not do this
        GetLibraryText = ExpandData(baFile)
        '--- VB6 fills the size up to 4 bytes with zeros
        sText = Split(StrConv(baFile, vbUnicode), vbNullChar)(0)
    End If
End Function
