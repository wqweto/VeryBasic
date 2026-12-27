Attribute VB_Name = "mdConsole"
'=========================================================================
'
' VeryBasic
'
' Unicode output to the console, or to a file or pipe when redirected
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- for GetStdHandle
Private Const STD_ERROR_HANDLE              As Long = -12
Private Const STD_OUTPUT_HANDLE             As Long = -11
'--- for WideCharToMultiByte
Private Const CP_UTF8                       As Long = 65001

Private Declare Function GetConsoleMode Lib "kernel32" (ByVal hConsoleHandle As LongPtr, lpMode As Long) As Long
Private Declare Function GetConsoleOutputCP Lib "kernel32" () As Long
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As LongPtr
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare Function WriteConsole Lib "kernel32" Alias "WriteConsoleW" (ByVal hConsoleOutput As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfCharsToWrite As Long, lpNumberOfCharsWritten As Long, ByVal lpReserved As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_CONSOLE_CHUNK         As Long = 8000

'=========================================================================
' Functions
'=========================================================================

Public Sub WriteOutput(sText As String)
    pvWriteText STD_OUTPUT_HANDLE, sText
End Sub

Public Sub WriteErrorOutput(sText As String)
    pvWriteText STD_ERROR_HANDLE, sText
End Sub

Private Sub pvWriteText(ByVal lStdHandle As Long, sText As String)
    Dim hOutput         As LongPtr
    Dim lMode           As Long

    If LenB(sText) = 0 Then
        Exit Sub
    End If
    hOutput = GetStdHandle(lStdHandle)
    If GetConsoleMode(hOutput, lMode) <> 0 Then
        pvWriteConsole hOutput, sText
    Else
        pvWriteFile hOutput, sText
    End If
End Sub

Private Sub pvWriteConsole(ByVal hOutput As LongPtr, sText As String)
    Dim lPos            As Long
    Dim lSize           As Long
    Dim lWritten        As Long

    Do While lPos < Len(sText)
        lSize = Len(sText) - lPos
        If lSize > LNG_CONSOLE_CHUNK Then
            lSize = LNG_CONSOLE_CHUNK
        End If
        If WriteConsole(hOutput, StrPtr(sText) + lPos * 2, lSize, lWritten, 0) = 0 Then
            Exit Do
        End If
        lPos = lPos + lWritten
    Loop
End Sub

Private Sub pvWriteFile(ByVal hOutput As LongPtr, sText As String)
    Dim lCodePage       As Long
    Dim lSize           As Long
    Dim baBuffer()      As Byte
    Dim lPos            As Long
    Dim lWritten        As Long

    lCodePage = GetConsoleOutputCP()
    If lCodePage = 0 Then
        lCodePage = CP_UTF8
    End If
    lSize = WideCharToMultiByte(lCodePage, 0, StrPtr(sText), Len(sText), 0, 0, 0, 0)
    If lSize = 0 Then
        Exit Sub
    End If
    ReDim baBuffer(0 To lSize - 1) As Byte
    Call WideCharToMultiByte(lCodePage, 0, StrPtr(sText), Len(sText), VarPtr(baBuffer(0)), lSize, 0, 0)
    Do While lPos < lSize
        If WriteFile(hOutput, VarPtr(baBuffer(lPos)), lSize - lPos, lWritten, 0) = 0 Then
            Exit Do
        End If
        lPos = lPos + lWritten
    Loop
End Sub
