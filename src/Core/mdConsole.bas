Attribute VB_Name = "mdConsole"
'=========================================================================
'
' VeryBasic
'
' Unicode input and output, for the console or for files and pipes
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
Private Const STD_INPUT_HANDLE              As Long = -10
'--- for PeekConsoleInput
Private Const KEY_EVENT                     As Long = 1
'--- for WideCharToMultiByte
Private Const CP_UTF8                       As Long = 65001

Private Declare Function FlushConsoleInputBuffer Lib "kernel32" (ByVal hConsoleInput As LongPtr) As Long
Private Declare Function GetConsoleCP Lib "kernel32" () As Long
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal hConsoleHandle As LongPtr, lpMode As Long) As Long
Private Declare Function GetConsoleOutputCP Lib "kernel32" () As Long
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As LongPtr
Private Declare Function PeekConsoleInput Lib "kernel32" Alias "PeekConsoleInputW" (ByVal hConsoleInput As LongPtr, ByVal lpBuffer As LongPtr, ByVal nLength As Long, lpNumberOfEventsRead As Long) As Long
Private Declare Function PeekNamedPipe Lib "kernel32" (ByVal hNamedPipe As LongPtr, ByVal lpBuffer As LongPtr, ByVal nBufferSize As Long, ByVal lpBytesRead As LongPtr, lpTotalBytesAvail As Long, ByVal lpBytesLeftThisMessage As LongPtr) As Long
Private Declare Function ReadConsole Lib "kernel32" Alias "ReadConsoleW" (ByVal hConsoleInput As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfCharsToRead As Long, lpNumberOfCharsRead As Long, ByVal pInputControl As LongPtr) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare Function WriteConsole Lib "kernel32" Alias "WriteConsoleW" (ByVal hConsoleOutput As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfCharsToWrite As Long, lpNumberOfCharsWritten As Long, ByVal lpReserved As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_CONSOLE_CHUNK         As Long = 8000
Private Const LNG_INPUT_CHUNK           As Long = 4096
Private Const LNG_MAX_RECORDS           As Long = 64
Private Const LNG_RECORD_SIZE           As Long = 5

'--- set by a built program that has no console
Public g_bWindowed                  As Boolean
'--- text for another program, whatever the console uses
Public g_bUtf8Only                  As Boolean

Private m_baInput()                 As Byte
Private m_lInputPos                 As Long
Private m_lInputSize                As Long

'=========================================================================
' Functions
'=========================================================================

Public Sub WriteOutput(sText As String)
    pvWriteText STD_OUTPUT_HANDLE, sText
End Sub

Public Sub WriteErrorOutput(sText As String)
    pvWriteText STD_ERROR_HANDLE, sText
End Sub

'--- an error that ends the program
Public Sub ReportFault(sText As String)
    If g_bWindowed Then
        MsgBox sText, vbCritical
    Else
        WriteErrorOutput sText & vbCrLf
    End If
End Sub

'--- returns False at the end of the input
Public Function ReadInputLine(sText As String) As Boolean
    Dim hInput          As LongPtr
    Dim lMode           As Long

    hInput = GetStdHandle(STD_INPUT_HANDLE)
    If GetConsoleMode(hInput, lMode) <> 0 Then
        ReadInputLine = pvReadConsoleLine(hInput, sText)
    Else
        ReadInputLine = pvReadFileLine(hInput, sText)
    End If
End Function

'--- False if ReadInputLine has to wait. Only for redirected input
Public Function HasInputLine() As Boolean
    Dim lAvailable      As Long

    If m_lInputPos < m_lInputSize Then
        HasInputLine = True
    ElseIf PeekNamedPipe(GetStdHandle(STD_INPUT_HANDLE), 0, 0, 0, lAvailable, 0) = 0 Then
        '--- a file, or the other side is gone
        HasInputLine = True
    Else
        HasInputLine = (lAvailable > 0)
    End If
End Function

'--- a line of the protocol between the IDE and the service has fields without tabs and line breaks
Public Function EscapeField(sText As String) As String
    EscapeField = sText
    If InStr(EscapeField, "\") > 0 Then
        EscapeField = Replace(EscapeField, "\", "\\")
    End If
    If InStr(EscapeField, vbTab) > 0 Then
        EscapeField = Replace(EscapeField, vbTab, "\t")
    End If
    If InStr(EscapeField, vbCr) > 0 Then
        EscapeField = Replace(EscapeField, vbCr, "\r")
    End If
    If InStr(EscapeField, vbLf) > 0 Then
        EscapeField = Replace(EscapeField, vbLf, "\n")
    End If
End Function

Public Function UnescapeField(sText As String) As String
    UnescapeField = sText
    If InStr(sText, "\") > 0 Then
        '--- a character that is not in the text stands for \\ in the meantime
        UnescapeField = Replace(UnescapeField, "\\", vbNullChar)
        UnescapeField = Replace(UnescapeField, "\t", vbTab)
        UnescapeField = Replace(UnescapeField, "\r", vbCr)
        UnescapeField = Replace(UnescapeField, "\n", vbLf)
        UnescapeField = Replace(UnescapeField, vbNullChar, "\")
    End If
End Function

'--- True if a key was pressed since the last call. Always False when the input is redirected
Public Function HasConsoleKey() As Boolean
    Dim hInput          As LongPtr
    Dim aRecords(0 To LNG_MAX_RECORDS * LNG_RECORD_SIZE - 1) As Long
    Dim lRead           As Long
    Dim lIdx            As Long

    hInput = GetStdHandle(STD_INPUT_HANDLE)
    If PeekConsoleInput(hInput, VarPtr(aRecords(0)), LNG_MAX_RECORDS, lRead) = 0 Then
        Exit Function
    End If
    For lIdx = 0 To lRead - 1
        '--- the first two fields of an INPUT_RECORD for a key that goes down
        If (aRecords(lIdx * LNG_RECORD_SIZE) And &HFFFF&) = KEY_EVENT And aRecords(lIdx * LNG_RECORD_SIZE + 1) <> 0 Then
            HasConsoleKey = True
        End If
    Next
    If lRead > 0 Then
        Call FlushConsoleInputBuffer(hInput)
    End If
End Function

Public Function IsInputRedirected() As Boolean
    Dim lMode           As Long

    IsInputRedirected = (GetConsoleMode(GetStdHandle(STD_INPUT_HANDLE), lMode) = 0)
End Function

Private Function pvReadConsoleLine(ByVal hInput As LongPtr, sText As String) As Boolean
    Dim sBuffer         As String
    Dim lRead           As Long

    sText = vbNullString
    Do
        sBuffer = String$(LNG_INPUT_CHUNK, 0)
        If ReadConsole(hInput, StrPtr(sBuffer), Len(sBuffer), lRead, 0) = 0 Or lRead = 0 Then
            Exit Do
        End If
        pvReadConsoleLine = True
        sText = sText & Left$(sBuffer, lRead)
    Loop While Right$(sText, 1) <> vbLf
    '--- Ctrl+Z at the start of a line ends the input
    If Left$(sText, 1) = ChrW$(ucsChrEndOfText) Then
        pvReadConsoleLine = False
    End If
    sText = pvTrimLineBreak(sText)
End Function

Private Function pvReadFileLine(ByVal hInput As LongPtr, sText As String) As Boolean
    Dim baLine()        As Byte
    Dim lSize           As Long
    Dim lCodePage       As Long

    ReDim baLine(0 To LNG_INPUT_CHUNK - 1) As Byte
    Do
        If m_lInputPos = m_lInputSize Then
            If m_lInputSize = 0 Then
                ReDim m_baInput(0 To LNG_INPUT_CHUNK - 1) As Byte
            End If
            m_lInputPos = 0
            If ReadFile(hInput, VarPtr(m_baInput(0)), LNG_INPUT_CHUNK, m_lInputSize, 0) = 0 Then
                m_lInputSize = 0
            End If
            If m_lInputSize = 0 Then
                Exit Do
            End If
        End If
        If lSize > UBound(baLine) Then
            ReDim Preserve baLine(0 To 2 * lSize - 1) As Byte
        End If
        baLine(lSize) = m_baInput(m_lInputPos)
        lSize = lSize + 1
        m_lInputPos = m_lInputPos + 1
    Loop While baLine(lSize - 1) <> ucsChrLineFeed
    lCodePage = GetConsoleCP()
    If lCodePage = 0 Or g_bUtf8Only Then
        lCodePage = CP_UTF8
    End If
    sText = pvTrimLineBreak(DecodeText(lCodePage, baLine, 0, lSize))
    pvReadFileLine = (lSize > 0)
End Function

Private Function pvTrimLineBreak(sText As String) As String
    pvTrimLineBreak = sText
    If Right$(pvTrimLineBreak, 1) = vbLf Then
        pvTrimLineBreak = Left$(pvTrimLineBreak, Len(pvTrimLineBreak) - 1)
    End If
    If Right$(pvTrimLineBreak, 1) = vbCr Then
        pvTrimLineBreak = Left$(pvTrimLineBreak, Len(pvTrimLineBreak) - 1)
    End If
End Function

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
    If lCodePage = 0 Or g_bUtf8Only Then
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
