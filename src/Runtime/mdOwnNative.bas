Attribute VB_Name = "mdOwnNative"
'=========================================================================
'
' VeryBasic
'
' Functions of DLL files and UDTs with ANSI texts, as mdNative of the
' compiler does it for the VM. Only programs without a VM have this file
'
'=========================================================================
Option Explicit
DefObj A-Z

#If DIRECT Then

'=========================================================================
' API
'=========================================================================

Private Declare Function GetIdentity Lib "own" Alias "vb_identity" () As LongPtr
Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryW" (ByVal lpLibFileName As LongPtr) As LongPtr
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpProcName As LongPtr) As LongPtr
Private Declare Function GetModuleFileName Lib "kernel32" Alias "GetModuleFileNameW" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_MAX_PATH              As Long = 32768

Private m_lpNull                    As LongPtr

'=========================================================================
' Functions
'=========================================================================

'--- the address of a function of a DLL. The file beside the program comes first
Public Sub OwnFindFunction(sLibrary As String, sName As String, ByVal bAnsi As Boolean, lpAddress As LongPtr)
    Dim sFolder         As String
    Dim hModule         As LongPtr
    Dim sText           As String

#If Win64 Then
    If sName = "VarPtr" And LCase$(sLibrary) Like "msvbvm60*" Then
        '--- the usual way to get the address of an array variable, there is no such DLL for x64
        lpAddress = GetIdentity()
        Exit Sub
    End If
#End If
    If InStr(sLibrary, "\") = 0 Then
        sFolder = String$(LNG_MAX_PATH, 0)
        sFolder = Left$(sFolder, GetModuleFileName(GetInstanceHandle(), StrPtr(sFolder), Len(sFolder)))
        sFolder = Left$(sFolder, InStrRev(sFolder, "\")) & sLibrary
        hModule = LoadLibrary(StrPtr(sFolder))
    End If
    If hModule = 0 Then
        hModule = LoadLibrary(StrPtr(sLibrary))
    End If
    If hModule = 0 Then
        On Error GoTo 0
        Err.Raise ucsErrFileNotFound, , OwnError(ucsErrFileNotFound) & ": " & sLibrary
    End If
    If Left$(sName, 1) = "#" Then
        lpAddress = GetProcAddress(hModule, CLng(Mid$(sName, 2)))
    Else
        lpAddress = pvGetFunction(hModule, sName)
    End If
    If lpAddress = 0 Then
        sText = Replace(Replace(OwnError(ucsErrNoEntryPoint), "%1", sName), "%2", sLibrary)
        On Error GoTo 0
        Err.Raise ucsErrNoEntryPoint, , sText & pvFindSimilar(hModule, sName, bAnsi)
    End If
End Sub

Private Function pvGetFunction(ByVal hModule As LongPtr, sName As String) As LongPtr
    Dim baName()        As Byte

    baName = StrConv(sName & vbNullChar, vbFromUnicode)
    pvGetFunction = GetProcAddress(hModule, VarPtr(baName(0)))
End Function

Private Function pvFindSimilar(ByVal hModule As LongPtr, sFunction As String, ByVal bAnsi As Boolean) As String
    Const LNG_MAX_ARGUMENT_BYTES As Long = 64
    Dim sName           As String
    Dim lSize           As Long

    sName = sFunction & IIf(bAnsi, "A", "W")
    If pvGetFunction(hModule, sName) = 0 Then
        sName = "_" & sFunction
        For lSize = 0 To LNG_MAX_ARGUMENT_BYTES Step 4
            If pvGetFunction(hModule, sName) <> 0 Then
                Exit For
            End If
            sName = "_" & sFunction & "@" & lSize
        Next
        If lSize > LNG_MAX_ARGUMENT_BYTES Then
            Exit Function
        End If
    End If
    pvFindSimilar = ", but there is " & sName
End Function

'--- UDTs with texts. The numbers of the types are those of the program

Public Sub OwnRecordToAnsi(ByVal lpRecord As LongPtr, ByVal eType As Long, sBytes As String)
    PrepareTypes
    sBytes = String$(GetAnsiSize(eType) \ 2 + 1, 0)
    CopyAnsiRecord eType, lpRecord, StrPtr(sBytes), True
End Sub

Public Sub OwnAnsiToRecord(sBytes As String, ByVal eType As Long, ByVal lpRecord As LongPtr)
    PrepareTypes
    CopyAnsiRecord eType, StrPtr(sBytes), lpRecord, False
End Sub

Private Function GetAnsiSize(ByVal eType As Long) As Long
    Dim lIdx            As Long

    For lIdx = 1 To g_aTypes(eType).FieldCount
        GetAnsiSize = pvAlign(GetAnsiSize, pvGetAnsiAlign(g_aTypes(eType).Fields(lIdx).DataType)) + pvGetAnsiFieldSize(g_aTypes(eType).Fields(lIdx).DataType)
    Next
    GetAnsiSize = pvAlign(GetAnsiSize, pvGetAnsiAlign(eType))
End Function

Private Sub CopyAnsiRecord(ByVal eType As Long, ByVal lpFrom As LongPtr, ByVal lpTo As LongPtr, ByVal bToAnsi As Boolean)
    Dim lIdx            As Long
    Dim lOffset         As Long
    Dim eField          As Long

    For lIdx = 1 To g_aTypes(eType).FieldCount
        eField = g_aTypes(eType).Fields(lIdx).DataType
        lOffset = pvAlign(lOffset, pvGetAnsiAlign(eField))
        If bToAnsi Then
            pvCopyAnsiField eField, lpFrom + g_aTypes(eType).Fields(lIdx).Offset, lpTo + lOffset, bToAnsi
        Else
            pvCopyAnsiField eField, lpFrom + lOffset, lpTo + g_aTypes(eType).Fields(lIdx).Offset, bToAnsi
        End If
        lOffset = lOffset + pvGetAnsiFieldSize(eField)
    Next
End Sub

Private Sub pvCopyAnsiField(ByVal eType As Long, ByVal lpFrom As LongPtr, ByVal lpTo As LongPtr, ByVal bToAnsi As Boolean)
    Dim eElement        As Long
    Dim lIdx            As Long
    Dim sText           As String
    Dim lpText          As LongPtr
    Dim baText()        As Byte

    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndRecord
        CopyAnsiRecord eType, lpFrom, lpTo, bToAnsi
    Case ucsKndFixedString
        If bToAnsi Then
            baText = StrConv(GetFixedString(eType, lpFrom), vbFromUnicode)
            '--- a character can need two bytes, the ones that do not fit are lost
            Call CopyMemory(lpTo, VarPtr(baText(0)), g_aTypes(eType).Length)
        Else
            ReDim baText(0 To g_aTypes(eType).Length - 1) As Byte
            Call CopyMemory(VarPtr(baText(0)), lpFrom, g_aTypes(eType).Length)
            SetFixedString eType, lpTo, StrConv(baText, vbUnicode)
        End If
    Case ucsKndArray
        If g_aTypes(eType).DimCount = 0 Then
            Call CopyMemory(lpTo, lpFrom, LenB(lpText))
            Exit Sub
        End If
        eElement = g_aTypes(eType).ElementType
        For lIdx = 0 To CountElements(g_aTypes, eType) - 1
            If bToAnsi Then
                pvCopyAnsiField eElement, lpFrom + lIdx * GetTypeSize(g_aTypes, eElement), lpTo + lIdx * pvGetAnsiFieldSize(eElement), bToAnsi
            Else
                pvCopyAnsiField eElement, lpFrom + lIdx * pvGetAnsiFieldSize(eElement), lpTo + lIdx * GetTypeSize(g_aTypes, eElement), bToAnsi
            End If
        Next
    Case Else
        If eType <> ucsTypStr Then
            Call CopyMemory(lpTo, lpFrom, GetTypeSize(g_aTypes, eType))
            Exit Sub
        End If
        Call CopyMemory(VarPtr(lpText), lpFrom, LenB(lpText))
        If bToAnsi Then
            If lpText <> 0 Then
                sText = StrConv(g_uMem.Strings(lpFrom \ 4), vbFromUnicode)
            End If
        Else
            '--- takes the copy back
            Call CopyMemory(VarPtr(sText), VarPtr(lpText), LenB(lpText))
            If lpText <> 0 Then
                sText = StrConv(sText, vbUnicode)
            End If
            g_uMem.Strings(lpTo \ 4) = vbNullString
        End If
        lpText = StrPtr(sText)
        Call CopyMemory(lpTo, VarPtr(lpText), LenB(lpText))
        lpText = 0
        Call CopyMemory(VarPtr(sText), VarPtr(lpText), LenB(lpText))
    End Select
End Sub

Private Function pvGetAnsiFieldSize(ByVal eType As Long) As Long
    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndFixedString
        pvGetAnsiFieldSize = g_aTypes(eType).Length
    Case ucsKndRecord
        pvGetAnsiFieldSize = GetAnsiSize(eType)
    Case ucsKndArray
        pvGetAnsiFieldSize = LenB(m_lpNull)
        If g_aTypes(eType).DimCount > 0 Then
            pvGetAnsiFieldSize = CountElements(g_aTypes, eType) * pvGetAnsiFieldSize(g_aTypes(eType).ElementType)
        End If
    Case Else
        pvGetAnsiFieldSize = GetTypeSize(g_aTypes, eType)
    End Select
End Function

Private Function pvGetAnsiAlign(ByVal eType As Long) As Long
    Dim lIdx            As Long
    Dim lAlign          As Long

    pvGetAnsiAlign = 1
    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndFixedString
        '--- characters are not aligned
    Case ucsKndRecord
        For lIdx = 1 To g_aTypes(eType).FieldCount
            lAlign = pvGetAnsiAlign(g_aTypes(eType).Fields(lIdx).DataType)
            If lAlign > pvGetAnsiAlign Then
                pvGetAnsiAlign = lAlign
            End If
        Next
    Case ucsKndArray
        pvGetAnsiAlign = LenB(m_lpNull)
        If g_aTypes(eType).DimCount > 0 Then
            pvGetAnsiAlign = pvGetAnsiAlign(g_aTypes(eType).ElementType)
        End If
    Case Else
        pvGetAnsiAlign = GetTypeSize(g_aTypes, eType)
        If pvGetAnsiAlign > LenB(m_lpNull) Then
            pvGetAnsiAlign = LenB(m_lpNull)
        End If
    End Select
End Function

Private Function pvAlign(ByVal lOffset As Long, ByVal lAlign As Long) As Long
    pvAlign = ((lOffset + lAlign - 1) \ lAlign) * lAlign
End Function
#End If
