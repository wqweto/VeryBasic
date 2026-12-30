Attribute VB_Name = "mdThunkImport"
'=========================================================================
'
' VeryBasic Command Line
'
' Projects with the Modern Subclassing Thunk (MST), whose functions make
' machine code at run time. They get the bodies that call std\ModernSubclassing.veb
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_LIBRARY               As String = "ModernSubclassing"
Private Const STR_ADDRESS               As String = "InitAddressOfMethod"
Private Const STR_FUNCTIONS             As String = " initaddressofmethod initsubclassingthunk inithookingthunk initfireoncetimerthunk initcleanupthunk "
Private Const STR_VALUES                As String = " callnexthookproc thunkprivatedata "

'=========================================================================
' Functions
'=========================================================================

'--- True if there are callbacks to methods. In VB6 a call gives the address, x.TimerProc or x.WndProc(0, 0, 0, 0, 0) with an x that
'--- comes from InitAddressOfMethod
Public Function ReplaceThunks(sText As String, sHeader As String) As Boolean
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim sNames          As String
    Dim bDefined        As Boolean
    Dim lIdx            As Long
    Dim lEnd            As Long
    Dim lPos            As Long
    Dim cParts          As Collection

    If InStr(1, sText, STR_ADDRESS, vbTextCompare) = 0 Then
        Exit Function
    End If
    ScanSource sText, uTree, uDiags
    sNames = pvFindNames(uTree, sText, bDefined)
    Set cParts = New Collection
    lPos = 1
    lIdx = 1
    Do While lIdx < uTree.TokenCount
        lEnd = 0
        If bDefined And uTree.Tokens(lIdx).Kind = ucsTokName Then
            lEnd = pvFindBody(uTree, sText, lIdx)
        End If
        If lEnd <> 0 Then
            lIdx = pvFindEndOfLine(uTree, lIdx)
            cParts.Add Mid$(sText, lPos, uTree.Tokens(lIdx).Position + uTree.Tokens(lIdx).Size - lPos)
            cParts.Add pvGetBody(uTree, sText, lEnd)
            lPos = uTree.Tokens(lEnd).Position
            lIdx = lEnd
        ElseIf pvIsCallback(uTree, sText, lIdx, sNames) Then
            ReplaceThunks = True
            cParts.Add Mid$(sText, lPos, uTree.Tokens(lIdx).Position - lPos)
            cParts.Add "AddressOf "
            lPos = uTree.Tokens(lIdx).Position
            lIdx = lIdx + 2
            If uTree.Tokens(lIdx + 1).Kind = ucsTokOpenParen Then
                cParts.Add Mid$(sText, lPos, uTree.Tokens(lIdx + 1).Position - lPos)
                lIdx = pvFindCloseParen(uTree, lIdx + 1)
                lPos = uTree.Tokens(lIdx).Position + uTree.Tokens(lIdx).Size
            End If
        End If
        lIdx = lIdx + 1
    Loop
    cParts.Add Mid$(sText, lPos)
    sText = ConcatCollection(cParts, vbNullString)
    If bDefined Then
        sHeader = sHeader & "Import ""std\" & STR_LIBRARY & ".veb""" & vbCrLf
    End If
End Function

'--- the variables and properties that are set with Set x = InitAddressOfMethod(Me, 5)
Private Function pvFindNames(uTree As UcsSyntaxTree, sText As String, bDefined As Boolean) As String
    Dim lIdx            As Long

    pvFindNames = " "
    For lIdx = 4 To uTree.TokenCount
        If StrComp(pvGetToken(uTree, sText, lIdx), STR_ADDRESS, vbTextCompare) = 0 Then
            If uTree.Tokens(lIdx - 1).Kind = ucsTokEqual And pvGetToken(uTree, sText, lIdx - 3) = "set" Then
                pvFindNames = pvFindNames & pvGetToken(uTree, sText, lIdx - 2) & " "
            ElseIf pvGetToken(uTree, sText, lIdx - 1) = "function" Then
                bDefined = True
            End If
        End If
    Next
End Function

'--- the End of the function whose name is the token, 0 if it is another one
Private Function pvFindBody(uTree As UcsSyntaxTree, sText As String, ByVal lToken As Long) As Long
    Dim lIdx            As Long
    Dim sWord           As String

    If InStr(STR_FUNCTIONS & STR_VALUES, " " & pvGetToken(uTree, sText, lToken) & " ") = 0 Or lToken < 3 Then
        Exit Function
    End If
    sWord = pvGetToken(uTree, sText, lToken - 1)
    If sWord = "get" Or sWord = "let" Then
        sWord = pvGetToken(uTree, sText, lToken - 2)
    End If
    If sWord <> "function" And sWord <> "property" Then
        Exit Function
    End If
    For lIdx = lToken To uTree.TokenCount - 1
        If pvGetToken(uTree, sText, lIdx) = "end" Then
            If pvGetToken(uTree, sText, lIdx + 1) = sWord Then
                pvFindBody = lIdx
                Exit Function
            End If
        End If
    Next
End Function

'--- calls the function of the library with the same parameters, the last one of a Property Let is the value
Private Function pvGetBody(uTree As UcsSyntaxTree, sText As String, ByVal lEnd As Long) As String
    Dim lToken          As Long
    Dim lIdx            As Long
    Dim sName           As String
    Dim sParams         As String
    Dim lPos            As Long

    lToken = lEnd
    Do While lToken > 1
        lToken = lToken - 1
        If uTree.Tokens(lToken).Kind = ucsTokName Then
            If pvFindBody(uTree, sText, lToken) = lEnd Then
                Exit Do
            End If
        End If
    Loop
    sName = Mid$(sText, uTree.Tokens(lToken).Position, uTree.Tokens(lToken).Size)
    For lIdx = lToken + 2 To pvFindCloseParen(uTree, lToken + 1)
        If pvGetToken(uTree, sText, lIdx) = "as" Then
            sParams = sParams & ", " & Mid$(sText, uTree.Tokens(lIdx - 1).Position, uTree.Tokens(lIdx - 1).Size)
        End If
    Next
    sParams = Mid$(sParams, 3)
    If pvGetToken(uTree, sText, lToken - 1) = "let" Then
        lPos = InStrRev(sParams, ", ")
        pvGetBody = "    " & STR_LIBRARY & "." & sName & "(" & Left$(sParams, lPos - 1) & ") = " & Mid$(sParams, lPos + 2) & vbCrLf
    Else
        pvGetBody = "    " & IIf(InStr(STR_FUNCTIONS, " " & LCase$(sName) & " ") <> 0, "Set ", vbNullString) & sName & " = " & STR_LIBRARY & "." & sName & "(" & sParams & ")" & vbCrLf
    End If
End Function

Private Function pvIsCallback(uTree As UcsSyntaxTree, sText As String, ByVal lToken As Long, sNames As String) As Boolean
    If uTree.Tokens(lToken).Kind = ucsTokName And uTree.Tokens(lToken + 1).Kind = ucsTokDot And lToken > 1 Then
        If uTree.Tokens(lToken - 1).Kind <> ucsTokDot Then
            pvIsCallback = (InStr(sNames, " " & pvGetToken(uTree, sText, lToken) & " ") <> 0)
        End If
    End If
End Function

Private Function pvFindEndOfLine(uTree As UcsSyntaxTree, ByVal lToken As Long) As Long
    pvFindEndOfLine = lToken
    Do While uTree.Tokens(pvFindEndOfLine).Kind <> ucsTokEndOfLine And pvFindEndOfLine < uTree.TokenCount
        pvFindEndOfLine = pvFindEndOfLine + 1
    Loop
End Function

Private Function pvFindCloseParen(uTree As UcsSyntaxTree, ByVal lToken As Long) As Long
    Dim lDepth          As Long

    For pvFindCloseParen = lToken To uTree.TokenCount - 1
        If uTree.Tokens(pvFindCloseParen).Kind = ucsTokOpenParen Then
            lDepth = lDepth + 1
        ElseIf uTree.Tokens(pvFindCloseParen).Kind = ucsTokCloseParen Then
            lDepth = lDepth - 1
            If lDepth = 0 Then
                Exit For
            End If
        End If
    Next
End Function

Private Function pvGetToken(uTree As UcsSyntaxTree, sText As String, ByVal lToken As Long) As String
    pvGetToken = LCase$(Mid$(sText, uTree.Tokens(lToken).Position, uTree.Tokens(lToken).Size))
End Function