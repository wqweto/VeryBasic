Attribute VB_Name = "mdLineMap"
'=========================================================================
'
' VeryBasic
'
' Finds where the lines of a text went after an edit, and the procedures in
' them, also when the text has errors
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

'--- a procedure with the same header and another body. File is for the caller
Public Type UcsEditedType
    File                As Long
    OldFirst            As Long
    OldLast             As Long
    NewFirst            As Long
    NewLast             As Long
    HeaderLines         As Long
    IsSame              As Boolean
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_EQUAL_SCORE           As Long = 1000
Private Const LNG_BLANK_SCORE           As Long = 100
Private Const LNG_MAX_CELLS             As Long = 4000000

'=========================================================================
' Functions
'=========================================================================

Public Sub SplitLines(sText As String, aLines() As String)
    Dim aSplit()        As String
    Dim lIdx            As Long

    aSplit = Split(Replace(Replace(sText, vbCrLf, vbLf), vbCr, vbLf), vbLf)
    ReDim aLines(1 To UBound(aSplit) + 2) As String
    For lIdx = 0 To UBound(aSplit)
        aLines(lIdx + 1) = aSplit(lIdx)
    Next
    If UBound(aSplit) >= 0 Then
        ReDim Preserve aLines(1 To UBound(aSplit) + 1) As String
    End If
End Sub

'--- aMap gives the new number of every old line in the range, 0 if it was deleted. When there are several
'--- equally good answers, the lines with a higher weight are kept
Public Sub MapLines(aOld() As String, ByVal lOldFirst As Long, ByVal lOldLast As Long, aNew() As String, ByVal lNewFirst As Long, ByVal lNewLast As Long, aWeights() As Long, aMap() As Long)
    Dim lIdx            As Long

    Do While lOldFirst <= lOldLast And lNewFirst <= lNewLast
        If aOld(lOldFirst) <> aNew(lNewFirst) Then
            Exit Do
        End If
        aMap(lOldFirst) = lNewFirst
        lOldFirst = lOldFirst + 1
        lNewFirst = lNewFirst + 1
    Loop
    Do While lOldFirst <= lOldLast And lNewFirst <= lNewLast
        If aOld(lOldLast) <> aNew(lNewLast) Then
            Exit Do
        End If
        aMap(lOldLast) = lNewLast
        lOldLast = lOldLast - 1
        lNewLast = lNewLast - 1
    Loop
    For lIdx = lOldFirst To lOldLast
        aMap(lIdx) = 0
    Next
    If lOldFirst > lOldLast Or lNewFirst > lNewLast Then
        Exit Sub
    End If
    If CDbl(lOldLast - lOldFirst + 2) * (lNewLast - lNewFirst + 2) > LNG_MAX_CELLS Then
        '--- too much has changed to compare every pair
        For lIdx = lOldFirst To lOldLast
            If lNewFirst + lIdx - lOldFirst <= lNewLast Then
                aMap(lIdx) = lNewFirst + lIdx - lOldFirst
            End If
        Next
    Else
        pvMapSimilar aOld, lOldFirst, lOldLast, aNew, lNewFirst, lNewLast, aWeights, aMap
    End If
End Sub

'--- makes the map negative for a deleted line, with the last line before it that is still there
Public Sub MarkDeletedLines(aMap() As Long)
    Dim lIdx            As Long

    For lIdx = 1 To UBound(aMap)
        If aMap(lIdx) = 0 Then
            aMap(lIdx) = -Abs(aMap(lIdx - 1))
        End If
    Next
End Sub

'--- lLine itself can be the negative number of a deleted line
Public Function GetMappedLine(aMap() As Long, ByVal lLine As Long) As Long
    If lLine >= 0 Then
        GetMappedLine = aMap(lLine)
    Else
        GetMappedLine = -Abs(aMap(-lLine))
    End If
End Function

'--- keeps the order of lines and prefers pairs that are equal or look alike
Private Sub pvMapSimilar(aOld() As String, ByVal lOldFirst As Long, ByVal lOldLast As Long, aNew() As String, ByVal lNewFirst As Long, ByVal lNewLast As Long, aWeights() As Long, aMap() As Long)
    Dim aBest()         As Long
    Dim lOld            As Long
    Dim lNew            As Long
    Dim lScore          As Long

    '--- the best total for the lines from each pair to the end
    ReDim aBest(lOldFirst To lOldLast + 1, lNewFirst To lNewLast + 1) As Long
    For lOld = lOldLast To lOldFirst Step -1
        For lNew = lNewLast To lNewFirst Step -1
            lScore = aBest(lOld + 1, lNew + 1) + pvGetSimilarity(aOld(lOld), aNew(lNew), aWeights(lOld))
            If aBest(lOld + 1, lNew) > lScore Then
                lScore = aBest(lOld + 1, lNew)
            End If
            If aBest(lOld, lNew + 1) > lScore Then
                lScore = aBest(lOld, lNew + 1)
            End If
            aBest(lOld, lNew) = lScore
        Next
    Next
    lOld = lOldFirst
    lNew = lNewFirst
    Do While lOld <= lOldLast And lNew <= lNewLast
        If aBest(lOld, lNew) = aBest(lOld + 1, lNew + 1) + pvGetSimilarity(aOld(lOld), aNew(lNew), aWeights(lOld)) Then
            aMap(lOld) = lNew
            lOld = lOld + 1
            lNew = lNew + 1
        ElseIf aBest(lOld, lNew) = aBest(lOld + 1, lNew) Then
            lOld = lOld + 1
        Else
            lNew = lNew + 1
        End If
    Loop
End Sub

Private Function pvGetSimilarity(sOld As String, sNew As String, ByVal lWeight As Long) As Long
    Dim sLeft           As String
    Dim sRight          As String
    Dim lMin            As Long
    Dim lMax            As Long
    Dim lStart          As Long
    Dim lEnd            As Long

    sLeft = Trim$(sOld)
    sRight = Trim$(sNew)
    If sLeft = sRight Then
        pvGetSimilarity = LNG_EQUAL_SCORE + lWeight
        If LenB(sLeft) = 0 Then
            pvGetSimilarity = LNG_BLANK_SCORE
        End If
        Exit Function
    End If
    lMin = Len(sLeft)
    lMax = Len(sRight)
    If lMin > lMax Then
        lMin = Len(sRight)
        lMax = Len(sLeft)
    End If
    Do While lStart < lMin
        If Mid$(sLeft, lStart + 1, 1) <> Mid$(sRight, lStart + 1, 1) Then
            Exit Do
        End If
        lStart = lStart + 1
    Loop
    Do While lStart + lEnd < lMin
        If Mid$(sLeft, Len(sLeft) - lEnd, 1) <> Mid$(sRight, Len(sRight) - lEnd, 1) Then
            Exit Do
        End If
        lEnd = lEnd + 1
    Loop
    pvGetSimilarity = 1 + (lStart + lEnd) * (LNG_EQUAL_SCORE \ 2) \ lMax
End Function

'--- procedures

'--- adds those that are not the same in both texts, or all of them. False if anything outside of their bodies is different
Public Function AddChanges(ByVal lFile As Long, aOld() As String, aNew() As String, aChanges() As UcsEditedType, lCount As Long, Optional ByVal ListAll As Boolean) As Boolean
    Dim lOld            As Long
    Dim lNew            As Long
    Dim uChange         As UcsEditedType

    lOld = 1
    lNew = 1
    Do While lOld <= UBound(aOld) And lNew <= UBound(aNew)
        If Not pvIsSameLine(aOld(lOld), aNew(lNew)) Then
            Exit Function
        End If
        If LenB(pvGetProcedureWord(aOld(lOld))) <> 0 Then
            uChange.File = lFile
            uChange.OldFirst = lOld
            uChange.OldLast = pvFindEnd(aOld, lOld)
            uChange.NewFirst = lNew
            uChange.NewLast = pvFindEnd(aNew, lNew)
            uChange.HeaderLines = CountHeaderLines(aOld, lOld)
            If uChange.OldLast = 0 Or uChange.NewLast = 0 Then
                Exit Function
            End If
            uChange.IsSame = pvIsSameRange(aOld, uChange.OldFirst, uChange.OldLast, aNew, uChange.NewFirst, uChange.NewLast)
            If Not uChange.IsSame Then
                If Not pvIsSameHeader(aOld, aNew, uChange) Then
                    Exit Function
                End If
            End If
            If Not uChange.IsSame Or ListAll Then
                lCount = lCount + 1
                If lCount > UBound(aChanges) Then
                    ReDim Preserve aChanges(1 To 2 * lCount) As UcsEditedType
                End If
                aChanges(lCount) = uChange
            End If
            lOld = uChange.OldLast
            lNew = uChange.NewLast
        End If
        lOld = lOld + 1
        lNew = lNew + 1
    Loop
    AddChanges = (lOld > UBound(aOld) And lNew > UBound(aNew))
End Function

'--- as MapLines, but after AddChanges it is known where each procedure is
Public Sub MapChanges(aOld() As String, aNew() As String, aChanges() As UcsEditedType, ByVal lCount As Long, aWeights() As Long, aMap() As Long)
    Dim lOld            As Long
    Dim lMoved          As Long
    Dim lIdx            As Long

    ReDim aMap(0 To UBound(aOld)) As Long
    lOld = 1
    For lIdx = 1 To lCount
        For lOld = lOld To aChanges(lIdx).OldFirst - 1
            aMap(lOld) = lOld + lMoved
        Next
        MapLines aOld, aChanges(lIdx).OldFirst, aChanges(lIdx).OldLast, aNew, aChanges(lIdx).NewFirst, aChanges(lIdx).NewLast, aWeights, aMap
        aMap(aChanges(lIdx).OldLast) = aChanges(lIdx).NewLast
        lOld = aChanges(lIdx).OldLast + 1
        lMoved = aChanges(lIdx).NewLast - aChanges(lIdx).OldLast
    Next
    For lOld = lOld To UBound(aOld)
        aMap(lOld) = lOld + lMoved
    Next
End Sub

'--- the case of names does not matter, that of a text does
Private Function pvIsSameLine(sOld As String, sNew As String) As Boolean
    pvIsSameLine = (sOld = sNew)
    If Not pvIsSameLine And Len(sOld) = Len(sNew) Then
        If InStr(sOld, """") = 0 Then
            pvIsSameLine = (StrComp(sOld, sNew, vbTextCompare) = 0)
        End If
    End If
End Function

Private Function pvIsSameRange(aOld() As String, ByVal lOldFirst As Long, ByVal lOldLast As Long, aNew() As String, ByVal lNewFirst As Long, ByVal lNewLast As Long, Optional ByVal IgnoreCase As Boolean) As Boolean
    Dim lIdx            As Long

    If lOldLast - lOldFirst = lNewLast - lNewFirst Then
        For lIdx = 0 To lOldLast - lOldFirst
            If aOld(lOldFirst + lIdx) <> aNew(lNewFirst + lIdx) Then
                If Not IgnoreCase Then
                    Exit Function
                ElseIf Not pvIsSameLine(aOld(lOldFirst + lIdx), aNew(lNewFirst + lIdx)) Then
                    Exit Function
                End If
            End If
        Next
        pvIsSameRange = True
    End If
End Function

'--- also the attributes inside, and no #If that ends outside
Private Function pvIsSameHeader(aOld() As String, aNew() As String, uChange As UcsEditedType) As Boolean
    Dim lDepth          As Long
    Dim sOld            As String
    Dim sNew            As String

    If uChange.HeaderLines <= uChange.NewLast - uChange.NewFirst Then
        If pvIsSameRange(aOld, uChange.OldFirst, uChange.OldFirst + uChange.HeaderLines - 1, aNew, uChange.NewFirst, uChange.NewFirst + uChange.HeaderLines - 1, IgnoreCase:=True) Then
            sOld = pvGetAttributes(aOld, uChange.OldFirst, uChange.OldLast, lDepth)
            If lDepth = 0 Then
                sNew = pvGetAttributes(aNew, uChange.NewFirst, uChange.NewLast, lDepth)
                pvIsSameHeader = (lDepth = 0 And sOld = sNew)
            End If
        End If
    End If
End Function

Private Function pvGetAttributes(aLines() As String, ByVal lFirst As Long, ByVal lLast As Long, lDepth As Long) As String
    Dim lIdx            As Long

    For lIdx = lFirst To lLast
        lDepth = lDepth + pvGetDepth(aLines(lIdx))
        If LCase$(Left$(LTrim$(aLines(lIdx)), 10)) = "attribute " Then
            pvGetAttributes = pvGetAttributes & aLines(lIdx) & vbLf
        End If
    Next
End Function

'--- 1 for #If and -1 for #End If
Private Function pvGetDepth(sLine As String) As Long
    Dim sText           As String

    If InStr(sLine, "#") > 0 Then
        sText = LCase$(Replace(Left$(LTrim$(sLine), 10), " ", vbNullString))
        If Left$(sText, 3) = "#if" Then
            pvGetDepth = 1
        ElseIf Left$(sText, 6) = "#endif" Then
            pvGetDepth = -1
        End If
    End If
End Function

'--- Sub, Function or Property if a procedure starts on this line
Private Function pvGetProcedureWord(sLine As String) As String
    Dim sText           As String
    Dim lPos            As Long

    sText = LTrim$(sLine)
    Do While sText Like "[PpFfSs]*"
        lPos = InStr(sText, " ")
        If lPos = 0 Then
            Exit Do
        End If
        Select Case LCase$(Left$(sText, lPos - 1))
        Case "public", "private", "friend", "static"
            sText = LTrim$(Mid$(sText, lPos + 1))
        Case "sub", "function", "property"
            pvGetProcedureWord = Left$(sText, lPos - 1)
            Exit Do
        Case Else
            Exit Do
        End Select
    Loop
End Function

Private Function pvIsProcedureEnd(sLine As String) As Boolean
    Dim sText           As String

    sText = LTrim$(sLine)
    If sText Like "[Ee][Nn][Dd] *" Then
        sText = LCase$(LTrim$(Mid$(sText, 4)))
        pvIsProcedureEnd = (sText Like "sub*" Or sText Like "function*" Or sText Like "property*")
    End If
End Function

'--- 0 if another one starts before the end
Private Function pvFindEnd(aLines() As String, ByVal lFirst As Long) As Long
    Dim lIdx            As Long

    If InStr(1, aLines(lFirst), "End " & pvGetProcedureWord(aLines(lFirst)), vbTextCompare) > 0 Then
        pvFindEnd = lFirst
        Exit Function
    End If
    For lIdx = lFirst + 1 To UBound(aLines)
        If pvIsProcedureEnd(aLines(lIdx)) Then
            pvFindEnd = lIdx
            Exit For
        ElseIf LenB(pvGetProcedureWord(aLines(lIdx))) <> 0 Then
            Exit For
        End If
    Next
End Function

Public Function CountHeaderLines(aLines() As String, ByVal lFirst As Long) As Long
    CountHeaderLines = 1
    Do While lFirst + CountHeaderLines <= UBound(aLines)
        If Right$(RTrim$(aLines(lFirst + CountHeaderLines - 1)), 2) <> " _" Then
            Exit Do
        End If
        CountHeaderLines = CountHeaderLines + 1
    Loop
End Function

'--- the first line of the procedure around a line, 0 outside of procedures
Public Function FindProcedureLine(aLines() As String, ByVal lLine As Long) As Long
    Dim lIdx            As Long

    For lIdx = IIf(lLine > UBound(aLines), UBound(aLines), lLine) To 1 Step -1
        If LenB(pvGetProcedureWord(aLines(lIdx))) <> 0 Then
            FindProcedureLine = lIdx
            Exit For
        ElseIf lIdx < lLine And pvIsProcedureEnd(aLines(lIdx)) Then
            Exit For
        End If
    Next
End Function

'--- what is after With for the names on a line that start with a dot, and lLine becomes the one of that With. Empty when there
'--- is none, or when it makes a new object
Public Function FindWithExpression(aLines() As String, lLine As Long) As String
    Dim lIdx            As Long
    Dim sText           As String
    Dim lDepth          As Long

    For lIdx = IIf(lLine > UBound(aLines), UBound(aLines), lLine - 1) To 1 Step -1
        sText = Trim$(Replace(aLines(lIdx), vbTab, " "))
        If LenB(pvGetProcedureWord(aLines(lIdx))) <> 0 Or pvIsProcedureEnd(aLines(lIdx)) Then
            Exit For
        ElseIf LCase$(sText) & " " Like "end with[ ':]*" Then
            lDepth = lDepth + 1
        ElseIf LCase$(sText) Like "with *" And lDepth > 0 Then
            lDepth = lDepth - 1
        ElseIf LCase$(sText) Like "with *" Then
            lLine = lIdx
            sText = pvCutComment(Mid$(sText, 6))
            If Not LCase$(sText) Like "new *" Then
                FindWithExpression = sText
            End If
            Exit For
        End If
    Next
End Function

Private Function pvCutComment(sText As String) As String
    Dim lPos            As Long

    pvCutComment = Trim$(sText)
    lPos = InStr(sText, "'")
    Do While lPos > 0
        If UBound(Split(Left$(sText, lPos), """")) Mod 2 = 0 Then
            pvCutComment = Trim$(Left$(sText, lPos - 1))
            Exit Do
        End If
        lPos = InStr(lPos + 1, sText, "'")
    Loop
End Function

'--- the name of the class around a line
Public Function FindClassName(aLines() As String, ByVal lLine As Long) As String
    Dim lIdx            As Long
    Dim sText           As String

    For lIdx = IIf(lLine > UBound(aLines), UBound(aLines), lLine) - 1 To 1 Step -1
        If InStr(1, aLines(lIdx), "class ", vbTextCompare) > 0 Or InStr(1, aLines(lIdx), "end class", vbTextCompare) > 0 Then
            sText = LTrim$(aLines(lIdx))
            Do While LCase$(sText) Like "public *" Or LCase$(sText) Like "private *" Or LCase$(sText) Like "partial *"
                sText = LTrim$(Mid$(sText, InStr(sText, " ") + 1))
            Loop
            If LCase$(sText) Like "class *" Then
                FindClassName = Split(Replace(LTrim$(Mid$(sText, 7)), "'", " ") & " ", " ")(0)
                Exit For
            ElseIf LCase$(sText) Like "end class*" Then
                Exit For
            End If
        End If
    Next
End Function

'--- a procedure alone in its class, with all lines that start with # before it. If it has no end it gets one. Skipped is
'--- what has to be added to a line of the new text
Public Function GetProcedureText(aLines() As String, ByVal lFirst As Long, sClass As String, lSkipped As Long) As String
    Dim aText()         As String
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lDepth          As Long
    Dim lLast           As Long

    ReDim aText(1 To UBound(aLines) + 4) As String
    For lIdx = 1 To lFirst - 1
        If Left$(LTrim$(aLines(lIdx)), 1) = "#" Then
            lCount = lCount + 1
            aText(lCount) = aLines(lIdx)
            lDepth = lDepth + pvGetDepth(aLines(lIdx))
        End If
    Next
    If LenB(sClass) <> 0 Then
        lCount = lCount + 1
        aText(lCount) = "Class " & sClass
    End If
    lSkipped = lFirst - 1 - lCount
    lLast = pvFindEnd(aLines, lFirst)
    lIdx = lFirst
    Do While lIdx <= UBound(aLines) And (lIdx <= lLast Or lLast = 0)
        If lIdx > lFirst And lLast = 0 Then
            If LenB(pvGetProcedureWord(aLines(lIdx))) <> 0 Then
                Exit Do
            End If
        End If
        lCount = lCount + 1
        aText(lCount) = aLines(lIdx)
        lDepth = lDepth + pvGetDepth(aLines(lIdx))
        lIdx = lIdx + 1
    Loop
    If lLast = 0 Then
        lCount = lCount + 1
        aText(lCount) = "End " & pvGetProcedureWord(aLines(lFirst))
    End If
    If LenB(sClass) <> 0 Then
        lCount = lCount + 1
        aText(lCount) = "End Class"
    End If
    ReDim Preserve aText(1 To lCount) As String
    GetProcedureText = Join(aText, vbCrLf) & vbCrLf
    For lIdx = 1 To lDepth
        GetProcedureText = GetProcedureText & "#End If" & vbCrLf
    Next
End Function

'--- the code outside of procedures around a line as a procedure with this name, because the line can need the statements
'--- before it, such as With. It ends where a declaration starts
Public Function GetModuleText(aLines() As String, ByVal lLine As Long, sName As String, lSkipped As Long) As String
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim aText()         As String
    Dim lIdx            As Long

    lFirst = lLine
    Do While lFirst > 1
        If IsDeclaration(aLines(lFirst - 1)) Then
            Exit Do
        End If
        lFirst = lFirst - 1
    Loop
    lLast = lLine
    Do While lLast < UBound(aLines)
        If IsDeclaration(aLines(lLast + 1)) Then
            Exit Do
        End If
        lLast = lLast + 1
    Loop
    ReDim aText(lFirst To lLast) As String
    For lIdx = lFirst To lLast
        aText(lIdx) = aLines(lIdx)
    Next
    lSkipped = lFirst - 2
    GetModuleText = "Private Sub " & sName & "()" & vbCrLf & Join(aText, vbCrLf) & vbCrLf & "End Sub"
End Function

'--- also the end of one, and what is only for the compiler
Public Function IsDeclaration(sLine As String) As Boolean
    Dim sText           As String
    Dim sWord           As String

    sText = LCase$(LTrim$(sLine))
    sWord = Split(sText & " ", " ")(0)
    If Left$(sText, 1) = "#" Then
        IsDeclaration = True
    ElseIf sWord = "end" Then
        IsDeclaration = (InStr(" sub function property class type enum ", " " & Split(LTrim$(Mid$(sText, 4)) & " ", " ")(0) & " ") > 0)
    ElseIf LenB(sWord) <> 0 Then
        IsDeclaration = (InStr(" import attribute option public private friend partial global declare sub function property class type enum event implements ", " " & sWord & " ") > 0)
    End If
End Function

'--- the first and the last line of the statement on this line, which can have _ at the end of its lines
Public Sub FindStatementLines(aLines() As String, ByVal lLine As Long, lFirst As Long, lLast As Long)
    lFirst = lLine
    Do While lFirst > 1
        If Not pvIsContinuedLine(aLines(lFirst - 1)) Then
            Exit Do
        End If
        lFirst = lFirst - 1
    Loop
    lLast = lLine
    Do While lLast < UBound(aLines)
        If Not pvIsContinuedLine(aLines(lLast)) Then
            Exit Do
        End If
        lLast = lLast + 1
    Loop
End Sub

Private Function pvIsContinuedLine(sLine As String) As Boolean
    pvIsContinuedLine = (Right$(RTrim$(sLine), 2) = " _")
End Function

'--- Type or Enum if the line is one of its members, Sub inside of a procedure
Public Function GetBlockWord(aLines() As String, ByVal lLine As Long) As String
    Dim lIdx            As Long
    Dim sText           As String

    For lIdx = lLine - 1 To 1 Step -1
        sText = LCase$(LTrim$(aLines(lIdx)))
        Do While sText Like "public *" Or sText Like "private *"
            sText = LTrim$(Mid$(sText, InStr(sText, " ") + 1))
        Loop
        If sText Like "type *" Then
            GetBlockWord = "Type"
        ElseIf sText Like "enum *" Then
            GetBlockWord = "Enum"
        ElseIf pvIsProcedureEnd(aLines(lIdx)) Or sText Like "end type*" Or sText Like "end enum*" Or sText Like "class *" Or sText Like "end class*" Then
            Exit For
        ElseIf LenB(pvGetProcedureWord(aLines(lIdx))) <> 0 Then
            GetBlockWord = "Sub"
        End If
        If LenB(GetBlockWord) <> 0 Then
            Exit For
        End If
    Next
End Function

'--- True if the statement can declare a name, also a label
Public Function HasDeclaration(aLines() As String, ByVal lLine As Long) As Boolean
    Dim sText           As String

    sText = LCase$(LTrim$(aLines(lLine)))
    If IsDeclaration(sText) Or InStr(sText, ":") > 0 Then
        HasDeclaration = True
    ElseIf InStr(" dim const static #const ", " " & Split(sText & " ", " ")(0) & " ") > 0 Then
        HasDeclaration = True
    Else
        Select Case GetBlockWord(aLines, lLine)
        Case "Type", "Enum"
            HasDeclaration = True
        End Select
    End If
End Function
