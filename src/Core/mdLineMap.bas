Attribute VB_Name = "mdLineMap"
'=========================================================================
'
' VeryBasic
'
' Finds where the lines of a text went after an edit
'
'=========================================================================
Option Explicit
DefObj A-Z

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
