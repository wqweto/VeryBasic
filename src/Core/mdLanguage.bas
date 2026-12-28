Attribute VB_Name = "mdLanguage"
'=========================================================================
'
' VeryBasic
'
' What an editor wants to know about a source text
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

'--- Level is 1 for the members of a class
Public Type UcsOutlineItem
    Level               As Long
    Kind                As String
    Name                As String
    Line                As Long
    EndLine             As Long
End Type

'=========================================================================
' Functions
'=========================================================================

'--- classes, procedures, types and enums in the order of the text
Public Sub ListOutline(sText As String, aItems() As UcsOutlineItem, lCount As Long)
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics

    ParseSource sText, uTree, uDiags
    lCount = 0
    ReDim aItems(1 To 64) As UcsOutlineItem
    pvAddOutline uTree, uTree.Root, 0, aItems, lCount
End Sub

Private Sub pvAddOutline(uTree As UcsSyntaxTree, ByVal lParent As Long, ByVal lLevel As Long, aItems() As UcsOutlineItem, lCount As Long)
    Dim lNode           As Long
    Dim sKind           As String

    lNode = uTree.Nodes(lParent).FirstChild
    Do While lNode <> 0
        sKind = vbNullString
        '--- statements outside of procedures are in one without a name
        If uTree.Nodes(lNode).NameId <> 0 Then
            sKind = pvGetOutlineKind(uTree, lNode)
        End If
        If LenB(sKind) <> 0 Then
            lCount = lCount + 1
            If lCount > UBound(aItems) Then
                ReDim Preserve aItems(1 To 2 * lCount) As UcsOutlineItem
            End If
            aItems(lCount).Level = lLevel
            aItems(lCount).Kind = sKind
            aItems(lCount).Name = GetNameText(uTree.Nodes(lNode).NameId)
            aItems(lCount).Line = uTree.Tokens(uTree.Nodes(lNode).Token).Line
            aItems(lCount).EndLine = uTree.Tokens(uTree.Nodes(lNode).EndToken).Line
            If uTree.Nodes(lNode).Kind = ucsNodClass Then
                pvAddOutline uTree, lNode, lLevel + 1, aItems, lCount
            End If
        End If
        lNode = uTree.Nodes(lNode).NextNode
    Loop
End Sub

Private Function pvGetOutlineKind(uTree As UcsSyntaxTree, ByVal lNode As Long) As String
    With uTree.Nodes(lNode)
        Select Case .Kind
        Case ucsNodClass
            pvGetOutlineKind = "class"
        Case ucsNodType
            pvGetOutlineKind = "type"
        Case ucsNodEnum
            pvGetOutlineKind = "enum"
        Case ucsNodProcedure
            If (.Flags And ucsFlgGet) <> 0 Then
                pvGetOutlineKind = "get"
            ElseIf (.Flags And ucsFlgLet) <> 0 Then
                pvGetOutlineKind = "let"
            ElseIf (.Flags And ucsFlgSet) <> 0 Then
                pvGetOutlineKind = "set"
            Else
                pvGetOutlineKind = "procedure"
            End If
        End Select
    End With
End Function
