Attribute VB_Name = "mdAlign"
'--- the order of controls with Align, which of their properties can be set, labels that fit their text, and the size of the form
Option Explicit

Private Sub ShowPlaces(ByVal sText As String)
    Dim oControl        As Object

    Log sText & " form " & fAlign.Width & "x" & fAlign.Height & " " & fAlign.ScaleWidth & "x" & fAlign.ScaleHeight
    For Each oControl In fAlign.Controls
        If TypeOf oControl Is PictureBox Then
            Log "  " & oControl.Name & " " & oControl.Align & " " & oControl.Left & "," & oControl.Top & "," & oControl.Width & "," & oControl.Height
        End If
    Next
End Sub

Private Sub SetPlace(ByVal sName As String, ByVal sProperty As String, ByVal sngValue As Single)
    Dim sText           As String

    On Error Resume Next
    sText = sName & "." & sProperty & "=" & sngValue
    CallByName fAlign.Controls(sName), sProperty, VbLet, sngValue
    If Err.Number <> 0 Then
        sText = sText & " error " & Err.Number & " " & Err.Description
        Err.Clear
    End If
    Log sText & " -> " & CallByName(fAlign.Controls(sName), sProperty, VbGet)
End Sub

Private Sub ShowLabel(oLabel As Label)
    Dim vText           As Variant

    For Each vText In Array("a", "Hello world", "two" & vbCrLf & "lines", vbNullString, "W")
        oLabel.Caption = vText
        Log oLabel.Name & " " & Len(vText) & " " & oLabel.Left & "," & oLabel.Top & "," & oLabel.Width & "," & oLabel.Height
    Next
End Sub

Sub Main()
    Dim vName           As Variant
    Dim vProperty       As Variant

    On Error GoTo EH
    fAlign.Show
    ShowPlaces "show"
    For Each vName In Array("pic0", "pic3", "pic5", "pic7")
        For Each vProperty In Array("Left", "Top", "Width", "Height")
            SetPlace vName, vProperty, 500.4
            SetPlace vName, vProperty, 1.5
        Next
        fAlign.Controls(vName).Move 10, 20, 600, 610
    Next
    ShowPlaces "moved"
    '--- two at the bottom: the lower edge tells which one is nearer
    For Each vName In Array("pic3", "pic4")
        For Each vProperty In Array(20, 450, 1000)
            fAlign.Controls(vName).Top = 1.5
            fAlign.Controls(vName).Height = 20
            fAlign.Controls(vName).Height = vProperty
            Log vName & " height " & vProperty & ": " & fAlign.pic3.Top & "," & fAlign.pic3.Height & " " & fAlign.pic4.Top & "," & fAlign.pic4.Height
        Next
    Next
    fAlign.Width = 7777
    fAlign.Height = 6666
    ShowPlaces "sized"
    fAlign.pic0.Align = vbAlignNone
    ShowPlaces "none"
    ShowLabel fAlign.labLeft
    ShowLabel fAlign.labCenter
    ShowLabel fAlign.labRight
    Unload fAlign
    Exit Sub
EH:
    Log "error " & Err.Number & " " & Err.Description
End Sub
