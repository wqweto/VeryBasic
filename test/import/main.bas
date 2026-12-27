Attribute VB_Name = "mdStart"
DefInt I-K
DefStr S

Global g_lCount As Long

Private Sub Main()
    Dim oItem As New cItem, vValue, i, sText 'three without a type
    Dim oNames As Scripting.Dictionary

    oItem.Name = "Nails"
    oItem = 12
    g_lCount = 5
    For i = 1 To 3
        vValue = Twice(i)
        sText = sText & vValue & " "
    Next i
    Console.WriteLine RTrim$(sText) & ", " & TypeName(i)
    Console.WriteLine oItem.Name & " " & oItem & " " & g_lCount
    Console.WriteLine WindowsLength("abc") & " " & App.Title & " " & App.Major & "." & App.Minor & "." & App.Revision
    Console.WriteLine LoadResString(1)
    Set oNames = New Scripting.Dictionary
    oNames.Add "a", Import(1)
    Console.WriteLine oNames.Count & " " & oItem.Class
#If DEMO Then
    Console.WriteLine "demo " & LEVEL_TEXT
#End If
End Sub
