VERSION 5.00
Begin VB.Form fContainer 
   Caption         =   "Container"
   ClientHeight    =   2000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2000
   ScaleWidth      =   4000
   Begin VB.OLE oleOne 
      AutoActivate    =   0  'Manual
      Height          =   900
      Left            =   120
      SizeMode        =   1  'Stretch
      TabIndex        =   0
      Top             =   120
      Width           =   1500
   End
End
Attribute VB_Name = "fContainer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim sFile As String

    On Error Resume Next
    Log "type " & oleOne.OLEType & ", size " & oleOne.SizeMode & ", width " & oleOne.Width
    Log "running " & oleOne.AppIsRunning
    Log "error " & Err.Number
    Err.Clear
    Log "verbs " & oleOne.ObjectVerbsCount
    Log "error " & Err.Number
    Err.Clear
    oleOne.FetchVerbs
    Log "fetch " & Err.Number
    Err.Clear
    oleOne.Update
    Log "update " & Err.Number & " " & Err.Description
    Err.Clear
    oleOne.DoVerb
    Log "verb " & Err.Number
    Err.Clear
    oleOne.Class = "None.Such"
    oleOne.CreateEmbed ""
    Log "class " & Err.Number
    Err.Clear
    oleOne.Action = 99
    Log "action " & Err.Number
    Err.Clear
    sFile = App.Path & "\container.txt"
    Open sFile For Output As #1
    Print #1, "text"
    Close #1
    oleOne.CreateEmbed sFile, "Package"
    Log "embed " & Err.Number & ", " & oleOne.OLEType & ", " & oleOne.Class & ", " & (oleOne.SourceDoc = sFile)
    Err.Clear
    Open App.Path & "\container.bin" For Binary As #1
    oleOne.SaveToFile 1
    Log "save " & Err.Number & ", " & (LOF(1) > 500)
    Close #1
    Err.Clear
    oleOne.Delete
    Log "delete " & Err.Number & ", " & oleOne.OLEType
    Err.Clear
    Open App.Path & "\container.bin" For Binary As #1
    oleOne.ReadFromFile 1
    Close #1
    Log "read " & Err.Number & ", " & oleOne.OLEType & ", " & oleOne.Class
    Kill App.Path & "\container.txt"
    Kill App.Path & "\container.bin"
    Unload Me
End Sub
