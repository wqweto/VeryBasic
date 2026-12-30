VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Begin VB.Form fTools 
   Caption         =   "Tools"
   ClientHeight    =   4500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6000
   LinkTopic       =   "Form1"
   ScaleHeight     =   300
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   400
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox picTop 
      Align           =   1  'Align Top
      Height          =   300
      Left            =   0
      ScaleHeight     =   240
      ScaleWidth      =   5940
      TabIndex        =   5
      Top             =   0
      Width           =   6000
   End
   Begin VB.Image imgIcon 
      Height          =   480
      Left            =   4680
      Top             =   2760
      Width           =   480
   End
   Begin VB.Timer tmrRun 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   5400
      Top             =   3480
   End
   Begin ComctlLib.ProgressBar pbrWork 
      Height          =   255
      Left            =   3120
      TabIndex        =   4
      Top             =   1200
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   450
      _Version        =   327682
      Appearance      =   1
      Max             =   200
   End
   Begin ComctlLib.TreeView tvItems 
      Height          =   2055
      Left            =   120
      TabIndex        =   3
      Top             =   1920
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   3625
      _Version        =   327682
      HideSelection   =   0   'False
      Indentation     =   423
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      ImageList       =   "ilItems"
      Appearance      =   1
   End
   Begin ComctlLib.TabStrip tbPages 
      Height          =   1335
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   2355
      TabWidthStyle   =   2
      TabFixedWidth   =   1323
      _Version        =   327682
      BeginProperty Tabs {0713E432-850A-101B-AFC0-4210102A8DA7} 
         NumTabs         =   3
         BeginProperty Tab1 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "One"
            Object.Tag             =   ""
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "Two"
            Key             =   "two"
            Object.Tag             =   "second"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "Three"
            Object.Tag             =   ""
            ImageVarType    =   2
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin ComctlLib.Slider sldLevel 
      Height          =   495
      Left            =   3120
      TabIndex        =   1
      Top             =   480
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   873
      _Version        =   327682
      BorderStyle     =   1
      LargeChange     =   20
      SmallChange     =   2
      Max             =   100
      TickStyle       =   2
      TickFrequency   =   10
   End
   Begin ComctlLib.StatusBar sbInfo 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   0
      Top             =   4200
      Width           =   6000
      _ExtentX        =   10583
      _ExtentY        =   529
      SimpleText      =   "simple"
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   3
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            AutoSize        =   1
            Object.Width           =   4683
            Text            =   "Ready"
            TextSave        =   "Ready"
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   1
            Object.Width           =   2646
            MinWidth        =   2646
            Text            =   "middle"
            TextSave        =   "middle"
            Key             =   "mid"
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   2
            Bevel           =   2
            Object.Width           =   1323
            MinWidth        =   1323
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin ComctlLib.ImageList ilItems 
      Left            =   5400
      Top             =   2760
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   2
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "fTools.frx":0000
            Key             =   "first"
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "fTools.frx":0000
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "fTools"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
DefObj A-Z

Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function SetKeyboardState Lib "user32" (lpKeyState As Any) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long

Private m_lStep                     As Long

Private Sub Form_Load()
    Dim oNode           As ComctlLib.Node
    Dim lIdx            As Long

    Log "tabs " & tbPages.Tabs.Count & " " & tbPages.SelectedItem.Index & " " & tbPages.Tabs(2).Key & " " & tbPages.Tabs("two").Tag & " " & tbPages.TabFixedWidth & " " & tbPages.TabWidthStyle
    Log "panels " & sbInfo.Panels.Count & " " & sbInfo.Panels("mid").Text & " " & sbInfo.Panels(1).AutoSize & " " & Round(sbInfo.Panels(2).Width) & " " & Round(sbInfo.Panels(2).MinWidth) & " " & sbInfo.Align & " " & sbInfo.SimpleText
    Log "slider " & sldLevel.Min & " " & sldLevel.Max & " " & sldLevel.Value & " " & sldLevel.LargeChange & " " & sldLevel.SmallChange & " " & sldLevel.GetNumTicks
    Log "images " & ilItems.ListImages.Count & " " & ilItems.ListImages(1).Key & " " & ilItems.ListImages("first").Index & " " & ilItems.ImageWidth & " " & ilItems.ListImages(1).Picture.Type
    Set imgIcon = ilItems.ListImages(1).Picture
    Log "image " & imgIcon.Picture.Type & " " & imgIcon.Width
    Set imgIcon = LoadPicture()
    Log "image " & imgIcon.Picture.Type
    Log "progress " & pbrWork.Min & " " & pbrWork.Max & " " & pbrWork.Value
    Log "tree " & tvItems.Nodes.Count & " " & tvItems.Style & " " & Round(tvItems.Indentation) & " " & tvItems.PathSeparator & " " & (tvItems.SelectedItem Is Nothing)
    Set oNode = tvItems.Nodes.Add(, , "root", "Root", 1, 2)
    oNode.Expanded = True
    Log "expanded " & oNode.Expanded & " " & oNode.Index
    tvItems.Nodes.Add "root", tvwChild, "b", "Beta", "first"
    tvItems.Nodes.Add "b", tvwPrevious, "a", "Alpha", "first"
    tvItems.Nodes.Add 1, tvwChild, , "Gamma"
    Set oNode = tvItems.Nodes.Add("a", tvwChild, "aa", "Deep", 2)
    oNode.Tag = 5
    tvItems.Nodes.Add , , "other", "Other"
    ShowNodes
    Log oNode.FullPath & " " & oNode.Root & " " & oNode.Parent.Key & " " & oNode.Tag & " " & oNode.Visible
    tvItems.Nodes.Add , , "from", "From"
    tvItems.Nodes.Add "from", tvwChild, "node", "Node"
    tvItems.Nodes.Add "node", tvwChild, "leaf", "Leaf"
    tvItems.Nodes.Add "node", tvwChild, "second", "Second"
    tvItems.Nodes.Add , , "to", "To"
    tvItems.Nodes.Add "to", tvwChild, "old", "Old"
    tvItems.Nodes.Add "to", tvwChild, "new", "New"
    Set tvItems.Nodes("node").Parent = tvItems.Nodes("to")
    Log "moved " & tvItems.Nodes("leaf").FullPath & " " & tvItems.Nodes("node").Index & " " & tvItems.Nodes("from").Children & " " & tvItems.Nodes("to").Children
    ShowNodes
    On Error Resume Next
    Set tvItems.Nodes("to").Parent = tvItems.Nodes("leaf")
    Log "cycle " & Err.Number & " " & tvItems.Nodes("leaf").FullPath
    Err.Clear
    tvItems.Nodes.Remove "from"
    tvItems.Nodes.Remove "to"
    tbPages.Tabs.Add , "two", "again"
    Log "key " & Err.Number
    Err.Clear
    sbInfo.Panels.Add , "12", "number"
    Log "key " & Err.Number
    Err.Clear
    Log tvItems.Nodes("none").Text
    Log "key " & Err.Number
    Err.Clear
    Log tvItems.Nodes(99).Text
    Log "key " & Err.Number
    Err.Clear
    pbrWork.Value = 300
    Log "value " & Err.Number & " " & pbrWork.Value
    On Error GoTo 0
    For lIdx = 1 To 2
        sbInfo.Panels.Add , , "more" & lIdx
    Next
    Log "panel " & sbInfo.Panels(5).Index & " " & sbInfo.Panels(5).Text
    sbInfo.Panels.Remove 4
    Log "panel " & sbInfo.Panels(4).Index & " " & sbInfo.Panels(4).Text
    sbInfo.Panels.Remove 4
    tmrRun.Enabled = True
End Sub

Private Sub ShowNodes()
    Dim oNode           As ComctlLib.Node

    For Each oNode In tvItems.Nodes
        Log oNode.Index & " " & oNode.Key & " " & oNode.Text & " children " & oNode.Children & " " & oNode.Expanded & " " & oNode.Selected & " next " & GetText(oNode.Next) & " previous " & GetText(oNode.Previous) & " child " & GetText(oNode.Child) & " first " & oNode.FirstSibling & " last " & oNode.LastSibling
    Next
End Sub

Private Function GetText(ByVal oNode As ComctlLib.Node) As String
    If Not oNode Is Nothing Then
        GetText = oNode.Text
    Else
        GetText = "-"
    End If
End Function

Private Sub Form_Resize()
    Log "resize " & ScaleWidth & " " & ScaleHeight & " bar " & sbInfo.Left & " " & sbInfo.Top & " " & sbInfo.Width & " " & sbInfo.Height & " top " & picTop.Left & " " & picTop.Top & " " & picTop.Height
End Sub

Private Sub Press(ByVal hWnd As Long, ByVal lKey As Long)
    Dim baKeys(0 To 255) As Byte

    Log "--- key " & lKey
    SetKeyboardState baKeys(0)
    PostMessage hWnd, &H100, lKey, 1
    PostMessage hWnd, &H101, lKey, &HC0000001
    Wait
End Sub

Private Sub ClickMouse(ByVal hWnd As Long, ByVal lX As Long, ByVal lY As Long)
    Dim baKeys(0 To 255) As Byte

    Log "--- mouse " & lX & " " & lY
    SetKeyboardState baKeys(0)
    PostMessage hWnd, &H201, 1, lX + lY * &H10000
    PostMessage hWnd, &H202, 0, lX + lY * &H10000
    Wait
End Sub

Private Sub Wait()
    Dim lIdx            As Long

    For lIdx = 1 To 10
        DoEvents
    Next
End Sub

Private Sub tmrRun_Timer()
    tmrRun.Enabled = False
    m_lStep = m_lStep + 1
    Log "=== step " & m_lStep
    Select Case m_lStep
    Case 1
        Log "client " & Round(tbPages.ClientLeft) & " " & Round(tbPages.ClientWidth)
        tbPages.Tabs(3).Selected = True
        Log "selected " & tbPages.SelectedItem.Caption & " " & tbPages.Tabs(1).Selected
        ClickMouse tbPages.hWnd, 60, 8
        Log "selected " & tbPages.SelectedItem.Caption
        Set tbPages.SelectedItem = tbPages.Tabs(1)
        tbPages.Tabs.Add 1, "zero", "Zero"
        Log "selected " & tbPages.SelectedItem.Caption & " " & tbPages.SelectedItem.Index & " " & tbPages.Tabs.Count
        tbPages.Tabs.Remove "zero"
        Log "selected " & tbPages.SelectedItem.Caption & " " & tbPages.SelectedItem.Index & " " & tbPages.Tabs.Count
    Case 2
        sldLevel.Value = 30
        sldLevel.Value = 30
        sldLevel.SetFocus
        Press sldLevel.hWnd, 39
        Press sldLevel.hWnd, 34
        sldLevel.Value = 500
        Log "slider " & sldLevel.Value
        sldLevel.Max = 40
        Log "slider " & sldLevel.Value
    Case 3
        ClickMouse sbInfo.hWnd, 10, 10
        ClickMouse sbInfo.hWnd, 390, 10
        Log "panels " & Round(sbInfo.Panels(1).Width) & " " & Round(sbInfo.Panels(2).Left) & " " & Round(sbInfo.Panels(3).Width)
        sbInfo.Panels(1).Text = "Changed"
        sbInfo.Style = sbrSimple
        sbInfo.SimpleText = "now"
        Log sbInfo.Style & " " & sbInfo.SimpleText & " " & sbInfo.Panels(1).Text
    Case 4
        tvItems.Nodes("a").Selected = True
        Log "selected " & tvItems.SelectedItem.Text
        tvItems.SetFocus
        Press tvItems.hWnd, 40
        Press tvItems.hWnd, 38
        Press tvItems.hWnd, 39
        Press tvItems.hWnd, 37
        tvItems.Nodes("root").Expanded = False
        tvItems.Nodes("root").Expanded = False
        Log "selected " & tvItems.SelectedItem.Text
        tvItems.Nodes("aa").EnsureVisible
        Log tvItems.Nodes("root").Expanded & " " & tvItems.Nodes("aa").Visible
        tvItems.Nodes("root").Sorted = True
        tvItems.Nodes.Add "root", tvwChild, , "Azure"
        ShowNodes
        tvItems.Nodes.Remove "a"
        Log "nodes " & tvItems.Nodes.Count
        ShowNodes
        tvItems.Nodes.Clear
        Log "nodes " & tvItems.Nodes.Count & " " & (tvItems.SelectedItem Is Nothing)
    Case 5
        pbrWork.Value = 100
        Log "progress " & pbrWork.Value
        picTop.Height = 40
        Log "top " & picTop.Height & " " & picTop.Width
        Move Left, Top, Width - 750, Height - 750
        picTop.Visible = False
    Case Else
        Unload Me
        Exit Sub
    End Select
    tmrRun.Enabled = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Log "unload"
End Sub

Private Sub sbInfo_PanelClick(ByVal Panel As ComctlLib.Panel)
    Log "panel click " & Panel.Index & " " & Panel.Text
End Sub

Private Sub sbInfo_Click()
    Log "status click"
End Sub

Private Sub sldLevel_Change()
    Log "slider change " & sldLevel.Value
End Sub

Private Sub sldLevel_Scroll()
    Log "slider scroll " & sldLevel.Value
End Sub

Private Sub sldLevel_Click()
    Log "slider click"
End Sub

Private Sub tbPages_BeforeClick(Cancel As Integer)
    Log "tab before click " & tbPages.SelectedItem.Caption
End Sub

Private Sub tbPages_Click()
    Log "tab click " & tbPages.SelectedItem.Caption
End Sub

Private Sub tvItems_Expand(ByVal Node As ComctlLib.Node)
    Log "expand " & Node.Text
End Sub

Private Sub tvItems_Collapse(ByVal Node As ComctlLib.Node)
    Log "collapse " & Node.Text
End Sub

Private Sub tvItems_NodeClick(ByVal Node As ComctlLib.Node)
    Log "node click " & Node.Text
End Sub

Private Sub tvItems_Click()
    Log "tree click"
End Sub

Private Sub tvItems_KeyDown(KeyCode As Integer, Shift As Integer)
    Log "tree key " & KeyCode
End Sub
