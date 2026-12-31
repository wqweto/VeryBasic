VERSION 5.00
Begin VB.Form fValues 
   Caption         =   "Values"
   ClientHeight    =   6000
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   9000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6000
   ScaleWidth      =   9000
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   8400
      Top             =   5400
   End
   Begin VB.VScrollBar VScroll1 
      Height          =   1335
      Left            =   8400
      TabIndex        =   14
      Top             =   3840
      Width           =   255
   End
   Begin VB.PictureBox Picture1 
      Height          =   1335
      Left            =   4800
      ScaleHeight     =   1275
      ScaleWidth      =   1755
      TabIndex        =   13
      Top             =   3840
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   1455
      Left            =   4800
      TabIndex        =   9
      Top             =   2160
      Width           =   3495
      Begin VB.OptionButton optB 
         Caption         =   "B2"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   12
         Top             =   840
         Width           =   1215
      End
      Begin VB.OptionButton optB 
         Caption         =   "B1"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   480
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.TextBox txtIn 
         Height          =   285
         Left            =   1560
         TabIndex        =   10
         Text            =   "in"
         Top             =   480
         Width           =   1335
      End
   End
   Begin VB.OptionButton optA2 
      Caption         =   "A2"
      Height          =   255
      Left            =   4800
      TabIndex        =   8
      Top             =   600
      Width           =   1335
   End
   Begin VB.OptionButton optA1 
      Caption         =   "A1"
      Height          =   255
      Left            =   4800
      TabIndex        =   7
      Top             =   240
      Width           =   1335
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Check1"
      Height          =   255
      Left            =   2520
      TabIndex        =   6
      Top             =   240
      Width           =   1815
   End
   Begin VB.ComboBox Combo2 
      Height          =   315
      Left            =   2520
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1560
      Width           =   1815
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   2520
      TabIndex        =   4
      Text            =   "Combo1"
      Top             =   960
      Width           =   1815
   End
   Begin VB.ListBox List1 
      Height          =   1425
      Left            =   240
      TabIndex        =   3
      Top             =   2160
      Width           =   1935
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   2
      Top             =   1440
      Width           =   1455
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   240
      MaxLength       =   5
      TabIndex        =   1
      Text            =   "Text2"
      Top             =   720
      Width           =   1455
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   240
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Label1"
      Height          =   195
      Left            =   240
      TabIndex        =   15
      Top             =   3960
      Width           =   480
   End
   Begin VB.Image Image1 
      Height          =   495
      Left            =   240
      Top             =   4440
      Width           =   615
   End
   Begin VB.Shape Shape1 
      Height          =   495
      Left            =   1080
      Top             =   4440
      Width           =   615
   End
   Begin VB.Line Line1 
      X1              =   240
      X2              =   1680
      Y1              =   5160
      Y2              =   5160
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu mnuItem 
         Caption         =   "One"
         Index           =   0
      End
   End
End
Attribute VB_Name = "fValues"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_bLog As Boolean

Private Sub Trace(sText As String)
    If m_bLog Then
        Log sText
    End If
End Sub

Private Sub V(sLabel As String, v1 As Variant)
    Dim sText As String

    If IsObject(v1) Then
        sText = "object"
    Else
        sText = "[" & v1 & "]"
    End If
    Trace sLabel & " = " & sText
End Sub

Private Sub X(sLabel As String)
    If Err.Number <> 0 Then
        Trace sLabel & " ! " & Err.Number & " " & Err.Description
        Err.Clear
    End If
End Sub

Private Sub Text1_Change()
    Trace "  Text1_Change " & Text1.Text
End Sub

Private Sub Text2_Change()
    Trace "  Text2_Change " & Text2.Text
End Sub

Private Sub Command1_Click(Index As Integer)
    Trace "  Command1_Click " & Index
End Sub

Private Sub Check1_Click()
    Trace "  Check1_Click " & Check1.Value
End Sub

Private Sub optA1_Click()
    Trace "  optA1_Click " & optA1.Value & optA2.Value
End Sub

Private Sub optA2_Click()
    Trace "  optA2_Click " & optA1.Value & optA2.Value
End Sub

Private Sub optB_Click(Index As Integer)
    Trace "  optB_Click " & Index & optB(0).Value & optB(1).Value
End Sub

Private Sub List1_Click()
    Trace "  List1_Click " & List1.ListIndex
End Sub

Private Sub Combo1_Click()
    Trace "  Combo1_Click " & Combo1.ListIndex & " " & Combo1.Text
End Sub

Private Sub Combo1_Change()
    Trace "  Combo1_Change " & Combo1.Text
End Sub

Private Sub Combo2_Click()
    Trace "  Combo2_Click " & Combo2.ListIndex & " " & Combo2.Text
End Sub

Private Sub VScroll1_Change()
    Trace "  VScroll1_Change " & VScroll1.Value
End Sub

Private Sub Label1_Change()
    Trace "  Label1_Change " & Label1.Caption
End Sub

Private Sub Picture1_Change()
    Trace "  Picture1_Change"
End Sub

Private Sub mnuItem_Click(Index As Integer)
    Trace "  mnuItem_Click " & Index
End Sub


Private Function Dump(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As String
    Dim X As Long, Y As Long
    For Y = Y1 To Y2
        For X = X1 To X2
            Dump = Dump & IIf(Picture1.Point(X, Y) = vbWhite, ".", "#")
        Next
        Dump = Dump & "|"
    Next
    Picture1.Cls
End Function

Public Sub Start()
    RunAll
End Sub

Private Sub P_text()
On Error Resume Next
m_bLog = True
Trace "== text"
Text2.Text = "123456789"
X "Text2.Text = '123456789'"
V "Text2.Text", Text2.Text
X "Text2.Text"
V "Text2.SelStart", Text2.SelStart
X "Text2.SelStart"
Text2.SelStart = 99
X "Text2.SelStart = 99"
V "Text2.SelStart", Text2.SelStart
X "Text2.SelStart"
Text2.SelLength = 99
X "Text2.SelLength = 99"
V "Text2.SelLength", Text2.SelLength
X "Text2.SelLength"
Text2.SelStart = 1
X "Text2.SelStart = 1"
V "Text2.SelLength", Text2.SelLength
X "Text2.SelLength"
Text2.SelLength = 2
X "Text2.SelLength = 2"
V "Text2.SelText", Text2.SelText
X "Text2.SelText"
Text2.SelText = "zzzzzz"
X "Text2.SelText = 'zzzzzz'"
V "Text2.Text", Text2.Text
X "Text2.Text"
Text2.SelStart = -1
X "Text2.SelStart = -1"
Text2.SelLength = -1
X "Text2.SelLength = -1"
Text1.Text = "Text1"
X "Text1.Text = 'Text1'"
Text1.Text = "new"
X "Text1.Text = 'new'"
Text1.Text = "new"
X "Text1.Text = 'new'"
V "Text1.SelStart", Text1.SelStart
X "Text1.SelStart"
Text1.Text = Null
X "Text1.Text = Null"
Text1.MaxLength = -1
X "Text1.MaxLength = -1"
Text1.MaxLength = 70000
X "Text1.MaxLength = 70000"
V "Text1.MaxLength", Text1.MaxLength
X "Text1.MaxLength"
Text1.PasswordChar = "ab"
X "Text1.PasswordChar = 'ab'"
V "Text1.PasswordChar", Text1.PasswordChar
X "Text1.PasswordChar"
Text1.PasswordChar = ""
X "Text1.PasswordChar = ''"
Text1.Alignment = 5
X "Text1.Alignment = 5"
Text1 = "default"
X "Text1 = 'default'"
V "Text1", Text1
X "Text1"
V "Text1.Text & ''", Text1.Text & ""
X "Text1.Text & ''"
V "Len(Text1)", Len(Text1)
X "Len(Text1)"
Text1.Locked = 5
X "Text1.Locked = 5"
V "Text1.Locked", Text1.Locked
X "Text1.Locked"
Text1.Locked = False
X "Text1.Locked = False"
End Sub

Private Sub P_combo()
On Error Resume Next
m_bLog = True
Trace "== combo"
Combo1.AddItem "b": Combo1.AddItem "a": Combo1.AddItem "c"
V "Combo1.NewIndex", Combo1.NewIndex
X "Combo1.NewIndex"
V "Combo1.ListIndex", Combo1.ListIndex
X "Combo1.ListIndex"
V "Combo1.Text", Combo1.Text
X "Combo1.Text"
Combo1.ItemData(1) = 77
X "Combo1.ItemData(1) = 77"
Combo1.ListIndex = 1
X "Combo1.ListIndex = 1"
Combo1.ListIndex = 1
X "Combo1.ListIndex = 1"
Combo1.List(1) = "changed"
X "Combo1.List(1) = 'changed'"
V "Combo1.ItemData(1)", Combo1.ItemData(1)
X "Combo1.ItemData(1)"
V "Combo1.ListIndex", Combo1.ListIndex
X "Combo1.ListIndex"
V "Combo1.Text", Combo1.Text
X "Combo1.Text"
V "Combo1.List(99)", Combo1.List(99)
X "Combo1.List(99)"
V "Combo1.List(-1)", Combo1.List(-1)
X "Combo1.List(-1)"
V "Combo1.ItemData(99)", Combo1.ItemData(99)
X "Combo1.ItemData(99)"
Combo1.ListIndex = 99
X "Combo1.ListIndex = 99"
Combo1.ListIndex = -2
X "Combo1.ListIndex = -2"
Combo1.ListIndex = -1
X "Combo1.ListIndex = -1"
V "Combo1.Text", Combo1.Text
X "Combo1.Text"
Combo1.Text = "c"
X "Combo1.Text = 'c'"
V "Combo1.ListIndex", Combo1.ListIndex
X "Combo1.ListIndex"
Combo1.AddItem "x", 99
X "Combo1.AddItem 'x', 99"
Combo1.AddItem "x", 0
X "Combo1.AddItem 'x', 0"
V "Combo1.NewIndex", Combo1.NewIndex
X "Combo1.NewIndex"
V "Combo1.ListIndex", Combo1.ListIndex
X "Combo1.ListIndex"
Combo1.RemoveItem 99
X "Combo1.RemoveItem 99"
Combo1.RemoveItem 0
X "Combo1.RemoveItem 0"
V "Combo1.NewIndex", Combo1.NewIndex
X "Combo1.NewIndex"
V "Combo1.ListCount", Combo1.ListCount
X "Combo1.ListCount"
Combo1.List(3) = "added"
X "Combo1.List(3) = 'added'"
V "Combo1.ListCount", Combo1.ListCount
X "Combo1.ListCount"
Combo1.List(9) = "added"
X "Combo1.List(9) = 'added'"
Combo1.Clear
X "Combo1.Clear"
V "Combo1.Text", Combo1.Text
X "Combo1.Text"
V "Combo1.NewIndex", Combo1.NewIndex
X "Combo1.NewIndex"
Combo2.AddItem "one"
X "Combo2.AddItem 'one'"
Combo2.AddItem "two"
X "Combo2.AddItem 'two'"
Combo2.Text = "two"
X "Combo2.Text = 'two'"
V "Combo2.ListIndex", Combo2.ListIndex
X "Combo2.ListIndex"
Combo2.Text = "TWO"
X "Combo2.Text = 'TWO'"
Combo2.Text = "none"
X "Combo2.Text = 'none'"
V "Combo2.Text", Combo2.Text
X "Combo2.Text"
Combo2.Text = ""
X "Combo2.Text = ''"
Combo2.RemoveItem 1
X "Combo2.RemoveItem 1"
V "Combo2.ListIndex", Combo2.ListIndex
X "Combo2.ListIndex"
V "Combo2.Text", Combo2.Text
X "Combo2.Text"
End Sub

Private Sub P_list()
On Error Resume Next
m_bLog = True
Trace "== list"
List1.AddItem "b": List1.AddItem "a": List1.AddItem "c"
V "List1.ListIndex", List1.ListIndex
X "List1.ListIndex"
V "List1.Selected(0)", List1.Selected(0)
X "List1.Selected(0)"
List1.Selected(1) = True
X "List1.Selected(1) = True"
V "List1.ListIndex", List1.ListIndex
X "List1.ListIndex"
V "List1.SelCount", List1.SelCount
X "List1.SelCount"
List1.Selected(1) = False
X "List1.Selected(1) = False"
V "List1.ListIndex", List1.ListIndex
X "List1.ListIndex"
List1.Selected(99) = True
X "List1.Selected(99) = True"
V "List1.Selected(99)", List1.Selected(99)
X "List1.Selected(99)"
List1.ListIndex = 2
X "List1.ListIndex = 2"
V "List1.Text", List1.Text
X "List1.Text"
V "List1", List1
X "List1"
List1.RemoveItem 2
X "List1.RemoveItem 2"
V "List1.ListIndex", List1.ListIndex
X "List1.ListIndex"
V "List1.Text", List1.Text
X "List1.Text"
List1.AddItem "z", 0
X "List1.AddItem 'z', 0"
V "List1.NewIndex", List1.NewIndex
X "List1.NewIndex"
V "List1.List(0)", List1.List(0)
X "List1.List(0)"
List1.TopIndex = 1
X "List1.TopIndex = 1"
V "List1.TopIndex", List1.TopIndex
X "List1.TopIndex"
List1.ItemData(0) = 5
X "List1.ItemData(0) = 5"
List1.List(0) = "zz"
X "List1.List(0) = 'zz'"
V "List1.ItemData(0)", List1.ItemData(0)
X "List1.ItemData(0)"
List1.AddItem 5
X "List1.AddItem 5"
List1.AddItem Null
X "List1.AddItem Null"
V "List1.List(3)", List1.List(3)
X "List1.List(3)"
List1.Text = "a"
X "List1.Text = 'a'"
V "List1.ListIndex", List1.ListIndex
X "List1.ListIndex"
List1.Text = "nope"
X "List1.Text = 'nope'"
V "List1.ListIndex", List1.ListIndex
X "List1.ListIndex"
List1.Clear
X "List1.Clear"
V "List1.ListCount", List1.ListCount
X "List1.ListCount"
V "List1.NewIndex", List1.NewIndex
X "List1.NewIndex"
End Sub

Private Sub P_buttons()
On Error Resume Next
m_bLog = True
Trace "== buttons"
Check1.Value = 1
X "Check1.Value = 1"
Check1.Value = 1
X "Check1.Value = 1"
Check1.Value = 2
X "Check1.Value = 2"
Check1.Value = 3
X "Check1.Value = 3"
Check1.Value = True
X "Check1.Value = True"
Check1.Value = 0
X "Check1.Value = 0"
optA1.Value = True
X "optA1.Value = True"
optA1.Value = True
X "optA1.Value = True"
optA2.Value = True
X "optA2.Value = True"
optA2.Value = False
X "optA2.Value = False"
V "optA1.Value", optA1.Value
X "optA1.Value"
optB(1).Value = True
X "optB(1).Value = True"
optB(0).Value = True
X "optB(0).Value = True"
V "optA2.Value", optA2.Value
X "optA2.Value"
Command1(0).Value = True
X "Command1(0).Value = True"
V "Command1(0).Value", Command1(0).Value
X "Command1(0).Value"
Command1(0).Value = False
X "Command1(0).Value = False"
Command1(0) = True
X "Command1(0) = True"
Command1(0).Enabled = False
X "Command1(0).Enabled = False"
Command1(0).Value = True
X "Command1(0).Value = True"
Command1(0).Enabled = True
X "Command1(0).Enabled = True"
mnuItem(0).Checked = True
X "mnuItem(0).Checked = True"
V "mnuItem(0).Checked", mnuItem(0).Checked
X "mnuItem(0).Checked"
mnuFile.Visible = False
X "mnuFile.Visible = False"
mnuFile.Visible = True
X "mnuFile.Visible = True"
End Sub

Private Sub P_scroll()
On Error Resume Next
m_bLog = True
Trace "== scroll"
V "VScroll1.Max", VScroll1.Max
X "VScroll1.Max"
V "VScroll1.LargeChange", VScroll1.LargeChange
X "VScroll1.LargeChange"
VScroll1.Value = 5
X "VScroll1.Value = 5"
VScroll1.Value = 5
X "VScroll1.Value = 5"
VScroll1.Value = -1
X "VScroll1.Value = -1"
VScroll1.Max = 3
X "VScroll1.Max = 3"
V "VScroll1.Value", VScroll1.Value
X "VScroll1.Value"
VScroll1.Value = 4
X "VScroll1.Value = 4"
VScroll1.Min = 10
X "VScroll1.Min = 10"
V "VScroll1.Value", VScroll1.Value
X "VScroll1.Value"
VScroll1.Value = 7
X "VScroll1.Value = 7"
VScroll1.Value = 11
X "VScroll1.Value = 11"
VScroll1.LargeChange = 0
X "VScroll1.LargeChange = 0"
VScroll1.LargeChange = -1
X "VScroll1.LargeChange = -1"
VScroll1.Max = 40000
X "VScroll1.Max = 40000"
VScroll1.Min = 0
X "VScroll1.Min = 0"
Timer1.Interval = -1
X "Timer1.Interval = -1"
Timer1.Interval = 65535
X "Timer1.Interval = 65535"
Timer1.Interval = 65536
X "Timer1.Interval = 65536"
Timer1.Interval = 0
X "Timer1.Interval = 0"
End Sub

Private Sub P_arrays()
On Error Resume Next
m_bLog = True
Trace "== arrays"
V "Command1.Count", Command1.Count
X "Command1.Count"
V "Command1.LBound", Command1.LBound
X "Command1.LBound"
V "Command1.UBound", Command1.UBound
X "Command1.UBound"
Load Command1(0)
X "Load Command1(0)"
Load Command1(3)
X "Load Command1(3)"
V "Command1(3).Visible", Command1(3).Visible
X "Command1(3).Visible"
V "Command1(3).Caption", Command1(3).Caption
X "Command1(3).Caption"
V "Command1(3).Left", Command1(3).Left
X "Command1(3).Left"
V "Command1(3).TabIndex", Command1(3).TabIndex
X "Command1(3).TabIndex"
V "Command1(3).Index", Command1(3).Index
X "Command1(3).Index"
V "Command1.UBound", Command1.UBound
X "Command1.UBound"
V "Command1.Count", Command1.Count
X "Command1.Count"
V "Command1(2).Caption", Command1(2).Caption
X "Command1(2).Caption"
Load Command1(-1)
X "Load Command1(-1)"
Unload Command1(0)
X "Unload Command1(0)"
V "Controls.Count", Controls.Count
X "Controls.Count"
Unload Command1(3)
X "Unload Command1(3)"
V "Command1.UBound", Command1.UBound
X "Command1.UBound"
V "Command1.Count", Command1.Count
X "Command1.Count"
V "Controls.Count", Controls.Count
X "Controls.Count"
Load mnuItem(1)
X "Load mnuItem(1)"
V "mnuItem(1).Caption", mnuItem(1).Caption
X "mnuItem(1).Caption"
V "mnuItem(1).Visible", mnuItem(1).Visible
X "mnuItem(1).Visible"
Unload mnuItem(1)
X "Unload mnuItem(1)"
Load Command1(5)
X "Load Command1(5)"
Unload Command1(5)
X "Unload Command1(5)"
Load Command1(5)
X "Load Command1(5)"
Unload Command1(5)
X "Unload Command1(5)"
End Sub

Private Sub P_controls()
On Error Resume Next
m_bLog = True
Trace "== controls"
Dim o As Object, v1 As Variant, l As Long
Set o = Controls.Add("VB.TextBox", "txtNew")
X "Set o = Controls.Add('VB.TextBox', 'txtNew')"
V "o.Visible", o.Visible
X "o.Visible"
V "o.Left & ' ' & o.Top & ' ' & o.Width & ' ' & o.Height", o.Left & " " & o.Top & " " & o.Width & " " & o.Height
X "o.Left & ' ' & o.Top & ' ' & o.Width & ' ' & o.Height"
V "o.Text", o.Text
X "o.Text"
V "o.TabIndex", o.TabIndex
X "o.TabIndex"
V "o.Name", o.Name
X "o.Name"
V "TypeName(o)", TypeName(o)
X "TypeName(o)"
Set o = Controls.Add("VB.TextBox", "txtNew")
X "Set o = Controls.Add('VB.TextBox', 'txtNew')"
Set o = Controls.Add("VB.TextBox", "bad name")
X "Set o = Controls.Add('VB.TextBox', 'bad name')"
Set o = Controls.Add("VB.TextBox", "")
X "Set o = Controls.Add('VB.TextBox', '')"
Set o = Controls.Add("VB.Nope", "x1")
X "Set o = Controls.Add('VB.Nope', 'x1')"
Set o = Controls.Add("Nope.Nope", "x1")
X "Set o = Controls.Add('Nope.Nope', 'x1')"
Set o = Controls.Add("VB.CommandButton", "cmdNew", Frame1)
X "Set o = Controls.Add('VB.CommandButton', 'cmdNew', Frame1)"
V "o.Container.Name", o.Container.Name
X "o.Container.Name"
V "o.Width & ' ' & o.Height & ' ' & o.Caption", o.Width & " " & o.Height & " " & o.Caption
X "o.Width & ' ' & o.Height & ' ' & o.Caption"
V "Controls('txtnew').Name", Controls("txtnew").Name
X "Controls('txtnew').Name"
V "Controls('nope').Name", Controls("nope").Name
X "Controls('nope').Name"
V "Controls(999).Name", Controls(999).Name
X "Controls(999).Name"
V "Controls(-1).Name", Controls(-1).Name
X "Controls(-1).Name"
Controls.Remove "txtNew"
X "Controls.Remove 'txtNew'"
Controls.Remove "Text1"
X "Controls.Remove 'Text1'"
Controls.Remove "nope"
X "Controls.Remove 'nope'"
Controls.Remove o
X "Controls.Remove o"
V "Controls.Count", Controls.Count
X "Controls.Count"
For Each v1 In Array("Label", "PictureBox", "Frame", "CheckBox", "OptionButton", "ComboBox", "HScrollBar", "VScrollBar", "Image", "Shape", "DirListBox", "FileListBox")
Set o = Controls.Add("VB." & v1, "ctl" & v1)
X "add " & v1
Trace v1 & " " & o.Width & " " & o.Height
X "size"
l = Controls.Count
Controls.Remove o
X "remove " & v1
Next
End Sub

Private Sub P_props()
On Error Resume Next
m_bLog = True
Trace "== props"
Text1.BackColor = -1
X "Text1.BackColor = -1"
Text1.BackColor = &H1FFFFFF
X "Text1.BackColor = &H1FFFFFF"
Text1.BackColor = &H80000099
X "Text1.BackColor = &H80000099"
Text1.BackColor = vbRed
X "Text1.BackColor = vbRed"
V "Text1.BackColor", Text1.BackColor
X "Text1.BackColor"
Text1.MousePointer = 98
X "Text1.MousePointer = 98"
Text1.MousePointer = 16
X "Text1.MousePointer = 16"
Text1.MousePointer = 0
X "Text1.MousePointer = 0"
Text1.FontSize = 0
X "Text1.FontSize = 0"
Text1.FontSize = 2000
X "Text1.FontSize = 2000"
Text1.FontSize = 7.9
X "Text1.FontSize = 7.9"
V "Text1.FontSize", Text1.FontSize
X "Text1.FontSize"
Text1.FontSize = 8.25
X "Text1.FontSize = 8.25"
V "Text1.FontSize", Text1.FontSize
X "Text1.FontSize"
Text1.FontName = ""
X "Text1.FontName = ''"
V "Text1.FontName", Text1.FontName
X "Text1.FontName"
Text1.FontName = "Arial"
X "Text1.FontName = 'Arial'"
V "Text1.Font", Text1.Font
X "Text1.Font"
V "Text1.Font.Weight", Text1.Font.Weight
X "Text1.Font.Weight"
Text1.Font.Bold = True
X "Text1.Font.Bold = True"
V "Text1.Font.Weight", Text1.Font.Weight
X "Text1.Font.Weight"
V "Text1.FontBold", Text1.FontBold
X "Text1.FontBold"
Text1.Font.Weight = 500
X "Text1.Font.Weight = 500"
V "Text1.FontBold", Text1.FontBold
X "Text1.FontBold"
ScaleMode = 9
X "ScaleMode = 9"
ScaleMode = 3
X "ScaleMode = 3"
V "ScaleWidth", ScaleWidth
X "ScaleWidth"
V "Text1.Left", Text1.Left
X "Text1.Left"
ScaleMode = 1
X "ScaleMode = 1"
DrawWidth = 0
X "DrawWidth = 0"
DrawWidth = 40000
X "DrawWidth = 40000"
DrawStyle = 7
X "DrawStyle = 7"
DrawMode = 0
X "DrawMode = 0"
DrawMode = 17
X "DrawMode = 17"
FillStyle = 8
X "FillStyle = 8"
ScaleWidth = 0
X "ScaleWidth = 0"
ScaleWidth = 100
X "ScaleWidth = 100"
V "ScaleMode", ScaleMode
X "ScaleMode"
V "Text1.Left", Text1.Left
X "Text1.Left"
ScaleMode = 1
X "ScaleMode = 1"
V "Text1.Left", Text1.Left
X "Text1.Left"
Picture1.Width = -5
X "Picture1.Width = -5"
V "Picture1.Width", Picture1.Width
X "Picture1.Width"
Picture1.Width = 1815
X "Picture1.Width = 1815"
Text1.Height = 10
X "Text1.Height = 10"
Text1.Height = 285
X "Text1.Height = 285"
Text1.Width = 1000000
X "Text1.Width = 1000000"
Text1.Width = 1455
X "Text1.Width = 1455"
Text1.Left = "x"
X "Text1.Left = 'x'"
Text1.Visible = "x"
X "Text1.Visible = 'x'"
Text1.Visible = 5
X "Text1.Visible = 5"
V "Text1.Visible", Text1.Visible
X "Text1.Visible"
Text1.TabIndex = -1
X "Text1.TabIndex = -1"
Text1.TabIndex = 99
X "Text1.TabIndex = 99"
V "Text1.TabIndex", Text1.TabIndex
X "Text1.TabIndex"
V "Text2.TabIndex", Text2.TabIndex
X "Text2.TabIndex"
Text1.TabIndex = 0
X "Text1.TabIndex = 0"
V "Text2.TabIndex", Text2.TabIndex
X "Text2.TabIndex"
Text1.Tag = 5
X "Text1.Tag = 5"
V "Text1.Tag", Text1.Tag
X "Text1.Tag"
Text1.HelpContextID = -1
X "Text1.HelpContextID = -1"
Text1.Move 10
X "Text1.Move 10"
V "Text1.Left & ' ' & Text1.Top", Text1.Left & " " & Text1.Top
X "Text1.Left & ' ' & Text1.Top"
Text1.Move 240, 240
X "Text1.Move 240, 240"
WindowState = 3
X "WindowState = 3"
Me.Width = -1
X "Me.Width = -1"
Shape1.Shape = 6
X "Shape1.Shape = 6"
Shape1.BorderWidth = 0
X "Shape1.BorderWidth = 0"
Shape1.BorderStyle = 7
X "Shape1.BorderStyle = 7"
Line1.BorderWidth = 0
X "Line1.BorderWidth = 0"
Line1.X1 = 100.4
X "Line1.X1 = 100.4"
Shape1.Width = -5
X "Shape1.Width = -5"
V "Shape1.Width", Shape1.Width
X "Shape1.Width"
Shape1.Width = 615
X "Shape1.Width = 615"
Image1.Width = -5
X "Image1.Width = -5"
Image1.Stretch = 7
X "Image1.Stretch = 7"
V "Image1.Stretch", Image1.Stretch
X "Image1.Stretch"
Check1.Alignment = 2
X "Check1.Alignment = 2"
Label1.Alignment = 3
X "Label1.Alignment = 3"
Label1.BorderStyle = 2
X "Label1.BorderStyle = 2"
Text1.Appearance = 1
X "Text1.Appearance = 1"
Text1.Appearance = 2
X "Text1.Appearance = 2"
Text1.ToolTipText = String(200, "x")
X "Text1.ToolTipText = String(200, 'x')"
V "Len(Text1.ToolTipText)", Len(Text1.ToolTipText)
X "Len(Text1.ToolTipText)"
Text1.Enabled = Null
X "Text1.Enabled = Null"
V "Text1.hWnd <> 0", Text1.hWnd <> 0
X "Text1.hWnd <> 0"
V "Text1.Parent.Name", Text1.Parent.Name
X "Text1.Parent.Name"
V "Text1.Container.Name", Text1.Container.Name
X "Text1.Container.Name"
V "txtIn.Container.Name", txtIn.Container.Name
X "txtIn.Container.Name"
Set txtIn.Container = Picture1
X "Set txtIn.Container = Picture1"
V "txtIn.Left & ' ' & txtIn.Top", txtIn.Left & " " & txtIn.Top
X "txtIn.Left & ' ' & txtIn.Top"
V "txtIn.Container.Name", txtIn.Container.Name
X "txtIn.Container.Name"
Set txtIn.Container = txtIn
X "Set txtIn.Container = txtIn"
Set txtIn.Container = Text1
X "Set txtIn.Container = Text1"
Set txtIn.Container = Nothing
X "Set txtIn.Container = Nothing"
Set txtIn.Container = Frame1
X "Set txtIn.Container = Frame1"
Set Frame1.Container = Frame1
X "Set Frame1.Container = Frame1"
End Sub

Private Sub P_label()
On Error Resume Next
m_bLog = True
Trace "== label"
Label1.Caption = "a longer text"
X "Label1.Caption = 'a longer text'"
Label1.Caption = "two" & vbCrLf & "lines"
X "Label1.Caption = 'two' & vbCrLf & 'lines'"
Label1.Caption = "two" & vbLf & "lines"
X "Label1.Caption = 'two' & vbLf & 'lines'"
Label1.Caption = "two" & vbCr & "lines"
X "Label1.Caption = 'two' & vbCr & 'lines'"
Label1.Caption = ""
X "Label1.Caption = ''"
Label1.Caption = "  spaces  "
X "Label1.Caption = '  spaces  '"
Label1.Caption = "a&b && c"
X "Label1.Caption = 'a&b && c'"
Label1.AutoSize = False
X "Label1.AutoSize = False"
Label1.Width = 1000
X "Label1.Width = 1000"
Label1.WordWrap = True
X "Label1.WordWrap = True"
Label1.AutoSize = True
X "Label1.AutoSize = True"
Label1.Caption = "some words that are too wide for it"
X "Label1.Caption = 'some words that are too wide for it'"
Label1.Alignment = 1
X "Label1.Alignment = 1"
Label1.WordWrap = False
X "Label1.WordWrap = False"
Label1.Caption = "right"
X "Label1.Caption = 'right'"
Label1.BorderStyle = 1
X "Label1.BorderStyle = 1"
End Sub

Private Sub P_draw()
On Error Resume Next
m_bLog = True
Trace "== draw"
Dim lX As Long
Picture1.AutoRedraw = True
Picture1.ScaleMode = 3
V "Picture1.ScaleWidth & ' ' & Picture1.ScaleHeight", Picture1.ScaleWidth & " " & Picture1.ScaleHeight
X "Picture1.ScaleWidth & ' ' & Picture1.ScaleHeight"
V "Picture1.TextWidth('abc') & ' ' & Picture1.TextHeight('abc')", Picture1.TextWidth("abc") & " " & Picture1.TextHeight("abc")
X "Picture1.TextWidth('abc') & ' ' & Picture1.TextHeight('abc')"
V "Picture1.TextWidth('abc' & vbCrLf & 'abcdef') & ' ' & Picture1.TextHeight('abc' & vbCrLf & 'abcdef')", Picture1.TextWidth("abc" & vbCrLf & "abcdef") & " " & Picture1.TextHeight("abc" & vbCrLf & "abcdef")
X "Picture1.TextWidth('abc' & vbCrLf & 'abcdef') & ' ' & Picture1.TextHeight('abc' & vbCrLf & 'abcdef')"
V "Picture1.TextWidth('abc' & vbCr & 'abcdef') & ' ' & Picture1.TextHeight('abc' & vbCr & 'abcdef')", Picture1.TextWidth("abc" & vbCr & "abcdef") & " " & Picture1.TextHeight("abc" & vbCr & "abcdef")
X "Picture1.TextWidth('abc' & vbCr & 'abcdef') & ' ' & Picture1.TextHeight('abc' & vbCr & 'abcdef')"
V "Picture1.TextWidth('abc' & vbLf & 'abcdef') & ' ' & Picture1.TextHeight('abc' & vbLf & 'abcdef')", Picture1.TextWidth("abc" & vbLf & "abcdef") & " " & Picture1.TextHeight("abc" & vbLf & "abcdef")
X "Picture1.TextWidth('abc' & vbLf & 'abcdef') & ' ' & Picture1.TextHeight('abc' & vbLf & 'abcdef')"
V "Picture1.TextHeight('') & ' ' & Picture1.TextHeight(vbCrLf) & ' ' & Picture1.TextHeight(vbCrLf & vbCrLf)", Picture1.TextHeight("") & " " & Picture1.TextHeight(vbCrLf) & " " & Picture1.TextHeight(vbCrLf & vbCrLf)
X "Picture1.TextHeight('') & ' ' & Picture1.TextHeight(vbCrLf) & ' ' & Picture1.TextHeight(vbCrLf & vbCrLf)"
V "Picture1.TextWidth(vbTab)", Picture1.TextWidth(vbTab)
X "Picture1.TextWidth(vbTab)"
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.Print "abc";
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.Print "d", "e";
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.Print
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.Print 5; -5;
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.Print Tab(3); "x"; Spc(2); "y";
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.Print "two" & vbCrLf & "lines";
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.Cls
X "Picture1.Cls"
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.BackColor = vbWhite
Picture1.Line (2, 2)-(5, 5), vbRed, BF
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
V "Hex(Picture1.Point(2, 2)) & ' ' & Hex(Picture1.Point(5, 5)) & ' ' & Hex(Picture1.Point(6, 6)) & ' ' & Hex(Picture1.Point(1, 1))", Hex(Picture1.Point(2, 2)) & " " & Hex(Picture1.Point(5, 5)) & " " & Hex(Picture1.Point(6, 6)) & " " & Hex(Picture1.Point(1, 1))
X "Hex(Picture1.Point(2, 2)) & ' ' & Hex(Picture1.Point(5, 5)) & ' ' & Hex(Picture1.Point(6, 6)) & ' ' & Hex(Picture1.Point(1, 1))"
Picture1.Line (10, 10)-(10, 10), vbBlue, BF
V "Hex(Picture1.Point(10, 10)) & ' ' & Hex(Picture1.Point(11, 10))", Hex(Picture1.Point(10, 10)) & " " & Hex(Picture1.Point(11, 10))
X "Hex(Picture1.Point(10, 10)) & ' ' & Hex(Picture1.Point(11, 10))"
Picture1.Line (12, 12)-(12, 12), vbBlue, B
V "Hex(Picture1.Point(12, 12)) & ' ' & Hex(Picture1.Point(13, 12))", Hex(Picture1.Point(12, 12)) & " " & Hex(Picture1.Point(13, 12))
X "Hex(Picture1.Point(12, 12)) & ' ' & Hex(Picture1.Point(13, 12))"
Picture1.Line (20, 20)-(25, 20), vbGreen
V "Hex(Picture1.Point(20, 20)) & ' ' & Hex(Picture1.Point(24, 20)) & ' ' & Hex(Picture1.Point(25, 20))", Hex(Picture1.Point(20, 20)) & " " & Hex(Picture1.Point(24, 20)) & " " & Hex(Picture1.Point(25, 20))
X "Hex(Picture1.Point(20, 20)) & ' ' & Hex(Picture1.Point(24, 20)) & ' ' & Hex(Picture1.Point(25, 20))"
Picture1.Line -(25, 30), vbGreen
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.Line Step(1, 1)-Step(5, 0), vbGreen
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.PSet (40, 40), vbRed
V "Picture1.CurrentX & ' ' & Picture1.CurrentY & ' ' & Hex(Picture1.Point(40, 40))", Picture1.CurrentX & " " & Picture1.CurrentY & " " & Hex(Picture1.Point(40, 40))
X "Picture1.CurrentX & ' ' & Picture1.CurrentY & ' ' & Hex(Picture1.Point(40, 40))"
Picture1.Circle (50, 50), 10, vbRed
V "Picture1.CurrentX & ' ' & Picture1.CurrentY & ' ' & Hex(Picture1.Point(60, 50)) & ' ' & Hex(Picture1.Point(50, 40)) & ' ' & Hex(Picture1.Point(50, 50))", Picture1.CurrentX & " " & Picture1.CurrentY & " " & Hex(Picture1.Point(60, 50)) & " " & Hex(Picture1.Point(50, 40)) & " " & Hex(Picture1.Point(50, 50))
X "Picture1.CurrentX & ' ' & Picture1.CurrentY & ' ' & Hex(Picture1.Point(60, 50)) & ' ' & Hex(Picture1.Point(50, 40)) & ' ' & Hex(Picture1.Point(50, 50))"
Picture1.Circle (50, 50), -10, vbRed
X "Picture1.Circle (50, 50), -10, vbRed"
Picture1.Circle (50, 50), 10, vbRed, 0, 7
X "Picture1.Circle (50, 50), 10, vbRed, 0, 7"
Picture1.Circle (50, 50), 10, vbRed, -7, 1
X "Picture1.Circle (50, 50), 10, vbRed, -7, 1"
Picture1.Circle (50, 50), 10, vbRed, , , -1
X "Picture1.Circle (50, 50), 10, vbRed, , , -1"
Picture1.Line (1, 1)-(5, 5), -1
X "Picture1.Line (1, 1)-(5, 5), -1"
V "Hex(Picture1.Point(-1, -1))", Hex(Picture1.Point(-1, -1))
X "Hex(Picture1.Point(-1, -1))"
V "Hex(Picture1.Point(9999, 1))", Hex(Picture1.Point(9999, 1))
X "Hex(Picture1.Point(9999, 1))"
V "Picture1.Image.Width & ' ' & Picture1.Image.Height & ' ' & Picture1.Image.Type", Picture1.Image.Width & " " & Picture1.Image.Height & " " & Picture1.Image.Type
X "Picture1.Image.Width & ' ' & Picture1.Image.Height & ' ' & Picture1.Image.Type"
V "Picture1.Picture.Type & ' ' & (Picture1.Picture Is Nothing) & ' ' & Picture1.Picture.Handle", Picture1.Picture.Type & " " & (Picture1.Picture Is Nothing) & " " & Picture1.Picture.Handle
X "Picture1.Picture.Type & ' ' & (Picture1.Picture Is Nothing) & ' ' & Picture1.Picture.Handle"
V "Picture1.Picture", Picture1.Picture
X "Picture1.Picture"
Picture1.Scale (0, 0)-(100, 200)
X "Picture1.Scale (0, 0)-(100, 200)"
V "Picture1.ScaleMode & ' ' & Picture1.ScaleWidth & ' ' & Picture1.ScaleHeight", Picture1.ScaleMode & " " & Picture1.ScaleWidth & " " & Picture1.ScaleHeight
X "Picture1.ScaleMode & ' ' & Picture1.ScaleWidth & ' ' & Picture1.ScaleHeight"
Picture1.Scale
X "Picture1.Scale"
V "Picture1.ScaleMode", Picture1.ScaleMode
X "Picture1.ScaleMode"
Set Picture1.Picture = Nothing
X "Set Picture1.Picture = Nothing"
V "Picture1.Picture Is Nothing", Picture1.Picture Is Nothing
X "Picture1.Picture Is Nothing"
Picture1.Picture = LoadPicture("")
X "Picture1.Picture = LoadPicture('')"
V "Picture1.Picture.Handle", Picture1.Picture.Handle
X "Picture1.Picture.Handle"
Picture1.Picture = LoadPicture("nofile.bmp")
X "Picture1.Picture = LoadPicture('nofile.bmp')"
Picture1.Picture = LoadPicture("fProbe.frm")
X "Picture1.Picture = LoadPicture('fProbe.frm')"
End Sub

Private Sub P_colors()
On Error Resume Next
m_bLog = True
Trace "== colors"
Dim v1 As Variant, l As Long
For Each v1 In Array(0, &HFFFFFF, &H1000000, &H2000000, &H2FFFFFF, &H3000000, &H4000000, &H7FFFFFFF, &H80000000, &H80000018, &H80000019, &H8000001E, &H80000020, &H81000000, &HFF000000, -2)
l = v1
Err.Clear
Text1.BackColor = l
Trace Hex(l) & " text " & Err.Number: Err.Clear
Text1.ForeColor = l
Trace Hex(l) & " fore " & Err.Number: Err.Clear
Shape1.BorderColor = l
Trace Hex(l) & " shape " & Err.Number: Err.Clear
Picture1.FillColor = l
Trace Hex(l) & " fill " & Err.Number: Err.Clear
Label1.BackColor = l
Trace Hex(l) & " label " & Err.Number: Err.Clear
BackColor = l
Trace Hex(l) & " form " & Err.Number: Err.Clear
Next
Text1.BackColor = vbWhite: Text1.ForeColor = 0: BackColor = vbButtonFace
X "Text1.BackColor = vbWhite: Text1.ForeColor = 0: BackColor = vbButtonFace"
End Sub

Private Sub P_pixels()
On Error Resume Next
m_bLog = True
Trace "== pixels"
Picture1.AutoRedraw = True: Picture1.ScaleMode = 3: Picture1.BackColor = vbWhite: Picture1.Cls
Picture1.Line (2, 2)-(6, 2), 0
Trace "right " & Dump(0, 0, 8, 4)
Picture1.Line (6, 2)-(2, 2), 0
Trace "left " & Dump(0, 0, 8, 4)
Picture1.Line (2, 1)-(2, 4), 0
Trace "down " & Dump(0, 0, 8, 5)
Picture1.Line (2, 1)-(5, 4), 0
Trace "diag " & Dump(0, 0, 8, 5)
Picture1.Line (2, 2)-(2, 2), 0
Trace "point " & Dump(0, 0, 8, 4)
Picture1.Line (2, 2)-(5, 4), 0, B
Trace "box " & Dump(0, 0, 8, 5)
Picture1.Line (5, 4)-(2, 2), 0, B
Trace "boxback " & Dump(0, 0, 8, 5)
Picture1.Line (2, 2)-(5, 4), 0, BF
Trace "fill " & Dump(0, 0, 8, 5)
Picture1.Line (2, 2)-(2, 2), 0, B
Trace "box1 " & Dump(0, 0, 8, 5)
Picture1.Line (2, 2)-(3, 3), 0, B
Trace "box2 " & Dump(0, 0, 8, 5)
Picture1.Line (2, 2)-(3, 2), 0, B
Trace "box21 " & Dump(0, 0, 8, 5)
Picture1.Line (2, 2)-(2, 5), 0, B
Trace "box14 " & Dump(0, 0, 8, 6)
Picture1.Line (2, 2)-(2, 2), 0, BF
Trace "fill1 " & Dump(0, 0, 8, 5)
Picture1.Line (2, 2)-(5, 2), 0, BF
Trace "fill41 " & Dump(0, 0, 8, 5)
Picture1.Line (2, 2)-(2, 5), 0, BF
Trace "fill14 " & Dump(0, 0, 8, 6)
Picture1.DrawWidth = 2
Picture1.Line (2, 2)-(6, 2), 0
Trace "w2 line " & Dump(0, 0, 8, 5)
Picture1.Line (2, 2)-(6, 6), 0, B
Trace "w2 box " & Dump(0, 0, 8, 8)
Picture1.Line (2, 2)-(6, 6), 0, BF
Trace "w2 fill " & Dump(0, 0, 8, 8)
Picture1.DrawWidth = 3
Picture1.Line (3, 3)-(3, 3), 0
Trace "w3 point " & Dump(0, 0, 8, 6)
Picture1.DrawWidth = 1
Picture1.Circle (5, 5), 3, 0
Trace "circle3 " & Dump(0, 0, 10, 10)
Picture1.Circle (5, 5), 1, 0
Trace "circle1 " & Dump(0, 0, 10, 10)
Picture1.Circle (5, 5), 0, 0
Trace "circle0 " & Dump(0, 0, 10, 10)
Picture1.Circle (5, 5), 4, 0, , , 0.5
Trace "flat " & Dump(0, 0, 10, 10)
Picture1.Circle (5, 5), 4, 0, , , 2
Trace "tall " & Dump(0, 0, 10, 10)
Picture1.FillStyle = 0: Picture1.FillColor = 0
Picture1.Circle (5, 5), 3, 0
Trace "disc " & Dump(0, 0, 10, 10)
Picture1.Line (2, 2)-(6, 6), 0, B
Trace "fillbox " & Dump(0, 0, 8, 8)
Picture1.FillStyle = 1
Picture1.DrawStyle = 5
Picture1.Line (2, 2)-(6, 6), 0, B
Trace "invisible box " & Dump(0, 0, 8, 8)
Picture1.DrawStyle = 0
Picture1.ScaleMode = 1
Picture1.Line (30, 30)-(90, 30), 0
Picture1.ScaleMode = 3
Trace "twips " & Dump(0, 0, 8, 4)
End Sub

Private Sub P_measure()
On Error Resume Next
m_bLog = True
Trace "== measure"
Dim v1 As Variant
V "Picture1.TextWidth('a' & vbTab & 'b') & ' ' & Picture1.TextWidth('ab') & ' ' & Picture1.TextWidth(vbTab & vbTab)", Picture1.TextWidth("a" & vbTab & "b") & " " & Picture1.TextWidth("ab") & " " & Picture1.TextWidth(vbTab & vbTab)
X "Picture1.TextWidth('a' & vbTab & 'b') & ' ' & Picture1.TextWidth('ab') & ' ' & Picture1.TextWidth(vbTab & vbTab)"
V "Picture1.TextWidth('a' & vbLf) & ' ' & Picture1.TextHeight('a' & vbLf)", Picture1.TextWidth("a" & vbLf) & " " & Picture1.TextHeight("a" & vbLf)
X "Picture1.TextWidth('a' & vbLf) & ' ' & Picture1.TextHeight('a' & vbLf)"
V "Picture1.TextWidth('a' & vbLf & vbCr & 'bb') & ' ' & Picture1.TextHeight('a' & vbLf & vbCr & 'bb')", Picture1.TextWidth("a" & vbLf & vbCr & "bb") & " " & Picture1.TextHeight("a" & vbLf & vbCr & "bb")
X "Picture1.TextWidth('a' & vbLf & vbCr & 'bb') & ' ' & Picture1.TextHeight('a' & vbLf & vbCr & 'bb')"
V "Picture1.TextHeight('a' & vbCr & vbCr & 'bb')", Picture1.TextHeight("a" & vbCr & vbCr & "bb")
X "Picture1.TextHeight('a' & vbCr & vbCr & 'bb')"
V "Picture1.TextWidth('a' & Chr$(0) & 'b')", Picture1.TextWidth("a" & Chr$(0) & "b")
X "Picture1.TextWidth('a' & Chr$(0) & 'b')"
V "Picture1.TextWidth('aaaaaaaaaaaaaaa' & vbTab & 'b')", Picture1.TextWidth("aaaaaaaaaaaaaaa" & vbTab & "b")
X "Picture1.TextWidth('aaaaaaaaaaaaaaa' & vbTab & 'b')"
For Each v1 In Array("a", "abcdefghijklm", "abcdefghijklmn", "abcdefghijklmnop", "mmmmmmmm")
Picture1.CurrentX = 0: Picture1.CurrentY = 0
Picture1.Print v1, "e";
Trace v1 & " " & Picture1.CurrentX & " " & Picture1.CurrentY
Next
Picture1.CurrentX = 0: Picture1.CurrentY = 0
Picture1.Print Tab(1); "a";
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.Print Tab(10);
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.Print Tab(5);
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.Print Spc(3);
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.Print Spc(0);
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.CurrentX = 0
Picture1.Print , "x";
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.CurrentX = 0
Picture1.Print , , "x";
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.FontName = "Courier New"
Picture1.CurrentX = 0
Picture1.Print "a", "b";
V "Picture1.CurrentX & ' ' & Picture1.CurrentY & ' ' & Picture1.TextWidth('a')", Picture1.CurrentX & " " & Picture1.CurrentY & " " & Picture1.TextWidth("a")
X "Picture1.CurrentX & ' ' & Picture1.CurrentY & ' ' & Picture1.TextWidth('a')"
Picture1.Print Tab(20); "b";
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
Picture1.CurrentX = 0
Picture1.Print "a" & vbTab & "b";
V "Picture1.CurrentX & ' ' & Picture1.CurrentY", Picture1.CurrentX & " " & Picture1.CurrentY
X "Picture1.CurrentX & ' ' & Picture1.CurrentY"
End Sub

Private Sub P_ranges()
On Error Resume Next
m_bLog = True
Trace "== ranges"
Dim l As Long, sBad As String, v1 As Variant
For l = -2 To 20: Err.Clear: Picture1.DrawStyle = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "DrawStyle " & sBad: sBad = ""
For l = -2 To 20: Err.Clear: Picture1.DrawMode = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "DrawMode " & sBad: sBad = ""
For l = -2 To 20: Err.Clear: Picture1.FillStyle = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "FillStyle " & sBad: sBad = ""
For l = -2 To 20: Err.Clear: Picture1.ScaleMode = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "ScaleMode " & sBad: sBad = ""
For l = -2 To 20: Err.Clear: Text1.MousePointer = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "MousePointer " & sBad: sBad = ""
For l = 95 To 101: Err.Clear: Text1.MousePointer = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "MousePointer95 " & sBad: sBad = ""
Text1.MousePointer = 0
For l = -2 To 9: Err.Clear: Shape1.Shape = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Shape " & sBad: sBad = ""
For l = -2 To 9: Err.Clear: Shape1.BorderStyle = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "BorderStyle " & sBad: sBad = ""
For l = -2 To 9: Err.Clear: Line1.BorderStyle = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "LineStyle " & sBad: sBad = ""
For l = -2 To 9: Err.Clear: Label1.BorderStyle = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Label.BorderStyle " & sBad: sBad = ""
For l = -2 To 9: Err.Clear: Picture1.BorderStyle = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Picture.BorderStyle " & sBad: sBad = ""
For l = -2 To 9: Err.Clear: Text1.BorderStyle = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Text.BorderStyle " & sBad: sBad = ""
For l = -2 To 9: Err.Clear: Frame1.BorderStyle = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Frame.BorderStyle " & sBad: sBad = ""
For l = -2 To 9: Err.Clear: Image1.BorderStyle = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Image.BorderStyle " & sBad: sBad = ""
For l = -2 To 9: Err.Clear: Label1.BackStyle = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Label.BackStyle " & sBad: sBad = ""
For l = -2 To 9: Err.Clear: Shape1.BackStyle = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Shape.BackStyle " & sBad: sBad = ""
For l = -2 To 20: Err.Clear: Shape1.DrawMode = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Shape.DrawMode " & sBad: sBad = ""
For l = -2 To 20: Err.Clear: Shape1.FillStyle = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Shape.FillStyle " & sBad: sBad = ""
For l = -2 To 9: Err.Clear: Label1.Alignment = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Label.Alignment " & sBad: sBad = ""
For l = -2 To 9: Err.Clear: Check1.Alignment = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Check.Alignment " & sBad: sBad = ""
For l = -2 To 9: Err.Clear: Picture1.Align = l: sBad = sBad & IIf(Err.Number, "x", "."): Next: Trace "Align " & sBad: sBad = ""
Picture1.Align = 0
For Each v1 In Array(0, 1, 2, 100, 8192, 8193, 32767, 32768)
Err.Clear: Picture1.DrawWidth = v1: Trace "DrawWidth " & v1 & " " & Err.Number
Err.Clear: Shape1.BorderWidth = v1: Trace "BorderWidth " & v1 & " " & Err.Number
Err.Clear: VScroll1.SmallChange = v1: Trace "SmallChange " & v1 & " " & Err.Number
Err.Clear: Text1.MaxLength = v1: Trace "MaxLength " & v1 & " " & Err.Number
Next
Picture1.DrawWidth = 1: Text1.MaxLength = 0
End Sub

Private Sub P_tabs()
On Error Resume Next
m_bLog = True
Trace "== tabs"
V "Text1.TabIndex & Text2.TabIndex & Command1(0).TabIndex & List1.TabIndex", Text1.TabIndex & Text2.TabIndex & Command1(0).TabIndex & List1.TabIndex
X "Text1.TabIndex & Text2.TabIndex & Command1(0).TabIndex & List1.TabIndex"
Text1.TabIndex = 99
X "Text1.TabIndex = 99"
V "Text1.TabIndex & ' ' & Text2.TabIndex & ' ' & Command1(0).TabIndex & ' ' & Label1.TabIndex & ' ' & Picture1.TabIndex", Text1.TabIndex & " " & Text2.TabIndex & " " & Command1(0).TabIndex & " " & Label1.TabIndex & " " & Picture1.TabIndex
X "Text1.TabIndex & ' ' & Text2.TabIndex & ' ' & Command1(0).TabIndex & ' ' & Label1.TabIndex & ' ' & Picture1.TabIndex"
Text1.TabIndex = 0
X "Text1.TabIndex = 0"
V "Text1.TabIndex & ' ' & Text2.TabIndex & ' ' & Label1.TabIndex", Text1.TabIndex & " " & Text2.TabIndex & " " & Label1.TabIndex
X "Text1.TabIndex & ' ' & Text2.TabIndex & ' ' & Label1.TabIndex"
Load Command1(1)
X "Load Command1(1)"
V "Command1(1).TabIndex", Command1(1).TabIndex
X "Command1(1).TabIndex"
Unload Command1(1)
X "Unload Command1(1)"
End Sub

Private Sub P_scrolls()
On Error Resume Next
m_bLog = True
Trace "== scrolls"
VScroll1.Max = 100
X "VScroll1.Max = 100"
VScroll1.Value = 50
X "VScroll1.Value = 50"
VScroll1.Max = 30
X "VScroll1.Max = 30"
V "VScroll1.Value", VScroll1.Value
X "VScroll1.Value"
VScroll1.Min = 40
X "VScroll1.Min = 40"
V "VScroll1.Value", VScroll1.Value
X "VScroll1.Value"
VScroll1.Min = 60
X "VScroll1.Min = 60"
V "VScroll1.Value", VScroll1.Value
X "VScroll1.Value"
VScroll1.Max = 80
X "VScroll1.Max = 80"
V "VScroll1.Value", VScroll1.Value
X "VScroll1.Value"
VScroll1.Max = 70
X "VScroll1.Max = 70"
VScroll1.Max = 0
X "VScroll1.Max = 0"
V "VScroll1.Value", VScroll1.Value
X "VScroll1.Value"
VScroll1.Min = 0
X "VScroll1.Min = 0"
V "VScroll1.Value", VScroll1.Value
X "VScroll1.Value"

End Sub

Private Sub RunAll()
P_text
P_combo
P_list
P_buttons
P_scroll
P_arrays
P_controls
P_props
P_label
P_draw
P_colors
P_pixels
P_measure
P_ranges
P_tabs
P_scrolls
End Sub
