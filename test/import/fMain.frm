VERSION 5.00
Begin VB.Form fMain 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Forms ""test"""
   ClientHeight    =   4500
   ClientLeft      =   150
   ClientTop       =   840
   ClientWidth     =   6000
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "fMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   300
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   400
   StartUpPosition =   2  'CenterScreen
   Begin FormTest.ucBar ucLevel 
      Height          =   300
      Left            =   3000
      TabIndex        =   11
      Tag             =   "level"
      Top             =   3000
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   529
      Max             =   20
   End
   Begin VB.PictureBox picDraw 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00C0FFFF&
      Height          =   900
      Left            =   3000
      ScaleHeight     =   100
      ScaleLeft       =   -50
      ScaleMode       =   0  'User
      ScaleTop        =   -50
      ScaleWidth      =   100
      TabIndex        =   10
      Top             =   1950
      Width           =   1500
      Begin VB.Label lblInside 
         BackStyle       =   0  'Transparent
         Caption         =   "In"
         Height          =   255
         Left            =   60
         TabIndex        =   12
         Top             =   60
         Width           =   375
      End
   End
   Begin VB.ComboBox cboKind 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "fMain.frx":0152
      Left            =   3000
      List            =   "fMain.frx":0161
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   120
      Width           =   1575
   End
   Begin VB.Frame fraKind 
      Caption         =   "&Kind"
      Height          =   1215
      Left            =   120
      TabIndex        =   5
      Top             =   1560
      Width           =   2655
      Begin VB.OptionButton optKind 
         Caption         =   "Second"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   7
         Top             =   600
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton optKind 
         Caption         =   "First"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   300
         Width           =   1335
      End
      Begin VB.CheckBox chkDone 
         Alignment       =   1  'Right Justify
         Caption         =   "&Done"
         Height          =   255
         Left            =   1560
         TabIndex        =   8
         Top             =   300
         Value           =   2  'Grayed
         Width           =   975
      End
   End
   Begin VB.TextBox txtNote 
      Height          =   855
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   4
      Text            =   "fMain.frx":0182
      Top             =   600
      Width           =   2655
   End
   Begin VB.TextBox txtName 
      Alignment       =   1  'Right Justify
      Height          =   345
      Left            =   1080
      MaxLength       =   10
      TabIndex        =   1
      Text            =   "name"
      Top             =   120
      Width           =   1695
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Enabled         =   0   'False
      Height          =   375
      Left            =   1560
      TabIndex        =   3
      Top             =   3840
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   120
      TabIndex        =   2
      ToolTipText     =   "Closes the form"
      Top             =   3840
      Width           =   1215
   End
   Begin VB.HScrollBar hsbSize 
      Height          =   255
      LargeChange     =   5
      Left            =   120
      Max             =   50
      Min             =   10
      TabIndex        =   13
      Top             =   3000
      Value           =   20
      Width           =   2655
   End
   Begin VB.Timer tmrRun 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   5400
      Top             =   3840
   End
   Begin VB.Image imgIcon 
      Height          =   480
      Left            =   5160
      Picture         =   "fMain.frx":019A
      Top             =   120
      Width           =   480
   End
   Begin VB.Shape shpBox 
      BorderColor     =   &H000000FF&
      FillColor       =   &H0000FF00&
      FillStyle       =   0  'Solid
      Height          =   495
      Left            =   5160
      Top             =   720
      Width           =   495
   End
   Begin VB.Line linBottom 
      BorderWidth     =   2
      X1              =   8
      X2              =   392
      Y1              =   240
      Y2              =   240
   End
   Begin VB.Label lblName 
      AutoSize        =   -1  'True
      Caption         =   "&Name:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   180
      Width           =   480
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuOpen 
         Caption         =   "&Open..."
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuRecent 
         Caption         =   "One"
         Index           =   0
      End
      Begin VB.Menu mnuRecent 
         Caption         =   "Two"
         Enabled         =   0   'False
         Index           =   1
      End
      Begin VB.Menu mnuLine 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit 
         Caption         =   "E&xit"
         Shortcut        =   +{F5}
      End
   End
   Begin VB.Menu mnuView 
      Caption         =   "&View"
      Begin VB.Menu mnuGrid 
         Caption         =   "Grid"
         Checked         =   -1  'True
      End
   End
End
Attribute VB_Name = "fMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
DefObj A-Z

Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetFocus Lib "user32" () As Long
Private Declare Function SetKeyboardState Lib "user32" (lpKeyState As Any) As Long
Private Declare Function LoadKeyboardLayout Lib "user32" Alias "LoadKeyboardLayoutA" (ByVal pwszKLID As String, ByVal flags As Long) As Long

Private m_lStep                     As Long

Private Sub Form_Initialize()
    Log "form initialize"
End Sub

Private Sub Form_Load()
    Log "form load " & ScaleWidth & " " & ScaleHeight & " " & ScaleMode & " " & Width - ScaleX(ScaleWidth, vbPixels, vbTwips) & " " & Caption
    Log "icon " & Icon.Type & " picture " & imgIcon.Picture.Type & " " & imgIcon.Picture.Width
    ShowControls Me
    cboKind.ListIndex = 1
    tmrRun.Enabled = True
End Sub

Public Sub ShowControls(oForm As Form)
    Dim oControl        As Control
    Dim sText           As String

    On Error GoTo EH
    For Each oControl In oForm.Controls
        sText = oControl.Name & " " & TypeName(oControl)
        sText = sText & " " & oControl.Left & " " & oControl.Top & " " & oControl.Width & " " & oControl.Height
        sText = sText & " " & oControl.Visible & " in " & oControl.Container.Name
        sText = sText & " tab " & oControl.TabIndex
        sText = sText & " " & oControl.TabStop
        sText = sText & " " & oControl.Font.Name & " " & oControl.Font.Size & " " & oControl.Font.Bold
NextControl:
        Log sText
    Next
    Exit Sub
EH:
    sText = sText & " error " & Err.Number
    Resume NextControl
End Sub

Private Sub Form_Resize()
    Log "form resize " & ScaleWidth & " " & ScaleHeight
End Sub

Private Sub Form_Activate()
    Log "form activate " & ActiveControl.Name
End Sub

Private Sub Form_Deactivate()
    Log "form deactivate"
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Log "form key down " & KeyCode & " " & Shift
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Log "form key press " & KeyAscii
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    Log "form key up " & KeyCode & " " & Shift
End Sub

Private Sub Press(ByVal lKey As Long)
    Dim baKeys(0 To 255) As Byte
    Dim lIdx            As Long

    Log "--- key " & lKey
    LoadKeyboardLayout "00000409", 1
    SetKeyboardState baKeys(0)
    PostMessage GetFocus(), &H100, lKey, 1
    PostMessage GetFocus(), &H101, lKey, &HC0000001
    For lIdx = 1 To 5
        DoEvents
    Next
    If Not ActiveControl Is Nothing Then
        Log "active " & ActiveControl.Name
    End If
End Sub

Private Sub ClickMouse(ByVal hWnd As Long, ByVal lX As Long, ByVal lY As Long)
    Dim lIdx            As Long

    Log "--- mouse " & lX & " " & lY
    PostMessage hWnd, &H200, 0, lX + lY * &H10000
    PostMessage hWnd, &H201, 1, lX + lY * &H10000
    PostMessage hWnd, &H202, 0, lX + lY * &H10000
    For lIdx = 1 To 5
        DoEvents
    Next
End Sub

Private Sub tmrRun_Timer()
    Dim lIdx            As Long
    Dim oControl        As Control

    On Error GoTo EH
    tmrRun.Enabled = False
    m_lStep = m_lStep + 1
    Log "=== step " & m_lStep
    Select Case m_lStep
    Case 1
        Press vbKeyTab
        Press vbKeyTab
        Press vbKeyTab
        Press vbKeyTab
        Press vbKeyTab
        Press vbKeyUp
        Press vbKeyDown
        Press vbKeyTab
        Press vbKeySpace
    Case 2
        txtName.SetFocus
        Press vbKeyA
        Press vbKeyReturn
        Press vbKeyEscape
        cmdCancel.Enabled = True
        Press vbKeyEscape
        txtName.Text = "12345678901234"
        txtName.SelStart = 3
        txtName.SelLength = 2
        Log txtName & " " & txtName.SelText
        txtName.SelText = "ab"
        Log txtName & " " & txtName.SelStart
        Log Replace(txtNote, vbCrLf, "|")
    Case 3
        ClickMouse cmdOK.hWnd, 5, 5
        ClickMouse chkDone.hWnd, 5, 5
        ClickMouse optKind(0).hWnd, 5, 5
        ClickMouse picDraw.hWnd, 50, 30
        ClickMouse hWnd, 370, 20
        ClickMouse hWnd, 20, 15
        ClickMouse hWnd, 390, 290
        ClickMouse ucLevel.hWnd, 50, 10
    Case 4
        hsbSize.Value = 30
        chkDone.Value = vbUnchecked
        optKind(2).Value = True
        cmdOK.Value = True
        For lIdx = 0 To cboKind.ListCount - 1
            Log cboKind.List(lIdx) & " " & cboKind.ItemData(lIdx)
        Next
        cboKind.RemoveItem 0
        Log cboKind.ListIndex & " " & cboKind.Text
        cboKind.AddItem "new", 0
        Log cboKind.ListIndex & " " & cboKind.NewIndex & " " & cboKind.ListCount
        cboKind.ListIndex = -1
        cboKind = "new"
        Log cboKind.ListIndex
    Case 5
        lblName.Caption = "Longer name"
        Log lblName.Left & " " & (lblName.Width > 50) & " " & lblName.Height
        lblName.AutoSize = False
        lblName.Caption = "x"
        fraKind.Move 10, 100, 180
        Log fraKind.Left & " " & fraKind.Top & " " & fraKind.Width & " " & fraKind.Height
        Set cmdOK.Container = fraKind
        cmdOK.Move 120, 800
        Log cmdOK.Left & " " & cmdOK.Top & " " & cmdOK.Width & " " & cmdOK.Height & " " & cmdOK.Container.Name
        picDraw.Line (-50, -50)-(0, 0), vbRed
        Log picDraw.CurrentX & " " & picDraw.CurrentY & " " & Hex$(picDraw.Point(-25, -25)) & " " & Hex$(picDraw.Point(25, 25))
        picDraw.Line (10, 10)-Step(20, 20), vbBlue, BF
        Log picDraw.CurrentX & " " & picDraw.CurrentY & " " & Hex$(picDraw.Point(25, 25))
        picDraw.Circle (-25, 25), 15, vbGreen
        picDraw.PSet Step(5, 5)
        Log picDraw.CurrentX & " " & picDraw.CurrentY
        CurrentX = 10
        CurrentY = 200
        Print "a"; 5; "b",
        Print -1
        Log CurrentX & " " & CurrentY
        Print Tab(5); "x"; Spc(3); "y"
        Log CurrentX & " " & CurrentY - TextHeight("x")
        Log TextWidth("Hello") & " " & TextHeight("Hello") & " " & TextWidth("Hello" & vbCrLf & "longer text")
        Line (10, 200)-(20, 205), , B
        Log CurrentX & " " & CurrentY & " " & Hex$(Point(10, 200)) & " " & Hex$(Point(20, 205)) & " " & Hex$(Point(15, 202))
        Log linBottom.X1 & " " & linBottom.Y1 & " " & linBottom.X2 & " " & linBottom.Y2
        Log shpBox.Left & " " & shpBox.Top & " " & shpBox.Shape & " " & shpBox.FillColor
    Case 6
        Log mnuFile.Caption & " " & mnuRecent(1).Enabled & " " & mnuRecent.Count & " " & mnuRecent.LBound & " " & mnuRecent.UBound
        mnuGrid.Checked = Not mnuGrid.Checked
        Log mnuGrid.Checked
        Log optKind.LBound & " " & optKind.UBound & " " & optKind.Count
        For Each oControl In optKind
            Log oControl.Index & " " & oControl.Caption & " " & oControl.Value
        Next
        ucLevel.Value = 7
        Log ucLevel.Max & " " & ucLevel.Value & " " & ucLevel.Tag & " " & ucLevel.Width
        ucLevel.Width = 80
        ucLevel.Enlarge
        Log "size " & ucLevel.Width & " " & ucLevel.Height
        ucLevel.Visible = False
        ucLevel.Visible = True
    Case 7
        fAsk.Caption = "Question"
        fAsk.Show vbModal
        Log "answer " & fAsk.Answer
        Log "forms " & Forms.Count
        Unload fAsk
        Log "forms " & Forms.Count
        Log "again " & fAsk.txtAnswer & " " & Forms.Count
        Unload fAsk
        Set fAsk = Nothing
    Case Else
        Unload Me
        Exit Sub
    End Select
    tmrRun.Enabled = True
    Exit Sub
EH:
    Log "error " & Err.Number & " " & Err.Description
    Resume Next
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Log "form mouse down " & Button & " " & X & " " & Y
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Log "form mouse up " & Button & " " & X & " " & Y
End Sub

Private Sub Form_Click()
    Log "form click"
End Sub

Private Sub imgIcon_Click()
    Log "image click"
End Sub

Private Sub imgIcon_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Log "image mouse up " & X & " " & Y
End Sub

Private Sub lblName_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Log "label mouse down " & X & " " & Y
End Sub

Private Sub lblName_Click()
    Log "label click"
End Sub

Private Sub picDraw_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Log "picture mouse down " & Round(X) & " " & Round(Y)
End Sub

Private Sub picDraw_Click()
    Log "picture click"
End Sub

Private Sub cmdOK_Click()
    Log "OK click"
End Sub

Private Sub cmdOK_GotFocus()
    Log "OK got focus"
End Sub

Private Sub cmdOK_LostFocus()
    Log "OK lost focus"
End Sub

Private Sub cmdOK_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Log "OK mouse down " & X & " " & Y
End Sub

Private Sub cmdOK_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Log "OK mouse up"
End Sub

Private Sub cmdCancel_Click()
    Log "cancel click"
End Sub

Private Sub txtName_Change()
    Log "name change " & txtName.Text
End Sub

Private Sub txtName_GotFocus()
    Log "name got focus"
End Sub

Private Sub txtName_LostFocus()
    Log "name lost focus"
End Sub

Private Sub txtName_KeyDown(KeyCode As Integer, Shift As Integer)
    Log "name key down " & KeyCode
End Sub

Private Sub txtName_KeyPress(KeyAscii As Integer)
    Log "name key press " & KeyAscii
    KeyAscii = Asc(UCase$(Chr$(KeyAscii)))
End Sub

Private Sub optKind_Click(Index As Integer)
    Log "option click " & Index & " " & optKind(Index).Value
End Sub

Private Sub chkDone_Click()
    Log "check click " & chkDone.Value
End Sub

Private Sub cboKind_Click()
    Log "combo click " & cboKind.ListIndex & " " & cboKind.Text
End Sub

Private Sub hsbSize_Change()
    Log "scroll change " & hsbSize.Value
End Sub

Private Sub ucLevel_Changed(ByVal Value As Long)
    Log "level changed " & Value
End Sub

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Log "form query unload " & UnloadMode
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Log "form unload"
End Sub

Private Sub Form_Terminate()
    Log "form terminate"
End Sub
