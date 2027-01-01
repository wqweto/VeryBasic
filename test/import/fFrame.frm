VERSION 5.00
Begin VB.MDIForm fFrame 
   BackColor       =   &H8000000C&
   Caption         =   "Frame"
   ClientHeight    =   6000
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   9000
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox picTop 
      Align           =   1  'Align Top
      Height          =   500
      Left            =   0
      ScaleHeight     =   440
      ScaleWidth      =   8940
      TabIndex        =   0
      Top             =   0
      Width           =   9000
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   600
      Top             =   1200
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuNew 
         Caption         =   "&New"
         Shortcut        =   ^N
      End
   End
   Begin VB.Menu mnuWindow 
      Caption         =   "&Window"
      WindowList      =   -1  'True
      Begin VB.Menu mnuCascade 
         Caption         =   "&Cascade"
      End
   End
End
Attribute VB_Name = "fFrame"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function GetMenu Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetSubMenu Lib "user32" (ByVal hMenu As Long, ByVal nPos As Long) As Long
Private Declare Function GetMenuItemCount Lib "user32" (ByVal hMenu As Long) As Long
Private Declare Function GetMenuString Lib "user32" Alias "GetMenuStringA" (ByVal hMenu As Long, ByVal wIDItem As Long, ByVal lpString As String, ByVal nMaxCount As Long, ByVal wFlag As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private m_lStep As Long
Private m_cDocs As New Collection

Private Function ListMenu(ByVal hMenu As Long) As String
    Dim lIdx As Long
    Dim sText As String
    Dim lSize As Long
    For lIdx = 0 To GetMenuItemCount(hMenu) - 1
        sText = String$(100, 0)
        lSize = GetMenuString(hMenu, lIdx, sText, 100, &H400)
        ListMenu = ListMenu & "[" & Left$(sText, lSize) & "]"
    Next
End Function

Private Sub Note(sWhat As String)
    Dim sActive As String
    If ActiveForm Is Nothing Then sActive = "none" Else sActive = ActiveForm.Caption
    Log sWhat & ": active " & sActive & ", forms " & Forms.Count & ", menu " & ListMenu(GetMenu(hwnd))
End Sub

Private Sub NewDoc()
    Dim oDoc As New fChild
    oDoc.Caption = "Doc " & m_cDocs.Count + 1
    oDoc.Show
    m_cDocs.Add oDoc
End Sub

Private Sub MDIForm_Activate()
    Log "frame activate"
End Sub

Private Sub MDIForm_Load()
    Log "frame load " & ScaleWidth \ 100 & " " & Width \ 100 & " " & (ScaleHeight < Height - 1000) & " " & AutoShowChildren
    Timer1.Enabled = True
End Sub

Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Log "frame query " & UnloadMode
End Sub

Private Sub MDIForm_Resize()
    Log "frame resize " & WindowState
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
    Log "frame unload"
End Sub

Private Sub mnuNew_Click()
    NewDoc
End Sub

Private Sub Timer1_Timer()
    Dim oDoc As fChild
    On Error GoTo EH
    m_lStep = m_lStep + 1
    Log "--- step " & m_lStep
    Select Case m_lStep
    Case 1
        Note "empty"
        NewDoc
        Note "one"
        NewDoc
        Note "two"
        Log "text " & ActiveForm.Text1.Text & " " & ActiveForm.MDIChild & " " & TypeName(ActiveForm) & " " & TypeName(Screen.ActiveForm) & " " & (TypeOf ActiveForm Is fChild)
    Case 2
        Arrange vbCascade
        Set oDoc = m_cDocs(1)
        Log "place " & oDoc.Left & " " & oDoc.Top
        oDoc.Move 300, 450, 3000, 2400
        Log "place " & oDoc.Left & " " & oDoc.Top & " " & oDoc.Width & " " & oDoc.Height
        oDoc.SetFocus
        Note "focus"
        oDoc.WindowState = vbMaximized
        Note "max"
        Log "states " & m_cDocs(1).WindowState & " " & m_cDocs(2).WindowState
        oDoc.WindowState = vbNormal
    Case 3
        SendMessage hwnd, &H117, GetSubMenu(GetMenu(hwnd), 1), 1
        Log "list " & ListMenu(GetSubMenu(GetMenu(hwnd), 1))
        m_cDocs(2).Hide
        Note "hidden"
        Unload m_cDocs(1)
        Note "unloaded"
        m_cDocs(2).Show
        Note "shown"
    Case 4
        fChild.Tag = "x"
        Note "default"
        Arrange vbTileHorizontal
        fChild.Show vbModal
    Case 5
        Timer1.Enabled = False
        Unload Me
    End Select
    Exit Sub
EH:
    Log "error " & Err.Number & " " & Err.Description
End Sub