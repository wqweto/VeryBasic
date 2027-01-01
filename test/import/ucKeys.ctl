VERSION 5.00
Begin VB.UserControl ucKeys 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
   DefaultCancel   =   -1  'True
   ScaleHeight     =   600
   ScaleWidth      =   1200
End
Attribute VB_Name = "ucKeys"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'--- the text box inside is a window that only Windows knows, as in many user controls
Option Explicit

Private Const WS_CHILD                      As Long = &H40000000
Private Const WS_VISIBLE                    As Long = &H10000000

Private Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExA" (ByVal dwExStyle As Long, ByVal lpClassName As String, ByVal lpWindowName As String, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByVal lpParam As Long) As Long
Private Declare Function SetFocusTo Lib "user32" Alias "SetFocus" (ByVal hWnd As Long) As Long

Private m_hWnd              As Long

Public Sub ShowState(sPlace As String)
    Log Ambient.DisplayName & " " & sPlace & ": frozen " & UserControl.EventsFrozen & ", default " & Ambient.DisplayAsDefault
End Sub

Public Sub ShowParent()
    Dim oParent         As VBRUN.ParentControls
    Dim oItem           As Object

    Set oParent = UserControl.ParentControls
    oParent.ParentControlsType = vbExtender
    Log TypeName(oParent) & " " & oParent.Count & " " & (UserControl.ParentControls.ParentControlsType = vbExtender)
    For Each oItem In oParent
        Log "  " & oItem.Name & " " & (TypeOf oItem Is VBControlExtender)
    Next
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    If Not g_bEnds Then
        ShowState "ReadProperties"
    End If
    m_hWnd = CreateWindowEx(0, "EDIT", "", WS_CHILD Or WS_VISIBLE, 0, 0, 60, 20, UserControl.hWnd, 0, App.hInstance, 0)
End Sub

Private Sub UserControl_GotFocus()
    SetFocusTo m_hWnd
End Sub

Private Sub UserControl_AccessKeyPress(KeyAscii As Integer)
    Log Ambient.DisplayName & " pressed " & KeyAscii
End Sub
