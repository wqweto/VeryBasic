VERSION 5.00
Begin {AC0714F6-3D04-11D1-AE7D-00A0C90F26F4} Connect 
   ClientHeight    =   6105
   ClientLeft      =   1740
   ClientTop       =   1545
   ClientWidth     =   6495
   _ExtentX        =   11456
   _ExtentY        =   10769
   _Version        =   393216
   Description     =   "A test"
   DisplayName     =   "Test"
   AppName         =   "Visual Basic"
   AppVer          =   "Visual Basic 6.0"
   LoadName        =   "None"
   RegLocation     =   "HKEY_CURRENT_USER\Software\Microsoft\Visual Basic\6.0"
End
Attribute VB_Name = "Connect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Sub AddinInstance_Initialize()
    Log "initialize"
End Sub

Private Sub AddinInstance_OnConnection(ByVal Application As Object, ByVal ConnectMode As AddInDesignerObjects.ext_ConnectMode, ByVal AddInInst As Object, custom() As Variant)
    Log "connected " & (Application Is Nothing) & " " & ConnectMode & " " & UBound(custom)
End Sub

Private Sub AddinInstance_OnDisconnection(ByVal RemoveMode As AddInDesignerObjects.ext_DisconnectMode, custom() As Variant)
    Log "disconnected " & RemoveMode
End Sub

Private Sub AddinInstance_Terminate()
    Log "terminate"
End Sub