VERSION 5.00
Begin {78E93846-85FD-11D0-8487-00A0C90DC8A9} rptItems 
   Caption         =   "Items"
   ClientHeight    =   6000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8000
   StartUpPosition =   2  'CenterScreen
   _ExtentX        =   14111
   _ExtentY        =   10583
   _Version        =   393216
   _DesignerVersion=   100684101
   ReportWidth     =   7000
   BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   GridX           =   1
   GridY           =   1
   LeftMargin      =   1440
   RightMargin     =   1440
   TopMargin       =   1440
   BottomMargin    =   1440
   NumSections     =   3
   SectionCode0    =   2
   BeginProperty Section0 {1C13A8E0-A0B6-11D0-848E-00A0C90DC8A9} 
      _Version        =   393216
      Name            =   "Header"
      Object.Height          =   500
      NumControls     =   1
      ItemType0       =   3
      BeginProperty Item0 {1C13A8E1-A0B6-11D0-848E-00A0C90DC8A9} 
         _Version        =   393216
         Name            =   "labTitle"
         Object.Left            =   100
         Object.Top             =   100
         Object.Width           =   3000
         Object.Height          =   285
         Object.Caption         =   "Items ""of"" today"
      EndProperty
   EndProperty
   SectionCode1    =   4
   BeginProperty Section1 {1C13A8E0-A0B6-11D0-848E-00A0C90DC8A9} 
      _Version        =   393216
      Name            =   "Detail"
      Object.Height          =   350
      NumControls     =   2
      ItemType0       =   4
      BeginProperty Item0 {1C13A8E2-A0B6-11D0-848E-00A0C90DC8A9} 
         _Version        =   393216
         Name            =   "txtName"
         Object.Left            =   100
         Object.Top             =   20
         Object.Width           =   3000
         Object.Height          =   285
         DataField       =   "Name"
      EndProperty
      ItemType1       =   4
      BeginProperty Item1 {1C13A8E2-A0B6-11D0-848E-00A0C90DC8A9} 
         _Version        =   393216
         Name            =   "txtPrice"
         Object.Left            =   3200
         Object.Top             =   20
         Object.Width           =   1500
         Object.Height          =   285
         DataField       =   "Price"
      EndProperty
   EndProperty
   SectionCode2    =   7
   BeginProperty Section2 {1C13A8E0-A0B6-11D0-848E-00A0C90DC8A9} 
      _Version        =   393216
      Name            =   "Footer"
      Object.Height          =   500
      NumControls     =   1
      ItemType0       =   5
      BeginProperty Item0 {1C13A8E3-A0B6-11D0-848E-00A0C90DC8A9} 
         _Version        =   393216
         Name            =   "fncTotal"
         Object.Left            =   3200
         Object.Top             =   100
         Object.Width           =   1500
         Object.Height          =   285
         DataField       =   "Price"
         FunctionType    =   0
      EndProperty
   EndProperty
End
Attribute VB_Name = "rptItems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub DataReport_Initialize()
    Log "initialize " & Caption
End Sub

Private Sub DataReport_Activate()
    Log "activate"
End Sub

Private Sub DataReport_QueryClose(Cancel As Integer, CloseMode As Integer)
    Log "query close " & Cancel & " " & CloseMode
End Sub

Private Sub DataReport_Terminate()
    Log "terminate"
End Sub

Public Property Get LabelText() As String
    LabelText = Sections("Header").Controls("labTitle").Caption
End Property