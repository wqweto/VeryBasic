VERSION 5.00
Object = "*\Acontrols.vbp"
Begin VB.Form fGroup 
   Caption         =   "Group"
   ClientHeight    =   2400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3600
   LinkTopic       =   "Form1"
   ScaleHeight     =   2400
   ScaleWidth      =   3600
   Begin Gauges.ucGauge ucOne 
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   529
      Value           =   40
      Style           =   7
   End
   Begin Gauges.ucGauge ucMany 
      Height          =   300
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   529
   End
   Begin Gauges.ucGauge ucMany 
      Height          =   300
      Index           =   1
      Left            =   120
      TabIndex        =   2
      Top             =   1080
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   529
      Value           =   3
   End
End
Attribute VB_Name = "fGroup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'--- a form in VB6 can have a member with this name
Public Property Get Form() As Collection
    Set Form = New Collection
End Property

Private Sub Form_Load()
    Dim oItem           As cItem
    Dim oOther          As ShopRules.cItem
    Dim oRules          As New cRules
    Dim oExt            As VBControlExtender
    Dim ucNew           As Gauges.ucGauge

    Total = Total + 1
    Log ucOne.Value & " " & ucOne.Style & " " & (ucOne.Style = gsRound) & " " & ucOne.Left & " " & ucOne.Width
    ucOne.Value = 250
    ucMany(1).Value = ucMany(1).Value + 1
    ucMany(0).Value = 9
    Log ucOne.Describe & ", " & ucMany(1).Describe & ", " & TypeName(ucOne)
    Log Replace("a-b", "-", "+") & " " & Total
    Set oItem = New cItem
    Set oOther = oRules.MakeItem
    Log oItem.Describe & ", " & oOther.Describe
    Log CreateObject("Shop" & "Named.cNamed").Describe & " " & TypeName(CreateObject("ShopRules.cItem"))
    Set oExt = Controls.Add("Gauges" & ".ucGauge", "ucNew")
    oExt.Move 120, 1500, 900, 300
    oExt.Visible = True
    oExt.object.Value = 77
    Set ucNew = oExt.object
    Log oExt.Name & " " & oExt.Width & " " & ucNew.Value & " " & ucNew.Describe & " " & (TypeOf oExt Is VBControlExtender) & " " & TypeName(Controls("ucNew"))
    Log FormatLimit(5) & " " & ShopRules.FormatLimit(6) & " " & Me.Form.Count
    Unload Me
End Sub

Private Sub ucMany_Changed(Index As Integer, ByVal Value As Long)
    Log "changed " & Index & " " & Value
End Sub

Private Sub ucOne_Changed(ByVal Value As Long)
    Log "changed " & Value
End Sub
