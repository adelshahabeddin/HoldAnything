VERSION 5.00
Begin VB.Form frmPPO_old 
   Caption         =   "SureHit Slim - Unmatched PPO Acronyms"
   ClientHeight    =   6270
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9465
   LinkTopic       =   "Form3"
   ScaleHeight     =   6270
   ScaleWidth      =   9465
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "End Program"
      Height          =   615
      Left            =   5760
      TabIndex        =   10
      Top             =   4920
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Skip this File"
      Height          =   615
      Left            =   3720
      TabIndex        =   9
      Top             =   4920
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   3135
      Left            =   240
      TabIndex        =   4
      Top             =   1440
      Width           =   7695
      Begin VB.TextBox txtBLIPPO 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   0
         Left            =   5760
         TabIndex        =   8
         Text            =   "BLI PPO"
         Top             =   240
         Width           =   1695
      End
      Begin VB.TextBox txtOutboundPPO 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   0
         Left            =   3840
         TabIndex        =   5
         Text            =   "Outbound PPO"
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label lblInboundPPO 
         Caption         =   "Inbound PPO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   0
         Left            =   2160
         TabIndex        =   7
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblClient 
         Alignment       =   1  'Right Justify
         Caption         =   "Client Code"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   0
         Left            =   0
         TabIndex        =   6
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.VScrollBar VScroll1 
      Height          =   3135
      LargeChange     =   500
      Left            =   8160
      SmallChange     =   100
      TabIndex        =   3
      Top             =   1560
      Width           =   255
   End
   Begin VB.Frame Frame2 
      BorderStyle     =   0  'None
      Height          =   1335
      Left            =   360
      TabIndex        =   1
      Top             =   0
      Width           =   8415
      Begin VB.Label lblTitle 
         Alignment       =   2  'Center
         Caption         =   "Unmatched PPO Acronyms"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   615
         Left            =   960
         TabIndex        =   2
         Top             =   240
         Width           =   6015
      End
   End
   Begin VB.CommandButton cmdAddPPO 
      Caption         =   "Add PPOs"
      Height          =   615
      Left            =   1560
      TabIndex        =   0
      Top             =   4920
      Width           =   1455
   End
End
Attribute VB_Name = "frmPPO_old"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function PlaySound Lib "winmm.dll" Alias "PlaySoundA" _
    (lpData As Any, _
    ByVal hModule As Long, _
    ByVal dwFlags As Long) As Long

Const SND_ASYNC = &H1 'play asynchronously


Private Sub cmdAddPPO_Click()
Dim strQuery  As String
Dim InPPO, InClient, OutPPO, BLIPPO As String
Dim ii As Integer

ii = 1
While ii <= cntPPO
    InClient = frmPPO.lblClient(ii).Caption
    InPPO = frmPPO.lblInboundPPO(ii).Caption
    OutPPO = frmPPO.txtOutboundPPO(ii).Text
    BLIPPO = frmPPO.txtBLIPPO(ii).Text

    strQuery = "INSERT INTO PPO_xref (Inbound_PPO_Code, Client_Code, Outbound_PPO_Code, BLI_PPO_Code) " & _
        "VALUES ('" & InPPO & "','" & InClient & "','" & OutPPO & "','" & BLIPPO & "')"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    ii = ii + 1
Wend
Unload frmPPO
End Sub

Private Sub Command1_Click()
    flgAbort = "S"
    Unload frmPPO
End Sub

Private Sub Command2_Click()
    flgAbort = "E"
    Unload frmPPO
End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsPPOUn As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

PlaySound ByVal "hgotohell.wav", 0&, SND_ASYNC

ii = 1
strQuery = "SELECT DISTINCT a.PPO_Code AS Inbound_PPo_code, a.Client_Code as Client_Code " & _
"FROM Outbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code))"

rsPPOUn.Open strQuery, shConn, adOpenStatic, adLockOptimistic

theRows = rsPPOUn.RecordCount
    
While Not rsPPOUn.EOF

    Load lblClient(ii)
    lblClient(ii).Top = lblClient(ii - 1).Top + 1.5 * lblClient(0).Height
    lblClient(ii).Left = lblClient(0).Left
    lblClient(ii).Caption = rsPPOUn(1)
    lblClient(ii).Visible = True
    
    Load lblInboundPPO(ii)
    lblInboundPPO(ii).Top = lblInboundPPO(ii - 1).Top + 1.5 * lblInboundPPO(0).Height
    lblInboundPPO(ii).Left = lblInboundPPO(0).Left
    lblInboundPPO(ii).Caption = rsPPOUn(0)
    lblInboundPPO(ii).Visible = True

    
    Load txtOutboundPPO(ii)
    txtOutboundPPO(ii).Top = txtOutboundPPO(ii - 1).Top + 1.5 * txtOutboundPPO(0).Height
    txtOutboundPPO(ii).Left = txtOutboundPPO(0).Left
    txtOutboundPPO(ii).Text = ""
    txtOutboundPPO(ii).BackColor = vbWindowBackground
    txtOutboundPPO(ii).BorderStyle = 1
    txtOutboundPPO(ii).Appearance = 1
    txtOutboundPPO(ii).Width = 1000
    txtOutboundPPO(ii).Visible = True
    
    Load txtBLIPPO(ii)
    txtBLIPPO(ii).Top = txtBLIPPO(ii - 1).Top + 1.5 * txtBLIPPO(0).Height
    txtBLIPPO(ii).Left = txtBLIPPO(0).Left
    txtBLIPPO(ii).Text = ""
    txtBLIPPO(ii).BackColor = vbWindowBackground
    txtBLIPPO(ii).BorderStyle = 1
    txtBLIPPO(ii).Appearance = 1
    txtBLIPPO(ii).Width = 1000
    txtBLIPPO(ii).Visible = True
    
    ii = ii + 1
    rsPPOUn.MoveNext
Wend
cntPPO = ii - 1

End Sub

Private Sub VScroll1_Change()
    Frame1.Top = 1600 - VScroll1.Value
End Sub
