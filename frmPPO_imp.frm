VERSION 5.00
Begin VB.Form frmPPO_imp 
   Caption         =   "Form1"
   ClientHeight    =   7485
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12255
   LinkTopic       =   "Form1"
   ScaleHeight     =   7485
   ScaleWidth      =   12255
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAddPPO 
      Caption         =   "Add PPOs"
      Height          =   615
      Left            =   3240
      TabIndex        =   15
      Top             =   6600
      Width           =   1455
   End
   Begin VB.Frame Frame2 
      BorderStyle     =   0  'None
      Height          =   1335
      Left            =   840
      TabIndex        =   13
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
         TabIndex        =   14
         Top             =   240
         Width           =   6015
      End
   End
   Begin VB.VScrollBar VScroll1 
      Height          =   3135
      LargeChange     =   500
      Left            =   11880
      SmallChange     =   100
      TabIndex        =   12
      Top             =   1680
      Width           =   255
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   3855
      Left            =   120
      TabIndex        =   3
      Top             =   1200
      Width           =   11535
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
         Left            =   3120
         TabIndex        =   9
         Text            =   "Outbound PPO"
         Top             =   240
         Width           =   1455
      End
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
         Left            =   4800
         TabIndex        =   8
         Text            =   "BLI PPO"
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox txtChkExt 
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
         Left            =   6000
         TabIndex        =   7
         Text            =   "External DB"
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtEff 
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
         Left            =   7440
         TabIndex        =   6
         Text            =   "Eff Date"
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox txtLookUp 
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
         Left            =   8520
         TabIndex        =   5
         Text            =   "Lookup Type"
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtOrig 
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
         Left            =   9960
         TabIndex        =   4
         Text            =   "Keep Orig HCP"
         Top             =   240
         Width           =   1455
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
         Left            =   -120
         TabIndex        =   11
         Top             =   240
         Width           =   1215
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
         Left            =   1560
         TabIndex        =   10
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Skip this File"
      Height          =   615
      Left            =   6000
      TabIndex        =   2
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton Command2 
      Caption         =   "End Program"
      Height          =   615
      Left            =   8640
      TabIndex        =   1
      Top             =   6600
      Width           =   1455
   End
   Begin VB.CommandButton Help 
      Caption         =   "Help"
      Height          =   615
      Left            =   480
      TabIndex        =   0
      Top             =   6600
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   $"frmPPO_imp.frx":0000
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   1095
      Left            =   1080
      TabIndex        =   16
      Top             =   5400
      Width           =   9495
   End
End
Attribute VB_Name = "frmPPO_imp"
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
Dim InPPO, InClient, OutPPO, BLIPPO, ChkExt, Eff, LookUp, OrigHCP As String
Dim ii As Integer
'
'ii = 1
'While ii <= cntPPO
'    InClient = frmPPO_imp.lblClient(ii).Caption
'    InPPO = frmPPO_imp.lblInboundPPO(ii).Caption
'    OutPPO = frmPPO_imp.txtOutboundPPO(ii).Text
'    BLIPPO = frmPPO_imp.txtBLIPPO(ii).Text
'    ChkExt = frmPPO_imp.txtChkExt(ii).Text
'    Eff = frmPPO_imp.txtEff(ii).Text
'    LookUp = frmPPO_imp.txtLookUp(ii).Text
'    OrigHCP = frmPPO_imp.txtOrig(ii).Text
'
'    strQuery = "INSERT INTO PPO_xref (Inbound_PPO_Code, Client_Code, Outbound_PPO_Code, BLI_PPO_Code, CheckExternal, Eff_Date, Lookup_Type, Orig_HCP04) " & _
'        "VALUES ('" & InPPO & "','" & InClient & "','" & OutPPO & "','" & BLIPPO & "','" & ChkExt & "','" & Eff & "','" & LookUp & "','" & OrigHCP & "')"
'    x = ExecuteSQL2(strQuery, spErr, sqlRow)
'    ii = ii + 1
'Wend


Unload frmPPO_imp
End Sub

Private Sub Command1_Click()
    flgAbort = "S"
    Unload frmPPO_imp
End Sub

Private Sub Command2_Click()
    flgAbort = "E"
    Unload frmPPO_imp
End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsPPOUn As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

PlaySound ByVal "hgotohell.wav", 0&, SND_ASYNC

ii = 1
strQuery = "SELECT DISTINCT a.PPO_Code AS Inbound_PPo_code, a.Client_Code as Client_Code " & _
"FROM inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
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
    
    Load txtChkExt(ii)
    txtChkExt(ii).Top = txtChkExt(ii - 1).Top + 1.5 * txtChkExt(0).Height
    txtChkExt(ii).Left = txtChkExt(0).Left
    txtChkExt(ii).Text = ""
    txtChkExt(ii).BackColor = vbWindowBackground
    txtChkExt(ii).BorderStyle = 1
    txtChkExt(ii).Appearance = 1
    txtChkExt(ii).Width = 1000
    txtChkExt(ii).Visible = True
    
    Load txtEff(ii)
    txtEff(ii).Top = txtEff(ii - 1).Top + 1.5 * txtEff(0).Height
    txtEff(ii).Left = txtEff(0).Left
    txtEff(ii).Text = ""
    txtEff(ii).BackColor = vbWindowBackground
    txtEff(ii).BorderStyle = 1
    txtEff(ii).Appearance = 1
    txtEff(ii).Width = 1000
    txtEff(ii).Visible = True
        
    Load txtLookUp(ii)
    txtLookUp(ii).Top = txtLookUp(ii - 1).Top + 1.5 * txtLookUp(0).Height
    txtLookUp(ii).Left = txtLookUp(0).Left
    txtLookUp(ii).Text = ""
    txtLookUp(ii).BackColor = vbWindowBackground
    txtLookUp(ii).BorderStyle = 1
    txtLookUp(ii).Appearance = 1
    txtLookUp(ii).Width = 1000
    txtLookUp(ii).Visible = True
    
    Load txtOrig(ii)
    txtOrig(ii).Top = txtOrig(ii - 1).Top + 1.5 * txtOrig(0).Height
    txtOrig(ii).Left = txtOrig(0).Left
    txtOrig(ii).Text = ""
    txtOrig(ii).BackColor = vbWindowBackground
    txtOrig(ii).BorderStyle = 1
    txtOrig(ii).Appearance = 1
    txtOrig(ii).Width = 1000
    txtOrig(ii).Visible = True
    
    ii = ii + 1
    rsPPOUn.MoveNext
Wend
cntPPO = ii - 1

End Sub

Private Sub Text1_Change(Index As Integer)

End Sub

Private Sub Help_Click()
Unmatched_PPO_Help.Show 1
End Sub

Private Sub VScroll1_Change()
    Frame1.Top = 1600 - VScroll1.Value
End Sub


