VERSION 5.00
Begin VB.Form frmSpec 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SureHit Slim - Unmatched Specialty Codes"
   ClientHeight    =   6750
   ClientLeft      =   -15
   ClientTop       =   375
   ClientWidth     =   10605
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6750
   ScaleWidth      =   10605
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAddSpec 
      Caption         =   "Add Specs"
      Height          =   615
      Left            =   1920
      TabIndex        =   6
      Top             =   4920
      Width           =   1455
   End
   Begin VB.Frame Frame2 
      BorderStyle     =   0  'None
      Height          =   1335
      Left            =   720
      TabIndex        =   4
      Top             =   0
      Width           =   8415
      Begin VB.Label lblTitle 
         Alignment       =   2  'Center
         Caption         =   "Unmatched Specialty Codes"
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
         Left            =   0
         TabIndex        =   5
         Top             =   240
         Width           =   7575
      End
   End
   Begin VB.VScrollBar VScroll1 
      Height          =   3135
      LargeChange     =   500
      Left            =   8520
      SmallChange     =   100
      TabIndex        =   3
      Top             =   1560
      Width           =   255
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   59550
      Left            =   600
      TabIndex        =   0
      Top             =   1440
      Width           =   7695
      Begin VB.CommandButton Command2 
         Caption         =   "End Program"
         Height          =   615
         Left            =   5520
         TabIndex        =   10
         Top             =   3480
         Width           =   1335
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Skip this File"
         Height          =   615
         Left            =   3480
         TabIndex        =   9
         Top             =   3480
         Width           =   1335
      End
      Begin VB.TextBox txtInboundPPO 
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
         Left            =   2040
         TabIndex        =   8
         Text            =   "Inbound PPO"
         Top             =   240
         Width           =   1575
      End
      Begin VB.TextBox txtOutboundSpec 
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
         TabIndex        =   1
         Text            =   "Outbound Spec"
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label lblInboundSpec 
         Caption         =   "Inbound Spec"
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
         TabIndex        =   7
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
         Left            =   0
         TabIndex        =   2
         Top             =   240
         Width           =   1575
      End
   End
End
Attribute VB_Name = "frmSpec"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function PlaySound Lib "winmm.dll" Alias "PlaySoundA" _
    (lpData As Any, _
    ByVal hModule As Long, _
    ByVal dwFlags As Long) As Long

Const SND_ASYNC = &H1 'play asynchronously


Private Sub cmdAddSpec_Click()
Dim strQuery  As String
Dim InPPO, InClient, InSpec, OutSpec As String
Dim ii As Integer
Dim myDate As Date
myDate = Format(Now, "mm/dd/yyyy")
ii = 1
While ii <= cntSpec
    InClient = frmSpec.lblClient(ii).Caption
    InPPO = frmSpec.txtInboundPPO(ii).Text
    InSpec = frmSpec.lblInboundSpec(ii).Caption
    OutSpec = frmSpec.txtOutboundSpec(ii).Text
    ' GS - 10/2/2007 - REMOVED SPEC_PPO_CODE FROM THE TABLE AND THIS STATEMENT
    'strQuery = "INSERT INTO Specialty_Code (Spec_Inbound_Spec, Spec_Client_Code, Spec_PPO_Code, Spec_Outbound_Spec) " & _
    '    "VALUES ('" & InSpec & "','" & InClient & "','" & InPPO & "','" & OutSpec & "')"
    ' GS - 10/2/2007 - END
    
    strQuery = "INSERT INTO Specialty_Code (Spec_Inbound_Spec, Spec_Client_Code, Spec_Outbound_Spec,Add_Date ) " & _
        "VALUES ('" & InSpec & "','" & InClient & "','" & OutSpec & "', '" & myDate & "')"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    ii = ii + 1
Wend
Unload frmSpec
End Sub

Private Sub Command1_Click()
    flgAbort = "S"
    Unload frmSpec
End Sub

Private Sub Command2_Click()
    flgAbort = "E"
    Unload frmSpec
End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsSpecUn As New ADODB.Recordset
Dim strQuery  As String

'20130613 - taking out the sound
'PlaySound ByVal "moron.wav", 0&, SND_ASYNC

ii = 1
'GS - 10/2/2007 - REMOVED SPEC_PPO_CODE
'strQuery = "select * from (Select distinct spec_code, client_code, ppo_code FROM Outbound_EDI_Providers " & _
'    "left JOIN Specialty_code ON Spec_Code = Spec_Inbound_Spec " & _
'    "AND client_code = spec_client_code AND ppo_code = spec_ppo_code where spec_client_code is null) a " & _
'    "where len(a.Spec_Code)<>0 ORDER BY a.spec_code, a.ppo_code"
' GS 10/2/2007 - END

strQuery = "select * from (Select distinct spec_code, client_code, ppo_code FROM " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers " & _
    "left JOIN Specialty_code ON Spec_Code = Spec_Inbound_Spec " & _
    "AND client_code = spec_client_code where spec_client_code is null) a " & _
    "where len(a.Spec_Code) > 2 ORDER BY a.spec_code, a.ppo_code"
    '20131018 - where where len(a.Spec_Code)<>0 changed to > 2

rsSpecUn.Open strQuery, shConn, adOpenStatic, adLockOptimistic

theRows = rsSpecUn.RecordCount
    
While Not rsSpecUn.EOF

    Load lblClient(ii)
    lblClient(ii).Top = lblClient(ii - 1).Top + 1.5 * lblClient(0).Height
    lblClient(ii).Left = lblClient(0).Left
    lblClient(ii).Caption = rsSpecUn(1)
    lblClient(ii).Visible = True
    
    Load txtInboundPPO(ii)
    txtInboundPPO(ii).Top = txtInboundPPO(ii - 1).Top + 1.5 * txtInboundPPO(0).Height
    txtInboundPPO(ii).Left = txtInboundPPO(0).Left
    txtInboundPPO(ii).Text = rsSpecUn(2)
    txtInboundPPO(ii).BackColor = vbWindowBackground
    txtInboundPPO(ii).BorderStyle = 1
    txtInboundPPO(ii).Appearance = 1
    txtInboundPPO(ii).Width = 1000
    txtInboundPPO(ii).Visible = True

    
    Load lblInboundSpec(ii)
    lblInboundSpec(ii).Top = lblInboundSpec(ii - 1).Top + 1.5 * lblInboundSpec(0).Height
    lblInboundSpec(ii).Left = lblInboundSpec(0).Left
    lblInboundSpec(ii).Caption = rsSpecUn(0)
    lblInboundSpec(ii).Visible = True
    
    Load txtOutboundSpec(ii)
    txtOutboundSpec(ii).Top = txtOutboundSpec(ii - 1).Top + 1.5 * txtOutboundSpec(0).Height
    txtOutboundSpec(ii).Left = txtOutboundSpec(0).Left
    txtOutboundSpec(ii).Text = ""
    txtOutboundSpec(ii).BackColor = vbWindowBackground
    txtOutboundSpec(ii).BorderStyle = 1
    txtOutboundSpec(ii).Appearance = 1
    txtOutboundSpec(ii).Width = 1000
    txtOutboundSpec(ii).Visible = True
    
    ii = ii + 1
    rsSpecUn.MoveNext
Wend
cntSpec = ii - 1
End Sub

Private Sub VScroll1_Change()
    Frame1.Top = 1600 - VScroll1.Value
End Sub
