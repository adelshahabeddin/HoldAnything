VERSION 5.00
Begin VB.Form frmPlan 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SureHit Slim - Unmatched Plans"
   ClientHeight    =   5940
   ClientLeft      =   -15
   ClientTop       =   375
   ClientWidth     =   9690
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5940
   ScaleWidth      =   9690
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAddSpec 
      Caption         =   "Add Plans"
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
         Caption         =   "Unmatched Plans"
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
      Left            =   9120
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
      Width           =   8415
      Begin VB.OptionButton optBlank 
         Caption         =   "Option1"
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   15
         Top             =   240
         Width           =   255
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Skip this File"
         Height          =   615
         Left            =   3240
         TabIndex        =   14
         Top             =   3480
         Width           =   1335
      End
      Begin VB.CommandButton Command1 
         Caption         =   "End Program"
         Height          =   615
         Left            =   5040
         TabIndex        =   13
         Top             =   3480
         Width           =   1215
      End
      Begin VB.TextBox txtTwo 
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
         Left            =   4860
         TabIndex        =   10
         Text            =   "PPO 2"
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox txtThree 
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
         Left            =   5700
         TabIndex        =   9
         Text            =   "PPO 3"
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox txtFour 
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
         Left            =   6540
         TabIndex        =   8
         Text            =   "PPO 4"
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox txtFive 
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
         Left            =   7380
         TabIndex        =   7
         Text            =   "PPO 5"
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox txtOne 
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
         Left            =   4020
         TabIndex        =   1
         Text            =   "PPO 1"
         Top             =   240
         Width           =   615
      End
      Begin VB.Label lblPlan 
         Caption         =   "Plan"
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
         Left            =   1670
         TabIndex        =   12
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblNetChoice 
         Caption         =   "NetChoice"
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
         Left            =   2750
         TabIndex        =   11
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblClient 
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
         Left            =   350
         TabIndex        =   2
         Top             =   240
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmPlan"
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
Dim PlanPlan, PlanClient, PlanNetChoice, PlanList As String
Dim ii As Integer

ii = 1
While ii <= cntPlan
    PlanPlan = frmPlan.lblPlan(ii).Caption
    PlanClient = frmPlan.lblClient(ii).Caption
    PlanNetChoice = frmPlan.lblNetChoice(ii).Caption
    
    PlanList = Space(0)
    
    If Len(txtOne(ii).Text) > 0 Then
    strQuery = "INSERT INTO Client_Plan (Client, PPO_Plan, NetChoice, ord, PPO_Match) " & _
        "VALUES ('" & PlanClient & "','" & PlanPlan & "','" & PlanNetChoice & "', 1, '" & txtOne(ii).Text & "')"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    PlanList = txtOne(ii).Text
    End If
    If Len(txtTwo(ii).Text) > 0 Then
    strQuery = "INSERT INTO Client_Plan (Client, PPO_Plan, NetChoice, ord, PPO_Match) " & _
        "VALUES ('" & PlanClient & "','" & PlanPlan & "','" & PlanNetChoice & "', 2, '" & txtTwo(ii).Text & "')"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    PlanList = PlanList & ", " & txtTwo(ii).Text
    End If
    If Len(txtThree(ii).Text) > 0 Then
    strQuery = "INSERT INTO Client_Plan (Client, PPO_Plan, NetChoice, ord, PPO_Match) " & _
        "VALUES ('" & PlanClient & "','" & PlanPlan & "','" & PlanNetChoice & "', 3, '" & txtThree(ii).Text & "')"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    PlanList = PlanList & ", " & txtThree(ii).Text
    End If
    If Len(txtFour(ii).Text) > 0 Then
    strQuery = "INSERT INTO Client_Plan (Client, PPO_Plan, NetChoice, ord, PPO_Match) " & _
        "VALUES ('" & PlanClient & "','" & PlanPlan & "','" & PlanNetChoice & "', 4, '" & txtFour(ii).Text & "')"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    PlanList = PlanList & ", " & txtFour(ii).Text
    End If
    If Len(txtFive(ii).Text) > 0 Then
    strQuery = "INSERT INTO Client_Plan (Client, PPO_Plan, NetChoice, ord, PPO_Match) " & _
        "VALUES ('" & PlanClient & "','" & PlanPlan & "','" & PlanNetChoice & "', 5, '" & txtFive(ii).Text & "')"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    PlanList = PlanList & ", " & txtFive(ii).Text
    End If

    ii = ii + 1
Wend
Unload frmPlan
End Sub



Private Sub Command1_Click()
    flgAbort = "E"
    Unload frmPlan
End Sub

Private Sub Command2_Click()
    flgAbort = "S"
    Unload frmPlan
End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsPlanUn As New ADODB.Recordset
Dim strQuery  As String

'20130613 - taking out the sound
'PlaySound ByVal "moron.wav", 0&, SND_ASYNC

ii = 1
strQuery = "select * from (Select distinct i.PPO_Plan, i.client_code, i.NetChoice FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i " & _
    "left JOIN Client_Plan p ON i.PPO_Plan = p.PPO_Plan " & _
    "AND i.client_code = p.client AND i.NetChoice=p.NetChoice where p.PPO_Plan is null) a where len(isnull(a.PPO_Plan,space(0)))<>0 AND a.PPO_Plan<>'Unknown'"
rsPlanUn.Open strQuery, shConn, adOpenStatic, adLockOptimistic

theRows = rsPlanUn.RecordCount
    
While Not rsPlanUn.EOF

    Load optBlank(ii)
    optBlank(ii).Top = optBlank(ii - 1).Top + 1.5 * optBlank(0).Height
    optBlank(ii).Left = optBlank(0).Left
    optBlank(ii).Visible = True
      
    Load lblClient(ii)
    lblClient(ii).Top = lblClient(ii - 1).Top + 1.5 * lblClient(0).Height
    lblClient(ii).Left = lblClient(0).Left
    lblClient(ii).Caption = rsPlanUn(1)
    lblClient(ii).Visible = True
    
    Load lblPlan(ii)
    lblPlan(ii).Top = lblPlan(ii - 1).Top + 1.5 * lblPlan(0).Height
    lblPlan(ii).Left = lblPlan(0).Left
    lblPlan(ii).Caption = rsPlanUn(0)
    lblPlan(ii).Visible = True

    
    Load lblNetChoice(ii)
    lblNetChoice(ii).Top = lblNetChoice(ii - 1).Top + 1.5 * lblNetChoice(0).Height
    lblNetChoice(ii).Left = lblNetChoice(0).Left
    lblNetChoice(ii).Caption = rsPlanUn(2)
    lblNetChoice(ii).Visible = True
    
    Load txtOne(ii)
    txtOne(ii).Top = txtOne(ii - 1).Top + 1.5 * txtOne(0).Height
    txtOne(ii).Left = txtOne(0).Left
    txtOne(ii).Text = ""
    txtOne(ii).BackColor = vbWindowBackground
    txtOne(ii).BorderStyle = 1
    txtOne(ii).Appearance = 1
    txtOne(ii).Width = 500
    txtOne(ii).Visible = True
    
    Load txtTwo(ii)
    txtTwo(ii).Top = txtTwo(ii - 1).Top + 1.5 * txtTwo(0).Height
    txtTwo(ii).Left = txtTwo(0).Left
    txtTwo(ii).Text = ""
    txtTwo(ii).BackColor = vbWindowBackground
    txtTwo(ii).BorderStyle = 1
    txtTwo(ii).Appearance = 1
    txtTwo(ii).Width = 500
    txtTwo(ii).Visible = True

    Load txtThree(ii)
    txtThree(ii).Top = txtThree(ii - 1).Top + 1.5 * txtThree(0).Height
    txtThree(ii).Left = txtThree(0).Left
    txtThree(ii).Text = ""
    txtThree(ii).BackColor = vbWindowBackground
    txtThree(ii).BorderStyle = 1
    txtThree(ii).Appearance = 1
    txtThree(ii).Width = 500
    txtThree(ii).Visible = True

    Load txtFour(ii)
    txtFour(ii).Top = txtFour(ii - 1).Top + 1.5 * txtFour(0).Height
    txtFour(ii).Left = txtFour(0).Left
    txtFour(ii).Text = ""
    txtFour(ii).BackColor = vbWindowBackground
    txtFour(ii).BorderStyle = 1
    txtFour(ii).Appearance = 1
    txtFour(ii).Width = 500
    txtFour(ii).Visible = True

    Load txtFive(ii)
    txtFive(ii).Top = txtFive(ii - 1).Top + 1.5 * txtFive(0).Height
    txtFive(ii).Left = txtFive(0).Left
    txtFive(ii).Text = ""
    txtFive(ii).BackColor = vbWindowBackground
    txtFive(ii).BorderStyle = 1
    txtFive(ii).Appearance = 1
    txtFive(ii).Width = 500
    txtFive(ii).Visible = True
    
    ii = ii + 1
    rsPlanUn.MoveNext
Wend
cntPlan = ii - 1
End Sub

Private Sub VScroll1_Change()
    Frame1.Top = 1600 - VScroll1.Value
End Sub
