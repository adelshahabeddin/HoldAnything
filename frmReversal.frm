VERSION 5.00
Begin VB.Form frmReversal 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Possibly Reversed Names"
   ClientHeight    =   8445
   ClientLeft      =   -15
   ClientTop       =   375
   ClientWidth     =   12375
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8445
   ScaleWidth      =   12375
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      Height          =   975
      Left            =   0
      TabIndex        =   10
      Top             =   7440
      Width           =   12255
      Begin VB.CommandButton Command1 
         Caption         =   "Update Records"
         Height          =   615
         Left            =   4320
         TabIndex        =   11
         Top             =   240
         Width           =   2895
      End
   End
   Begin VB.VScrollBar VScroll1 
      Height          =   6495
      LargeChange     =   500
      Left            =   12000
      SmallChange     =   100
      TabIndex        =   9
      Top             =   960
      Width           =   255
   End
   Begin VB.Frame Frame2 
      BorderStyle     =   0  'None
      Height          =   90000
      Left            =   1200
      TabIndex        =   1
      Top             =   840
      Width           =   10815
      Begin VB.TextBox txtFacility 
         Height          =   285
         Index           =   0
         Left            =   480
         TabIndex        =   15
         Text            =   "Facility"
         Top             =   240
         Width           =   3375
      End
      Begin VB.Label lblOldFac 
         Caption         =   "Label4"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   16
         Top             =   240
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Label lblAsIs 
         Caption         =   "As Is BLI ID"
         Height          =   285
         Index           =   0
         Left            =   9120
         TabIndex        =   8
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label lblReversed 
         Caption         =   "Reversed BLI ID"
         Height          =   285
         Index           =   0
         Left            =   7320
         TabIndex        =   7
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label lblFname 
         Caption         =   "First Name"
         Height          =   285
         Index           =   0
         Left            =   3960
         TabIndex        =   6
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblLname 
         Caption         =   "Last Name"
         Height          =   285
         Index           =   0
         Left            =   5520
         TabIndex        =   5
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   50001
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   975
      Begin VB.Frame optAction 
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   855
         Begin VB.OptionButton optIgnore 
            Height          =   285
            Index           =   0
            Left            =   600
            TabIndex        =   4
            Top             =   0
            Width           =   255
         End
         Begin VB.OptionButton optSwitch 
            Height          =   285
            Index           =   0
            Left            =   0
            TabIndex        =   3
            Top             =   0
            Width           =   255
         End
      End
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Caption         =   "Possible Name Reversals"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   615
      Left            =   2160
      TabIndex        =   14
      Top             =   120
      Width           =   8295
   End
   Begin VB.Label Label2 
      Caption         =   "Ignore"
      Height          =   255
      Left            =   840
      TabIndex        =   13
      Top             =   480
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "Switch"
      Height          =   255
      Left            =   0
      TabIndex        =   12
      Top             =   480
      Width           =   615
   End
End
Attribute VB_Name = "frmReversal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Command1_Click()
Dim strQuery As String
Dim ii As Integer

ii = 1

While ii <= cntReversal
    If optSwitch(ii).Value = True Then
        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
        "[82_last_org] = '" & lblFname(ii).Caption & "'," & _
        "[82_first] = '" & lblLname(ii).Caption & "', " & _
        "[85_last_org] = '" & txtFacility(ii).Text & "' " & _
        "WHERE [82_last_org] = '" & lblLname(ii).Caption & "' AND " & _
        "[82_first] = '" & lblFname(ii).Caption & "' AND " & _
        "[85_last_org] = '" & lblOldFac(ii).Caption & "' "
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
    End If
    ii = ii + 1
Wend
Unload frmReversal
End Sub

Private Sub Form_Load()
Dim ii As Integer

ii = 1

While Not rsReversal.EOF
    Load optAction(ii)
    optAction(ii).Top = optAction(ii - 1).Top + 1.5 * optAction(0).Height
    optAction(ii).Left = optAction(0).Left
    optAction(ii).Visible = True

    Load optSwitch(ii)
    Set optSwitch(ii).Container = optAction(ii)
    optSwitch(ii).Top = optSwitch(ii - 1).Top
    optSwitch(ii).Left = optSwitch(0).Left
    optSwitch(ii).Visible = True

    Load optIgnore(ii)
    Set optIgnore(ii).Container = optAction(ii)
    optIgnore(ii).Top = optIgnore(ii - 1).Top
    optIgnore(ii).Left = optIgnore(0).Left
    optIgnore(ii).Visible = True
    optIgnore(ii).Value = True
   
    Load txtFacility(ii)
    With txtFacility(ii)
        .Top = txtFacility(ii - 1).Top + 1.5 * txtFacility(0).Height
        .Left = txtFacility(0).Left
        .Text = rsReversal(4)
        .Visible = True
    End With
    
    Load lblOldFac(ii)
    With lblOldFac(ii)
        .Caption = rsReversal(4)
        .Visible = False
    End With
   
    Load lblLname(ii)
    With lblLname(ii)
        .Top = lblLname(ii - 1).Top + 1.5 * lblLname(0).Height
        .Left = lblLname(0).Left
        .Caption = rsReversal(0)
        .Visible = True
    End With

    Load lblFname(ii)
    With lblFname(ii)
        .Top = lblFname(ii - 1).Top + 1.5 * lblFname(0).Height
        .Left = lblFname(0).Left
        .Caption = rsReversal(1)
        .Visible = True
    End With
    
    Load lblReversed(ii)
    With lblReversed(ii)
        .Top = lblReversed(ii - 1).Top + 1.5 * lblReversed(0).Height
        .Left = lblReversed(0).Left
        .Caption = rsReversal(2)
        .Visible = True
    End With
    
    Load lblAsIs(ii)
    With lblAsIs(ii)
        .Top = lblAsIs(ii - 1).Top + 1.5 * lblAsIs(0).Height
        .Left = lblAsIs(0).Left
        .Caption = rsReversal(3)
        .Visible = True
    End With
    
    ii = ii + 1
    rsReversal.MoveNext
Wend
cntReversal = ii - 1
End Sub

Private Sub VScroll1_Change()
   Frame1.Top = 1600 - VScroll1.Value
   Frame2.Top = 1600 - VScroll1.Value
End Sub
