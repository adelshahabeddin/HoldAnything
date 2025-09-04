VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmUnmatchedFeeSched 
   Caption         =   "Unmatched Fee Schedule"
   ClientHeight    =   6405
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8085
   LinkTopic       =   "Form2"
   ScaleHeight     =   6405
   ScaleWidth      =   8085
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCloseFee 
      Caption         =   "Close"
      Height          =   855
      Left            =   4680
      TabIndex        =   2
      Top             =   5400
      Width           =   1815
   End
   Begin VB.CommandButton cmdFeeSave 
      Caption         =   "Save"
      Height          =   495
      Left            =   240
      TabIndex        =   1
      Top             =   5640
      Width           =   2295
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   1455
      Left            =   240
      TabIndex        =   0
      Top             =   3000
      Width           =   7695
      _ExtentX        =   13573
      _ExtentY        =   2566
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label lblUnmatchedFee 
      Caption         =   "Unmatched Fee Schedules"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   1200
      TabIndex        =   3
      Top             =   240
      Width           =   5895
   End
End
Attribute VB_Name = "frmUnmatchedFeeSched"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdCloseFee_Click()
Unload frmUnmatchedFeeSched
End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsPPOUn2 As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String
'20240828
'PlaySound ByVal "hgotohell.wav", 0&, SND_ASYNC

ii = 1

strQuery = "SELECT DISTINCT a.Client_Code as Client_Code, a.PPO_Code AS Inbound_PPo_code, a.Claim_Num as Claim_Number, a.In_File as Inbound_File, a.REFF8 as REF_F8,  a.ref_d9 as REF_D9 " & _
"FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code)) "


rsPPOUn2.Open strQuery, shConn, adOpenStatic, adLockOptimistic


theRows = rsPPOUn2.RecordCount
    
While Not rsPPOUn2.EOF
    
    ii = ii + 1
    rsPPOUn2.MoveNext
Wend
cntPPO = ii - 1
Set DataGrid1.DataSource = rsPPOUn2
    DataGrid1.AllowAddNew = False
    DataGrid1.AllowDelete = False
End Sub


