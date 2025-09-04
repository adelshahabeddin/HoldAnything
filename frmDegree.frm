VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmDegree 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SureHit Slim - Unmatched Degrees"
   ClientHeight    =   7965
   ClientLeft      =   -15
   ClientTop       =   375
   ClientWidth     =   10725
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7965
   ScaleWidth      =   10725
   StartUpPosition =   3  'Windows Default
   Begin MSDataGridLib.DataGrid DataGrid2 
      Height          =   3015
      Left            =   1320
      TabIndex        =   10
      Top             =   1200
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   5318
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
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   2295
      Left            =   1320
      TabIndex        =   9
      Top             =   5280
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   4048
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
   Begin VB.CommandButton Command2 
      Caption         =   "End Program"
      Height          =   615
      Left            =   7800
      TabIndex        =   8
      Top             =   4440
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Skip this File"
      Height          =   615
      Left            =   4800
      TabIndex        =   7
      Top             =   4440
      Width           =   1815
   End
   Begin VB.CommandButton cmdAddDegree 
      Caption         =   "Add Degrees"
      Height          =   615
      Left            =   1440
      TabIndex        =   6
      Top             =   4440
      Width           =   2055
   End
   Begin VB.Frame Frame2 
      BorderStyle     =   0  'None
      Height          =   1335
      Left            =   1320
      TabIndex        =   4
      Top             =   0
      Visible         =   0   'False
      Width           =   7455
      Begin VB.Label lblTitle 
         Alignment       =   2  'Center
         Caption         =   "Unmatched Degrees"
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
         Left            =   480
         TabIndex        =   5
         Top             =   360
         Width           =   6015
      End
   End
   Begin VB.VScrollBar VScroll1 
      Height          =   3135
      LargeChange     =   500
      Left            =   8400
      SmallChange     =   100
      TabIndex        =   1
      Top             =   1560
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   3135
      Left            =   1320
      TabIndex        =   0
      Top             =   1440
      Visible         =   0   'False
      Width           =   6855
      Begin VB.TextBox txtOutgoing 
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
         Left            =   3480
         TabIndex        =   3
         Text            =   "Outgoing Degree"
         Top             =   240
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.Label lblIncoming 
         Alignment       =   1  'Right Justify
         Caption         =   "Incoming Degree"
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
         Left            =   1680
         TabIndex        =   2
         Top             =   240
         Visible         =   0   'False
         Width           =   1575
      End
   End
End
Attribute VB_Name = "frmDegree"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function PlaySound Lib "winmm.dll" Alias "PlaySoundA" _
    (lpData As Any, _
    ByVal hModule As Long, _
    ByVal dwFlags As Long) As Long

Const SND_ASYNC = &H1 'play asynchronously


Private Sub cmdAddDegree_Click()
Dim strSQL1, strSQL2, strQuery  As String
Dim InDegree, OutDegree As String
Dim ii As Integer

DataGrid2.DataChanged = True

    strQuery = "INSERT INTO surehit.dbo.Degree_Table (Incoming_Degree, Outgoing_Degree, user_add) " & _
        "select Incoming_Degree, Outgoing_Degree, user_add " & _
        "from  " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_Degree] "
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    
    mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_Degree] "
    x = ExecuteSQL(mainQry, rscol, rsmodal)
'    ii = ii + 1
'Wend


Unload frmPPO_sec

'ii = 1
'While ii <= cntDegree
'    InDegree = frmDegree.lblIncoming(ii).Caption
'    OutDegree = frmDegree.txtOutgoing(ii).Text
    'strQuery = "INSERT INTO surehit.dbo.Degree_Table (Incoming_Degree, Outgoing_Degree) VALUES " & _
        "('" & InDegree & "','" & OutDegree & "')"
'    strQuery = "INSERT INTO surehit.dbo.Degree_Table (Incoming_Degree, Outgoing_Degree, user_add) " & _
'    "VALUES('" & puttin & "',space(0),'" & SH_username & "' )"
'    x = ExecuteSQL2(strQuery, spErr, sqlRow)
'    ii = ii + 1
'Wend
Unload frmDegree
End Sub

Private Sub Command1_Click()
    flgAbort = "S"
    Unload frmDegree
End Sub

Private Sub Command2_Click()
    flgAbort = "E"
    Unload frmDegree
End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsDegreeUn As New ADODB.Recordset
Dim strSQL1, strSQL2, strQuery  As String

mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_degree] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

If Len(Err.Description) > 0 Then
        If InStr(1, UCase(Err.Description), "exist") = 0 Then
            'nothing
        Else
            spErr = ""
        End If
End If
        
mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[temp_unmatched_Degree]( " & _
          "[Incoming_Degree] [nvarchar](10) NULL, " & _
          "[Outgoing_Degree] [nvarchar](10) NULL, " & _
          "[Add_Date] [datetime] NULL CONSTRAINT [DF_Degree_Table_AddDate]  DEFAULT (getdate()), " & _
          "[User_Add] [varchar](50) NULL, " & _
          "[Approved_By] [varchar](20) NULL, " & _
          "[Approved_Date] [datetime] NULL ) "
x = ExecuteSQL(mainQry, rscol, rsmodal)
          
'20170116 - bringing the degree form up to our datagrid display
Dim nRows
Dim SQL As String
    SQL = "select Incoming_Degree, outgoing_Degree, add_date, user_add, approved_by, approved_Date from surehit.dbo.Degree_table order by incoming_degree " & strSort
    strSort = ""
    Set rsKW = New ADODB.Recordset
    rsKW.Open SQL, shConn, adOpenStatic, adLockOptimistic
    Set DataGrid1.DataSource = rsKW
    DataGrid1.Columns(0).Width = 3500
    DataGrid1.Columns(1).Width = 3500
    DataGrid1.Columns(2).Width = 1800
    DataGrid1.Columns(3).Width = 1200
    DataGrid1.Columns(4).Width = 1000

    DataGrid1.AllowUpdate = False
    DataGrid1.AllowAddNew = False
    DataGrid1.AllowDelete = False
    
    
strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_degree] (incoming_degree, outgoing_degree, add_date, user_add, approved_by, approved_date) " & _
        "SELECT DISTINCT a.prv_degree as incoming_degree, ' ' AS outgoing_degree, ' ' as add_date, '" & SH_username & "' as user_add, ' ' as approved_by,  ' ' as approved_date " & _
        "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a  Where " & _
"a.prv_degree not in (select incoming_degree from degree_table ) "
x = ExecuteSQL2(strQuery, spErr, sqlRow)

    Dim rePPOUnTemp As New ADODB.Recordset
    
    SQL = "select Incoming_Degree, outgoing_Degree, add_date, user_add, approved_by, approved_Date from " & STRCLIENT_CODE & ".dbo.Temp_unmatched_degree ORDER BY incoming_degree"
    Set rePPOUnTemp = New ADODB.Recordset
    rePPOUnTemp.Open SQL, shConn, adOpenStatic, adLockOptimistic

    Set DataGrid2.DataSource = rePPOUnTemp
    DataGrid2.Columns(0).Width = 3500
    DataGrid2.Columns(1).Width = 3500
    DataGrid2.Columns(2).Width = 1800
    DataGrid2.Columns(3).Width = 1200
    DataGrid2.Columns(4).Width = 1000
    
    DataGrid2.AllowUpdate = True
    DataGrid2.AllowAddNew = True
    DataGrid2.AllowDelete = False
    DataGrid2.EditActive = True
'20130613 - taking out the sounds
'PlaySound ByVal "english.wav", 0&, SND_ASYNC

ii = 1
strSQL1 = "Select distinct a.PRV_Degree from  " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a where  not exists  "
strSQL2 = "(select b.Incoming_Degree from surehit.dbo.Degree_table b where a.PRV_Degree=b.Incoming_Degree) and not a.PRV_Degree = ' '"
strQuery = strSQL1 & strSQL2
rsDegreeUn.Open strQuery, shConn, adOpenStatic, adLockOptimistic

theRows = rsDegreeUn.RecordCount
    
While Not rsDegreeUn.EOF

    Load lblIncoming(ii)
    lblIncoming(ii).Top = lblIncoming(ii - 1).Top + 1.5 * lblIncoming(0).Height
    lblIncoming(ii).Left = lblIncoming(0).Left
    lblIncoming(ii).Caption = rsDegreeUn(0)
    lblIncoming(ii).Visible = True
    
    Load txtOutgoing(ii)
    txtOutgoing(ii).Top = txtOutgoing(ii - 1).Top + 1.5 * txtOutgoing(0).Height
    txtOutgoing(ii).Left = txtOutgoing(0).Left
    txtOutgoing(ii).Text = ""
    txtOutgoing(ii).BackColor = vbWindowBackground
    txtOutgoing(ii).BorderStyle = 1
    txtOutgoing(ii).Appearance = 1
    txtOutgoing(ii).Width = 1000
    txtOutgoing(ii).Visible = True
    
    ii = ii + 1
    rsDegreeUn.MoveNext
Wend
cntDegree = ii - 1
End Sub

Private Sub VScroll1_Change()
    Frame1.Top = 1600 - VScroll1.Value
End Sub
