VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmUnmatchedClient 
   BackColor       =   &H80000004&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   7815
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12090
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7815
   ScaleWidth      =   12090
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "Close Program - not applied yet"
      Height          =   615
      Left            =   480
      TabIndex        =   13
      Top             =   7080
      Width           =   2535
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Submit"
      Height          =   615
      Left            =   9000
      TabIndex        =   12
      Top             =   7080
      Width           =   2415
   End
   Begin VB.Frame Frame4 
      Caption         =   "Instructions"
      Height          =   1575
      Left            =   5040
      TabIndex        =   8
      Top             =   840
      Width           =   6495
      Begin VB.Label Label4 
         Caption         =   "3.  Click the 'Submit' button to apply your changes and attempt to reprocess the file."
         Height          =   375
         Left            =   120
         TabIndex        =   11
         Top             =   1080
         Width           =   5535
      End
      Begin VB.Label Label3 
         Caption         =   "2.  Use the bottom table as a guide to enter any further missing information - or contact the client."
         Height          =   375
         Left            =   120
         TabIndex        =   10
         Top             =   600
         Width           =   5415
      End
      Begin VB.Label Label1 
         Caption         =   "1.  Enter the Client Code for the Client you are currently processing."
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Width           =   6255
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid_All_Client_xref 
      Height          =   2295
      Left            =   600
      TabIndex        =   0
      Top             =   4440
      Width           =   10935
      _ExtentX        =   19288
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
   Begin VB.Frame Frame1 
      Caption         =   "Current Client X-Ref entries for specified Client Code"
      Height          =   2775
      Left            =   480
      TabIndex        =   4
      Top             =   4080
      Width           =   11295
   End
   Begin VB.CommandButton Command_Confirm_Client_Code 
      Caption         =   "Confirm Client Code"
      Enabled         =   0   'False
      Height          =   495
      Left            =   600
      TabIndex        =   3
      Top             =   1680
      Width           =   1695
   End
   Begin VB.TextBox Text_Client_Code 
      Height          =   375
      Left            =   600
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   1200
      Width           =   1695
   End
   Begin MSDataGridLib.DataGrid DataGrid_Unmatched_Client_xref 
      Height          =   855
      Left            =   600
      TabIndex        =   1
      Top             =   2880
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   1508
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      AllowAddNew     =   -1  'True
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
   Begin VB.Frame Frame2 
      Caption         =   "Client X-ref provided from the most recent file imported"
      Height          =   1455
      Left            =   480
      TabIndex        =   5
      Top             =   2520
      Width           =   11295
   End
   Begin VB.Frame Frame3 
      Caption         =   "Enter Client Code for client being processed"
      Height          =   1575
      Left            =   480
      TabIndex        =   7
      Top             =   840
      Width           =   3735
   End
   Begin VB.Label Label2 
      Caption         =   "Missing Client X-Ref"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   615
      Left            =   3840
      TabIndex        =   6
      Top             =   240
      Width           =   3375
   End
End
Attribute VB_Name = "FrmUnmatchedClient"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Command_Confirm_Client_Code_Click()

STRCLIENT_CODE = FrmUnmatchedClient.Text_Client_Code

mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_Client_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

'20170327 - edited the table to show all columns in Unmatched_Client_Xref in the Temp table as well.
mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_Client_Xref]( " & _
    "[Sub_ID_Code] [nvarchar](100) NULL, " & _
    "[Client_Code] [nvarchar](20) NULL, " & _
    "[Source] [nvarchar](100) NULL, " & _
    "[Eligibility] [varchar](1) NULL, " & _
    "[SpecCode] [bit] NULL CONSTRAINT [DF_Client_Xref_SpecCode]  DEFAULT ((0)), " & _
    "[DefaultPPO] [nvarchar](50) NULL, [Create_HCP04] [varchar](20) NULL, [Client_No_82_Names] [varchar](1) NULL, " & _
    "[PPO_from_HCP] [varchar](1) NULL, [CN1_PPO] [varchar](1) NULL, " & _
    "[PPO_from_SBR] [varchar](1) NULL, [PPO_Routing] [varchar](50) NULL, [Name_as_Office] [varchar](1) NULL, " & _
    "[Create_Dup_Office_Rec] [varchar](1) NULL, [Tin_No_Master_Rec] [varchar](1) NULL, [Provider_Spec_Split] varchar(1) NULL, " & _
    "[Create_999]  nvarchar(1) NULL, [Beg_Of_Key]  varchar(9) NULL, [NO_1099]  nvarchar(9) NULL, " & _
    "[Beg_Of_Key_PPO]  nvarchar(50) NULL, [Tin_Xref]    varchar(1) NULL, " & _
    "[999_IK5]   varchar(1) NULL, flgCLM08    [varchar](1) NULL, Place_Of_Service_Lookup [varchar](1)  NULL, Prepend_PRV [varchar](25) NULL, " & _
    "Prepend_BLI [varchar](25) NULL, AdvantekPlaceOfServiceException [varchar](1)  NULL , " & _
    "flgLookAtHCP14  [varchar](1)  NULL) "

 x = ExecuteSQL(mainQry, rscol, rsmodal)

'    Sub_ID_Code , Client_Code, Source, Eligibility, SpecCode, DefaultPPO, Create_HCP04, Client_No_82_Names, PPO_From_HCP, CN1_PPO, PPO_from_SBR, PPO_Routing, Name_as_Office, Create_Dup_Office_Rec, Tin_No_Master_Rec
    
'20120718
'    strQuery = "INSERT INTO Degree_Table (Incoming_Degree, Outgoing_Degree) VALUES " & _
        "('" & InDegree & "','" & OutDegree & "')"
'x= ExecuteSQL2(strQuery, spErr, sqlRow)
'20170327 - 20161221 - edited the table
strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_Client_Xref] (Sub_ID_Code, Client_Code, Source, Eligibility, SpecCode, DefaultPPO, Create_HCP04, Client_No_82_Names, PPO_from_HCP, CN1_PPO, PPO_from_SBR, PPO_Routing, Name_as_Office, Create_Dup_Office_Rec, Tin_No_Master_Rec, [Provider_Spec_Split], [Create_999], [Beg_Of_Key], [NO_1099], [Beg_Of_Key_PPO], [Tin_Xref], [999_IK5], [flgCLM08], [Place_Of_Service_Lookup], [Prepend_PRV], [Prepend_BLI], [AdvantekPlaceOfServiceException], [flgLookAtHCP14] ) VALUES " & _
           "('" & strNSub_ID_Code & "', '" & STRCLIENT_CODE & "','" & strNSub_ID_Code40 & "', null,'False',null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null)"

'strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_Client_Xref] (Sub_ID_Code, Client_Code, Source, Eligibility, SpecCode, DefaultPPO, Create_HCP04, Client_No_82_Names, PPO_from_HCP, CN1_PPO, PPO_from_SBR, PPO_Routing, Name_as_Office, Create_Dup_Office_Rec, Tin_No_Master_Rec, [Provider_Spec_Split], [Create_999], [Beg_Of_Key], [Beg_Of_Key_PPO], [Tin_Xref], [999_IK5] ) VALUES " & _
'           "('" & strNSub_ID_Code & "', '" & STRCLIENT_CODE & "','" & strNSub_ID_Code40 & "', null,'False',null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null)"
'        "SELECT DISTINCT FrmUnmatchedclient.Text_Client_Code as Client_Code, a.PPO_Code AS Inbound_PPo_code, ' ' as Outbound_PPO_Code, ' ' as BLI_PPO_Code, ' ' as Creation_Date,  ' ' as OldOutBound_PPo_Code, ' ' as ChangeDate, ' ' as CheckExternal, ' ' as NoLoad, ' ' as Spec_Code, ' ' as Eff_Date, ' ' as Lookup_Type, ' ' as orig_HCP04, ' ' as Dup_PPO "
x = ExecuteSQL2(strQuery, spErr, sqlRow)

'    sql = "SELECT * FROM " & STRCLIENT_CODE & ".dbo.Temp_unmatched_PPO_Xref ORDER BY inbound_ppo_code"

    SQL = "SELECT * FROM dbo.Client_Xref where dbo.Client_Xref.client_Code = '" & STRCLIENT_CODE & "' "
    Set rsAllClientXref = New ADODB.Recordset
    rsAllClientXref.Open SQL, shConn, adOpenStatic, adLockOptimistic

    Set DataGrid_All_Client_xref.DataSource = rsAllClientXref
    DataGrid_All_Client_xref.AllowUpdate = True
    DataGrid_All_Client_xref.AllowAddNew = True
    DataGrid_All_Client_xref.AllowDelete = False
    DataGrid_All_Client_xref.EditActive = True
    
    SQL = "SELECT * FROM " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_Client_Xref] "
    Set rsClientXref = New ADODB.Recordset
    rsClientXref.Open SQL, shConn, adOpenStatic, adLockOptimistic

    Set DataGrid_Unmatched_Client_xref.DataSource = rsClientXref
    DataGrid_Unmatched_Client_xref.AllowUpdate = True
    DataGrid_Unmatched_Client_xref.AllowAddNew = True
    DataGrid_Unmatched_Client_xref.AllowDelete = False
    DataGrid_Unmatched_Client_xref.EditActive = True
    
    
    

End Sub


Private Sub Command1_Click()
Dim strQuery As String

DataGrid_Unmatched_Client_xref.DataChanged = True


'strQuery = "update " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_Client_Xref](Sub_ID_Code, Client_Code, Source, Eligibility, SpecCode, DefaultPPO, Create_HCP04, Client_No_82_Names, PPO_From_HCP, CN1_PPO, PPO_from_SBR, PPO_Routing, Name_as_Office, Create_Dup_Office_Rec, Tin_No_Master_Rec) " & _
            " select Sub_ID_Code, Client_Code, Source, Eligibility, SpecCode, DefaultPPO, Create_HCP04, Client_No_82_Names, PPO_From_HCP, CN1_PPO, PPO_from_SBR, PPO_Routing, Name_as_Office, Create_Dup_Office_Rec, Tin_No_Master_Rec " & _
            " from " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_Client_Xref] "
'X = ExecuteSQL2(strQuery, spErr, sqlRow)

strQuery = "insert into client_xref(Sub_ID_Code, Client_Code, Source, Eligibility, SpecCode, DefaultPPO, Create_HCP04, Client_No_82_Names, PPO_From_HCP, CN1_PPO, PPO_from_SBR, PPO_Routing, Name_as_Office, Create_Dup_Office_Rec, Tin_No_Master_Rec, [Provider_Spec_Split], [Create_999], [Beg_Of_Key], [Beg_Of_Key_PPO], [Tin_Xref], [999_IK5]) " & _
            " select Sub_ID_Code, Client_Code, Source, Eligibility, SpecCode, DefaultPPO, Create_HCP04, Client_No_82_Names, PPO_From_HCP, CN1_PPO, PPO_from_SBR, PPO_Routing, Name_as_Office, Create_Dup_Office_Rec, Tin_No_Master_Rec, [Provider_Spec_Split], [Create_999], [Beg_Of_Key], [Beg_Of_Key_PPO], [Tin_Xref], [999_IK5] " & _
            " from " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_Client_Xref] "
x = ExecuteSQL2(strQuery, spErr, sqlRow)
    
    mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_Client_Xref] "
    x = ExecuteSQL(mainQry, rscol, rsmodal)

Unload FrmUnmatchedClient

End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsPPOUn As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String


'20130613 - taking out the sound
'PlaySound ByVal "hgotohell.wav", 0&, SND_ASYNC

ii = 1

'strQuery = "SELECT DISTINCT a.Client_Code as Client_Code, a.PPO_Code AS Inbound_PPo_code, ' ' as Outbound_PPO_Code, ' ' as BLI_PPO_Code, ' ' as Creation_Date,  ' ' as OldOutBound_PPo_Code, ' ' as ChangeDate, ' ' as CheckExternal, ' ' as NoLoad, ' ' as Spec_Code, ' ' as Eff_Date, ' ' as Lookup_Type, ' ' as orig_HCP04, ' ' as Dup_PPO " & _
'"FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
'"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
'"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code)) "

'Sub_ID_Code, Client_Code, Source, Eligibility, SpecCode, DefaultPPO, Create_HCP04, Client_No_82_Names, PPO_from_HCP, CN1_PPO, PPO_from_SBR,
'PPO_Routing , Name_as_Office, Create_Dup_Office_Rec, Tin_No_Master_Rec



'rsPPOUn.Open strQuery, shConn, adOpenStatic, adLockOptimistic

'strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_PPO_Xref] (Client_Code, Inbound_PPO_Code, Outbound_PPO_Code, BLI_PPO_Code, Creation_Date, OldOutBound_PPo_Code, ChangeDate, CheckExternal, NoLoad, Spec_Code, Eff_Date, Lookup_Type, orig_HCP04, Dup_PPO) " & _
'        "SELECT DISTINCT a.Client_Code as Client_Code, a.PPO_Code AS Inbound_PPo_code, ' ' as Outbound_PPO_Code, ' ' as BLI_PPO_Code, ' ' as Creation_Date,  ' ' as OldOutBound_PPo_Code, ' ' as ChangeDate, ' ' as CheckExternal, ' ' as NoLoad, ' ' as Spec_Code, ' ' as Eff_Date, ' ' as Lookup_Type, ' ' as orig_HCP04, ' ' as Dup_PPO " & _
'"FROM CYP053.dbo.inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
'"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
'"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code)) "
'x = ExecuteSQL2(strQuery, spErr, sqlRow)


'theRows = rsPPOUn.RecordCount
    
'While Not rsPPOUn.EOF

    
'    ii = ii + 1
'Wend
'cntPPO = ii - 1

Dim x, nRows
Dim SQL As String
Dim rsUnmatchedClient As ADODB.Recordset

    'SQL = "SELECT * FROM " & viewTable & " ORDER BY BLI_key"
    'sql = "SELECT * FROM PPO_Xref where client_code = '" & STRCLIENT_CODE & "' ORDER BY inbound_ppo_code"
    SQL = "Select * from '" & STRCLIENT_CODE & "'.[dbo].[Temp_unmatched_Client_Xref]"
    Set rsUnmatchedClient = New ADODB.Recordset
'    rsUnmatchedClient.Open sql, shConn, adOpenStatic, adLockOptimistic

    'txtRecords.Text = rsTV.RecordCount
    Set DataGrid_Unmatched_Client_xref.DataSource = rsUnmatchedClient
    DataGrid_Unmatched_Client_xref.AllowUpdate = True
    DataGrid_Unmatched_Client_xref.AllowAddNew = True
    DataGrid_Unmatched_Client_xref.AllowDelete = False
    DataGrid_Unmatched_Client_xref.EditActive = True


'strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_PPO_Xref] (Client_Code, Inbound_PPO_Code, Outbound_PPO_Code, BLI_PPO_Code, Creation_Date, OldOutBound_PPo_Code, ChangeDate, CheckExternal, NoLoad, Spec_Code, Eff_Date, Lookup_Type, orig_HCP04, Dup_PPO) " & _
'        "SELECT DISTINCT a.Client_Code as Client_Code, a.PPO_Code AS Inbound_PPo_code, ' ' as Outbound_PPO_Code, ' ' as BLI_PPO_Code, ' ' as Creation_Date,  ' ' as OldOutBound_PPo_Code, ' ' as ChangeDate, ' ' as CheckExternal, ' ' as NoLoad, ' ' as Spec_Code, ' ' as Eff_Date, ' ' as Lookup_Type, ' ' as orig_HCP04, ' ' as Dup_PPO " & _
'"FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
'"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
'"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code)) "
'x = ExecuteSQL2(strQuery, spErr, sqlRow)
'Stop


End Sub

Private Sub Text_Client_Code_Change()

    Dim rsAllClientXref As New ADODB.Recordset
    

Command_Confirm_Client_Code.Enabled = True



End Sub
