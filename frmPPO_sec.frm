VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmPPO_sec 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SureHit Slim - Unmatched PPO Acronyms"
   ClientHeight    =   8175
   ClientLeft      =   -15
   ClientTop       =   375
   ClientWidth     =   12885
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8175
   ScaleWidth      =   12885
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPPOReport 
      Caption         =   "Unmatched PPO Report"
      Height          =   615
      Left            =   7320
      TabIndex        =   9
      Top             =   7320
      Width           =   1215
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Height          =   1935
      Left            =   720
      TabIndex        =   7
      Top             =   1320
      Width           =   11295
      _ExtentX        =   19923
      _ExtentY        =   3413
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
   Begin VB.CommandButton Help 
      Caption         =   "Help"
      Height          =   615
      Left            =   720
      TabIndex        =   5
      Top             =   7320
      Width           =   1455
   End
   Begin VB.CommandButton Command2 
      Caption         =   "End Program"
      Height          =   615
      Left            =   5640
      TabIndex        =   4
      Top             =   7320
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Skip this File"
      Height          =   615
      Left            =   4080
      TabIndex        =   3
      Top             =   7320
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BorderStyle     =   0  'None
      Height          =   975
      Left            =   1080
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
         Left            =   1320
         TabIndex        =   2
         Top             =   120
         Width           =   6015
      End
   End
   Begin VB.CommandButton cmdAddPPO 
      Caption         =   "Add PPOs"
      Height          =   615
      Left            =   2400
      TabIndex        =   0
      Top             =   7320
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   2295
      Left            =   840
      TabIndex        =   6
      Top             =   4800
      Width           =   11295
      _ExtentX        =   19923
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
   Begin VB.Label Label1 
      Caption         =   $"frmPPO_sec.frx":0000
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   840
      TabIndex        =   8
      Top             =   3480
      Width           =   11055
   End
End
Attribute VB_Name = "frmPPO_sec"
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
Dim InPPO, InClient, OutPPO, BLIPPO, ChkExt, Eff, LookUp, OrigHCP, NoLoad, SpecCode, DupPPO As String
Dim ii As Integer

DataGrid2.DataChanged = True



    strQuery = "INSERT INTO surehit.dbo.PPO_xref (Client_Code, Inbound_PPO_Code, Outbound_PPO_Code, BLI_PPO_Code, OldOutBound_PPo_Code, ChangeDate, CheckExternal, NoLoad, Spec_Code, Eff_Date, Lookup_Type, Orig_HCP04, Dup_PPO, Keep_PPO_T1, Delete_PPO_Providers ) " & _
        "select Client_Code, Inbound_PPO_Code, Outbound_PPO_Code, BLI_PPO_Code, OldOutBound_PPo_Code, ChangeDate, CheckExternal, NoLoad, Spec_Code, Eff_Date, Lookup_Type, Orig_HCP04, Dup_PPO, Keep_PPO_T1, Delete_PPO_Providers " & _
        "from  " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_PPO_Xref] "
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    
    mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_PPO_Xref] "
    x = ExecuteSQL(mainQry, rscol, rsmodal)
'    ii = ii + 1
'Wend


Unload frmPPO_sec
End Sub

Private Sub Command1_Click()
'this is the "Skip this File" button.
    flgAbort = "S"
    Unload frmPPO_sec
End Sub

Private Sub Command2_Click()
    flgAbort = "E"
    Unload frmPPO_sec
End Sub
Private Sub cmdPPOReport_Click()
'20130523
'going to make a report
'Stop
frmUnmatchedPPOReport.Show 1
    'flgAbort = "E"
    'Unload frmPPO_sec
End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsPPOUn As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

'20130613 - taking out the sound
'PlaySound ByVal "hgotohell.wav", 0&, SND_ASYNC

ii = 1
'strQuery = "SELECT DISTINCT a.PPO_Code AS Inbound_PPo_code, a.Client_Code as Client_Code " &
''"FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
'"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code))"
    
'strQuery = "SELECT DISTINCT a.Client_Code as Client_Code, a.PPO_Code AS Inbound_PPo_code,  ' ' as Outbound_PPO_Code, ' ' as Creation_Date," & _
'" ' ' as OldOutBound_PPo_Code, ' ' as ChangeDate, ' ' as CheckExternal, ' ' as NoLoad, ' ' as Spec_Code, " & _
'" ' ' as Eff_Date, ' ' as Lookup_Type, ' ' as orig_HCP04, ' ' as Dup_PPO " & _
'"FROM CYP053.dbo.inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
'"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
'"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code)) "

'20170327 - 20161227 - reminder for Allegiance
If UCase(STRCLIENT_CODE) = "ALLEGIANCE" Then
MsgBox "It appears you have unmatched PPOs for Allegiance." & vbCrLf & "" & vbCrLf & "Per Gary Ritter, we can set the PPOs as nonPAR (blank) and proceed." & vbCrLf & "" & vbCrLf & "Please follow an example of a pre-existing entry for the current addition.", vbOKOnly, "Client Reminder: Allegiance"
End If
'20170327 - 20161227 - end


strQuery = "SELECT DISTINCT a.Client_Code as Client_Code, a.PPO_Code AS Inbound_PPo_code, ' ' as Outbound_PPO_Code, ' ' as BLI_PPO_Code, ' ' as Creation_Date,  ' ' as OldOutBound_PPo_Code, ' ' as ChangeDate, ' ' as CheckExternal, ' ' as NoLoad, ' ' as Spec_Code, ' ' as Eff_Date, ' ' as Lookup_Type, ' ' as orig_HCP04, ' ' as Dup_PPO " & _
"FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code)) "




rsPPOUn.Open strQuery, shConn, adOpenStatic, adLockOptimistic

'strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_PPO_Xref] (Client_Code, Inbound_PPO_Code, Outbound_PPO_Code, BLI_PPO_Code, Creation_Date, OldOutBound_PPo_Code, ChangeDate, CheckExternal, NoLoad, Spec_Code, Eff_Date, Lookup_Type, orig_HCP04, Dup_PPO) " & _
'        "SELECT DISTINCT a.Client_Code as Client_Code, a.PPO_Code AS Inbound_PPo_code, ' ' as Outbound_PPO_Code, ' ' as BLI_PPO_Code, ' ' as Creation_Date,  ' ' as OldOutBound_PPo_Code, ' ' as ChangeDate, ' ' as CheckExternal, ' ' as NoLoad, ' ' as Spec_Code, ' ' as Eff_Date, ' ' as Lookup_Type, ' ' as orig_HCP04, ' ' as Dup_PPO " & _
'"FROM CYP053.dbo.inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
'"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
'"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code)) "
'x = ExecuteSQL2(strQuery, spErr, sqlRow)


theRows = rsPPOUn.RecordCount
    
While Not rsPPOUn.EOF

'    Load lblClient(ii)
'    lblClient(ii).Top = lblClient(ii - 1).Top + 1.5 * lblClient(0).Height
'    lblClient(ii).Left = lblClient(0).Left
'    lblClient(ii).Caption = rsPPOUn(0)
'    lblClient(ii).Visible = True
'
'    Load lblInboundPPO(ii)
'    lblInboundPPO(ii).Top = lblInboundPPO(ii - 1).Top + 1.5 * lblInboundPPO(0).Height
'    lblInboundPPO(ii).Left = lblInboundPPO(0).Left
'    lblInboundPPO(ii).Caption = rsPPOUn(1)
'    lblInboundPPO(ii).Visible = True
'
'    Load txtEligPPO(ii)
'    txtEligPPO(ii).Top = txtEligPPO(ii - 1).Top + 1.5 * txtEligPPO(0).Height
'    txtEligPPO(ii).Left = txtEligPPO(0).Left
'    txtEligPPO(ii).Text = ""
'    txtEligPPO(ii).BackColor = vbWindowBackground
'    txtEligPPO(ii).BorderStyle = 1
'    txtEligPPO(ii).Appearance = 1
'    txtEligPPO(ii).Width = 800
'    txtEligPPO(ii).Visible = True
    
'    Load txtOutboundPPO(ii)
'    txtOutboundPPO(ii).Top = txtOutboundPPO(ii - 1).Top + 1.5 * txtOutboundPPO(0).Height
'    txtOutboundPPO(ii).Left = txtOutboundPPO(0).Left
'    txtOutboundPPO(ii).Text = ""
'    txtOutboundPPO(ii).BackColor = vbWindowBackground
'    txtOutboundPPO(ii).BorderStyle = 1
'    txtOutboundPPO(ii).Appearance = 1
'    txtOutboundPPO(ii).Width = 800
'    txtOutboundPPO(ii).Visible = True
    
'    Load txtBLIPPO(ii)
'    txtBLIPPO(ii).Top = txtBLIPPO(ii - 1).Top + 1.5 * txtBLIPPO(0).Height
'    txtBLIPPO(ii).Left = txtBLIPPO(0).Left
'    txtBLIPPO(ii).Text = ""
'    txtBLIPPO(ii).BackColor = vbWindowBackground
'    txtBLIPPO(ii).BorderStyle = 1
'    txtBLIPPO(ii).Appearance = 1
'    txtBLIPPO(ii).Width = 800
'    txtBLIPPO(ii).Visible = True
    
'    Load txtChkExt(ii)
'    txtChkExt(ii).Top = txtChkExt(ii - 1).Top + 1.5 * txtChkExt(0).Height
'    txtChkExt(ii).Left = txtChkExt(0).Left
'    txtChkExt(ii).Text = ""
'    txtChkExt(ii).BackColor = vbWindowBackground
'    txtChkExt(ii).BorderStyle = 1
'    txtChkExt(ii).Appearance = 1
'    txtChkExt(ii).Width = 800
'    txtChkExt(ii).Visible = True
    
'    Load txtNoLoad(ii)
'    txtNoLoad(ii).Top = txtNoLoad(ii - 1).Top + 1.5 * txtNoLoad(0).Height
'    txtNoLoad(ii).Left = txtNoLoad(0).Left
'    txtNoLoad(ii).Text = ""
'    txtNoLoad(ii).BackColor = vbWindowBackground
'    txtNoLoad(ii).BorderStyle = 1
'    txtNoLoad(ii).Appearance = 1
'    txtNoLoad(ii).Width = 800
'    txtNoLoad(ii).Visible = True
    
'    Load txtSpecCode(ii)
'    txtSpecCode(ii).Top = txtSpecCode(ii - 1).Top + 1.5 * txtSpecCode(0).Height
'    txtSpecCode(ii).Left = txtSpecCode(0).Left
'    txtSpecCode(ii).Text = ""
'    txtSpecCode(ii).BackColor = vbWindowBackground
'    txtSpecCode(ii).BorderStyle = 1
'    txtSpecCode(ii).Appearance = 1
 '   txtSpecCode(ii).Width = 800
 '   txtSpecCode(ii).Visible = True
    
 '   Load txtEff(ii)
 '   txtEff(ii).Top = txtEff(ii - 1).Top + 1.5 * txtEff(0).Height
 '   txtEff(ii).Left = txtEff(0).Left
 '   txtEff(ii).Text = ""
 '   txtEff(ii).BackColor = vbWindowBackground
 '   txtEff(ii).BorderStyle = 1
 '   txtEff(ii).Appearance = 1
 '   txtEff(ii).Width = 800
 '   txtEff(ii).Visible = True
        
 '   Load txtLookUp(ii)
 '   txtLookUp(ii).Top = txtLookUp(ii - 1).Top + 1.5 * txtLookUp(0).Height
 '   txtLookUp(ii).Left = txtLookUp(0).Left
 '   txtLookUp(ii).Text = ""
 '   txtLookUp(ii).BackColor = vbWindowBackground
 '   txtLookUp(ii).BorderStyle = 1
 '   txtLookUp(ii).Appearance = 1
 '   txtLookUp(ii).Width = 800
 '   txtLookUp(ii).Visible = True
    
'    Load txtOrig(ii)
'    txtOrig(ii).Top = txtOrig(ii - 1).Top + 1.5 * txtOrig(0).Height
'    txtOrig(ii).Left = txtOrig(0).Left
'    txtOrig(ii).Text = ""
'    txtOrig(ii).BackColor = vbWindowBackground
'    txtOrig(ii).BorderStyle = 1
'    txtOrig(ii).Appearance = 1
'    txtOrig(ii).Width = 800
'    txtOrig(ii).Visible = True
    
'    Load txtDupPPO(ii)
'    txtDupPPO(ii).Top = txtDupPPO(ii - 1).Top + 1.5 * txtDupPPO(0).Height
'    txtDupPPO(ii).Left = txtDupPPO(0).Left
'    txtDupPPO(ii).Text = ""
'    txtDupPPO(ii).BackColor = vbWindowBackground
'    txtDupPPO(ii).BorderStyle = 1
'    txtDupPPO(ii).Appearance = 1
'    txtDupPPO(ii).Width = 800
'    txtDupPPO(ii).Visible = True
    
'    Load txtKeepPPOT1(ii)
'    txtKeepPPOT1(ii).Top = txtKeepPPOT1(ii - 1).Top + 1.5 * txtKeepPPOT1(0).Height
'    txtKeepPPOT1(ii).Left = txtKeepPPOT1(0).Left
'    txtKeepPPOT1(ii).Text = ""
'    txtKeepPPOT1(ii).BackColor = vbWindowBackground
'    txtKeepPPOT1(ii).BorderStyle = 1
'    txtKeepPPOT1(ii).Appearance = 1
'    txtKeepPPOT1(ii).Width = 800
'    txtKeepPPOT1(ii).Visible = True
    
    ii = ii + 1
    rsPPOUn.MoveNext
Wend
cntPPO = ii - 1

Dim x, nRows
Dim SQL As String
Dim rsTV As ADODB.Recordset

    'SQL = "SELECT * FROM " & viewTable & " ORDER BY BLI_key"
    SQL = "SELECT * FROM PPO_Xref where client_code = '" & STRCLIENT_CODE & "' ORDER BY inbound_ppo_code"
    Set rsTV = New ADODB.Recordset
    rsTV.Open SQL, shConn, adOpenStatic, adLockOptimistic

    'txtRecords.Text = rsTV.RecordCount
    Set DataGrid1.DataSource = rsTV
    DataGrid1.AllowUpdate = True
    DataGrid1.AllowAddNew = True
    DataGrid1.AllowDelete = False

'Dim x, nRows
'Dim sql As String
'Dim rsInboundPPO As ADODB.Recordset

    'SQL = "SELECT * FROM " & viewTable & " ORDER BY BLI_key"
'    sql = "SELECT rsPPOUn(0) FROM PPO_Xref where client_code = '" & STRCLIENT_CODE & "' ORDER BY inbound_ppo_code"
' Client_Code
'Inbound_PPo_code
'OutBound_PPo_code
'BLI_PPo_code
'Creation_Date
'OldOutBound_PPo_Code
'ChangeDate
'CheckExternal
'NoLoad
'Spec_Code
'Eff_Date
'Lookup_Type
'Orig_HCP04
'Dup_PPO
    
'strQuery = "SELECT DISTINCT a.Client_Code as Client_Code, a.PPO_Code AS Inbound_PPo_code, '' as Outbound_PPO_Code, '' as Creation_Date," & _
'"'' as OldOutBound_PPo_Code, '' as ChangeDate, '' as CheckExternal, '' as NoLoad, '' as Spec_Code, " & _
'"'' as Eff_Date, '' as Lookup_Type, '' as orig_HCP04, '' as Dup_PPO " & _
'"FROM CYP053.dbo.inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
'"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
'"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code)) "


'strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_PPO_Xref] (Client_Code, Inbound_PPO_Code) " & _
'        "select rsPPOUn(0), rsPPOUn(1) from rsPPOUn "
'x = ExecuteSQL2(strQuery, spErr, sqlRow)


'strQuery = "Select into into " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_PPO_Xref] (Client_Code, Inbound_PPO_Code) " & _
'        "select rsPPOUn(0), rsPPOUn(1) from [rsPPOUn] "
'x = ExecuteSQL2(strQuery, spErr, sqlRow)
strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_PPO_Xref] (Client_Code, Inbound_PPO_Code, Outbound_PPO_Code, BLI_PPO_Code, Creation_Date, OldOutBound_PPo_Code, ChangeDate, CheckExternal, NoLoad, Spec_Code, Eff_Date, Lookup_Type, orig_HCP04, Dup_PPO, Keep_PPO_T1, Delete_PPO_Providers) " & _
        "SELECT DISTINCT a.Client_Code as Client_Code, a.PPO_Code AS Inbound_PPo_code, ' ' as Outbound_PPO_Code, ' ' as BLI_PPO_Code, ' ' as Creation_Date,  ' ' as OldOutBound_PPo_Code, ' ' as ChangeDate, ' ' as CheckExternal, ' ' as NoLoad, ' ' as Spec_Code, ' ' as Eff_Date, ' ' as Lookup_Type, ' ' as orig_HCP04, ' ' as Dup_PPO, ' ' as Keep_PPO_T1, ' ' as Delete_PPO_Providers " & _
"FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code)) "
x = ExecuteSQL2(strQuery, spErr, sqlRow)
'Stop
'From some_table

'Select * from #temps

'strQuery = "SELECT DISTINCT a.Client_Code as Client_Code, a.PPO_Code AS Inbound_PPo_code, ' ' as Outbound_PPO_Code, ' ' as BLI_PPO_Code, ' ' as Creation_Date,  ' ' as OldOutBound_PPo_Code, ' ' as ChangeDate, ' ' as CheckExternal, ' ' as NoLoad, ' ' as Spec_Code, ' ' as Eff_Date, ' ' as Lookup_Type, ' ' as orig_HCP04, ' ' as Dup_PPO " & _
'"FROM CYP053.dbo.inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
'"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
'"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code)) "


'rsPPOUnTemp.Open strQuery, shConn, adOpenStatic, adLockOptimistic

'theRows = rsPPOUnTemp.RecordCount
    
'While Not rsPPOUn.EOF
    Dim rePPOUnTemp As New ADODB.Recordset
    
    SQL = "SELECT * FROM " & STRCLIENT_CODE & ".dbo.Temp_unmatched_PPO_Xref ORDER BY inbound_ppo_code"
    Set rePPOUnTemp = New ADODB.Recordset
    rePPOUnTemp.Open SQL, shConn, adOpenStatic, adLockOptimistic

    Set DataGrid2.DataSource = rePPOUnTemp
    DataGrid2.AllowUpdate = True
    DataGrid2.AllowAddNew = True
    DataGrid2.AllowDelete = False
    DataGrid2.EditActive = True

End Sub

Private Sub Text1_Change(Index As Integer)

End Sub


Private Sub Help_Click()
Unmatched_PPO_Help.Show 1
End Sub

Private Sub HScroll1_Change()
    Frame1.Left = 2600 - HScroll1.Value
End Sub

Private Sub VScroll1_Change()
    Frame1.Top = 1600 - VScroll1.Value
End Sub
