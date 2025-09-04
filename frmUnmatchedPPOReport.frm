VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmUnmatchedPPOReport 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   6360
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   7260
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6360
   ScaleWidth      =   7260
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdClose 
      Caption         =   "close"
      Height          =   615
      Left            =   4920
      TabIndex        =   3
      Top             =   5160
      Width           =   1455
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "save"
      Height          =   615
      Left            =   1080
      TabIndex        =   2
      Top             =   5160
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   3855
      Left            =   960
      TabIndex        =   1
      Top             =   840
      Width           =   5295
      _ExtentX        =   9340
      _ExtentY        =   6800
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
      Caption         =   "Unmatched PPO codes"
      Height          =   495
      Left            =   1920
      TabIndex        =   0
      Top             =   120
      Width           =   1695
   End
End
Attribute VB_Name = "frmUnmatchedPPOReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdClose_Click()
Unload frmUnmatchedPPOReport
End Sub
Private Sub cmdSave_Click()
'Stop

'20130524 - lets get our record set again
Dim ii, theRows As Integer
Dim rsPPOUn2 As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

ii = 1

strQuery = "SELECT DISTINCT a.Client_Code as Client_Code, a.PPO_Code AS Inbound_PPo_code, a.Claim_Num as Claim_Number, a.In_File as Inbound_File, a.REFF8 as REF_F8,  a.ref_d9 as REF_D9 " & _
"FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON a.PPO_Code = PPO_Xref.Inbound_PPo_code Where " & _
"(NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
"FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code)) "

rsPPOUn2.Open strQuery, shConn, adOpenStatic, adLockOptimistic

theRows = rsPPOUn2.RecordCount
    
'While Not rsPPOUn2.EOF
    
'    ii = ii + 1
'    rsPPOUn2.MoveNext
'Wend
'cntPPO = ii - 1
strExport_PPO = "Client_Code" & "," & _
         "Inbound_PPo_code" & "," & "Outbound PPO Code" & "," & "Effective Date" & "," & _
         "Claim_Number" & "," & _
        "Inbound_File" & "," & _
         "REF_F8" & "," & _
         "REF_D9"

'20130524 - done with getting records set
    Dim strExport_Unmatched_PPO As String
    'rsFiles.Open rsPPOUn2, shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    strPPOFile = inputPath & "\" & inputFile & ".csv"
    Set objFS = fs.OpenTextFile(strPPOFile, ForWriting, True, 0)
    Call objFS.WriteLine(strExport_PPO)
    Do Until rsPPOUn2.EOF
    'While Not rsPPOUn2.EOF
    
    ii = ii + 1
    'rsPPOUn2.MoveNext
'Wend
cntPPO = ii - 1

'orig
'Left(rsFiles!Effective_Date & Space(10), 10) & _

         strExport_PPO = rsPPOUn2!Client_Code & "," & _
         "'" & rsPPOUn2!Inbound_PPo_code & "'" & ",,," & _
         "'" & rsPPOUn2!Claim_Number & "'" & "," & _
         "'" & rsPPOUn2!Inbound_File & "'" & "," & _
         "'" & rsPPOUn2!REF_F8 & "'" & "," & _
         "'" & rsPPOUn2!REF_D9 & "'"

        Call objFS.WriteLine(strExport_PPO)
        'Screen_Message rsFiles!Fee_Convert_Sched & " " & rsFiles!Fee_Schedule_CPT_Code
        rsPPOUn2.MoveNext
    Loop
    cntPPO = ii - 1
    rsPPOUn2.Close
    objFS.Close

Unload frmUnmatchedPPOReport
End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsPPOUn2 As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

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


