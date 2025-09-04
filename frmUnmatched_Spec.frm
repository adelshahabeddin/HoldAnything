VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmUnmatched_Spec 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   8070
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11550
   ForeColor       =   &H000000C0&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8070
   ScaleWidth      =   11550
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "close"
      Height          =   495
      Left            =   6000
      TabIndex        =   5
      Top             =   7200
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Add"
      Height          =   495
      Left            =   3480
      TabIndex        =   4
      Top             =   7200
      Width           =   1575
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Height          =   2655
      Left            =   360
      TabIndex        =   3
      Top             =   4200
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   4683
      _Version        =   393216
      AllowUpdate     =   0   'False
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
      Height          =   1575
      Left            =   360
      TabIndex        =   0
      Top             =   960
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   2778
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
   Begin VB.Label Label2 
      Caption         =   $"frmUnmatched_Spec.frx":0000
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
      Left            =   600
      TabIndex        =   2
      Top             =   2880
      Width           =   10335
   End
   Begin VB.Label Label1 
      Caption         =   "Unmatched Specialty Codes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   375
      Left            =   2760
      TabIndex        =   1
      Top             =   240
      Width           =   5415
   End
End
Attribute VB_Name = "frmUnmatched_Spec"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Dim strQuery As String

    DataGrid1.DataChanged = True
    Call Update_Grandslam_Table_Specialty
    Unload frmUnmatched_Spec

End Sub

Private Sub Command2_Click()
    
    Unload frmUnmatched_Spec
    
End Sub

Private Sub Form_Load()
'20131029
Dim ii, theRows As Integer
Dim rsSpecUn As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery, mainQry  As String

If rsSpecUn.State = adStateOpen Then rsSpecUn.Close

'create temp table
    mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Spec_Xref] "
    
    x = ExecuteSQL(mainQry, rscol, rsmodal)

    mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Spec_Xref]( " & _
    "[Spec_Client] [nvarchar](5) NULL," & _
    "[Spec_PPO_Code] [nvarchar](7) NULL," & _
    "[Spec_PPO_Spec] [nvarchar](40) NULL," & _
    "[Spec_Convert_Spec] [nvarchar](15) NULL," & _
    "[Spec_OCN_Matrix] [nvarchar](15) NULL," & _
    "[Spec_Creation_Date] [datetime] NULL," & _
    "[Spec_Misc1] [nvarchar](50) NULL," & _
    "[Spec_OLD_Convert_Spec] [nvarchar](40) NULL," & _
    "[Spec_OLD_Creation_Date] [datetime] NULL," & _
    "[PRV_Off/Hos] [nvarchar](1) NULL," & _
    "[Spec_Provider_Type] [nvarchar](2) NULL)"
    
    x = ExecuteSQL(mainQry, rscol, rsmodal)
'end create temp table
'populate our temp table
Dim tempclient
If STRCLIENT_CODE = "MBA165" Then
    'Dim tempclient
    tempclient = "165"
End If
'20140430
If UCase(STRCLIENT_CODE) = "BENESYS" Then
    'Dim tempclient
    tempclient = "027"
End If

'going to change from outbound to inbound
    strQuery = "select * from (Select distinct spec_code, client_code, ppo_code FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "left JOIN surehit.dbo.Specialty_code ON Spec_Code = Spec_Inbound_Spec " & _
    "AND client_code = spec_client_code where spec_client_code is null AND UPPER(PPO_code) <> 'NONPAR') a " & _
    "where len(a.Spec_Code) > 2 ORDER BY a.spec_code, a.ppo_code"
    '20131018 - where where len(a.Spec_Code)<>0 changed to > 2

    rsSpecUn.Open strQuery, shConn, adOpenStatic, adLockOptimistic

While Not rsSpecUn.EOF
    strQuery = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Temp_Spec_Xref (Spec_Client, Spec_PPO_Code, Spec_PPO_Spec, " & _
        "Spec_Convert_Spec, Spec_OCN_Matrix, Spec_Creation_Date, Spec_Misc1, Spec_OLD_Convert_Spec, " & _
        "Spec_OLD_Creation_Date, [PRV_Off/Hos], Spec_Provider_Type) " & _
        "select '" & tempclient & "', '" & rsSpecUn(2) & "', '" & rsSpecUn(0) & "','','','','','','','',''"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)

    rsSpecUn.MoveNext
Wend


'end populating our temp table.
'Stop
'populate our top window with the values from our temp table
Dim nRows
Dim SQL As String
Dim rsTV As ADODB.Recordset

Set rsTV = New ADODB.Recordset

If rsTV.State = adStateOpen Then rsTV.Close

    SQL = "SELECT * FROM " & STRCLIENT_CODE & ".dbo.Temp_Spec_Xref where spec_client = '" & tempclient & "' ORDER BY Spec_PPO_Spec, Spec_PPO_Code "
    rsTV.Open SQL, shConn, adOpenStatic, adLockOptimistic

    Set DataGrid1.DataSource = rsTV
    DataGrid1.AllowUpdate = True
    DataGrid1.AllowAddNew = True
    DataGrid1.AllowDelete = False
    'done populating our top window

'populate our bottom window with the values from theGrandslam location
    Dim reSpecGrandSlam As New ADODB.Recordset

    Set reSpecGrandSlam = New ADODB.Recordset
    
    If reSpecGrandSlam.State = adStateOpen Then reSpecGrandSlam.Close
        
    SQL = "SELECT * FROM ppoPRG.dbo.table_specialty where table_specialty.spec_client = '" & tempclient & "'  ORDER BY spec_ppo_spec, spec_ppo_code"

    reSpecGrandSlam.Open SQL, npConn, adOpenStatic, adLockOptimistic

    Set DataGrid2.DataSource = reSpecGrandSlam
    DataGrid2.AllowUpdate = False
    DataGrid2.AllowAddNew = True
    DataGrid2.AllowDelete = False
    DataGrid2.EditActive = True
'done populating our bottom window

End Sub

