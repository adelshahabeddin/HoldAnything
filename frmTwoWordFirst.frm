VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmTwoWordFirst 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   7800
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11985
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7800
   ScaleWidth      =   11985
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAddKeyword 
      Caption         =   "Add"
      Height          =   615
      Left            =   8520
      TabIndex        =   2
      Top             =   3120
      Width           =   2895
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Height          =   4335
      Left            =   600
      TabIndex        =   1
      Top             =   3240
      Width           =   7575
      _ExtentX        =   13361
      _ExtentY        =   7646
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
      Height          =   2175
      Left            =   600
      TabIndex        =   0
      Top             =   600
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   3836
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
      Caption         =   "Info"
      Height          =   3615
      Left            =   8520
      TabIndex        =   3
      Top             =   3960
      Width           =   3135
      Begin VB.Label Label1 
         Caption         =   $"frmTwoWordFirst.frx":0000
         Height          =   3255
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   2895
      End
   End
End
Attribute VB_Name = "frmTwoWordFirst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdAddKeyword_Click()
Dim rsPPOUn2 As New ADODB.Recordset

'frmDataErrii = 1
'cntErrors = DataGrid1

'theRows
'adodcname.Recordset.RecordCount

'strquery = "select a.Office as Office, a.inbound_last_name as Last_Name, a.inbound_middle_init as Middle_Init, a.inbound_first_name as First_Name, a.outbound_first_name as Outbound_First_Name, a.outbound_middle_init as Outbound_Middle_Init from " & _
'           " " & STRCLIENT_CODE & ".[dbo].Temp_Table_First_Name a"
'rsPPOUn2.Open strquery, shConn, adOpenStatic, adLockOptimistic
'theRows = rsPPOUn2.RecordCount

For i = 0 To theRows

'rsPPOUn2.Close
'strquery = "select UPPER('" & frmTwoWordFirst.DataGrid1.Columns(0).Value & "'), UPPER('" & frmTwoWordFirst.DataGrid1.Columns(1).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid1.Columns(2).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid1.Columns(3).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid1.Columns(4).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid1.Columns(5).Value & "') "
'rsPPOUn2.Open strquery, shConn, adOpenStatic, adLockOptimistic

    strQuery = "INSERT INTO surehit.dbo.Table_First_Name (Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, User_Add, AddDate) " & _
        "select UPPER('" & frmTwoWordFirst.DataGrid1.Columns(3).Value & "'), UPPER('" & frmTwoWordFirst.DataGrid1.Columns(4).Value & "'), UPPER('" & frmTwoWordFirst.DataGrid1.Columns(5).Value & "'), 'BLI', getdate() " & _
        " " & _
        " " & _
        " "
'    strQuery = "INSERT INTO surehit.dbo.Table_First_Name (Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, User_Add, AddDate) " & _
        "select distinct Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, 'BLI', AddDate " & _
        "from  " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
        "where ltrim(rtrim(" & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name].Outbound_First_Name)) <> '' " & _
        "and outbound_first_name <> inbound_first_name "
    
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    If spErr Like "*Duplicate key was ignored*" Then
                spErr = ""
    End If
Next
'20180524 - we should still call keywords before loading the visible screen
'Stop
'20180524 - end
'20180618 - making call to update the names with cross references again.
x = ExecuteSP("Keyword2_Client_new" & "'" & strDB & "'", spErr)

'Next

strQuery = "select a.Office as Office, a.inbound_last_name as Last_Name, a.inbound_middle_init as Middle_Init, a.inbound_first_name as First_Name, a.outbound_first_name as Outbound_First_Name, a.outbound_middle_init as Outbound_Middle_Init from " & _
           " " & STRCLIENT_CODE & ".[dbo].Temp_Table_First_Name a"
'strQuery = "SELECT DISTINCT a.[85_Last_Org] as Office, a.[82_Last_Org] as Last_Name, a.[82_First] as First_Name " & _
"FROM surehit.dbo.inbound_EDI_Providers a " & _
"WHERE a.[82_First] like '% %' and a.[82_first] not in( " & _
"select outbound_first_name from surehit.dbo.table_first_name) "
rsPPOUn2.Open strQuery, shConn, adOpenStatic, adLockOptimistic


theRows = rsPPOUn2.RecordCount
If theRows = 0 Then
    Unload frmTwoWordFirst

Else

'DataGrid1.DataChanged = True
    
'20180515 - comment out the call below:
'    Call DataGrid1_Click


'        mainQry = "insert into " & STRCLIENT_CODE & ".dbo.temp_name select * from rsPPOUn2 "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    frmTwoWordFirst2.Show 1
'    strQuery = "INSERT INTO surehit.dbo.Table_First_Name (Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, AddDate) " & _
        "select Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, AddDate " & _
        "from  " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
        "where ltrim(rtrim(" & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name].Outbound_First_Name)) <> '' "
'    x = ExecuteSQL2(strQuery, spErr, sqlRow)

'Unload frmTwoWordFirst2

'Unload frmTwoWordFirst
End If
End Sub
'Private Sub DataGrid1_Click()

'    DataGrid1.SetFocus
'    DataGrid1.DataChanged = True
    'DataGrid1.DataChanged = True

'End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsPPOUn2 As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String


'PlaySound ByVal "hgotohell.wav", 0&, SND_ASYNC

ii = 1

strQuery = "select a.Office as Office, a.inbound_last_name as Last_Name, a.inbound_middle_init as Middle_Init, a.inbound_first_name as First_Name, a.outbound_first_name as Outbound_First_Name, a.outbound_middle_init as Outbound_Middle_Init from " & _
           " " & STRCLIENT_CODE & ".[dbo].Temp_Table_First_Name a"
'strQuery = "SELECT DISTINCT a.[85_Last_Org] as Office, a.[82_Last_Org] as Last_Name, a.[82_First] as First_Name " & _
"FROM surehit.dbo.inbound_EDI_Providers a " & _
"WHERE a.[82_First] like '% %' and a.[82_first] not in( " & _
"select outbound_first_name from surehit.dbo.table_first_name) "


rsPPOUn2.Open strQuery, shConn, adOpenStatic, adLockOptimistic


theRows = rsPPOUn2.RecordCount
    
While Not rsPPOUn2.EOF
    
    ii = ii + 1
    rsPPOUn2.MoveNext
Wend
cntPPO = ii - 1


Dim NewcntTemp As Integer
NewcntTemp = 0
'flgSecondaryIsZeroBackToPopulate = "N"
'mainQry = "Select Count(Inbound_First_Name) As Total FROM " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name]"
'x = ExecuteSQL(mainQry, rscol, rsmodal)
'NewcntTemp = Trim(rscol(0, 0))
'If NewcntTemp > 1 Then
'
'mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] "
'            x = ExecuteSQL(mainQry, rscol, rsmodal)
'            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name]( " & _
                "[Inbound_First_Name] [nvarchar](50) NULL, " & _
                "[OutBound_First_Name] [nvarchar](50) NOT NULL CONSTRAINT [DF_Temp_Table_First_Name_OutBound_First_Name]  DEFAULT (space((0))), " & _
                "[AddDate] [datetime] NULL CONSTRAINT [DF_Table_First_Name_AddDate]  DEFAULT (getdate()), " & _
                "[User_add] [varchar](50) NULL ) "
'            x = ExecuteSQL(mainQry, rscol, rsmodal)

            'Dim newKeyword As New ADODB.Recordset
    
            SQL = "SELECT * FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_First_Name "
            Set newKeyword = New ADODB.Recordset
            newKeyword.Open SQL, shConn, adOpenStatic, adLockOptimistic

            Set DataGrid2.DataSource = newKeyword
            DataGrid2.AllowUpdate = True
            DataGrid2.AllowAddNew = True
            DataGrid2.AllowDelete = False
            DataGrid2.EditActive = True
            SQL = "SELECT * FROM surehit.dbo.Table_First_Name ORDER BY Inbound_First_Name"

Set rsKW2 = New ADODB.Recordset
    rsKW2.Open SQL, shConn, adOpenStatic, adLockOptimistic
    'txtRecords.Text = rsKW2.RecordCount

    'lblTable.Caption = strKeyTable

    Set DataGrid2.DataSource = rsKW2
    DataGrid2.AllowUpdate = True
    DataGrid2.AllowAddNew = True
    DataGrid2.AllowDelete = True
    DataGrid2.AllowRowSizing = True

Set DataGrid1.DataSource = rsPPOUn2
    DataGrid1.AllowUpdate = True
    DataGrid1.AllowAddNew = False
    DataGrid1.AllowDelete = False
    DataGrid1.AllowRowSizing = True
    DataGrid1.EditActive = True
    

End Sub




