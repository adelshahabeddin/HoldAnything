VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmKeywords2 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SureHit Slim - Keywords"
   ClientHeight    =   8115
   ClientLeft      =   -15
   ClientTop       =   375
   ClientWidth     =   9900
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8115
   ScaleWidth      =   9900
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAddKeyword 
      Caption         =   "Add Keyword"
      Height          =   495
      Left            =   8040
      TabIndex        =   6
      Top             =   1920
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Height          =   735
      Left            =   240
      TabIndex        =   5
      Top             =   1080
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   1296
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
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   495
      Left            =   8040
      TabIndex        =   2
      Top             =   7440
      Width           =   1455
   End
   Begin VB.TextBox txtRecords 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6120
      TabIndex        =   1
      Text            =   "0"
      Top             =   7440
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   4695
      Left            =   240
      TabIndex        =   0
      Top             =   2520
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   8281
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
   Begin VB.Label lblTable 
      Caption         =   "Table"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2400
      TabIndex        =   4
      Top             =   240
      Width           =   6375
   End
   Begin VB.Label lblRecords 
      Caption         =   "Total Records"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3840
      TabIndex        =   3
      Top             =   7440
      Width           =   2055
   End
End
Attribute VB_Name = "frmKeywords2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAddKeyword_Click()
DataGrid2.DataChanged = True

    Select Case strKeyTable
    Case "Table_Facility_Keyword"
        strQuery = "INSERT INTO surehit.dbo.Table_Facility_Keyword (Inbound_Facility_keyword, Outbound_Facility_Keyword, Outbound_Facility_Type, User_add) " & _
            "select Inbound_Facility_keyword, Outbound_Facility_Keyword, Outbound_Facility_Type, '" & SH_username & "' " & _
            "from  " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Facility_Keyword] "
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Last_Name] "
        x = ExecuteSQL(mainQry, rscol, rsmodal)
    Case "Table_First_Name"
        strQuery = "INSERT INTO surehit.dbo.Table_First_Name (Inbound_First_name, Outbound_first_name, User_add) " & _
            "select Inbound_First_name, Outbound_first_name, '" & SH_username & "' " & _
            "from  " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] "
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Last_Name] "
        x = ExecuteSQL(mainQry, rscol, rsmodal)
    Case "Table_Last_Name"
        strQuery = "INSERT INTO surehit.dbo.Table_Last_Name (Inbound_last_name, Outbound_last_name, User_add) " & _
            "select Inbound_last_name, Outbound_last_name, '" & SH_username & "' " & _
            "from  " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Last_Name] "
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Last_Name] "
        x = ExecuteSQL(mainQry, rscol, rsmodal)
    End Select
    cmdAddKeyword.Enabled = False
End Sub

Private Sub cmdClose_Click()
    Unload frmKeywords2
    viewTable = ""
End Sub

Private Sub Form_Load()
Dim x, nRows
Dim SQL As String
Dim rsKW2 As ADODB.Recordset
    Dim newKeyword As New ADODB.Recordset
    Select Case strKeyTable
        Case "Table_Facility_Keyword"
        ''20130429 - creating temp table for new keyword, to store username.
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Facility_Keyword] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Facility_Keyword]( " & _
                "[Inbound_Facility_keyword] [nvarchar](50) NOT NULL, " & _
                "[Outbound_Facility_Keyword] [nvarchar](50) NULL CONSTRAINT [DF_Temp_Table_Facility_Keyword_Outbound_Facility_Keyword]  DEFAULT (space((0))), " & _
                "[AddDate] [datetime] NULL CONSTRAINT [DF_Temp_Table_Facility_Keyword_AddDate]  DEFAULT (getdate()), " & _
                "[Outbound_Facility_Type] [nvarchar](50) NULL CONSTRAINT [DF_Temp_Table_Facility_Keyword_Outbound_Facility_Type]  DEFAULT (space((0)))," & _
                "[User_add] [varchar](50) NULL ) "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            '20130429 - top form
            'Dim newKeyword As New ADODB.Recordset
    
            SQL = "SELECT * FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Facility_Keyword "
            Set newKeyword = New ADODB.Recordset
            newKeyword.Open SQL, shConn, adOpenStatic, adLockOptimistic

            Set DataGrid2.DataSource = newKeyword
            DataGrid2.AllowUpdate = True
            DataGrid2.AllowAddNew = True
            DataGrid2.AllowDelete = False
            DataGrid2.EditActive = True
            '20130429 end
            SQL = "SELECT * FROM " & strKeyTable & " ORDER BY Inbound_Facility_Keyword"
        Case "Table_First_Name"
        '20130429 - creating temp table for new keyword, to store username.
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name]( " & _
                "[Inbound_First_Name] [nvarchar](50) NULL, " & _
                "[OutBound_First_Name] [nvarchar](50) NOT NULL CONSTRAINT [DF_Temp_Table_First_Name_OutBound_First_Name]  DEFAULT (space((0))), " & _
                "[AddDate] [datetime] NULL CONSTRAINT [DF_Table_First_Name_AddDate]  DEFAULT (getdate()), " & _
                "[User_add] [varchar](50) NULL ) "
            x = ExecuteSQL(mainQry, rscol, rsmodal)

            'Dim newKeyword As New ADODB.Recordset
    
            SQL = "SELECT * FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_First_Name "
            Set newKeyword = New ADODB.Recordset
            newKeyword.Open SQL, shConn, adOpenStatic, adLockOptimistic

            Set DataGrid2.DataSource = newKeyword
            DataGrid2.AllowUpdate = True
            DataGrid2.AllowAddNew = True
            DataGrid2.AllowDelete = False
            DataGrid2.EditActive = True
            SQL = "SELECT * FROM " & strKeyTable & " ORDER BY Inbound_First_Name"
        Case "Table_Last_Name"
        '20130429 - creating temp table for new keyword, to store username.
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Last_Name] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Last_Name]( " & _
            "[Inbound_Last_Name] [nvarchar](50) NULL, " & _
            "[OutBound_Last_Name] [nvarchar](50) NOT NULL CONSTRAINT [DF_Temp_Table_Last_Name_OutBound_Last_Name]  DEFAULT (space((0))), " & _
            "[AddDate] [datetime] NULL CONSTRAINT [DF_Table_Last_Name_AddDate]  DEFAULT (getdate()), " & _
            "[User_add] [varchar](50) NULL ) "
            x = ExecuteSQL(mainQry, rscol, rsmodal)

            'Dim newKeyword As New ADODB.Recordset
    
            SQL = "SELECT * FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Last_Name "
            Set newKeyword = New ADODB.Recordset
            newKeyword.Open SQL, shConn, adOpenStatic, adLockOptimistic

            Set DataGrid2.DataSource = newKeyword
            DataGrid2.AllowUpdate = True
            DataGrid2.AllowAddNew = True
            DataGrid2.AllowDelete = False
            DataGrid2.EditActive = True
            SQL = "SELECT * FROM " & strKeyTable & " ORDER BY Inbound_Last_Name"
    End Select
    Set rsKW2 = New ADODB.Recordset
    rsKW2.Open SQL, shConn, adOpenStatic, adLockOptimistic
    txtRecords.Text = rsKW2.RecordCount

    lblTable.Caption = strKeyTable

    Set DataGrid1.DataSource = rsKW2
    DataGrid1.AllowUpdate = True
    DataGrid1.AllowAddNew = False
    DataGrid1.AllowDelete = True
    
End Sub
