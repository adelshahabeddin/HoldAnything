VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmTwoWordFirstNew 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Name X-Ref Window"
   ClientHeight    =   9105
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   13650
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9105
   ScaleWidth      =   13650
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Height          =   1215
      Left            =   8040
      Picture         =   "frmTwoWordFirstNew.frx":0000
      ScaleHeight     =   1155
      ScaleWidth      =   4635
      TabIndex        =   18
      Top             =   7800
      Width           =   4695
   End
   Begin VB.CommandButton cmdAllowNameNPI 
      Caption         =   "Allow Name for NPI"
      Height          =   735
      Left            =   9240
      TabIndex        =   15
      Top             =   6840
      Width           =   1815
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Make Your X-ref"
      Height          =   735
      Left            =   6960
      TabIndex        =   7
      Top             =   6840
      Width           =   2055
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Apply GOV NPI Name xref"
      Height          =   735
      Left            =   840
      TabIndex        =   6
      Top             =   3840
      Width           =   2055
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Apply Full Name X-ref"
      Height          =   735
      Left            =   840
      TabIndex        =   5
      Top             =   2400
      Width           =   2055
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Close"
      Height          =   735
      Left            =   11280
      TabIndex        =   4
      Top             =   6840
      Width           =   1935
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Apply Name to first and last"
      Height          =   735
      Left            =   720
      TabIndex        =   3
      Top             =   6840
      Width           =   2175
   End
   Begin MSDataGridLib.DataGrid DataGrid3 
      Height          =   735
      Left            =   3240
      TabIndex        =   2
      Top             =   3840
      Width           =   9735
      _ExtentX        =   17171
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
      ColumnCount     =   5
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
      BeginProperty Column02 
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
      BeginProperty Column03 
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
      BeginProperty Column04 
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
         BeginProperty Column02 
         EndProperty
         BeginProperty Column03 
         EndProperty
         BeginProperty Column04 
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Height          =   735
      Left            =   3240
      TabIndex        =   1
      Top             =   5400
      Width           =   9735
      _ExtentX        =   17171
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
      ColumnCount     =   5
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
      BeginProperty Column02 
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
      BeginProperty Column03 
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
      BeginProperty Column04 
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
         BeginProperty Column02 
         EndProperty
         BeginProperty Column03 
         EndProperty
         BeginProperty Column04 
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   735
      Left            =   3240
      TabIndex        =   0
      Top             =   2400
      Width           =   9735
      _ExtentX        =   17171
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
      ColumnCount     =   5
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
      BeginProperty Column02 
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
      BeginProperty Column03 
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
      BeginProperty Column04 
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
         BeginProperty Column02 
         EndProperty
         BeginProperty Column03 
         EndProperty
         BeginProperty Column04 
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame1 
      Caption         =   "Our New Name X-Ref"
      Height          =   1335
      Left            =   600
      TabIndex        =   8
      Top             =   5040
      Width           =   12735
   End
   Begin VB.Frame Frame2 
      Caption         =   "Results from Gov't NPI lookup"
      Height          =   1335
      Left            =   600
      TabIndex        =   9
      Top             =   3480
      Width           =   12735
   End
   Begin VB.Frame Frame3 
      Caption         =   "Inbound Name to be Adjusted"
      Height          =   1335
      Left            =   600
      TabIndex        =   10
      Top             =   2040
      Width           =   12735
   End
   Begin VB.Frame Frame4 
      Caption         =   "Its just a bad name and I want to have it blanked"
      Height          =   2295
      Left            =   600
      TabIndex        =   13
      Top             =   6600
      Width           =   6015
      Begin VB.CommandButton cmdXrefLast 
         Caption         =   "X-ref Last Name Value"
         Height          =   735
         Left            =   3000
         TabIndex        =   17
         Top             =   1320
         Width           =   2295
      End
      Begin VB.CommandButton cmdXrefFirst 
         Caption         =   "X-ref First Name Value"
         Height          =   735
         Left            =   120
         TabIndex        =   16
         Top             =   1320
         Width           =   2415
      End
      Begin VB.Label Label3 
         Caption         =   "If the name you clicked is bad, and truly want to add it to the First and Last Name Tables to X-ref as blank, click this button"
         Height          =   735
         Left            =   2520
         TabIndex        =   14
         Top             =   240
         Width           =   3255
      End
   End
   Begin VB.Label Label2 
      Caption         =   $"frmTwoWordFirstNew.frx":5A3F
      Height          =   855
      Left            =   720
      TabIndex        =   12
      Top             =   960
      Width           =   12375
   End
   Begin VB.Label Label1 
      Caption         =   "SureHit Full Name X-Ref"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   22.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   3960
      TabIndex        =   11
      Top             =   240
      Width           =   5535
   End
End
Attribute VB_Name = "frmTwoWordFirstNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAllowNameNPI_Click()
'20181016 - if we say always allow, then we want to use what we have in our 837.
'If frmTwoWordFirstNew.DataGrid2.Columns(0) = "" Or frmTwoWordFirstNew.DataGrid2.Columns(1) = "" Then


'msgBox "It looks like you are trying to apply a blank First or Last name to the x-ref table." & vbCrLf & "Please apply that name only by clicking the appropriate button in the bottom left of the form." & vbCrLf & "If you feel this is an issue, see a developer.", vbOKOnly, "Full Name X-ref should not be blank!"
'       Screen.MousePointer = vbDefault
'       GoTo NotGoingToAddIt
'Else
'SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
"AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI], Always_Allow) " & _
"SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "', " & _
"UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(0).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(1).Value & "'), UPPER(isnull('" & frmTwoWordFirstNew.DataGrid2.Columns(2).Value & "',space(0))), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(3).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(4).Value & "'), " & _
"getdate(), '" & SH_username & "', '', '','', '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "', 'Y' "
SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
"AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI], Always_Allow) " & _
"SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "', " & _
"'', '', '', '', '', " & _
"getdate(), '" & SH_username & "', '', '','', '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "', 'Y' "

x = ExecuteSQL2(SQL, spErr, sqlRow)
'End If
NotGoingToAddIt:
'Stop
'Unload frmTwoWordFirstNew
cmdAllowNameNPI.Enabled = False
cmdAllowNameNPI.Caption = "You have applied this x-ref"
cmdAllowNameNPI.Enabled = False

'20181024 - we want to delete
SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
"where [82_NPI] = '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "' " & _
"and [PRV_Last_Name] = UPPER('" & Replace(frmTwoWordFirstNew.DataGrid2.Columns(0).Value, "'", "") & "') " & _
"and [PRV_FIRST_Name] = UPPER('" & Replace(frmTwoWordFirstNew.DataGrid2.Columns(1).Value, "'", "") & "') "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20181024 - end

'20180628 - we will set this to hopefully refresh the frmKeywords screen
    strRefreshKeywordAfterFullNameXref = "Y"
'20180628 - end
Unload frmTwoWordFirstNew
End Sub

Private Sub cmdXrefFirst_Click()
    strKeyTable = "Table_First_Name"
    frmKeywords2.Show 1
    '20181023
    strWeReallyDoubleClickedKeyword = "Y"
End Sub

Private Sub cmdXrefLast_Click()
'20200528 - this was looking at Table_First_Name
    strKeyTable = "Table_Last_Name"
    frmKeywords2.Show 1
    '20181023
    strWeReallyDoubleClickedKeyword = "Y"
End Sub

Private Sub Command1_Click()
strWeReallyDoubleClickedKeyword = "Y"
Unload frmTwoWordFirstNew
End Sub

Private Sub Command2_Click()
Unload frmTwoWordFirstNew
'Stop
'frmTwoWordFirstNew.Show 1
'Stop
If frmKeywords.Visible Then
    '20180628 - makes it crash
    'Unload frmKeywords
    'frmKeywords.Show 1
End If

End Sub

Private Sub Command3_Click()

'20180626 - this wasnt working on just jasons broken name, need to find out why
'Stop

'20180517 - instead, lets insert this data into a temp table, then have the datagrid2 read from that table
mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Full_Name_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

'20170327 - edited the table to show all columns in Unmatched_Client_Xref in the Temp table as well.
mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Full_Name_Xref]( " & _
    "[Inbound_Last_Name] [varchar](50) NULL, " & _
    "[Inbound_First_Name] [varchar](50) NULL, " & _
    "[Inbound_Middle_Init] [varchar](50) NULL, " & _
    "[Inbound_Suffix] [varchar](50) NULL, " & _
    "[Inbound_Degree] [varchar](50) NULL, " & _
    "[Outbound_Last_Name] [varchar](50) NULL, " & _
    "[Outbound_First_Name] [varchar](50) NULL, " & _
    "[Outbound_Middle_Init] [varchar](50) NULL, " & _
    "[Outbound_Suffix] [varchar](50) NULL, " & _
    "[Outbound_Degree] [varchar](50) NULL, " & _
    "[82_NPI] [varchar](10) NULL) "

 x = ExecuteSQL(mainQry, rscol, rsmodal)
 
SQL = "Insert Into " & STRCLIENT_CODE & ".[dbo].[Temp_Full_Name_Xref] ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, [82_NPI]) " & _
"SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "', " & _
"'','','','','','" & strFrmNPI & "' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20180517 - end thought

'    SQL = "SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "' "
    SQL = "SELECT Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, [82_NPI] from " & STRCLIENT_CODE & ".[dbo].[Temp_Full_Name_Xref]"
    Set rsKW_dg2 = New ADODB.Recordset
    'rsKW_dg2.Open SQL, shConn, adUseClient, adLockOptimistic
    rsKW_dg2.Open SQL, shConn, adOpenStatic, adLockOptimistic
    
    Set DataGrid2.DataSource = rsKW_dg2

'lets set our datagrid 2
DataGrid2.Columns(0).Caption = "Last Name"
DataGrid2.Columns(1).Caption = "First Name"
DataGrid2.Columns(2).Caption = "Middle Init"
DataGrid2.Columns(3).Caption = "Suffix"
DataGrid2.Columns(4).Caption = "Degree"
DataGrid2.Columns(5).Caption = "82_NPI"

'DataGrid1.Columns.Add (2)
    DataGrid2.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid2.Columns(1).Width = 2000   '[82_Last_Org]
    DataGrid2.Columns(2).Width = 2000   '[82_First]
    DataGrid2.Columns(3).Width = 1200   '[82_Middle]
    DataGrid2.Columns(4).Width = 1200   '[82_Suffix]
    DataGrid2.Columns(5).Width = 1000   '[82_NPI]

    DataGrid2.AllowUpdate = True
    DataGrid2.AllowAddNew = False
    DataGrid2.AllowDelete = False
'DataGrid2.Caption = .d .Item(0, 1) = DataGrid1.Columns(0).Text
'DataGrid2.Columns(0).Value = DataGrid1.Columns(0).Text
'DataGrid2.Columns(1).Text = DataGrid1.Columns(1).Text
'DataGrid2.Columns(2).Text = DataGrid1.Columns(2).Text
'DataGrid2.Columns(3).Text = DataGrid1.Columns(3).Text
'DataGrid2.Columns(4).Text = DataGrid1.Columns(4).Text
End Sub

Private Sub Command4_Click()
'Call GOVNPI_Conn
'Set GOV_Values = New ADODB.Recordset
'Set GOV_TIN = New ADODB.Recordset
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

'20180517 - instead, lets insert this data into a temp table, then have the datagrid2 read from that table
mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Full_Name_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

'20170327 - edited the table to show all columns in Unmatched_Client_Xref in the Temp table as well.
mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Full_Name_Xref]( " & _
    "[Inbound_Last_Name] [varchar](50) NULL, " & _
    "[Inbound_First_Name] [varchar](50) NULL, " & _
    "[Inbound_Middle_Init] [varchar](50) NULL, " & _
    "[Inbound_Suffix] [varchar](50) NULL, " & _
    "[Inbound_Degree] [varchar](50) NULL, " & _
    "[Outbound_Last_Name] [varchar](50) NULL, " & _
    "[Outbound_First_Name] [varchar](50) NULL, " & _
    "[Outbound_Middle_Init] [varchar](50) NULL, " & _
    "[Outbound_Suffix] [varchar](50) NULL, " & _
    "[Outbound_Degree] [varchar](50) NULL, " & _
    "[82_NPI] [varchar](10) NULL) "

 x = ExecuteSQL(mainQry, rscol, rsmodal)

'we've got to get our info again
If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20180711 - comment this out
'mainQry = "select [82_NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where bli_key = '" & intKeywordRowSelect & "' + 1 "
'GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'20180711 - done commenting out
'20180711 - we will use "strFrmNPI" instead of govtin(0)
'SQL = "select Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "'  "
SQL = "select Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & strFrmNPI & "'  "
                
                GOV_Values.Open SQL, npConn, adOpenStatic, adLockOptimistic
'select '" & Replace(GOVTIN(7), "'", "") & "' ,
'GOV_Values(0) = Replace(GOV_Values(0), "'", "")
'GOV_Values(1) = Replace(GOV_Values(1), "'", "")
'GOV_Values(2) = Replace(GOV_Values(2), "'", "")

'SQL = "Insert Into " & STRCLIENT_CODE & ".[dbo].[Temp_Full_Name_Xref] ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, [82_NPI]) " & _
"select upper('" & GOV_Values(0) & "'), upper('" & GOV_Values(1) & "'), upper('" & GOV_Values(2) & "'), upper('" & GOV_Values(3) & "'), upper('" & GOV_Values(4) & "'), " & _
"'','','','','', '" & GOVTIN(0) & "' "
SQL = "Insert Into " & STRCLIENT_CODE & ".[dbo].[Temp_Full_Name_Xref] ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, [82_NPI]) " & _
"select upper('" & Replace(GOV_Values(0), "'", "") & "'), upper('" & Replace(GOV_Values(1), "'", "") & "'), upper('" & Replace(GOV_Values(2), "'", "") & "'), upper('" & GOV_Values(3) & "'), upper('" & GOV_Values(4) & "'), " & _
"'','','','','', '" & strFrmNPI & "' "

'Replace(" & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[85_country], 'A', '')

x = ExecuteSQL2(SQL, spErr, sqlRow)

    SQL = "SELECT Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, [82_NPI] from " & STRCLIENT_CODE & ".[dbo].[Temp_Full_Name_Xref]"
    Set rsKW_dg3 = New ADODB.Recordset
        rsKW_dg3.Open SQL, shConn, adOpenStatic, adLockOptimistic
    
    Set DataGrid2.DataSource = rsKW_dg3
'20180517 - end thought

''Call GOVNPI_Conn
''If npConn.State = adStateOpen Then npConn.Close

'If GOVTIN.State = adStateOpen Then GOVTIN.Close
''If npConn.State = adStateOpen Then npConn.Close
''Call GOVNPI_Conn
'mainQry = "select [82_NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
'          "where bli_key = '" & intKeywordRowSelect & "' + 1 "
'GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'
''SQL = "select Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_credential " & _
'                "from gov_npi.dbo.government_npi " & _
'                "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "' "
'SQL = "select Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
'                "from gov_npi.dbo.government_npi " & _
'                "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "'  "
'
'                GOV_Values.Open SQL, npConn, adOpenStatic, adLockOptimistic
'                'GOV_Values.Open SQL, npConn, adOpenDynamic, adLockOptimistic
'
'                Set DataGrid2.DataSource = GOV_Values
'    'GOV_Values.Open SQL, shConn, adOpenStatic, adLockOptimistic
DataGrid2.Columns(0).Caption = "Last Name"
DataGrid2.Columns(1).Caption = "First Name"
DataGrid2.Columns(2).Caption = "Middle Init"
DataGrid2.Columns(3).Caption = "Suffix"
DataGrid2.Columns(4).Caption = "Degree"
DataGrid2.Columns(5).Caption = "[82_NPI]"

    DataGrid2.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid2.Columns(1).Width = 2000   '[82_Last_Org]
    DataGrid2.Columns(2).Width = 2000   '[82_First]
    DataGrid2.Columns(3).Width = 1200   '[82_Middle]
    DataGrid2.Columns(4).Width = 1200   '[82_Suffix]
    DataGrid2.Columns(5).Width = 1000   '[82_NPI]
    
    DataGrid2.AllowUpdate = True
    DataGrid2.AllowAddNew = False
    DataGrid2.AllowDelete = False

End Sub

Private Sub Command5_Click()
'Table_Full_Name_Xref
'20180518
If frmTwoWordFirstNew.DataGrid2.Columns(0) = "" Or frmTwoWordFirstNew.DataGrid2.Columns(1) = "" Then
'20190110 - ADDED STATEMENT TO ALLOW X-REF OF BLANK NAME
'Stop
SQL = "INSERT INTO Table_Full_Name_Xref ( Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "', '', '', '', '', '', getdate(), '" & SH_username & "', '', '','', '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "' "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "INSERT INTO Table_Full_Name_Xref ( Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI], Always_Allow) SELECT '', '', '', '', '', getdate(), '" & SH_username & "', '', '','', '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "', 'Y' "

x = ExecuteSQL2(SQL, spErr, sqlRow)

'20181024 - we want to delete
SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match where [82_NPI] = '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "' and [PRV_Last_Name] = '" & strFrmLast & "' and [PRV_FIRST_Name] = '" & strFrmFirst & "' "
x = ExecuteSQL2(SQL, spErr, sqlRow)

'Stop
'20190110 - ADDED STATEMENT TO ALLOW X-REF OF BLANK NAME - END
'MsgBox "It looks like you are trying to apply a blank First or Last name to the x-ref table." & vbCrLf & "Please apply that name only by clicking the appropriate button in the bottom left of the form." & vbCrLf & "If you feel this is an issue, see a developer.", vbOKOnly, "Full Name X-ref should not be blank!"
'       Screen.MousePointer = vbDefault
'       GoTo NotGoingToAddIt
Else

'20180924 - we want to keep the first degree, before the comma, if its there
    If frmTwoWordFirstNew.DataGrid2.Columns(4).Value Like "*,*" Then
        frmTwoWordFirstNew.DataGrid2.Columns(4).Value = Left(frmTwoWordFirstNew.DataGrid2.Columns(4).Value, (InStr(frmTwoWordFirstNew.DataGrid2.Columns(4).Value, ",")) - 1)
    End If
'20180924 - end

'20181010 - Gerard wants us to set it so we dont see it come up again, so perhaps the always allow flag should be set too...
SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
"AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
"SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "', " & _
"UPPER('" & Replace(frmTwoWordFirstNew.DataGrid2.Columns(0).Value, "'", "") & "'), UPPER('" & Replace(frmTwoWordFirstNew.DataGrid2.Columns(1).Value, "'", "") & "'), UPPER(isnull('" & Replace(frmTwoWordFirstNew.DataGrid2.Columns(2).Value, "'", "") & "',space(0))), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(3).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(4).Value & "'), " & _
"getdate(), '" & SH_username & "', '', '','', '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "' "

x = ExecuteSQL2(SQL, spErr, sqlRow)

'20181010 - right here, make it add in the values we are x-reffing to, with the always allow flag.
SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI], Always_Allow) " & _
"SELECT UPPER('" & Replace(frmTwoWordFirstNew.DataGrid2.Columns(0).Value, "'", "") & "'), UPPER('" & Replace(frmTwoWordFirstNew.DataGrid2.Columns(1).Value, "'", "") & "'), UPPER(isnull('" & Replace(frmTwoWordFirstNew.DataGrid2.Columns(2).Value, "'", "") & "',space(0))), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(3).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(4).Value & "'), " & _
"getdate(), '" & SH_username & "', '', '','', '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "', 'Y' "

x = ExecuteSQL2(SQL, spErr, sqlRow)

'20181024 - we want to delete
SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
"where [82_NPI] = '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "' " & _
"and [PRV_Last_Name] = UPPER('" & Replace(frmTwoWordFirstNew.DataGrid2.Columns(0).Value, "'", "") & "') " & _
"and [PRV_FIRST_Name] = UPPER('" & Replace(frmTwoWordFirstNew.DataGrid2.Columns(1).Value, "'", "") & "') "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20181024 - end
End If
'NotGoingToAddIt:
'Stop
'Unload frmTwoWordFirstNew
Command5.Enabled = False
Command5.Caption = "You have applied this x-ref"
Command5.Enabled = False

'20180628 - we will set this to hopefully refresh the frmKeywords screen
    strRefreshKeywordAfterFullNameXref = "Y"
    strGlobalMadeNameXref = "Y"
'20180628 - end
NotGoingToAddIt:
Unload frmTwoWordFirstNew
End Sub

Private Sub Form_Load()
Dim x, nRows
Dim SQL As String

'DataGrid1.Columns(0) = frmKeywords.DataGrid1.Col
'DataGrid1.Columns(0) = UCase(frmKeywords.DataGrid1.Columns(frmKeywords.DataGrid1.Col).Value)
'20181016 - if we are doing the office then we do an if:
If UCase(strShowOfficeOrNames) = "OFFICE" Then
    SQL = "SELECT '" & strFrmOffice & "' , '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "' , '" & strFrmNPI & "' "
Else
    SQL = "SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "' , '" & strFrmNPI & "' "
End If
    Set rsKW = New ADODB.Recordset
    rsKW.Open SQL, shConn, adOpenStatic, adLockOptimistic
    Set DataGrid1.DataSource = rsKW
'DataGrid1.Columns(0) = strFrmLast
'DataGrid1.Columns(0) = strFrmFirst
'DataGrid1.Columns(0) = strFrmMiddle
'DataGrid1.Columns(0) = strFrmSuffix
'DataGrid1.Columns(0) = strFrmDegree

If UCase(strShowOfficeOrNames) = "OFFICE" Then
DataGrid1.Columns(0).Caption = "Office Name"
DataGrid1.Columns(1).Caption = "Last Name"
DataGrid1.Columns(2).Caption = "First Name"
DataGrid1.Columns(3).Caption = "Middle Init"
DataGrid1.Columns(4).Caption = "Suffix"
DataGrid1.Columns(5).Caption = "Degree"
DataGrid1.Columns(6).Caption = "82_NPI"
Else
DataGrid1.Columns(0).Caption = "Last Name"
DataGrid1.Columns(1).Caption = "First Name"
DataGrid1.Columns(2).Caption = "Middle Init"
DataGrid1.Columns(3).Caption = "Suffix"
DataGrid1.Columns(4).Caption = "Degree"
DataGrid1.Columns(5).Caption = "82_NPI"
End If
'DataGrid1.Columns.Add (2)
    
If UCase(strShowOfficeOrNames) = "OFFICE" Then
    DataGrid1.Columns(0).Width = 3000
    DataGrid1.Columns(1).Width = 3000   '[85_Last_Org]
    DataGrid1.Columns(2).Width = 2000   '[82_Last_Org]
    DataGrid1.Columns(3).Width = 2000   '[82_First]
    DataGrid1.Columns(4).Width = 1200   '[82_Middle]
    DataGrid1.Columns(5).Width = 1200   '[82_Suffix]
    DataGrid1.Columns(6).Width = 1000   '[82_NPI]
Else
    DataGrid1.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid1.Columns(1).Width = 2000   '[82_Last_Org]
    DataGrid1.Columns(2).Width = 2000   '[82_First]
    DataGrid1.Columns(3).Width = 1200   '[82_Middle]
    DataGrid1.Columns(4).Width = 1200   '[82_Suffix]
    DataGrid1.Columns(5).Width = 1000   '[82_NPI]
End If
    DataGrid1.AllowUpdate = True
    DataGrid1.AllowAddNew = False
    DataGrid1.AllowDelete = False
    
'lets set our datagrid 2
If UCase(strShowOfficeOrNames) = "OFFICE" Then
DataGrid2.Columns(0).Caption = "Office Name"
DataGrid2.Columns(1).Caption = "Last Name"
DataGrid2.Columns(2).Caption = "First Name"
DataGrid2.Columns(3).Caption = "Middle Init"
DataGrid2.Columns(4).Caption = "Suffix"
DataGrid2.Columns.Add (5)
DataGrid2.Columns(5).Caption = "Degree"
Else
DataGrid2.Columns(0).Caption = "Last Name"
DataGrid2.Columns(1).Caption = "First Name"
DataGrid2.Columns(2).Caption = "Middle Init"
DataGrid2.Columns(3).Caption = "Suffix"
DataGrid2.Columns(4).Caption = "Degree"
'DataGrid2.Columns(5).Caption = "NPI"
End If
'DataGrid1.Columns.Add (2)
If UCase(strShowOfficeOrNames) = "OFFICE" Then
    DataGrid2.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid2.Columns(1).Width = 3000   '[85_Last_Org]
    DataGrid2.Columns(2).Width = 2000   '[82_Last_Org]
    DataGrid2.Columns(3).Width = 2000   '[82_First]
    DataGrid2.Columns(4).Width = 1200   '[82_Middle]
    DataGrid2.Columns(5).Width = 1200   '[82_Suffix]
Else
    DataGrid2.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid2.Columns(1).Width = 2000   '[82_Last_Org]
    DataGrid2.Columns(2).Width = 2000   '[82_First]
    DataGrid2.Columns(3).Width = 1200   '[82_Middle]
    DataGrid2.Columns(4).Width = 1200   '[82_Suffix]
    'DataGrid2.Columns(5).Width = 1000   '[82_Suffix]
End If
    DataGrid2.AllowUpdate = True
    DataGrid2.AllowAddNew = False
    DataGrid2.AllowDelete = False
    
'lets do datagrid 3 - govnpi data
'we want the inbound NPI number from bli_key of what we selected + 1
'so select npi where bli_key = intKeywordRowSelect + 1
If npConn.State = adStateOpen Then npConn.Close
Call GOVNPI_Conn
'Set GOV_Values = New ADODB.Recordset
'Set GOV_TIN = New ADODB.Recordset
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

'Call GOVNPI_Conn
'If npConn.State = adStateOpen Then npConn.Close

If GOVTIN.State = adStateOpen Then GOVTIN.Close
If strFromKeyWords_No_GOVNPI_Match = "Y" Then
    strFromKeyWords_No_GOVNPI_Match = ""
    'mainQry = "select [82_NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where bli_key = '" & intKeywordRowSelect & "' "
'20180928 - adding 4 apostrophes to replace a single apostrophe to nothing
If UCase(strShowOfficeOrNames) = "OFFICE" Then
'20181018 - was just the 4 apostrophes
    'SQL = "select ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))), replace(Gov_NPI.dbo.Government_NPI.prv_last_name,'''',''), replace(Gov_NPI.dbo.Government_NPI.prv_first_name,'''',''), replace(Gov_NPI.dbo.Government_NPI.prv_middle_name,'''',''), Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & strFrmNPI & "'  "
SQL = "select ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.bli_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))), replace(Gov_NPI.dbo.Government_NPI.prv_last_name,'''',''), replace(Gov_NPI.dbo.Government_NPI.prv_first_name,'''',''), replace(Gov_NPI.dbo.Government_NPI.prv_middle_name,'''',''), Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & strFrmNPI & "'  "
Else
    SQL = "select replace(Gov_NPI.dbo.Government_NPI.prv_last_name,'''',''), replace(Gov_NPI.dbo.Government_NPI.prv_first_name,'''',''), replace(Gov_NPI.dbo.Government_NPI.prv_middle_name,'''',''), Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & strFrmNPI & "'  "
End If
Else
'mainQry = "select [82_NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where bli_key = '" & intKeywordRowSelect & "' + 1 "

'GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'20180928 - adding 4 apostrophes to replace a single apostrophe to nothing
If UCase(strShowOfficeOrNames) = "OFFICE" Then
'20181018 - was just eh 4 apostrophes in offname
    'SQL = "select ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))), replace(Gov_NPI.dbo.Government_NPI.prv_last_name,'''',''), replace(Gov_NPI.dbo.Government_NPI.prv_first_name,'''',''), replace(Gov_NPI.dbo.Government_NPI.prv_middle_name,'''',''), Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & strFrmNPI & "'  "
    SQL = "select ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.bli_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))), replace(Gov_NPI.dbo.Government_NPI.prv_last_name,'''',''), replace(Gov_NPI.dbo.Government_NPI.prv_first_name,'''',''), replace(Gov_NPI.dbo.Government_NPI.prv_middle_name,'''',''), Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & strFrmNPI & "'  "
Else
    SQL = "select replace(Gov_NPI.dbo.Government_NPI.prv_last_name,'''',''), replace(Gov_NPI.dbo.Government_NPI.prv_first_name,'''',''), replace(Gov_NPI.dbo.Government_NPI.prv_middle_name,'''',''), Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & strFrmNPI & "'  "
End If
'SQL = "select Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "'  "
End If
                GOV_Values.Open SQL, npConn, adOpenStatic, adLockOptimistic
                Set DataGrid3.DataSource = GOV_Values
    'GOV_Values.Open SQL, shConn, adOpenStatic, adLockOptimistic
    
If UCase(strShowOfficeOrNames) = "OFFICE" Then
DataGrid3.Columns(0).Caption = "Office Name"
DataGrid3.Columns(1).Caption = "Last Name"
DataGrid3.Columns(2).Caption = "First Name"
DataGrid3.Columns(3).Caption = "Middle Init"
DataGrid3.Columns(4).Caption = "Suffix"
DataGrid3.Columns(5).Caption = "Degree"
Else
DataGrid3.Columns(0).Caption = "Last Name"
DataGrid3.Columns(1).Caption = "First Name"
DataGrid3.Columns(2).Caption = "Middle Init"
DataGrid3.Columns(3).Caption = "Suffix"
DataGrid3.Columns(4).Caption = "Degree"
End If
If UCase(strShowOfficeOrNames) = "OFFICE" Then
    DataGrid3.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid3.Columns(1).Width = 3000   '[85_Last_Org]
    DataGrid3.Columns(2).Width = 2000   '[82_Last_Org]
    DataGrid3.Columns(3).Width = 2000   '[82_First]
    DataGrid3.Columns(4).Width = 1200   '[82_Middle]
    DataGrid3.Columns(5).Width = 1200   '[82_Suffix]
Else
    DataGrid3.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid3.Columns(1).Width = 2000   '[82_Last_Org]
    DataGrid3.Columns(2).Width = 2000   '[82_First]
    DataGrid3.Columns(3).Width = 1200   '[82_Middle]
    DataGrid3.Columns(4).Width = 1200   '[82_Suffix]
End If

    DataGrid3.AllowUpdate = False
    DataGrid3.AllowAddNew = False
    DataGrid3.AllowDelete = False
End Sub
