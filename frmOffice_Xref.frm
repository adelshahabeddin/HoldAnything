VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmOffice_Xref 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Office Name Renaming"
   ClientHeight    =   6720
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   10545
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6720
   ScaleWidth      =   10545
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Height          =   1215
      Left            =   0
      Picture         =   "frmOffice_Xref.frx":0000
      ScaleHeight     =   1155
      ScaleWidth      =   4635
      TabIndex        =   12
      Top             =   5520
      Width           =   4695
   End
   Begin VB.Frame Frame1 
      Caption         =   " Instructions "
      Height          =   1215
      Left            =   960
      TabIndex        =   10
      Top             =   1080
      Width           =   8295
      Begin VB.Label Label2 
         Caption         =   $"frmOffice_Xref.frx":5A3F
         Height          =   735
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   7935
      End
   End
   Begin VB.CommandButton cmdApplyGov 
      Caption         =   "Apply GOV NPI Office"
      Height          =   495
      Left            =   480
      TabIndex        =   7
      Top             =   3480
      Width           =   2055
   End
   Begin VB.CommandButton cmdApplyOrig 
      Caption         =   "Apply Orig Office"
      Height          =   495
      Left            =   480
      TabIndex        =   6
      Top             =   2640
      Width           =   2055
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Height          =   495
      Left            =   3360
      TabIndex        =   5
      Top             =   4320
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   873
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
   Begin MSDataGridLib.DataGrid DataGrid3 
      Height          =   495
      Left            =   3360
      TabIndex        =   4
      Top             =   3480
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   873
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
   Begin VB.CommandButton frmOffice_Xref_confirm 
      Caption         =   "Apply Update"
      Height          =   855
      Left            =   5160
      TabIndex        =   3
      ToolTipText     =   "Apply the changes you've just made."
      Top             =   5400
      Width           =   2535
   End
   Begin VB.CommandButton command_close 
      Caption         =   "Close Window"
      Height          =   855
      Left            =   8400
      TabIndex        =   2
      ToolTipText     =   "Lets Close the Window"
      Top             =   5400
      Width           =   1695
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   495
      Left            =   3360
      TabIndex        =   1
      Top             =   2640
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   873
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
   Begin VB.TextBox Office_Orig 
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   360
      Visible         =   0   'False
      Width           =   6615
   End
   Begin VB.CommandButton cmdAlwaysAllow 
      Caption         =   "Always Allow Original Office"
      Height          =   615
      Left            =   3960
      TabIndex        =   8
      ToolTipText     =   "Click this if you want to always allow what came in, but you can do that from the window that brought you here."
      Top             =   5520
      Visible         =   0   'False
      Width           =   3735
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Office Renaming Window"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   22.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   720
      TabIndex        =   9
      Top             =   240
      Width           =   8775
   End
End
Attribute VB_Name = "frmOffice_Xref"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAlwaysAllow_Click()
'Stop
'If str837orGOVOffice = "GOV" Then End If
'If str837orGOVOffice = "837" Then End If

'If frmTwoWordFirstNew.DataGrid2.Columns(0) = "" Or frmTwoWordFirstNew.DataGrid2.Columns(1) = "" Then
'If frmOffice_Xref.DataGrid2.Columns(0) = "" Then


'msgBox "It looks like you are trying to apply a blank Office name to the x-ref table." & vbCrLf & "Please apply that name only by clicking the appropriate button in the bottom left of the form." & vbCrLf & "If you feel this is an issue, see a developer.", vbOKOnly, "Full Name X-ref should not be blank!"
'       Screen.MousePointer = vbDefault
'       GoTo NotGoingToAddIt
'Else
'Office_In
'Office_Out
'Always_Allow , Add_Date, Approved_By, Approved_Date, User_Add

'20181017 - we want to take the left 50 of the office out
SQL = "INSERT INTO Office_Xref ( " & _
"Office_In, " & _
"Office_Out, " & _
"Always_Allow , Add_Date, Approved_By, Approved_Date, User_Add, NPI) " & _
"SELECT UPPER('" & frmOffice_Xref.DataGrid1.Columns(0).Value & "') , " & _
"left(UPPER('" & frmOffice_Xref.DataGrid1.Columns(0).Value & "'),50) , " & _
"'Y', getdate(), '', '', '" & SH_username & "', '" & frmOffice_Xref.DataGrid1.Columns(1).Value & "' "

x = ExecuteSQL2(SQL, spErr, sqlRow)

'20181211
If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If
'20181211 - end

'End If
NotGoingToAddIt:
'Stop
'Unload frmTwoWordFirstNew
frmOffice_Xref_confirm.Enabled = False
frmOffice_Xref_confirm.Caption = "You have applied this x-ref"
frmOffice_Xref_confirm.Enabled = False

'20180628 - we will set this to hopefully refresh the frmKeywords screen
    strRefreshKeywordAfterFullNameXref = "Y"
'20180628 - end

'20180921 - lets make it do what the close button does too
mainQry = "Drop TABLE " & STRCLIENT_CODE & ".dbo.[Temp_Office_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

'rsAddrtoXref.Close
'20181023 - lets make a variable stating we've made an x-ref
strGlobalMadeOfficeXref = "Y"
'20181023
'From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match
SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
"where [82_NPI] = '" & frmOffice_Xref.DataGrid1.Columns(1).Value & "' " & _
"and [85_last_org] = '" & frmOffice_Xref.DataGrid1.Columns(0).Value & "' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20181023

Unload frmOffice_Xref
'20180921 - end
End Sub

Private Sub cmdApplyGov_Click()
str837orGOVOffice = "GOV"
'Stop 'this didnt update the text box
mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Office_Name_Xref_gov] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

'20170327 - edited the table to show all columns in Unmatched_Client_Xref in the Temp table as well.
'CREATE TABLE [dbo].[Office_Xref](
'    [Office_In] [nvarchar](100) NOT NULL,
'    [Office_Out] [nvarchar](50) NULL,
'    [Always_Allow] [nvarchar](1) NULL,
'    [Add_Date] [datetime] NOT NULL,
'    [Approved_By] [varchar](20) NULL,
'    [Approved_Date] [datetime] NULL,
'    [User_Add] [varchar](50) NULL
mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Office_Name_Xref_gov]( " & _
    "[Inbound_Office_Name] [varchar](50) NULL, " & _
    "[Outbound_Office_Name] [varchar](50) NULL, " & _
    "[Always_Allow] [nvarchar](1) NULL) "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
 x = ExecuteSQL(mainQry, rscol, rsmodal)
 
strOutGovOffice = frmOffice_Xref.DataGrid3.Columns(0).Value
SQL = "Insert Into " & STRCLIENT_CODE & ".[dbo].[Temp_Office_Name_Xref_gov] ( " & _
"Inbound_Office_Name,  Outbound_Office_Name, Always_Allow ) " & _
"SELECT '" & strFrmOffice & "', left('" & strOutGovOffice & "',50) , '' "
'"SELECT '" & strFrmOffice & "', '', '' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20180517 - end thought

'    SQL = "SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "' "
    SQL = "SELECT outbound_Office_Name from " & STRCLIENT_CODE & ".[dbo].[Temp_Office_Name_Xref_gov]"
    Set rsKW_dg3 = New ADODB.Recordset
    'rsKW_dg2.Open SQL, shConn, adUseClient, adLockOptimistic
    rsKW_dg3.Open SQL, shConn, adOpenStatic, adLockOptimistic
    
    Set DataGrid2.DataSource = rsKW_dg3

'lets set our datagrid 2
DataGrid2.Columns(0).Caption = "Office Name"


'DataGrid1.Columns.Add (2)
    DataGrid2.Columns(0).Width = 5000   '[85_Last_Org]


    DataGrid2.AllowUpdate = True
    DataGrid2.AllowAddNew = False
    DataGrid2.AllowDelete = False
End Sub

Private Sub cmdApplyOrig_Click()
str837orGOVOffice = "837"
'Stop
mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Office_Name_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

'20170327 - edited the table to show all columns in Unmatched_Client_Xref in the Temp table as well.
'CREATE TABLE [dbo].[Office_Xref](
'    [Office_In] [nvarchar](100) NOT NULL,
'    [Office_Out] [nvarchar](50) NULL,
'    [Always_Allow] [nvarchar](1) NULL,
'    [Add_Date] [datetime] NOT NULL,
'    [Approved_By] [varchar](20) NULL,
'    [Approved_Date] [datetime] NULL,
'    [User_Add] [varchar](50) NULL
mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Office_Name_Xref]( " & _
    "[Inbound_Office_Name] [varchar](50) NULL, " & _
    "[Outbound_Office_Name] [varchar](50) NULL, " & _
    "[Always_Allow] [nvarchar](1) NULL) "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
 x = ExecuteSQL(mainQry, rscol, rsmodal)
 
SQL = "Insert Into " & STRCLIENT_CODE & ".[dbo].[Temp_Office_Name_Xref] ( " & _
"Inbound_Office_Name,  Outbound_Office_Name, Always_Allow ) " & _
"SELECT '" & strFrmOffice & "', '', '' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20180517 - end thought

'    SQL = "SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "' "
    SQL = "SELECT Inbound_Office_Name from " & STRCLIENT_CODE & ".[dbo].[Temp_Office_Name_Xref]"
    Set rsKW_dg2 = New ADODB.Recordset
    'rsKW_dg2.Open SQL, shConn, adUseClient, adLockOptimistic
    rsKW_dg2.Open SQL, shConn, adOpenStatic, adLockOptimistic
    
    Set DataGrid2.DataSource = rsKW_dg2

'lets set our datagrid 2
DataGrid2.Columns(0).Caption = "Office Name"


'DataGrid1.Columns.Add (2)
    DataGrid2.Columns(0).Width = 5000   '[85_Last_Org]


    DataGrid2.AllowUpdate = True
    DataGrid2.AllowAddNew = False
    DataGrid2.AllowDelete = False
End Sub

Private Sub command_close_Click()

mainQry = "Drop TABLE " & STRCLIENT_CODE & ".dbo.[Temp_Office_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

'rsAddrtoXref.Close

Unload frmOffice_Xref

End Sub
Private Sub Form_Load()

Dim rsAddrtoXref As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

Dim orig_str_Office As String

'If Error_value_to_fix = "" Then
    SQL = "SELECT '" & strFrmOffice & "', '" & strFrmNPI & "' "
If UCase(strShowOfficeOrNames) = "OFFICENOGOV" Then
SQL = "SELECT '" & strFrmOffice & "', '" & strFrmNPI & "' "
'strFrmLast
End If
'Else
    'we get from chekka, so we get the value from the 85_ssn_tin since that initially holds the 85_NPI
    'not sure why we get rid of the 85 NPI and replace it with 82 NPI, thought we'd hold it just in case
'    SQL = "SELECT TOP 1 [85_LAST_ORG], [85_ssn_tin] FROM " & STRCLIENT_CODE & ".[dbo].chekka WHERE [85_LAST_ORG] = '" & Error_value_to_fix & " '"
'End If
    Set rsKW = New ADODB.Recordset
    rsKW.Open SQL, shConn, adOpenStatic, adLockOptimistic
    Set DataGrid1.DataSource = rsKW
'strFrmNPI = rsKW(1)
DataGrid1.Columns(0).Caption = "Office_Name"
DataGrid1.Columns(1).Caption = "NPI"
    
    DataGrid1.Columns(0).Width = 4000   '[85_Last_Org]
    DataGrid1.Columns(1).Width = 800   '[82_NPI]

    DataGrid1.AllowUpdate = True
    DataGrid1.AllowAddNew = False
    DataGrid1.AllowDelete = False
    
DataGrid2.Columns(0).Caption = "Office_Name"
DataGrid2.Columns(1).Caption = "NPI"
    
    DataGrid2.Columns(0).Width = 4000   '[85_Last_Org]
    DataGrid2.Columns(1).Width = 800   '[82_NPI]
    
    DataGrid2.AllowUpdate = True
    DataGrid2.AllowAddNew = False
    DataGrid2.AllowDelete = False
    
    If npConn.State = adStateOpen Then npConn.Close
'    Call GOVNPI_Conn
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

'20181030 - put an if statement in
If UCase(strShowOfficeOrNames) = "OFFICENOGOV" Then
SQL = "SELECT '" & strFrmLast & "' "
'strFrmLast
    Set GOV_Values = New ADODB.Recordset
                GOV_Values.Open SQL, shConn, adOpenStatic, adLockOptimistic
                'GOV_Values.Open SQL, npConn, adOpenStatic, adLockOptimistic
                
                Set DataGrid3.DataSource = GOV_Values
Else
'    If npConn.State = adStateOpen Then npConn.Close
    Call GOVNPI_Conn
'Dim GOVTIN As New ADODB.Recordset
'Dim GOV_Values As New ADODB.Recordset

If GOVTIN.State = adStateOpen Then GOVTIN.Close

'Else
If strFromKeyWords_No_GOVNPI_Match = "Y" Then
    strFromKeyWords_No_GOVNPI_Match = ""
    '20181018 - this was just selecting the offname, no replaces
    'SQL = "select ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & strFrmNPI & "'  "
    SQL = "select ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.bli_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & strFrmNPI & "'  "
Else
    '20181018 - this was just selecing the offname, no replace
    'SQL = "select ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & strFrmNPI & "'  "
    SQL = "select ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.bli_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & strFrmNPI & "'  "
End If
                GOV_Values.Open SQL, npConn, adOpenStatic, adLockOptimistic
                Set DataGrid3.DataSource = GOV_Values

End If

    DataGrid3.Columns(0).Caption = "Office_Name"
    DataGrid3.Columns(0).Width = 4000   '[85_Last_Org]
    
    DataGrid3.AllowUpdate = False
    DataGrid3.AllowAddNew = False
    DataGrid3.AllowDelete = False
                
End Sub
Private Sub Form_Load_old()

Dim rsAddrtoXref As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

Dim orig_str_Office As String
'Dim frmDataErrii As Integer

'20120726 - creating temp table for Office X-ref'ing
mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Office_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Office_Xref]( " & _
    "[Office_In] [nvarchar](100) NULL, " & _
    "[Office_Out] [nvarchar](50) NULL, " & _
    "[Always_Allow] [nvarchar](1) NULL, " & _
    "[Add_Date] [datetime] NOT NULL CONSTRAINT [DF_Office_Xref_Add_Date]  DEFAULT (getdate())) "
x = ExecuteSQL(mainQry, rscol, rsmodal)

   
frmDataErrii = 1
    
    Error_value_to_fix = Error_value_to_fix
    '20121011 - added next 2 lines
    orig_str_Office = Error_value_to_fix
    Office_Orig.Text = orig_str_Office
    
    strQuery = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Temp_Office_Xref (Office_In, Office_Out, Always_Allow) " & _
        "select '" & orig_str_Office & "', '', '' "
    x = ExecuteSQL2(strQuery, spErr, sqlRow)

strQuery = "SELECT Office_in, Office_out, Always_Allow, Add_Date FROM " & STRCLIENT_CODE & ".dbo.Temp_Office_Xref "
Set rsAddrtoXref = New ADODB.Recordset
    rsAddrtoXref.Open strQuery, shConn, adOpenStatic, adLockOptimistic

 Set DataGrid_New_Office_Xref.DataSource = rsAddrtoXref
    DataGrid_New_Office_Xref.AllowUpdate = True
    DataGrid_New_Office_Xref.AllowAddNew = True
    DataGrid_New_Office_Xref.AllowDelete = False
    DataGrid_New_Office_Xref.EditActive = True
    
'rsAddrtoXref.Close

End Sub
Private Sub frmOffice_Xref_confirm_Click_old()
DataGrid_New_Office_Xref.DataChanged = True

'20130226 - we changed the inbound value on the form so set it to a 1
'strOfficeFixedOnForm = 1

'20121003 - djs - variable for Always_Allow
Dim flgAlwaysAllow As String
Dim SQLppo As String

    SQLppo = "SELECT isnull(Always_Allow,space(0)) " & _
             "from  " & STRCLIENT_CODE & ".dbo.temp_office_xref "
    x = ExecuteSQL(SQLppo, rscol, rsmodal)
    flgAlwaysAllow = UCase(Trim(rscol(0, 0)))

If flgAlwaysAllow <> "Y" And flgAlwaysAllow <> "y" Then
    strQuery = "INSERT INTO surehit.dbo.Office_xref (Office_In, Office_Out) " & _
        "select Office_In, Office_Out " & _
        "from  " & STRCLIENT_CODE & ".dbo.temp_office_xref "
    x = ExecuteSQL2(strQuery, spErr, sqlRow)

'20130207 - we need to pass back the correct value
    strQuery = "select office_in, isnull(office_out,space(0)) " & _
        "from  " & STRCLIENT_CODE & ".dbo.temp_office_xref "
    x = ExecuteSQL(strQuery, rscol, rsmodal)
strShort1 = Trim(rscol(1, 0))
'20130207 - end
End If
If flgAlwaysAllow = "Y" Or flgAlwaysAllow = "y" Then
    strQuery = "INSERT INTO surehit.dbo.Office_xref (office_in, office_out, Always_Allow) " & _
        "select Office_in, Office_in, Always_Allow " & _
        "from  " & STRCLIENT_CODE & ".dbo.temp_office_xref "
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
End If

frmOffice_Xref_confirm.Enabled = False
End Sub

Private Sub frmOffice_Xref_confirm_Click()
'Stop
'If str837orGOVOffice = "GOV" Then End If
'If str837orGOVOffice = "837" Then End If

'If frmTwoWordFirstNew.DataGrid2.Columns(0) = "" Or frmTwoWordFirstNew.DataGrid2.Columns(1) = "" Then
If frmOffice_Xref.DataGrid2.Columns(0) = "" Then


MsgBox "It looks like you are trying to apply a blank Office name to the x-ref table." & vbCrLf & "Please apply that name only by clicking the appropriate button in the bottom left of the form." & vbCrLf & "If you feel this is an issue, see a developer.", vbOKOnly, "Full Name X-ref should not be blank!"
       Screen.MousePointer = vbDefault
       GoTo NotGoingToAddIt
Else
'Office_In
'Office_Out
'Always_Allow , Add_Date, Approved_By, Approved_Date, User_Add

SQL = "INSERT INTO Office_Xref ( " & _
"Office_In, " & _
"Office_Out, " & _
"Always_Allow , Add_Date, Approved_By, Approved_Date, User_Add, NPI) " & _
"SELECT UPPER('" & frmOffice_Xref.DataGrid1.Columns(0).Value & "') , " & _
"left(UPPER('" & frmOffice_Xref.DataGrid2.Columns(0).Value & "'),50) , " & _
"'', getdate(), '', '', '" & SH_username & "', '" & frmOffice_Xref.DataGrid1.Columns(1).Value & "' "

x = ExecuteSQL2(SQL, spErr, sqlRow)

'20181211
If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If
'20181211 - end

'20181023 - We should also add it with a "Y" since you told it that's how you want it.
SQL = "INSERT INTO Office_Xref ( " & _
"Office_In, " & _
"Office_Out, " & _
"Always_Allow , Add_Date, Approved_By, Approved_Date, User_Add, NPI) " & _
"SELECT left(UPPER('" & frmOffice_Xref.DataGrid2.Columns(0).Value & "'),50) , " & _
"left(UPPER('" & frmOffice_Xref.DataGrid2.Columns(0).Value & "'),50) , " & _
"'Y', getdate(), '', '', '" & SH_username & "', '" & frmOffice_Xref.DataGrid1.Columns(1).Value & "' "
x = ExecuteSQL2(SQL, spErr, sqlRow)

'20181211
If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If
'20181211 - end

'20181023 - END
End If
NotGoingToAddIt:
'Stop
'Unload frmTwoWordFirstNew
frmOffice_Xref_confirm.Enabled = False
frmOffice_Xref_confirm.Caption = "You have applied this x-ref"
frmOffice_Xref_confirm.Enabled = False

'20180628 - we will set this to hopefully refresh the frmKeywords screen
    strRefreshKeywordAfterFullNameXref = "Y"
'20180628 - end

'20181023
'From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match
SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
"where [82_NPI] = '" & frmOffice_Xref.DataGrid1.Columns(1).Value & "' " & _
"and [85_last_org] = '" & frmOffice_Xref.DataGrid1.Columns(0).Value & "' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20181023

'20180921 - lets make it do what the close button does too
mainQry = "Drop TABLE " & STRCLIENT_CODE & ".dbo.[Temp_Office_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

'rsAddrtoXref.Close

'20181023 - end
strGlobalMadeOfficeXref = "Y"
Unload frmOffice_Xref
'20180921 - end
End Sub
