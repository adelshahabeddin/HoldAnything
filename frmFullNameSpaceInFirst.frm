VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmFullNameSpaceInFirst 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   5235
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   12960
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5235
   ScaleWidth      =   12960
   StartUpPosition =   3  'Windows Default
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   2175
      Left            =   600
      TabIndex        =   0
      Top             =   720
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
   Begin MSDataGridLib.DataGrid DataGrid3 
      Height          =   735
      Left            =   1560
      TabIndex        =   1
      Top             =   3720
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
End
Attribute VB_Name = "frmFullNameSpaceInFirst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub DataGrid1_Click()

'Stop
'stopstopstop

    intKeywordRowSelect = frmFullNameSpaceInFirst.DataGrid1.Row
    'intKeywordRowSelect = frmFullNameSpaceInFirst.DataGrid1.Row
'frmFullNameSpaceInFirst.SetFocus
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

'20180528 - lets set our initial intKeywordRowSelect value to zero
'intKeywordRowSelect = 0

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [82_NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where bli_key = '" & intKeywordRowSelect & "' + 1 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

'SQL = "select Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_credential " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "' "
SQL = "select Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "'  "
                
                GOV_Values.Open SQL, npConn, adOpenStatic, adLockOptimistic
                Set DataGrid3.DataSource = GOV_Values
    'GOV_Values.Open SQL, shConn, adOpenStatic, adLockOptimistic
DataGrid3.Columns(0).Caption = "Last Name"
DataGrid3.Columns(1).Caption = "First Name"
DataGrid3.Columns(2).Caption = "Middle Init"
DataGrid3.Columns(3).Caption = "Suffix"
DataGrid3.Columns(4).Caption = "Degree"

    DataGrid3.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid3.Columns(1).Width = 2000   '[82_Last_Org]
    DataGrid3.Columns(2).Width = 2000   '[82_First]
    DataGrid3.Columns(3).Width = 1200   '[82_Middle]
    DataGrid3.Columns(4).Width = 1200   '[82_Suffix]

    DataGrid3.AllowUpdate = False
    DataGrid3.AllowAddNew = False
    DataGrid3.AllowDelete = False
End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsPPOUn2 As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

ii = 1

'what is Temp_table_first_name, and when is it created and what does it consist of?
strQuery = "select a.Office as Office, a.inbound_last_name as Last_Name, a.inbound_middle_init as Middle_Init, a.inbound_first_name as First_Name, a.inbound_Suffix as Suffix, a.inbound_Degree as Degree, a.outbound_first_name as Outbound_First_Name, a.outbound_middle_init as Outbound_Middle_Init, a.outbound_suffix as Outbound_Suffix, a.outbound_degree as Outbound_Degree  from " & _
           " " & STRCLIENT_CODE & ".[dbo].Temp_Table_First_Name2 a"


rsPPOUn2.Open strQuery, shConn, adOpenStatic, adLockOptimistic

theRows = rsPPOUn2.RecordCount
While Not rsPPOUn2.EOF
    
    ii = ii + 1
    rsPPOUn2.MoveNext
Wend
cntPPO = ii - 1

Dim NewcntTemp As Integer
NewcntTemp = 0

Set DataGrid1.DataSource = rsPPOUn2
    DataGrid1.AllowUpdate = True
    DataGrid1.AllowAddNew = False
    DataGrid1.AllowDelete = False
    DataGrid1.AllowRowSizing = True
    DataGrid1.EditActive = True
    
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

'20180528 - lets set our initial intKeywordRowSelect value to zero
intKeywordRowSelect = 0

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [82_NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where bli_key = '" & intKeywordRowSelect & "' + 1 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

'SQL = "select Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_credential " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "' "
SQL = "select Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "'  "
                
                GOV_Values.Open SQL, npConn, adOpenStatic, adLockOptimistic
                Set DataGrid3.DataSource = GOV_Values
    'GOV_Values.Open SQL, shConn, adOpenStatic, adLockOptimistic
DataGrid3.Columns(0).Caption = "Last Name"
DataGrid3.Columns(1).Caption = "First Name"
DataGrid3.Columns(2).Caption = "Middle Init"
DataGrid3.Columns(3).Caption = "Suffix"
DataGrid3.Columns(4).Caption = "Degree"

    DataGrid3.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid3.Columns(1).Width = 2000   '[82_Last_Org]
    DataGrid3.Columns(2).Width = 2000   '[82_First]
    DataGrid3.Columns(3).Width = 1200   '[82_Middle]
    DataGrid3.Columns(4).Width = 1200   '[82_Suffix]

    DataGrid3.AllowUpdate = False
    DataGrid3.AllowAddNew = False
    DataGrid3.AllowDelete = False
    

End Sub




