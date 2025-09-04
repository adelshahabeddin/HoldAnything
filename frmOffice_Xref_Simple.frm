VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmOffice_Xref_Simple 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   5205
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9840
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5205
   ScaleWidth      =   9840
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton command_close 
      Caption         =   "Close Window"
      Height          =   615
      Left            =   6600
      TabIndex        =   3
      Top             =   4200
      Width           =   1935
   End
   Begin VB.CommandButton frmOffice_Xref_simple_confirm 
      Caption         =   "Apply Update"
      Height          =   615
      Left            =   6600
      TabIndex        =   2
      Top             =   3120
      Width           =   1935
   End
   Begin VB.TextBox Office_Orig 
      Height          =   375
      Left            =   2760
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   720
      Width           =   6255
   End
   Begin MSDataGridLib.DataGrid DataGrid_New_Office_Xref_simple 
      Height          =   975
      Left            =   1200
      TabIndex        =   1
      Top             =   1560
      Width           =   7815
      _ExtentX        =   13785
      _ExtentY        =   1720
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
   Begin VB.Label Label3 
      Caption         =   "Simple Office X-ref"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3120
      TabIndex        =   6
      Top             =   120
      Width           =   3615
   End
   Begin VB.Label Label2 
      Caption         =   $"frmOffice_Xref_Simple.frx":0000
      Height          =   1815
      Left            =   600
      TabIndex        =   5
      Top             =   3000
      Width           =   4695
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Current Office Name:"
      Height          =   255
      Left            =   360
      TabIndex        =   4
      Top             =   840
      Width           =   2295
   End
End
Attribute VB_Name = "frmOffice_Xref_Simple"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub command_close_Click()

mainQry = "Drop TABLE " & STRCLIENT_CODE & ".dbo.[Temp_Office_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

'rsAddrtoXref.Close

Unload frmOffice_Xref_Simple

End Sub
Private Sub Form_Load()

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

 Set DataGrid_New_Office_Xref_simple.DataSource = rsAddrtoXref
 
 DataGrid_New_Office_Xref_simple.Columns(0).Caption = "Inbound Office_Name"
 DataGrid_New_Office_Xref_simple.Columns(1).Caption = "X-ref Office Name"
 DataGrid_New_Office_Xref_simple.Columns(2).Caption = "Always Allow Orig Name (Y or N)"
 DataGrid_New_Office_Xref_simple.Columns(0).Width = 2500
 DataGrid_New_Office_Xref_simple.Columns(1).Width = 2500
 
    DataGrid_New_Office_Xref_simple.AllowUpdate = True
    DataGrid_New_Office_Xref_simple.AllowAddNew = True
    DataGrid_New_Office_Xref_simple.AllowDelete = False
    DataGrid_New_Office_Xref_simple.EditActive = True
    
'rsAddrtoXref.Close

End Sub
Private Sub frmOffice_Xref_Simple_confirm_Click()
DataGrid_New_Office_Xref_simple.DataChanged = True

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
    strQuery = "INSERT INTO surehit.dbo.Office_xref (Office_In, Office_Out, user_add) " & _
        "select Office_In, Office_Out, '" & SH_username & "' " & _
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
    strQuery = "INSERT INTO surehit.dbo.Office_xref (office_in, office_out, Always_Allow, user_add) " & _
        "select Office_in, Office_in, Always_Allow, '" & SH_username & "' " & _
        "from  " & STRCLIENT_CODE & ".dbo.temp_office_xref "
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
End If

frmOffice_Xref_simple_confirm.Enabled = False
End Sub


