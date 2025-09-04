VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmAddr_Xref 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   3915
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11430
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3915
   ScaleWidth      =   11430
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton command_close 
      Caption         =   "Close Window"
      Height          =   615
      Left            =   360
      TabIndex        =   3
      Top             =   2640
      Width           =   1815
   End
   Begin VB.CommandButton frmAddr_Xref_confirm 
      Caption         =   "Apply Update"
      Height          =   615
      Left            =   7800
      TabIndex        =   2
      Top             =   2640
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid DataGrid_new_xref 
      Height          =   735
      Left            =   360
      TabIndex        =   1
      Top             =   1200
      Width           =   10695
      _ExtentX        =   18865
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
   Begin VB.TextBox Addr1_Orig 
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   240
      Width           =   6615
   End
End
Attribute VB_Name = "frmAddr_Xref"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub command_close_Click()

mainQry = "Drop TABLE " & STRCLIENT_CODE & ".dbo.[Temp_Address_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

'rsAddrtoXref.Close

Unload frmAddr_Xref

End Sub

Private Sub Form_Load()

Dim rsAddrtoXref As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

Dim orig_str_Addr1 As String
Dim orig_str_Addr2 As String
'Dim frmDataErrii As Integer

'20120726 - creating temp table for Address X-ref'ing
mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Address_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

'mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Address_Xref]( " & _
    "[Addr1_In] [nvarchar](100) NULL, " & _
    "[Addr2_In] [nvarchar](100) NULL, " & _
    "[Addr1_Out] [nvarchar](30) NULL, " & _
    "[Addr2_Out] [nvarchar](30) NULL, " & _
    "[Always_Allow] [nvarchar](1) NULL, " & _
    "[Add_Date] [datetime] NOT NULL CONSTRAINT [Temp_DF_Address_Xref_Add_Date]  DEFAULT (getdate())) "
'x = ExecuteSQL(mainQry, rscol, rsmodal)
mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Address_Xref]( " & _
    "[Addr1_In] [nvarchar](100) NULL, " & _
    "[Addr2_In] [nvarchar](100) NULL, " & _
    "[Addr1_Out] [nvarchar](30) NULL, " & _
    "[Addr2_Out] [nvarchar](30) NULL, " & _
    "[Always_Allow] [nvarchar](1) NULL, " & _
    "[Add_Date] [datetime] NOT NULL CONSTRAINT [Temp_DF_Address_Xref_Add_Date]  DEFAULT (getdate()), " & _
"[User_Add] [nvarchar](50) NULL ) "
x = ExecuteSQL(mainQry, rscol, rsmodal)
   
frmDataErrii = 1
'what does "Addr1_Orig" contain?
    'orig_str_Addr1 = frmDataErr.txtAddr1(Index).Text
    '20121011 - commented out next 2 lines
    'orig_str_Addr1 = frmDataErr.txtAddr1(frmDataErrii).Text
    'Addr1_Orig.Text = orig_str_Addr1
    
    Error_value_to_fix = Error_value_to_fix
    '20121011 - added next 2 lines
    orig_str_Addr1 = Error_value_to_fix
    orig_str_Addr2 = strShort2
    Addr1_Orig.Text = orig_str_Addr1
    
    '20130207 - make stmt if we have an Address2 - was just the first of these strQuery
    If orig_str_Addr2 = "" Then
    strQuery = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Temp_Address_Xref (Addr1_In, Addr2_In, Addr1_Out, Addr2_Out, Always_Allow, User_Add) " & _
        "select '" & orig_str_Addr1 & "', '" & orig_str_Addr2 & "', '', '', '', '" & SH_username & "'"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
    Else
    strQuery = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Temp_Address_Xref (Addr1_In, Addr2_In, Addr1_Out, Addr2_Out, Always_Allow, User_Add) " & _
        "select '" & orig_str_Addr1 & "', '" & orig_str_Addr2 & "', '', '', '', '" & SH_username & "' "
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    End If
    'end 20130207
    
strQuery = "SELECT Addr1_in, Addr2_in, Addr1_out, Addr2_out, Always_Allow, Add_Date FROM " & STRCLIENT_CODE & ".dbo.Temp_Address_Xref "
Set rsAddrtoXref = New ADODB.Recordset
    rsAddrtoXref.Open strQuery, shConn, adOpenStatic, adLockOptimistic

 Set DataGrid_new_xref.DataSource = rsAddrtoXref
    DataGrid_new_xref.AllowUpdate = True
    DataGrid_new_xref.AllowAddNew = True
    DataGrid_new_xref.AllowDelete = False
    DataGrid_new_xref.EditActive = True
    
'rsAddrtoXref.Close

End Sub

Private Sub frmAddr_Xref_confirm_Click()
DataGrid_new_xref.DataChanged = True

'20130226 - we changed the inbound value on the form so set it to a 1
strAddrFixedOnForm = 1

'20121003 - djs - variable for Always_Allow
Dim flgAlwaysAllow As String
Dim SQLppo As String

    SQLppo = "SELECT isnull(Always_Allow,space(0)) " & _
             "from  " & STRCLIENT_CODE & ".dbo.temp_address_xref "
    x = ExecuteSQL(SQLppo, rscol, rsmodal)
    flgAlwaysAllow = UCase(Trim(rscol(0, 0)))

'20130215 - added SH_username
If flgAlwaysAllow <> "Y" And flgAlwaysAllow <> "y" Then
    strQuery = "INSERT INTO surehit.dbo.Address_xref (Addr1_in, Addr2_in, Addr1_out, Addr2_out, User_add) " & _
        "select Addr1_in, Addr2_in, Addr1_out, Addr2_out, User_add " & _
        "from  " & STRCLIENT_CODE & ".dbo.temp_address_xref "
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
'20130128
    strQuery = "select Addr1_in, isnull(ADDR2_IN,space(0)), isnull(ADDR1_OUT,space(0)), isnull(ADDR2_OUT,space(0)) " & _
        "from  " & STRCLIENT_CODE & ".dbo.temp_address_xref "
        '"Client_HCP_No_Override, Client_Independent, CheckExternalIRoute, Client_Export_Format, isnull(Client_Record_627,space(0)), isnull([85_NPI_flag],space(0)), isnull(SBR_over_HCP,space(0)), isnull(Export_Errors,space(0)), isnull(Tin_Switch,space(0)), isnull(OON_T1_ok,space(0)), isnull(Ignore_87_info,space(0)), isnull(Release_all_85,space(0)), isnull(ReleaseNonParIfPar,space(0)), isnull(TinOfficeAddrXref,space(0)), isnull(Ignore_77_info,space(0)), isnull(NPI_export,space(0)), isnull(PPO_by_Tin_Client,space(0)) " & _
        '"from Client where client_code = " & "'" & STRCLIENT_CODE & "'"
    x = ExecuteSQL(strQuery, rscol, rsmodal)
    str85_Addr1 = Trim(rscol(2, 0))
    str85_Addr2 = Trim(rscol(3, 0))
    strFA_Addr1 = Trim(rscol(2, 0))
    strFA_Addr2 = Trim(rscol(3, 0))


End If
If flgAlwaysAllow = "Y" Or flgAlwaysAllow = "y" Then
    strQuery = "INSERT INTO surehit.dbo.Address_xref (Addr1_in, Addr2_in, Always_Allow, User_add) " & _
        "select Addr1_in, Addr2_in, Always_Allow, User_add " & _
        "from  " & STRCLIENT_CODE & ".dbo.temp_address_xref "
    x = ExecuteSQL2(strQuery, spErr, sqlRow)

End If

        '20130304
        If InStr(1, UCase(spErr), "DUPLICATE") = 0 Then
            'myERR = "SP Error on **" & SQL & "**" & vbCrLf & Err.Number & vbCrLf & Err.Description
            'ExecuteSP = 2
            'x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Big Ass ERROR")
            'mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
            'x = ExecuteSQL2(mainQry, spErr, sqlRow)
            'spErr = ""
        Else
            spErr = ""
            'x = 0
            'Err.Number = 0
            'ExecuteSP = 0
            'myERR = ""
        End If
        'end 20130304
frmAddr_Xref_confirm.Enabled = False

End Sub
