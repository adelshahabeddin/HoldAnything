VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmKeywords 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SureHit Slim - Keywords"
   ClientHeight    =   8115
   ClientLeft      =   -15
   ClientTop       =   375
   ClientWidth     =   12795
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8115
   ScaleWidth      =   12795
   StartUpPosition =   3  'Windows Default
   Begin MSDataGridLib.DataGrid DataGrid2 
      Height          =   6255
      Left            =   480
      TabIndex        =   12
      Top             =   840
      Visible         =   0   'False
      Width           =   15135
      _ExtentX        =   26696
      _ExtentY        =   11033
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
   Begin VB.CommandButton cmdCloseProcess 
      Caption         =   "Close && Process Again"
      Height          =   495
      Left            =   10920
      TabIndex        =   11
      Top             =   7440
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdCloseView 
      Caption         =   "Close && View Again"
      Height          =   495
      Left            =   10800
      TabIndex        =   10
      Top             =   7440
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdLast 
      Caption         =   "Last Name Keyword"
      Height          =   495
      Left            =   3480
      TabIndex        =   7
      Top             =   7440
      Width           =   1095
   End
   Begin VB.CommandButton cmdFirst 
      Caption         =   "First Name Keyword"
      Height          =   495
      Left            =   2040
      TabIndex        =   6
      Top             =   7440
      Width           =   1095
   End
   Begin VB.CommandButton cmdFacility 
      Caption         =   "Facilty Keyword"
      Height          =   495
      Left            =   480
      TabIndex        =   5
      Top             =   7440
      Width           =   1215
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   495
      Left            =   9120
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
      Left            =   7320
      TabIndex        =   1
      Text            =   "0"
      Top             =   7440
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   6255
      Left            =   240
      TabIndex        =   0
      Top             =   960
      Width           =   11895
      _ExtentX        =   20981
      _ExtentY        =   11033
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
   Begin VB.Label lblClient 
      Caption         =   "Client"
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
      Left            =   360
      TabIndex        =   9
      Top             =   240
      Width           =   2895
   End
   Begin VB.Label lblFile 
      Caption         =   "Input File"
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
      Left            =   8640
      TabIndex        =   8
      Top             =   240
      Width           =   2895
   End
   Begin VB.Label lblTable 
      Caption         =   "Inbound_EDI_Providers"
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
      Left            =   3600
      TabIndex        =   4
      Top             =   240
      Width           =   4455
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
      Left            =   5040
      TabIndex        =   3
      Top             =   7440
      Width           =   2055
   End
End
Attribute VB_Name = "frmKeywords"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSort As String
Public rsKW As ADODB.Recordset

Private Sub cmdClose_Click()
    Unload frmKeywords
    viewTable = ""
    'djs added via jf code 11/24/2008
    flgProcessAgain = "N"
    'end djs added via jf code 11/24/2008
End Sub

Private Sub cmdCloseProcess_Click()
    'cmdCloseProcess.SetFocus
    'DataGrid1.DataChanged = True
    Unload frmKeywords
    viewTable = ""
    flgDoKeyword = "Y"
    flgShowAgain = "Y"
    'djs added via jf code 11/24/2008
    flgProcessAgain = "Y"
    'end djs added via jf code 11/24/2008
End Sub

Private Sub cmdCloseView_Click()
    Unload frmKeywords
    viewTable = ""
    flgShowAgain = "Y"
    'djs added via jf code 11/24/2008
    flgProcessAgain = "Y"
    'end djs added via jf code 11/24/2008
End Sub
Private Sub cmdCloseView_Click_Automatic()
    Unload frmKeywords
    viewTable = ""
    flgShowAgain = "N"
    'djs added via jf code 11/24/2008
    flgProcessAgain = "N"
    'end djs added via jf code 11/24/2008
End Sub

Private Sub cmdFacility_Click()
    strKeyTable = "Table_Facility_Keyword"
    frmKeywords2.Show 1
End Sub

Private Sub cmdFirst_Click()
    strKeyTable = "Table_First_Name"
    frmKeywords2.Show 1
End Sub

Private Sub cmdLast_Click()
    strKeyTable = "Table_Last_Name"
    frmKeywords2.Show 1
End Sub

Private Sub DataGrid1_DblClick()
    Dim x As Integer
    Dim puttin, tellin As String
    '20121203
    Dim column_clicked As String
    column_clicked = frmKeywords.DataGrid1.Col
    '20180710 - have to add 1 to this, zero based?
    intKeywordRowSelect = frmKeywords.DataGrid1.Row + 1
    puttin = UCase(frmKeywords.DataGrid1.Columns(frmKeywords.DataGrid1.Col).Value)
    '20180516 show our new form:
    'frmAddr_Xref.Show 1
    strFrmOffice = UCase(frmKeywords.DataGrid1.Columns(0).Value)
    strFrmLast = UCase(frmKeywords.DataGrid1.Columns(1).Value)
    strFrmFirst = UCase(frmKeywords.DataGrid1.Columns(2).Value)
    strFrmMiddle = UCase(frmKeywords.DataGrid1.Columns(3).Value)
    strFrmSuffix = UCase(frmKeywords.DataGrid1.Columns(4).Value)
    strFrmDegree = UCase(frmKeywords.DataGrid1.Columns(5).Value)
    strFrmNPI = frmKeywords.DataGrid1.Columns(6).Value
    
    '20180810 - end
    If column_clicked = 0 Then
    'then we want to call the office x-ref
    'Stop
    frmOffice_Xref.Show 1
    '20180813 - lets put this in:
    Call Office_hit_Office_Xref_table
    'Stop
    End If
    '20180810 - end
    If column_clicked > 0 Then
    '20180813 - lets put this in:
    Call Office_hit_Office_Xref_table
    frmTwoWordFirstNew.Show 1
    End If
    '20180628 - we should refresh our screen.  We will have to keep an eye on
    '           refresh times, if this is too slow then we wont, itll have to be manual
    If strRefreshKeywordAfterFullNameXref = "Y" Then
        strRefreshKeywordAfterFullNameXref = ""
        'this is a call from --> cmdCloseProcess_Click()
        'cmdCloseProcess.SetFocus
        'DataGrid1.DataChanged = True
        Unload frmKeywords
        viewTable = ""
        flgDoKeyword = "Y"
        flgShowAgain = "Y"
        'djs added via jf code 11/24/2008
        flgProcessAgain = "Y"
        'end djs added via jf code 11/24/2008
    End If
    '20180628 - end
    'Stop
    '20180517 - allowing this double click logic if thats what we really wanted
    If strWeReallyDoubleClickedKeyword = "Y" Then
    strWeReallyDoubleClickedKeyword = ""
    tellin = ""
    '20121203
    'was 8 or 9, but now that we have full addresses, we are doing 12 and 13
    If column_clicked = "6" Or column_clicked = "7" Or column_clicked = "12" Or column_clicked = "13" Then
    Dim orig_str As String
    
    'orig_str = txtAddr1(Index).Text
    orig_str = puttin
    '20120727 - Error_value_to_fix will be public
    'Error_value_to_fix = txtAddr1(Index).Text
    Error_value_to_fix = puttin
    If Len(orig_str) > 0 Then
        'txtAddr1(Index).Text = InputBox("Update if needed:", , orig_str)
        frmAddr_Xref.Show 1
    End If
    'If puttin = 0 Then
    '    puttin = orig_str
    'End If
    Call Address_hit_Address_Xref_table
    Else
    'end 20121203
    '20180516 - this is where we want our new form to come up
    'this new form will give us a chance to correct a full name always
    'but we will need a new table that has the inbound first/middle/last/suffix/degree
    'and an outbound first/middle/last/suffix/degree
    'we will also have a button to add to first and last name
    'maybe we also put in the info from the govnpi table with the name info as an option
    
    x = MsgBox("Add **" & puttin & "** to First and Last Name Tables?", vbYesNo)
    If x = 6 Then
        mainQry = "Select count(*) FROM Table_Last_Name Where Inbound_Last_Name = '" & puttin & "'"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        If Trim(rscol(0, 0)) = 0 Then
        '20130429
            strQuery = "INSERT INTO Table_Last_Name (Inbound_Last_Name, Outbound_Last_Name, user_add) " & _
                "VALUES('" & puttin & "',space(0),'" & SH_username & "' )"
'            xx = shConn.Execute(strQuery)
            xx = ExecuteSQL2(strQuery, spErr, sqlRow)
            tellin = tellin & puttin & " added to Table_Last_Name" & vbCrLf
            '20151110 - add to double click table
            If column_clicked = 1 Then
                strQuery = "INSERT INTO Table_Last_Name_double_click (Inbound_First_Name, Inbound_Last_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, Outbound_Last_Name, user_add) " & _
                "VALUES('" & frmKeywords.DataGrid1.Columns(2).Value & "','" & frmKeywords.DataGrid1.Columns(1).Value & "','" & frmKeywords.DataGrid1.Columns(3).Value & "','" & frmKeywords.DataGrid1.Columns(4).Value & "','" & frmKeywords.DataGrid1.Columns(5).Value & "',space(0),'" & SH_username & "' )"
                xx = ExecuteSQL2(strQuery, spErr, sqlRow)
            End If
            '20151110 - end
        Else
            tellin = tellin & puttin & " was already in Table_Last_Name" & vbCrLf
        End If
        mainQry = "Select count(*) FROM Table_First_Name Where Inbound_First_Name = '" & puttin & "'"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        If Trim(rscol(0, 0)) = 0 Then
            strQuery = "INSERT INTO Table_First_Name (Inbound_First_Name, Outbound_First_Name, user_add) " & _
                "VALUES('" & puttin & "',space(0), '" & SH_username & "')"
'            xx = shConn.Execute(strQuery)
            xx = ExecuteSQL2(strQuery, spErr, sqlRow)
            tellin = tellin & puttin & " added to Table_First_Name" & vbCrLf
            '20151110 - add to double click table
            If column_clicked = 2 Then
                strQuery = "INSERT INTO Table_First_Name_double_click (Inbound_First_Name, Inbound_Last_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, Outbound_First_Name, user_add) " & _
                "VALUES('" & frmKeywords.DataGrid1.Columns(2).Value & "','" & frmKeywords.DataGrid1.Columns(1).Value & "','" & frmKeywords.DataGrid1.Columns(3).Value & "','" & frmKeywords.DataGrid1.Columns(4).Value & "','" & frmKeywords.DataGrid1.Columns(5).Value & "',space(0),'" & SH_username & "' )"
                xx = ExecuteSQL2(strQuery, spErr, sqlRow)
            End If
            '20151110 - end
        Else
            tellin = tellin & puttin & " was already in Table_First_Name" & vbCrLf
        End If
        MsgBox (tellin)
    End If
    End If
    End If '20180517 - added extra end if for the doublclick check on strWeReallyDoubleClickedKeyword = "Y"
    
End Sub

Private Sub DataGrid1_HeadClick(ByVal ColIndex As Integer)
    '20150410 - set the focus so it wont crash
    rsKW.Update
    '20150410 - end
    strSort = "ORDER BY [" & rsKW.Fields(ColIndex).Name & "]"
    rsKW.Close
    Call Form_Load
End Sub

Private Sub Form_Load()
Dim x, nRows
Dim SQL As String
    'SQL = "SELECT [85_Last_Org],[82_Last_Org],[82_First],[82_Middle],[82_Suffix],PRV_Degree, ZP4_Addr1, Zp4_Addr2, Zp4_City, Zp4_State, Zp4_Zip, Zp4_Zip4, ZP4_Addr1_FA, ZP4_leftovers_FA, Zp4_City_FA, Zp4_State_FA, Zp4_Zip_FA, Zp4_Zip4_FA FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & strSort
    '20180605 - we only want to show the recs that the 1st and last didnt match to gov NPI
    'maybe a recordset?
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
Dim temp_results_GOV_Values As New ADODB.Recordset
Dim GOV_Values_Office As New ADODB.Recordset
If npConn.State = adStateOpen Then npConn.Close
Call GOVNPI_Conn


If flgShowAgain = "N" And flgProcessAgain = "N" Then
Exit Sub
End If
'20180812 - done deleting our Offices with a "Y"

''20180810 - if we dont have any recs then dont show the table:
'    mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
'    x = ExecuteSQL(mainQry, rscol, rsmodal)
'    If Trim(rscol(0, 0)) = 0 Then
'    Exit Sub
'    'Call cmdCloseView_Click
'        Unload frmKeywords
'        viewTable = ""
'        GoTo WeHaveNothingToShow
'    End If
''20180810 - end

'now we will display the records that are not first and last name matches to GovNPI and facility only records.
'    SQL = "SELECT [85_Last_Org],[82_Last_Org],[82_First],[82_Middle],[82_Suffix],PRV_Degree, ZP4_Addr1, Zp4_Addr2, Zp4_City, Zp4_State, Zp4_Zip, Zp4_Zip4, ZP4_Addr1_FA, ZP4_leftovers_FA, Zp4_City_FA, Zp4_State_FA, Zp4_Zip_FA, Zp4_Zip4_FA FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers where inbound_edi_providers.bli_key not in (select bli_key from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_GOVNPI_Match) " & strSort
'we are only going to do names, and their GOVNPI counterparts and facility records
'                       0           1               2       3           4           5        6  7  8  9   10
'    SQL = "SELECT [85_Last_Org],[82_Last_Org],[82_First],[82_Middle],[82_Suffix],PRV_Degree, '','','','','' FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers where inbound_edi_providers.bli_key in (select bli_key from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match) " & strSort
    SQL = "SELECT [85_Last_Org],[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, [82_NPI], GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & strSort
    
    'instead, lets make a table holding the names and offices that we are going to show
    'mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Show_No_GOVNPI_Match]( " & _
    '            "[BLI_Key] [bigint] NOT NULL, " & _
    '            "[82_NPI] [varchar](20) NULL) "
    '            '[BLI_Key] [bigint] IDENTITY(1,1) NOT NULL,
    '        x = ExecuteSQL(mainQry, rscol, rsmodal)
    '20180605 - end
    
    strSort = ""
    Set rsKW = New ADODB.Recordset
    rsKW.Open SQL, shConn, adOpenStatic, adLockOptimistic
    txtRecords.Text = rsKW.RecordCount
    lblClient.Caption = STRCLIENT_CODE
    lblFile.Caption = inputFile
    Set DataGrid1.DataSource = rsKW
    'Set DataGrid2.DataSource = rsKW
    'with the addresses we have 17 total, so (16) columns
'    DataGrid2.Columns(0).Width = 4000   '[85_Last_Org]
'    DataGrid2.Columns(1).Width = 2000   '[82_Last_Org]
'    DataGrid2.Columns(2).Width = 1800   '[82_First]
'    DataGrid2.Columns(3).Width = 1200   '[82_Middle]
'    DataGrid2.Columns(4).Width = 1000   '[82_Suffix]
'    DataGrid2.Columns(5).Width = 1200   'PRV_Degree

    DataGrid1.Columns(0).Width = 4000   '[85_Last_Org]
    DataGrid1.Columns(1).Width = 2000   '[82_Last_Org]
    DataGrid1.Columns(2).Width = 1800   '[82_First]
    DataGrid1.Columns(3).Width = 1200   '[82_Middle]
    DataGrid1.Columns(4).Width = 1000   '[82_Suffix]
    DataGrid1.Columns(5).Width = 1200   'PRV_Degree
    DataGrid1.Columns(5).Width = 1000   'PRV_Degree
    
'    DataGrid1.Columns(6).Width = 3000   'ZP4_Addr1
'    DataGrid1.Columns(7).Width = 2000   'Zp4_Addr2
'    DataGrid1.Columns(8).Width = 3000   'Zp4_City
'    DataGrid1.Columns(9).Width = 2000   'Zp4_State
'    DataGrid1.Columns(10).Width = 2000  'Zp4_Zip
'    DataGrid1.Columns(11).Width = 1200  'Zp4_Zip4
'    DataGrid1.Columns(12).Width = 3000  'ZP4_Addr1_FA
'    DataGrid1.Columns(13).Width = 2000  'Zp4_Addr2_FA
'    DataGrid1.Columns(14).Width = 3000  'Zp4_City_FA
'    DataGrid1.Columns(15).Width = 2000  'Zp4_State_FA
'    DataGrid1.Columns(16).Width = 2000  'Zp4_Zip_FA
'    DataGrid1.Columns(17).Width = 1200  'Zp4_Zip4_FA
    
    
    DataGrid1.AllowUpdate = True
    DataGrid1.AllowAddNew = False
    DataGrid1.AllowDelete = False
'    DataGrid2.AllowUpdate = True
'    DataGrid2.AllowAddNew = False
'    DataGrid2.AllowDelete = False
    
    '20121010 - commenting out this, keeping active all the time.
    ''djs added via jf code 11/24/2008
    'If flgProcessAgain = "Y" Then
    'cmdcLose.Enabled = True
    'Else
    'cmdcLose.Enabled = False
    'End If
    ''end djs added via jf code 11/24/2008
    'end 20121010
    
    '20121010 - we always want this active, we are doing known updates prior to screen load.
    cmdClose.Enabled = True
    'end 20121010
    
    '20180810 - if we dont have any recs then dont show the table:
    mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
    x = ExecuteSQL(mainQry, rscol, rsmodal)
    If Trim(rscol(0, 0)) = 0 Then
    'Exit Sub
    'Call cmdCloseView_Click
    Call cmdCloseView_Click_Automatic
    '    Unload frmKeywords
    '    viewTable = ""
    '    GoTo WeHaveNothingToShow
    End If
'20180810 - end

    If flgKeywordComplete = "N" Then
        cmdCloseView.Visible = True
        cmdCloseProcess.Visible = False
    Else
        cmdCloseView.Visible = False
        cmdCloseProcess.Visible = True
        Exit Sub
    End If

End Sub
