VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmUnconfirmedAddresses 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Unconfirmed Addresses"
   ClientHeight    =   8115
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   14310
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   MousePointer    =   1  'Arrow
   ScaleHeight     =   8115
   ScaleWidth      =   14310
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Instructions"
      Height          =   1215
      Left            =   2520
      TabIndex        =   11
      Top             =   1080
      Width           =   9135
      Begin VB.Label Label2 
         Caption         =   $"frmUnconfirmedAddresses.frx":0000
         Height          =   855
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   8655
      End
   End
   Begin VB.PictureBox Picture1 
      Height          =   1215
      Left            =   0
      Picture         =   "frmUnconfirmedAddresses.frx":01B6
      ScaleHeight     =   1155
      ScaleWidth      =   4635
      TabIndex        =   10
      Top             =   6960
      Width           =   4695
   End
   Begin VB.CommandButton cmdLazy 
      Caption         =   "Lazy Button - All all these address for this file only"
      Height          =   615
      Left            =   4680
      TabIndex        =   9
      Top             =   6240
      Visible         =   0   'False
      Width           =   3975
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      ItemData        =   "frmUnconfirmedAddresses.frx":5BF5
      Left            =   1440
      List            =   "frmUnconfirmedAddresses.frx":5BFC
      TabIndex        =   8
      Text            =   "Combo1"
      Top             =   4680
      Width           =   1575
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   3240
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   5040
      Visible         =   0   'False
      Width           =   1695
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      CausesValidation=   0   'False
      Height          =   3615
      Left            =   240
      TabIndex        =   6
      Top             =   2640
      Width           =   13575
      _ExtentX        =   23945
      _ExtentY        =   6376
      _Version        =   393216
      Cols            =   10
      FixedCols       =   2
   End
   Begin VB.CommandButton cmdRun_ZP4_SH_Classic 
      Caption         =   "Run_ZP4_SH Classic"
      Height          =   855
      Left            =   600
      TabIndex        =   5
      Top             =   6360
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.CommandButton cmdZP4 
      Caption         =   "ZP4 Process the Records"
      Height          =   855
      Left            =   2880
      TabIndex        =   4
      Top             =   6360
      Visible         =   0   'False
      Width           =   2655
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "Refresh"
      Height          =   855
      Left            =   9240
      TabIndex        =   3
      Top             =   6840
      Width           =   1815
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   855
      Left            =   11760
      TabIndex        =   2
      Top             =   6840
      Width           =   1815
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   3015
      Left            =   960
      TabIndex        =   1
      Top             =   2400
      Visible         =   0   'False
      Width           =   10575
      _ExtentX        =   18653
      _ExtentY        =   5318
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
      Caption         =   "Label3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5760
      TabIndex        =   13
      Top             =   7080
      Width           =   2895
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Listing of Unconfirmed Addresses"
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
      Left            =   2640
      TabIndex        =   0
      Top             =   240
      Width           =   8895
   End
End
Attribute VB_Name = "frmUnconfirmedAddresses"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim oBM_CASS_INIT As Object
Dim oBM_CASS As Object
Dim rstClient As New ADODB.Recordset

Dim lnInputOrder As Integer
Dim lnOutputOrder As Integer
Dim lnOpen As Integer
Dim lnClose As Integer
Dim lnExpire As Integer
Dim lcReturn As String
Dim llRemove As Integer

Dim ZP4_Addr1 As String
Dim ZP4_Leftovers As String
Dim ZP4_City As String
Dim ZP4_State As String
Dim ZP4_Zip As String
Dim ZP4_County As String
Dim ZP4_Error As String
Dim ZP4_ErrMsg As String

Dim strType As String
Dim intCount As Long

Dim fs As New FileSystemObject
Dim objFS
Dim x

Private Sub cmdClose_Click()
Dim whaterrorrecord As Integer '
Dim x, nRows  '
Dim mainQry As String
Dim SQL As String
Dim strQuery As String  '
Dim rscol, rsmodal '
'20180928 - we should make it apply any drop downs selected too
cmdRefresh.SetFocus
    frmDataErrii = 1
    cntErrors = Me.MSFlexGrid1.Rows - 1 '(we have to say minus 2 b/c we have the gray space plus our blank line.)

whaterrorrecord = 1
While frmDataErrii <= cntErrors
frmDataErrii = frmDataErrii + 1
whaterrorrecord = whaterrorrecord + 19

If LTrim(RTrim(UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)))) = "" Then
    Me.MSFlexGrid1.TextArray(whaterrorrecord) = ""
End If

    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "ALWALLOW" Then
    SQL = "INSERT INTO Address_Xref_Full ( " & _
          "Addr1_In, Addr2_In, City_In, State_In, Zip_In, " & _
          "  " & _
          "Always_Allow, " & _
          "Add_Date, User_Add, Approved_By, Approved_Date ) " & _
          "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 7)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 8)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 9)) & "', " & _
          "  " & _
          " 'Y', " & _
          "getdate(), '" & SH_username & "', '', '' "

    x = ExecuteSQL2(SQL, spErr, sqlRow)
    End If
    
Wend
    
'20180928 - end

'20180615 - we need to add the routine to do the addr xref here before we close.
'This is our table:
'   [dbo].[Address_Xref_Full](
'    [Addr1_In] [nvarchar](80) NOT NULL,
'    [Addr2_In] [nvarchar](50) NOT NULL,
'    [City_In] [nvarchar](25) NOT NULL,
'    [State_In] [nvarchar](2) NOT NULL,
'    [Zip_In] [nvarchar](10) NOT NULL,
'    [Addr1_Out] [nvarchar](80) NULL,
'    [Addr2_Out] [nvarchar](50) NULL,
'    [City_Out] [nvarchar](25) NOT NULL,
'    [State_OUT] [nvarchar](2) NOT NULL,
'    [Zip_Out] [nvarchar](5) NOT NULL,
'    [Zip4_Out] [nvarchar](4) NOT NULL,
'    [Always_Allow] [nvarchar](1) NULL,
'    [Add_Date] [datetime] NOT NULL,
'    [User_add] [varchar](50) NULL,
'    [Approved_By] [varchar](20) NULL,
'    [Approved_Date] [datetime] NULL
    
'    [Addr1_In], [Addr2_In],[City_In],[State_In],[Zip_In],[Addr1_Out],[Addr2_Out],[City_Out],[State_OUT],[Zip_Out],[Zip4_Out],[Always_Allow] ,[Add_Date] , [User_add],[Approved_By], [Approved_Date]

'20180619 - lets have the grid lose focus
'frmUnconfirmedAddresses.DataGrid1.DataChanged = True
frmUnconfirmedAddresses.cmdClose.SetFocus
'but first, we will have to get our values from inbound_edi_providers again
    mainQry = "UPDATE u SET u.[Addr1_in] = isnull(i.ZP4_Addr1,space(0)) ,u.[Addr2_in] = isnull(i.ZP4_leftovers,space(0)), " & _
        "u.[City_in] = isnull(i.ZP4_City,space(0)), u.[State_in] = isnull(i.ZP4_State,space(0)), u.[Zip_in] = isnull(i.[ZP4_Zip],space(0)) + isnull(i.[ZP4_Zip4],space(0)) " & _
        " " & _
        " " & _
        " " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified u JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i ON u.POS=i.POS "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
    SQL = "Insert into [Address_Xref_Full] " & _
    "(        [Addr1_In], [Addr2_In],[City_In], [State_In], [Zip_In], [Addr1_Out],[Addr2_Out],    [City_Out], [State_OUT], [Zip_Out], [Zip4_Out], [County_Out], [Always_Allow] ,[Add_Date] , [User_add],[Approved_By], [Approved_Date], [ZP4_DPVConfirm] ) " & _
      "select left([Addr1_in],80), left([Addr2_in],50),left([City_in],25), left([State_in],2), left([Zip_in],9), left([ZP4_Addr1],80),left([ZP4_Leftovers],50),left([ZP4_City],25), left([ZP4_State],2), left([ZP4_Zip],5), left([ZP4_Zip4],4), left([ZP4_County],25), '', getdate(), '" & SH_username & "', '','' , [ZP4_DPVConfirm]   " & _
      " " & _
      "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
      "where (ZP4_DPVConfirm in('Y','D','S'))"
      '20180620 - Gerard says D/S/Y - just where it is not N or blank
      '"where (ZP4_DPVConfirm = 'Y')"
'x = ExecuteSQL(SQL, rscol, rsmodal)
x = ExecuteSQL2(SQL, spErr, sqlRow)

'20180618 - we need something the determine if we need to go back to our update of inbound:
If sqlRow > 0 Then
    'strAddressCorrection = "Y"
    
Call Address_Xref_Full_Match

'20190116 - make a call to Address_Xref_Full_Match_Single when we do the other call
Call Address_Xref_Full_Match_Single
'20190116 - end

'20180618 - end

'20170731
EndTime3 = Now
StartTime4 = Now
'20170731

'20180928 - commenting out
'Call Address_switching

'20181204 - here's another call
Call Address_Too_Long

Call Address_hit_Address_Xref_table

Call frmMain_step_2_done

Call Address_DPV_Count

Call Blank_85_Addr_where_85_is_FA_and_Billing_is_3

End If

'20180712 - set our variable that says we closed it
strWeAreDoneWithAddresses = "Y"
'20180712 - end
Unload frmUnconfirmedAddresses
End Sub

Private Sub cmdLazy_Click()
strWeAreDoneWithAddresses = "Y"
strShowAddressesAgain = "N"
Unload frmUnconfirmedAddresses

End Sub

Private Sub cmdRefresh_Click()
Dim whaterrorrecord As Integer
Dim x, nRows
Dim SQL As String
Dim mainQry As String
Dim strQuery As String
Dim rscol, rsmodal

cmdRefresh.SetFocus
    frmDataErrii = 1
    cntErrors = Me.MSFlexGrid1.Rows - 1 '(we have to say minus 2 b/c we have the gray space plus our blank line.)

whaterrorrecord = 1
While frmDataErrii <= cntErrors
frmDataErrii = frmDataErrii + 1
whaterrorrecord = whaterrorrecord + 19

If LTrim(RTrim(UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)))) = "" Then
    Me.MSFlexGrid1.TextArray(whaterrorrecord) = ""
End If

    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "ALWALLOW" Then
    '20180628 - we need to just update the "Y" if the last name, first name, and NPI match.
   ' Stop
    
    '20180710 - dont think we need to do anything here, just need to add it to the table
    '    mainQry = "UPDATE Table_Full_Name_Xref SET Always_Allow = 'Y' " & _
                  "where Inbound_Last_Name = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' and " & _
                  "Inbound_First_Name = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "' and " & _
                  "[82_NPI] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
    '    x = ExecuteSQL2(mainQry, spErr, sqlRow)

   ' Stop
    'we need to add it to table_full_name_xref
    'actually the table "Address_Xref_Full"
    
    '2018119 - lets not allow blanks
    If LTrim(RTrim(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5))) <> "" And LTrim(RTrim(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 7))) <> "" And LTrim(RTrim(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 8))) <> "" And LTrim(RTrim(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 9))) <> "" Then
    SQL = "INSERT INTO Address_Xref_Full ( " & _
          "Addr1_In, Addr2_In, City_In, State_In, Zip_In, " & _
          "  " & _
          "Always_Allow, " & _
          "Add_Date, User_Add, Approved_By, Approved_Date ) " & _
          "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 7)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 8)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 9)) & "', " & _
          "  " & _
          " 'Y', " & _
          "getdate(), '" & SH_username & "', '', '' "

    x = ExecuteSQL2(SQL, spErr, sqlRow)
    End If
   ' Stop
    '20180710 - dont need to do anything here
            'strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & _
            "[82_Last_Org] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 7)) & "'," & _
            "[82_first] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 8)) & "'," & _
            "[82_middle] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 9)) & "'," & _
            "[82_suffix] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 10)) & "'," & _
            "[PRV_Degree] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11)) & "' " & _
            " " & _
            " " & _
            " " & _
            "where [82_Last_Org] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' and " & _
            "[82_First] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "' and " & _
            "[82_NPI] =  '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' " & _
            " " & _
            " " & _
            " " & _
            " " & _
            " "
            'x = ExecuteSQL2(strQuery, spErr, sqlRow)
   ' Stop
    '20180625 - end AlwAllow flag.
    End If
    
Wend

strShowAddressesAgain = "Y"
Unload frmUnconfirmedAddresses

End Sub

Private Sub cmdRun_ZP4_SH_Classic_Click()
'20180614 - since our other way isnt working the way we want, we've got to try it like this.
'we have to do manipulation of inbound_edi_providers

'lets copy from inbound to a temporary holding table
'    mainQry = "select * into " & STRCLIENT_CODE & ".dbo.Temp_Inbound_EDI_Providers" & _
              "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
              "  "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
'20200111 - we should not be doing this button anymore.
'Run_ZP4_SH

End Sub

Private Sub cmdZP4_Click()
Dim x, nRows
Dim SQL As String
Dim mainQry As String
Dim strQuery As String
Dim rscol, rsmodal

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
Dim temp_results_GOV_Values As New ADODB.Recordset
Dim rsDataGrid As New ADODB.Recordset

Dim rsFLEX As ADODB.Recordset

strAddressCorrection = "Y"
'20210111 - didnt encounter this exact call during testing, but addressing it here.
'Run_ZP4_SH
'20220802 - emergency bypass
New_AddrCOM
strAddressCorrection = ""

'20180627
frmUnconfirmedAddresses.cmdZP4.SetFocus

'20180614 - comment out the whole thing
''20180613
''This is where we will have a lite call to the ZP4 Process, we will just do A1 + A2, no other smooshing and reversing
''Correct_File_SH_Addr1_2
'Set rstClient = New ADODB.Recordset
''Dim oBM_CASS_INIT As Object
''Dim oBM_CASS As Object
''Dim lnInputOrder As Integer
''Dim lnOutputOrder As Integer
''Dim lnOpen As Integer
''Dim lnClose As Integer
''Dim lnExpire As Integer
''Dim lcReturn As String
''Dim llRemove As Integer

''Dim ZP4_Addr1 As String
''Dim ZP4_Leftovers As String
''Dim ZP4_City As String
''Dim ZP4_State As String
''Dim ZP4_Zip As String
''Dim ZP4_County As String
''Dim ZP4_Error As String
''Dim ZP4_ErrMsg As String

''Dim strType As String
''Dim intCount As Long

''Dim fs As New FileSystemObject
''Dim objFS
''Dim x

'Init_CASS_SH
'Define_IO_SH
'
'Correct_File_SH
'
''If rstClient.State = adStateOpen Then rstClient.Close
''    rstClient.Open "SELECT [Addr1_in] + [Addr2_in], [City_in], [State_in], [Zip_In], [Zip4_in] , POS " & _
''        " " & _
''        "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
''        " ", shConn, adOpenDynamic, adLockOptimistic
''    Do Until rstClient.EOF
''    '20150225
''    'ZP4_Addr1 = Trim(Left(lcReturn, InStr(1, lcReturn, Chr(9)) - 1))
''
''    'lcReturn = oBM_CASS.addr_inq(rstClient![Addr1_in] & " " & rstClient![Addr2_in] & Chr(9)
''    'rstClient![City_in] & Chr(9) & rstClient![State_in] & Chr(9) & rstClient![Zip_In] & rstClient![Zip4_in])
''     lcReturn = oBM_CASS.addr_inq(rstClient![Addr1_in] & Chr(9) & rstClient![City_in] & Chr(9) & rstClient![State_in] & Chr(9) & rstClient![Zip_In])
''        lcReturn = oBM_CASS.addr_inq(rstClient![Addr1_in] & Chr(9) & _
''            rstClient![City_in] & Chr(9) & rstClient![State_in] & Chr(9) & rstClient![Zip_In])
''        'frmMain.txtInput = lcReturn
''        DoEvents
''        ParseReturn
''        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
''            Update_Address
''        End If
''        rstClient.MoveNext
''    Loop
'
'
'    lnClose = oBM_CASS.api_close()
'    llRemove = oBM_CASS.api_remove()
'
'
''20180613 - end
'20180614 - end commenting out the whole thing

'we need to refresh our grid
Dim i As Integer
Dim J As Integer

    SQL = "SELECT '' as X, '        ' as Action, [85_Last_Org],[FA_Last_Org],[rendering_name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in], " & _
          "[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified "
        Set rsFLEX = New ADODB.Recordset
        rsFLEX.Open SQL, shConn, adOpenStatic, adLockOptimistic

If Not rsFLEX.EOF Then
    
        MSFlexGrid1.Rows = rsFLEX.RecordCount + 1
        MSFlexGrid1.Cols = rsFLEX.Fields.count
        

    
        For i = 0 To rsFLEX.Fields.count - 1
            MSFlexGrid1.TextMatrix(0, i) = rsFLEX.Fields(i).Name
           Next
    
        i = 1
        Do While Not rsFLEX.EOF
    
            For J = 0 To rsFLEX.Fields.count - 1
                If Not IsNull(rsFLEX.Fields(J).Value) Then
                    MSFlexGrid1.TextMatrix(i, J) = _
                       rsFLEX.Fields(J).Value
                End If
            Next
    
        i = i + 1
        rsFLEX.MoveNext
        Loop
    
    
    End If
    
MSFlexGrid1.Rows = MSFlexGrid1.Rows + 1
'PopulateFlexGrid = True

'MSFlexGrid1.FixedCols = 1
MSFlexGrid1.FixedCols = 1


        DataGrid1.AllowUpdate = True
        DataGrid1.AllowAddNew = False
        DataGrid1.AllowDelete = False
        
'ResizeGrid MSFlexGrid1, Form1
ResizeGrid MSFlexGrid1, frmUnconfirmedAddresses


End Sub

Private Sub DataGrid1_DblClick()
    Dim x As Integer
    Dim puttin, tellin As String
    '20121203
    Dim column_clicked As String
    column_clicked = frmUnconfirmedAddresses.DataGrid1.Col
    intKeywordRowSelect = frmUnconfirmedAddresses.DataGrid1.Row
    'puttin = UCase(frmUnconfirmedAddresses.DataGrid1.Columns(frmUnconfirmedAddresses.DataGrid1.Col).Value)
    '20180516 show our new form:
    'frmAddr_Xref.Show 1
    'strFrmLast = UCase(frmKeywords.DataGrid1.Columns(1).Value)
    'strFrmFirst = UCase(frmKeywords.DataGrid1.Columns(2).Value)
    'strFrmMiddle = UCase(frmKeywords.DataGrid1.Columns(3).Value)
    'strFrmSuffix = UCase(frmKeywords.DataGrid1.Columns(4).Value)
    'strFrmDegree = UCase(frmKeywords.DataGrid1.Columns(5).Value)
    
    'frmTwoWordFirstNew.Show 1
    '20180614 - commented these next 7 out b/c threw error
    'orig_str = puttin
    'Error_value_to_fix = puttin
    'If Len(orig_str) > 0 Then
    'frmAddr_Xref.Show 1
    'frmAddr_Xref_Big.Show 1
    'Stop
    'End If
    Call Address_hit_Address_Xref_table
    'Stop
    'stopstopstop
End Sub

Private Sub Form_Load()
Dim x, nRows
Dim SQL As String
Dim mainQry As String
Dim strQuery As String
Dim rscol, rsmodal

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
Dim temp_results_GOV_Values As New ADODB.Recordset
Dim rsDataGrid As New ADODB.Recordset

Dim theRows As Integer
Dim rsErrorData As New ADODB.Recordset
Dim rsTV As ADODB.Recordset
Dim rsFLEX As ADODB.Recordset

Screen.MousePointer = vbDefault

Dim strCombo1Click As String
lastrow = "0"
lastcol = "0"

    Dim c As Integer
    Dim r As Integer
    Dim mCol, mRow
    
'20180711 - commented out
'mCol = MSFlexGrid1.Col
'mRow = MSFlexGrid1.Row
'
'    Me.Combo1.Visible = False
'    Me.Text1.Visible = False
'
'    With Me.MSFlexGrid1
'        .FixedCols = 2
'        'For c = 0 To 28
'        '    .ColWidth(c) = 2000
'        'Next c
'        'For r = 0 To 28
'        '    .RowHeight(r) = Me.Combo1.Height
'        'Next r
'    End With
'
'frmDataErrii = 1


'If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn


''20180614 - whole new approach
''lets copy from inbound to a temporary holding table
'        strquery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
'        "ZP4_DPVConfirm = '' " & _
'        "WHERE ZP4_DPVConfirm is null "
'        x = ExecuteSQL2(strquery, spErr, sqlRow)
'
'    mainQry = "select * into " & STRCLIENT_CODE & ".dbo.Temp_Inbound_EDI_Providers" & _
'              "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
'              "  "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'
'    'this will give us just our recs to review
'    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
'          "where (ZP4_DPVConfirm = 'Y')"
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
'
'
''lets delete where our records were ok
'
''20180614 - end whole new approach

'20180925 - if VBA clients lets do this:
If flgClient_Export_Format = "VBA" Then
'then we have our table populated
Else

'        If strShowAddressesAgain = "FA" Then
'            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
'            "ZP4_DPVConfirm_FA = '' " & _
'            "WHERE ZP4_DPVConfirm_FA is null "
'            x = ExecuteSQL2(strQuery, spErr, sqlRow)
'        Else
'            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
'            "ZP4_DPVConfirm = '' " & _
'            "WHERE ZP4_DPVConfirm is null "
'            x = ExecuteSQL2(strQuery, spErr, sqlRow)
'        End If
        
'we will make a new address x-ref table to include city
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)

            'mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified]( " & _
                "[POS] [varchar] (50) NULL, " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "[FA_Last_Org] [varchar] (50) NULL, " & _
                "[Addr1_in] [varchar] (50) NULL, " & _
                "[Addr2_in] [varchar] (50) NULL, " & _
                "[City_in] [varchar] (50) NULL, " & _
                "[State_in] [varchar] (50) NULL, " & _
                "[Zip_in] [varchar] (50) NULL, " & _
                "[Zip4_in] [varchar] (4) NULL, " & _
                "[Addr1_out] [varchar] (50) NULL, " & _
                "[Addr2_out] [varchar] (50) NULL, " & _
                "[City_out] [varchar] (50) NULL, " & _
                "[State_out] [varchar] (50) NULL, " & _
                "[Zip_out] [varchar] (50) NULL, " & _
                "[Zip4_out] [varchar] (4) NULL ) "
                '"[BLI_Key] [bigint] NOT NULL, " & _
                '"[82_NPI] [varchar](20) NULL) "
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified]( " & _
                "[POS] [varchar] (50) NULL, " & _
                "[85_Last_Org] [varchar] (60) NULL, " & _
                "[FA_Last_Org] [varchar] (60) NULL, " & _
                "[Rendering_Name] [varchar] (75) NULL, " & _
                "[Addr1_in] [varchar] (50) NULL, " & _
                "[Addr2_in] [varchar] (50) NULL, " & _
                "[City_in] [varchar] (50) NULL, " & _
                "[State_in] [varchar] (50) NULL, " & _
                "[Zip_in] [varchar] (50) NULL, " & _
                "[ZP4_Addr1] [varchar] (50) NULL, " & _
                "[ZP4_Leftovers] [varchar] (50) NULL, " & _
                "[ZP4_City] [varchar] (50) NULL, " & _
                "[ZP4_State] [varchar] (50) NULL, " & _
                "[ZP4_Zip] [varchar] (50) NULL, " & _
                "[ZP4_Zip4] [varchar] (4) NULL, " & _
                "[ZP4_Errors] [varchar] (50) NULL, " & _
                "[ZP4_County] [varchar] (50) NULL, " & _
                "[ZP4_DPVConfirm] [varchar] (50) NULL) "
                
                '"[BLI_Key] [bigint] NOT NULL, " & _
                '"[82_NPI] [varchar](20) NULL) "
            
            x = ExecuteSQL(mainQry, rscol, rsmodal)
 
 '20180615 - adding rendering name
 If strShowAddressesAgain = "FA" Then
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
    "(POS,[85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select POS,isnull([85_Last_Org],space(0)), isnull([FA_Last_Org],space(0)), " & _
      "left(replace(isnull([82_first],space(0)) +' '+ isnull([82_Middle],space(0)) +' '+ isnull([82_Last_Org],space(0)) +' '+ isnull([82_Suffix],space(0)) +' '+ isnull([prv_degree],space(0)),'  ', ' '),75), " & _
      "isnull(ZP4_Addr1_FA,space(0)) , isnull(ZP4_leftovers_FA,space(0)), isnull(ZP4_City_FA,space(0)), isnull(ZP4_State_FA,space(0)), isnull([ZP4_Zip_FA],space(0)) + isnull([ZP4_Zip4_FA],space(0)), '','','','','','', '', '', '' " & _
      "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
      "where ((ZP4_DPVConfirm_FA <> 'Y') and (ZP4_DPVConfirm_FA <> 'D') and (ZP4_DPVConfirm_FA <> 'S')) or ZP4_DPVConfirm_FA is null "
'x = ExecuteSQL(SQL, rscol, rsmodal)
x = ExecuteSQL2(SQL, spErr, sqlRow)
 Else
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
    "(POS,[85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select POS,isnull([85_Last_Org],space(0)), isnull([FA_Last_Org],space(0)), " & _
      "left(replace(isnull([82_first],space(0)) +' '+ isnull([82_Middle],space(0)) +' '+ isnull([82_Last_Org],space(0)) +' '+ isnull([82_Suffix],space(0)) +' '+ isnull([prv_degree],space(0)),'  ', ' '),75), " & _
      "isnull(ZP4_Addr1,space(0)) , isnull(ZP4_leftovers,space(0)), isnull(ZP4_City,space(0)), isnull(ZP4_State,space(0)), isnull([ZP4_Zip],space(0)) + isnull([ZP4_Zip4],space(0)), '','','','','','', '', '', '' " & _
      "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
      "where ((ZP4_DPVConfirm <> 'Y') and (ZP4_DPVConfirm <> 'D') and (ZP4_DPVConfirm <> 'S')) or ZP4_DPVConfirm is null "
'x = ExecuteSQL(SQL, rscol, rsmodal)
x = ExecuteSQL2(SQL, spErr, sqlRow)
End If

    '20180712 - we'll use this to delete the duplicate entries
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          " Where POS not in ( " & _
          " SELECT min(pos) as pos from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          " group by addr1_in, addr1_in, city_in, state_in, zip_in ) "
    x = ExecuteSQL2(SQL, spErr, sqlRow)

'20180710 - we need a delete from temp_table_Address_unverified where it's in the x-ref table with always_allow being "Y"
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified t join " & _
          "Address_Xref_Full a " & _
          "on ltrim(rtrim(t.addr1_in)) = ltrim(rtrim(a.addr1_in)) and ltrim(rtrim(t.addr2_in)) = ltrim(rtrim(a.addr2_in)) and ltrim(rtrim(t.city_in)) = ltrim(rtrim(a.city_in)) and ltrim(rtrim(t.state_in)) = ltrim(rtrim(a.state_in)) and ltrim(rtrim(t.zip_in)) = ltrim(rtrim(a.zip_in)) " & _
          "where a.always_allow = 'Y' "
x = ExecuteSQL2(SQL, spErr, sqlRow)

    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified t join " & _
          "Address_Xref_Full a " & _
          "on ltrim(rtrim(t.addr1_in)) = ltrim(rtrim(a.addr1_in)) and ltrim(rtrim(t.addr2_in)) = ltrim(rtrim(a.addr2_in)) and ltrim(rtrim(t.city_in)) = ltrim(rtrim(a.city_in)) and ltrim(rtrim(t.state_in)) = ltrim(rtrim(a.state_in)) and ltrim(rtrim(t.zip_in)) = ltrim(rtrim(a.zip_in)) " & _
          "where a.always_allow = 'Y' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'Stop
'Stop

End If
'this end the VBA client check

'20180710 - if it's empty, let get out of here
SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified  "
x = ExecuteSQL(SQL, rscol, rsmodal)
If Trim(rscol(0, 0)) = 0 Then
    Unload frmUnconfirmedAddresses
End If
'20180710 - end

'20181219 - lets show our count
Label3.Caption = Trim(rscol(0, 0)) & " records"
'20181219 - end

        'mainQry = "UPDATE i SET i.[85_Addr1] = t.Addr1, i.[85_addr2] = t.Addr2, i.[85_City] = t.City, i.[85_State] = t.State, i.[85_Zip] = t.Zip " & _
        "From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i join surehit.dbo.Client_Tin_Addr_Switch t on i.[85_SSN_TIN] = t.Tax_ID and i.client_code = t.client_code "
        'x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
'20180710 - end

'20180711 - copied here:
mCol = MSFlexGrid1.Col
mRow = MSFlexGrid1.Row

    Me.Combo1.Visible = False
    Me.Text1.Visible = False
    
    With Me.MSFlexGrid1
        .FixedCols = 2
        'For c = 0 To 28
        '    .ColWidth(c) = 2000
        'Next c
        'For r = 0 To 28
        '    .RowHeight(r) = Me.Combo1.Height
        'Next r
    End With
    
frmDataErrii = 1
'20180711 - done copying

'    SQL = "SELECT '' as X, '        ' as Action, [85_Last_Org],[FA_Last_Org],[rendering_name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in], " & _
          "[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified "
''    SQL = "SELECT '        ' as Action, [85_Last_Org],[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & strSort

'        Set rsDataGrid = New ADODB.Recordset
'        rsDataGrid.Open SQL, shConn, adOpenStatic, adLockOptimistic

'        Set DataGrid1.DataSource = rsDataGrid
'        DataGrid1.AllowUpdate = True
'        DataGrid1.AllowAddNew = False
'        DataGrid1.AllowDelete = False
        
Dim i As Integer
Dim J As Integer

    SQL = "SELECT '' as X, '        ' as Action, [85_Last_Org],[FA_Last_Org],[rendering_name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in], " & _
          "[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          "order by Addr1_in "
        Set rsFLEX = New ADODB.Recordset
        rsFLEX.Open SQL, shConn, adOpenStatic, adLockOptimistic
        'rsFLEX.Open SQL, shConn, adOpenStatic, adLockReadOnly

If Not rsFLEX.EOF Then
    
        MSFlexGrid1.Rows = rsFLEX.RecordCount + 1
        MSFlexGrid1.Cols = rsFLEX.Fields.count
        

    
        For i = 0 To rsFLEX.Fields.count - 1
            MSFlexGrid1.TextMatrix(0, i) = rsFLEX.Fields(i).Name
           Next
    
        i = 1
        Do While Not rsFLEX.EOF
    
            For J = 0 To rsFLEX.Fields.count - 1
                If Not IsNull(rsFLEX.Fields(J).Value) Then
                    MSFlexGrid1.TextMatrix(i, J) = _
                       rsFLEX.Fields(J).Value
                End If
            Next
    
        i = i + 1
        rsFLEX.MoveNext
        Loop
    
    
    End If
    
MSFlexGrid1.Rows = MSFlexGrid1.Rows + 1
'PopulateFlexGrid = True

'MSFlexGrid1.FixedCols = 1
MSFlexGrid1.FixedCols = 1


        DataGrid1.AllowUpdate = True
        DataGrid1.AllowAddNew = False
        DataGrid1.AllowDelete = False
        
'ResizeGrid MSFlexGrid1, Form1
ResizeGrid MSFlexGrid1, frmUnconfirmedAddresses

'20180711

End Sub

Function Init_CASS_SH()
'20170404 - this is where we will go once the file has been fixed
CassKickoff:

    Set oBM_CASS = CreateObject("bmc_cass.zip4")
    lnOpen = oBM_CASS.api_open("C:\Program Files\BM_Win\Z4CONFIG.DAT", "Y", "Y", "Y", "N", "Y", oBM_CASS.zip4cycle(), "Y")
    '20150619 - testing for Ashley
    If lnOpen <> 0 Then
        lnOpen = oBM_CASS.api_open("C:\Program Files (x86)\BM_Win\Z4CONFIG.DAT", "Y", "Y", "Y", "N", "Y", oBM_CASS.zip4cycle(), "Y")
    End If
    '20150619 - end test
    If lnOpen = 0 Then
        ' Success
    ElseIf lnOpen = 1 Or lnOpen = 2 Then
    '20170404 - doing our check on ZP4 Failure
    'this check will notify the processor that ZP4 needs to be fixed
    'this check will keep us from having to re-import everything again.
        'x = MsgBox("The import/export of file " & inputFile & " failed.  Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel)
        lnOpen = ""
        x = MsgBox("It appears the Address Validation process has failed!" & vbCrLf & vbCrLf & "Please contact BASELoad IT Department.  This will likely be fixed by replacing the ZP4 system file on the server." & vbCrLf & vbCrLf & "Once they give you the go-ahead click OK to resume.", vbOKCancel)
        If x = 1 Then GoTo CassKickoff
        
        lnExpire = oBM_CASS.zip4expire()
        If lnExpire = 1 Then
            MsgBox "Expired Database", vbCritical, "Expired Database"
        Else
            MsgBox "CASS API Not Opened", vbCritical, "API Not Opened"
        End If
        Exit Function
    ElseIf lnOpen = 3 Then
        MsgBox "Expired Database", vbCritical, "Expired Database"
        Exit Function
    ElseIf lnOpen = 4 Then
        MsgBox "API - Not enough parameters"
        Exit Function
    ElseIf lnOpen = 5 Then
        MsgBox "Could not open Z4 Config file"
        Exit Function
    ElseIf lnOpen = 6 Then
        MsgBox "Invalid ELOT Parameters"
        Exit Function
    ElseIf lnOpen = 7 Then
        MsgBox "Invalid Parameter Type"
        Exit Function
    ElseIf lnOpen = 8 Then
        MsgBox "Could Not Find Z4 Congif File"
        Exit Function
    Else
        MsgBox "CASS API Not Opened", vbCritical, "API Not Opened"
        Exit Function
    End If
End Function

Function ParseReturn()
    Dim strTemp As String
    ZP4_Error = " "
    ZP4_ErrMsg = " "
    ZP4_Addr1 = Trim(Left(lcReturn, InStr(1, lcReturn, Chr(9)) - 1))
    strTemp = Mid(lcReturn, InStr(1, lcReturn, Chr(9)) + 1)
    ZP4_Leftovers = Trim(Left(strTemp, InStr(1, strTemp, Chr(9)) - 1))
    strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    ZP4_City = Trim(Left(strTemp, InStr(1, strTemp, Chr(9)) - 1))
    strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    ZP4_State = Trim(Left(strTemp, InStr(1, strTemp, Chr(9)) - 1))
    strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    ZP4_Zip = Trim(Replace(Left(strTemp, InStr(1, strTemp, Chr(9)) - 1), "-", ""))
    If Len(ZP4_Zip) > 5 Then
        ZP4_Zip4 = Mid(ZP4_Zip, 6)
    Else
        ZP4_Zip4 = " "
    End If
    strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    ZP4_County = Trim(Left(strTemp, InStr(1, strTemp, Chr(9)) - 1))
    strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    If InStr(1, strTemp, "DPV") > 0 Then
        ZP4_Error = Mid(strTemp, InStr(strTemp, "DPV=") + 4, 1)
    ElseIf Left(strTemp, 2) = "31" Then
        ZP4_Error = "Y"
    Else
        ZP4_ErrMsg = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    End If
    If IsNumeric(ZP4_Leftovers) Then
        ZP4_Addr1 = ZP4_Addr1 & ZP4_Leftovers
        ZP4_Leftovers = ""
    End If
    
    If ZP4_Leftovers <> "" Then
        If (Not (ZP4_Leftovers Like "use *" Or ZP4_Leftovers Like "unit *" Or ZP4_Leftovers Like "tax *" _
            Or ZP4_Leftovers Like "stop *" Or ZP4_Leftovers Like "ste *" Or ZP4_Leftovers Like "slot *" _
            Or ZP4_Leftovers Like "sds *" Or ZP4_Leftovers Like "sdb *" Or ZP4_Leftovers Like "nw*" _
            Or ZP4_Leftovers Like "new *" Or ZP4_Leftovers Like "msc *" Or ZP4_Leftovers Like "mc*" _
            Or ZP4_Leftovers Like "lock*" Or ZP4_Leftovers Like "lb*" Or ZP4_Leftovers Like "file*" Or ZP4_Leftovers Like "lkb*" _
            Or ZP4_Leftovers Like "drwr*" Or ZP4_Leftovers Like "draw*" Or ZP4_Leftovers Like "dpt*" _
            Or ZP4_Leftovers Like "do *" Or ZP4_Leftovers Like "div*" Or ZP4_Leftovers Like "dep*" _
            Or ZP4_Leftovers Like "att*" Or ZP4_Leftovers Like "c o *" Or ZP4_Leftovers Like "c/o *" _
            Or ZP4_Leftovers Like "USE *" Or ZP4_Leftovers Like "UNIT *" Or ZP4_Leftovers Like "TAX *" _
            Or ZP4_Leftovers Like "STOP *" Or ZP4_Leftovers Like "STE *" Or ZP4_Leftovers Like "SLOT *" _
            Or ZP4_Leftovers Like "SDS *" Or ZP4_Leftovers Like "SDB *" Or ZP4_Leftovers Like "NW*" _
            Or ZP4_Leftovers Like "NEW *" Or ZP4_Leftovers Like "MSC *" Or ZP4_Leftovers Like "MC*" _
            Or ZP4_Leftovers Like "LOCK*" Or ZP4_Leftovers Like "LB*" Or ZP4_Leftovers Like "FILE*" Or ZP4_Leftovers Like "LKB*" _
            Or ZP4_Leftovers Like "DRWR*" Or ZP4_Leftovers Like "DRAW*" Or ZP4_Leftovers Like "DPT*" _
            Or ZP4_Leftovers Like "DO *" Or ZP4_Leftovers Like "DIV*" Or ZP4_Leftovers Like "DEP*" _
            Or ZP4_Leftovers Like "ATT*" Or ZP4_Leftovers Like "C O *" Or ZP4_Leftovers Like "C/O *")) _
            And ZP4_Leftovers <> " " Then
                ZP4_Leftovers = " "
        End If
    End If

End Function


Function Correct_File_SH()
    Dim i As Integer
    For i = 1 To 4
        Select Case i
            Case 1  ' 1 and 2 Together
                Correct_File_SH_Addr1_2
            Case 2  ' 1 Only
                'Correct_File_SH_Addr1
            Case 3  ' 2 and 1 Together
                'Correct_File_SH_Addr2_1
            Case 4  ' 1 and 2 Seperate
                'lnInputOrder = oBM_CASS.InputOrder("Address" + Chr(9) + "Alternate Address" + Chr(9) + "City" + Chr(9) + "State" + Chr(9) + "Zip")
                'Correct_File_SH_Alternate
        End Select
    Next

End Function
Function Correct_File_SH_Addr1_2()
    If rstClient.State = adStateOpen Then rstClient.Close
    'rstClient.Open "SELECT [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y')", shConn, adOpenDynamic, adLockOptimistic
    rstClient.Open "SELECT [Addr1_in], [Addr2_in], [City_in], [State_in], [Zip_in], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, POS " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
        " ", shConn, adOpenDynamic, adLockOptimistic
    
    Do Until rstClient.EOF
    '20150225
    'ZP4_Addr1 = Trim(Left(lcReturn, InStr(1, lcReturn, Chr(9)) - 1))
    
        lcReturn = oBM_CASS.addr_inq(rstClient![Addr1_in] & " " & rstClient![Addr2_in] & Chr(9) & _
            rstClient![City_in] & Chr(9) & rstClient![State_in] & Chr(9) & rstClient![Zip_in])
        'frmMain.txtInput = lcReturn
        DoEvents
        ParseReturn
        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address
        End If
        rstClient.MoveNext
    Loop
End Function

Public Sub ResizeGrid(pGrid As MSFlexGrid, pForm As Form)
        Dim intRow As Integer
        Dim intCol As Integer
        
        With pGrid
            For intCol = 0 To .Cols - 1
                For intRow = 0 To .Rows - 1
                    If .ColWidth(intCol) < pForm.TextWidth(.TextMatrix(intRow, intCol)) + 100 Then
                       .ColWidth(intCol) = pForm.TextWidth(.TextMatrix(intRow, intCol)) + 100
                    End If
                    
                    '20170721
                    If intCol = 0 Then
                        .ColWidth(0) = 150
                    End If
                Next
            Next
        End With
    End Sub
    
Private Sub Text1_DblClick()
'20180706 - enough of this, we are going to make a form like our name form and allow the user to modify from there
'we will still have our "Always Allow" in the drop down though.
'Stop
'Dim x As Integer
'Dim mRow
'Dim mColSel

'    Dim puttin, tellin As String
'    '20121203
'    Dim column_clicked As String
'    mRow = Me.MSFlexGrid1.Row   ' these variables are set during this click event and saved for future use (note, dim as public variables in Declarations) mCol = grid1.Col
'    mColSel = Me.MSFlexGrid1.ColSel
'    lastrow = Me.MSFlexGrid1.Row
'    lastcol = Me.MSFlexGrid1.Col
'    column_clicked = mColSel
'    intKeywordRowSelect = mRow
'    puttin = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, lastcol))
'    strFrmLast = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 2))
    
    Dim x, i, J As Integer
    Dim puttin, tellin As String
    '20121203
    Dim column_clicked As String
    Dim intColumn_Clicked As Integer
    Dim SQL As String
    Dim rscol, rsmodal
    Dim rsFLEX As ADODB.Recordset
    column_clicked = frmUnconfirmedAddresses.MSFlexGrid1.Col
    intColumn_Clicked = frmUnconfirmedAddresses.MSFlexGrid1.Col
    intKeywordRowSelect = frmUnconfirmedAddresses.MSFlexGrid1.Row
    puttin = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, intColumn_Clicked))
    
    'puttin =
    'puttin = UCase(frmUnconfirmedAddresses.DataGrid1.Columns(frmUnconfirmedAddresses.MSFlexGrid1.Col)
    'Text2.Text = flex1.TextMatrix(Row, Col)
    'puttin = UCase(frmUnconfirmedAddresses.MSFlexGrid1.Columns(frmUnconfirmedAddresses.MSFlexGrid1.Col).Value)
    '20180516 show our new form:
    'frmAddr_Xref.Show 1
    'Public strfrm85Office, strfrmFAOffice, strfrmRenderingName, strfrmAddr1_in, strfrmAddr2_in, strfrmCity_in, strfrmState_in, strfrmZip_in As String
    'strfrm85Office = UCase(frmUnconfirmedAddresses.MSFlexGrid1.Col(1).Value)
    strfrm85Office = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 2))
    'strfrm85Office = UCase(frmUnconfirmedAddresses.MSFlexGrid1.Text)
    'strfrm85Office = UCase(frmUnconfirmedAddresses.DataGrid1.Columns(2).Value)
    'Stop
    'strfrmFAOffice = UCase(frmUnconfirmedAddresses.DataGrid1.Columns(3).Value)
    strfrmFAOffice = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 3))
    'strfrmRenderingName = UCase(frmUnconfirmedAddresses.DataGrid1.Columns(4).Value)
    strfrmRenderingName = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 4))
    strfrmAddr1_in = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 5))
    strfrmAddr2_in = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 6))
    strfrmCity_in = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 7))
    strfrmState_in = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 8))
    strfrmZip_in = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 9))
    
    '20180712 - maybe a lose focus
    Me.Text1.DataChanged = False
    Me.cmdRefresh.SetFocus
    '20180712 - end lose focus
    '20180709 - new table
    SQL = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified_Single] "
          x = ExecuteSQL(SQL, rscol, rsmodal)
            
SQL = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified_Single]( " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "[FA_Last_Org] [varchar] (50) NULL, " & _
                "[Rendering_Name] [varchar] (75) NULL, " & _
                "[Addr1_in] [varchar] (50) NULL, " & _
                "[Addr2_in] [varchar] (50) NULL, " & _
                "[City_in] [varchar] (50) NULL, " & _
                "[State_in] [varchar] (50) NULL, " & _
                "[Zip_in] [varchar] (50) NULL, " & _
                "[ZP4_Addr1] [varchar] (50) NULL, " & _
                "[ZP4_Leftovers] [varchar] (50) NULL, " & _
                "[ZP4_City] [varchar] (50) NULL, " & _
                "[ZP4_State] [varchar] (50) NULL, " & _
                "[ZP4_Zip] [varchar] (50) NULL, " & _
                "[ZP4_Zip4] [varchar] (4) NULL, " & _
                "[ZP4_Errors] [varchar] (50) NULL, " & _
                "[ZP4_County] [varchar] (50) NULL, " & _
                "[ZP4_DPVConfirm] [varchar] (50) NULL) "
                
                '"[POS] [varchar] (50) NULL, " & _
                '"[BLI_Key] [bigint] NOT NULL, " & _
                '"[82_NPI] [varchar](20) NULL) "
            
            x = ExecuteSQL(SQL, rscol, rsmodal)
            
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single " & _
    "([85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select ltrim(rtrim('" & strfrm85Office & "')), ltrim(rtrim('" & strfrmFAOffice & "')), " & _
      "ltrim(rtrim('" & strfrmRenderingName & "')), " & _
      "ltrim(rtrim('" & strfrmAddr1_in & "')), ltrim(rtrim('" & strfrmAddr2_in & "')), ltrim(rtrim('" & strfrmCity_in & "')), ltrim(rtrim('" & strfrmState_in & "')),ltrim(rtrim('" & strfrmZip_in & "')),  '','','','','','', '', '', '' "
'x = ExecuteSQL(SQL, rscol, rsmodal)
x = ExecuteSQL2(SQL, spErr, sqlRow)

'20180713
With Me.MSFlexGrid1
'If rsFLEX.State = 1 Then rsFLEX.Close

    SQL = "SET NOCOUNT OFF SELECT '' as X, '        ' as Action, [85_Last_Org],[FA_Last_Org],[rendering_name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in], " & _
          "[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified where POS = '0' "
        Set rsFLEX = New ADODB.Recordset
        rsFLEX.Open SQL, shConn, adOpenStatic, adLockOptimistic
        'rsFLEX.Open SQL, shConn, adOpenStatic, adLockReadOnly

If Not rsFLEX.EOF Then
    
        MSFlexGrid1.Rows = rsFLEX.RecordCount + 1
        MSFlexGrid1.Cols = rsFLEX.Fields.count
        

    
        For i = 0 To rsFLEX.Fields.count - 1
            MSFlexGrid1.TextMatrix(0, i) = rsFLEX.Fields(i).Name
           Next
    
        i = 1
        Do While Not rsFLEX.EOF
    
            For J = 0 To rsFLEX.Fields.count - 1
                If Not IsNull(rsFLEX.Fields(J).Value) Then
                    MSFlexGrid1.TextMatrix(i, J) = _
                       rsFLEX.Fields(J).Value
                End If
            Next
    
        i = i + 1
        rsFLEX.MoveNext
        Loop
    
    
    End If
    
MSFlexGrid1.Rows = MSFlexGrid1.Rows + 1
End With

MSFlexGrid1.Rows = 0
Text1.Text = ""
MSFlexGrid1.SetFocus

Me.cmdRefresh.SetFocus

MSFlexGrid1.CausesValidation = False
    frmAddr_Xref_Big.Show 1
    
'20180927 - we should drop our table holding the addresses we are looking at
    SQL = "truncate TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified_Single] "
          x = ExecuteSQL(SQL, rscol, rsmodal)
          
    SQL = "truncate TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified] "
          x = ExecuteSQL(SQL, rscol, rsmodal)
'20180927 - end

    'Stop
    'this is where we should close and refresh the screen
    strShowAddressesAgain = "Y"
    Call Address_Xref_Full_Match

'20190116 - make a call to Address_Xref_Full_Match_Single when we do the other call
Call Address_Xref_Full_Match_Single
'20190116 - end

'20180618 - end

'20170731
EndTime3 = Now
StartTime4 = Now
'20170731

'20180928 - commenting out
'Call Address_switching

'20181204 - this is when we split the addr1 to addr2 if too long.
'took the 1500 off a1, and moved to a2, still only have 1 field with 1500
'not even sure if we need to do the address_hit_address_xref_table again
'20181205 - swap order
Call Address_hit_Address_Xref_table
Call Address_Too_Long
'Call Address_hit_Address_Xref_table
'Call Address_hit_Address_Xref_table

Call frmMain_step_2_done

Call Address_DPV_Count

Call Blank_85_Addr_where_85_is_FA_and_Billing_is_3

Unload frmUnconfirmedAddresses
    
End Sub
Private Sub MSFlexGrid1_Click_not_used()
'making this similar to text1_dblclick
Dim x As Integer
    Dim puttin, tellin As String
    '20121203
    Dim column_clicked As String
    Dim intColumn_Clicked As Integer
    Dim SQL As String
    Dim rscol, rsmodal
    
    Dim rsFLEX As ADODB.Recordset
    
    column_clicked = frmUnconfirmedAddresses.MSFlexGrid1.Col
    intColumn_Clicked = frmUnconfirmedAddresses.MSFlexGrid1.Col
    intKeywordRowSelect = frmUnconfirmedAddresses.MSFlexGrid1.Row
    puttin = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, intColumn_Clicked))

    strfrm85Office = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 2))
    

    strfrmFAOffice = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 3))
    'strfrmRenderingName = UCase(frmUnconfirmedAddresses.DataGrid1.Columns(4).Value)
    strfrmRenderingName = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 4))
    strfrmAddr1_in = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 5))
    strfrmAddr2_in = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 6))
    strfrmCity_in = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 7))
    strfrmState_in = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 8))
    strfrmZip_in = UCase(MSFlexGrid1.TextMatrix(intKeywordRowSelect, 9))
    
    '20180712 - maybe a lose focus
    Me.Text1.DataChanged = False
    Me.cmdRefresh.SetFocus
    '20180712 - end lose focus
    '20180709 - new table
    SQL = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified_Single] "
          x = ExecuteSQL(SQL, rscol, rsmodal)
            
SQL = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified_Single]( " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "[FA_Last_Org] [varchar] (50) NULL, " & _
                "[Rendering_Name] [varchar] (75) NULL, " & _
                "[Addr1_in] [varchar] (50) NULL, " & _
                "[Addr2_in] [varchar] (50) NULL, " & _
                "[City_in] [varchar] (50) NULL, " & _
                "[State_in] [varchar] (50) NULL, " & _
                "[Zip_in] [varchar] (50) NULL, " & _
                "[ZP4_Addr1] [varchar] (50) NULL, " & _
                "[ZP4_Leftovers] [varchar] (50) NULL, " & _
                "[ZP4_City] [varchar] (50) NULL, " & _
                "[ZP4_State] [varchar] (50) NULL, " & _
                "[ZP4_Zip] [varchar] (50) NULL, " & _
                "[ZP4_Zip4] [varchar] (4) NULL, " & _
                "[ZP4_Errors] [varchar] (50) NULL, " & _
                "[ZP4_County] [varchar] (50) NULL, " & _
                "[ZP4_DPVConfirm] [varchar] (50) NULL) "
                
                '"[POS] [varchar] (50) NULL, " & _
                '"[BLI_Key] [bigint] NOT NULL, " & _
                '"[82_NPI] [varchar](20) NULL) "
            
            x = ExecuteSQL(SQL, rscol, rsmodal)
            
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single " & _
    "([85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select ltrim(rtrim('" & strfrm85Office & "')), ltrim(rtrim('" & strfrmFAOffice & "')), " & _
      "ltrim(rtrim('" & strfrmRenderingName & "')), " & _
      "ltrim(rtrim('" & strfrmAddr1_in & "')), ltrim(rtrim('" & strfrmAddr2_in & "')), ltrim(rtrim('" & strfrmCity_in & "')), ltrim(rtrim('" & strfrmState_in & "')),ltrim(rtrim('" & strfrmZip_in & "')),  '','','','','','', '', '', '' "
'x = ExecuteSQL(SQL, rscol, rsmodal)
x = ExecuteSQL2(SQL, spErr, sqlRow)

    frmAddr_Xref_Big.Show 1
    
    'Stop
    'this is where we should close and refresh the screen
    strShowAddressesAgain = "Y"
    Call Address_Xref_Full_Match

'20190116 - make a call to Address_Xref_Full_Match_Single when we do the other call
Call Address_Xref_Full_Match_Single
'20190116 - end

'20180618 - end

'20170731
EndTime3 = Now
StartTime4 = Now
'20170731

End Sub
Private Sub MSFlexGrid1_Click()


'20170720, look at scrolltrack
Me.Combo1.Visible = False
'Stop
'If lastrow = 0 And lastcol = 0 Then
lastrow = Me.MSFlexGrid1.Row
lastcol = Me.MSFlexGrid1.Col
'End If
'20180611 - hard set it to 1
'Me.MSFlexGrid1.Col = 0
'20180611

If Me.MSFlexGrid1.Row = MSFlexGrid1.Rows - 1 Then
Call Text1_LostFocus
GoTo GetMeOut
End If
'MSFlexGrid1.ScrollBars = flexScrollBarBoth
'MSFlexGrid1.ScrollTrack

'20180611 - if 0 or 1 we want to make the combo visible
If Me.MSFlexGrid1.Col = 0 Or Me.MSFlexGrid1.Col = 1 Then
    MSFlexGrid1.FixedCols = 1
    Me.Combo1.Visible = True
End If


If Me.MSFlexGrid1.Col <> 2 Then
    MSFlexGrid1.FixedCols = 1
    Me.Combo1.Visible = False

End If

    If Me.MSFlexGrid1.Col = 1 Or Me.MSFlexGrid1.Col = 0 Then
        Me.Combo1.Width = Me.MSFlexGrid1.CellWidth + 55
        Me.Combo1.Top = Me.MSFlexGrid1.CellTop + Me.MSFlexGrid1.Top
        Me.Combo1.Left = Me.MSFlexGrid1.CellLeft + Me.MSFlexGrid1.Left
    
        Me.Combo1.Visible = True
    End If
    If Me.MSFlexGrid1.Col >= 2 Then
    
        'Me.Text1.SetFocus
        Me.Text1.Text = Me.MSFlexGrid1.Text
        Me.Text1.Left = Me.MSFlexGrid1.Left + Me.MSFlexGrid1.CellLeft
        Me.Text1.Top = Me.MSFlexGrid1.Top + Me.MSFlexGrid1.CellTop
        'Me.Text1.BackColor = vbYellow
        Me.Text1.Width = Me.MSFlexGrid1.CellWidth
        Me.Text1.Height = Me.MSFlexGrid1.CellHeight
        Me.Text1.Visible = True
    End If

    '20170721 - try to edit locked frame
    If Me.MSFlexGrid1.Col = 2 Then
'20180611 - i've commented out all these steps, we want it to behave the same as >=2
'    'MSFlexGrid1.FixedCols = 1
''    Me.Combo1.Visible = True
'    Me.Combo1.Top = Me.MSFlexGrid1.Top + Me.MSFlexGrid1.CellTop
'    'Me.Combo1.Top = Me.MSFlexGrid1.Top + Me.MSFlexGrid1.CellTop
'
'    Me.Combo1.Width = Me.MSFlexGrid1.CellWidth - 1100
'
'    'Me.Combo1.Width = Me.MSFlexGrid1.CellWidth
'
'    'Me.Combo1.Height = Me.MSFlexGrid1.CellHeight
'
'    Me.Text1.Visible = False
''        'Me.Text1.SetFocus
''        Me.Text1.Text = Me.MSFlexGrid1.Text
''        Me.Text1.Left = Me.MSFlexGrid1.Left + Me.MSFlexGrid1.CellLeft
''        Me.Text1.Top = Me.MSFlexGrid1.Top + Me.MSFlexGrid1.CellTop
''        'Me.Text1.BackColor = vbYellow
''        Me.Text1.Width = Me.MSFlexGrid1.CellWidth
''        Me.Text1.Height = Me.MSFlexGrid1.CellHeight
''        Me.Text1.Visible = True
    End If
GetMeOut:
End Sub

Private Sub Combo1_Click()
    'Me.MSFlexGrid1.TextMatrix(Me.MSFlexGrid1.Row, Me.MSFlexGrid1.Col) = Me.Combo1.Text
    Me.MSFlexGrid1.TextMatrix(Me.MSFlexGrid1.Row, 1) = Me.Combo1.Text
    Me.Combo1.Visible = False
    Me.MSFlexGrid1.SetFocus
    Me.cmdClose.SetFocus
    'frmKeywords_no_GOVNPI_Match.cmdApplyChanges.SetFocus
    'Me.Combo1.Clear
End Sub
Private Sub DataGrid1_Click()
'Stop
Call Text1_LostFocus
End Sub
Private Sub Text1_Click_commentout() 'need to save where you are in the grid, as well as what is the original text of the cell
Me.Text1.SetFocus
'mRow = Me.MSFlexGrid1.Row   ' these variables are set during this click event and saved for future use (note, dim as public variables in Declarations) mCol = grid1.Col
'mColSel = Me.MSFlexGrid1.ColSel
'mText = Trim(Me.Text1.Text)
End Sub
Private Sub Text1_LostFocus()
'If strCombo1Click = "Y" Then
'    strCombo1Click = ""
'Else

'20180709 - comment this out

''If lastrow > Me.MSFlexGrid1.Rows - 2 Then
''    'do nothing
''Else
''    If lastcol <> 1 Then
    
''   Me.MSFlexGrid1.TextMatrix(lastrow, lastcol) = Me.Text1.Text
''   Else
''   Me.MSFlexGrid1.TextMatrix(lastrow, lastcol) = Me.Combo1.Text
''   End If
''End If

'End If
'20170720 - lets change to true
''Me.Text1.Visible = False
'End If
End Sub
Private Sub Text1_Change_commentout()

'20170720
If Me.MSFlexGrid1.Row = MSFlexGrid1.Rows - 1 Then

    If Me.MSFlexGrid1.Col <> 2 Then
        'Me.MSFlexGrid1.TextMatrix(Me.MSFlexGrid1.Row, Me.MSFlexGrid1.Col) = Me.Text1.Text
        Me.MSFlexGrid1.TextMatrix(lastrow, lastcol) = Me.Text1.Text
    End If
'    Me.Text1.Visible = False

End If '20170720
End Sub

