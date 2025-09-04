VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmDataErrors_2017 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   7605
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   13545
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7605
   ScaleWidth      =   13545
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   1440
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   5520
      Width           =   2295
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      ItemData        =   "frmDataErrors_2017.frx":0000
      Left            =   2400
      List            =   "frmDataErrors_2017.frx":0010
      TabIndex        =   9
      Text            =   "Action"
      Top             =   6600
      Width           =   2055
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   4575
      Left            =   600
      TabIndex        =   8
      Top             =   1680
      Width           =   12495
      _ExtentX        =   22040
      _ExtentY        =   8070
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   1455
      Left            =   240
      TabIndex        =   7
      Top             =   1440
      Visible         =   0   'False
      Width           =   11295
      _ExtentX        =   19923
      _ExtentY        =   2566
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
   Begin VB.CommandButton Command2 
      Caption         =   "Refresh"
      Height          =   615
      Left            =   9360
      TabIndex        =   4
      Top             =   6720
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Close && Commit"
      Height          =   615
      Left            =   11160
      TabIndex        =   3
      Top             =   6720
      Width           =   1695
   End
   Begin VB.Label lblFilename 
      Caption         =   "lblFilename"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   840
      TabIndex        =   6
      Top             =   840
      Width           =   4575
   End
   Begin VB.Label Label3 
      Caption         =   "File:"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   840
      Width           =   735
   End
   Begin VB.Label lblClient 
      Caption         =   "lblClient"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   960
      TabIndex        =   2
      Top             =   240
      Width           =   1575
   End
   Begin VB.Label Label2 
      Caption         =   "Client:"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Potential Data Errors"
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   23.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   615
      Left            =   5160
      TabIndex        =   0
      Top             =   240
      Width           =   5775
   End
End
Attribute VB_Name = "frmDataErrors_2017"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
    
'20170719 - lets lose the focus
'Call Text1_LostFocus

'20170410 - this is the order of our selections:
'err_type - 0,
'Operation - 1 ,
'bli_id - 2,
'zp4_addr1 - 3,
'zp4_addr2 - 4,
'zp4_city - 5,
'zp4_state - 6,
'zp4_zip - 7,
'zp4_zip4 - 8,
'[85_last_org] - 9,
'[82_first] - 10,
'[82_middle] - 11,
'[82_suffix] - 12,
'[82_prefix] - 13,
'PRV_Degree - 14,
'[85_ssn_tin] - 15,
'[82_last_org] - 16,
'zp4_addr1_fa - 17,
'zp4_city_fa - 18,
'zp4_state_fa - 19,
'zp4_zip_fa - 20,
'zp4_zip4_fa - 21,
'zp4_county_fa - 22,
'zp4_dpvconfirm_fa - 23


    Command1.SetFocus
    
    frmDataErrii = 1
    cntErrors = Me.MSFlexGrid1.Rows - 2 '(we have to say minus 2 b/c we have the gray space plus our blank line.)
'
'
'    ReDoFlag = "N"
'    flgRecreateErrors = ""
'    While frmDataErrii <= cntErrors
'
'    whaterrorrecord = (frmDataErrii * 25) - (frmDataErrii - 1)
'
'        'If optFix(frmDataErrii).Value = True Then
'        'If UCase(Me.MSFlexGrid1.Col(1).Text) = "REPAIR" Then
'        If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "REPAIR" Then
'            ReDoFlag = "Y"
'            'zp4_addr1 = '" & txtAddr1(frmDataErrii).Text & "',
'            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
'            "zp4_addr1 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 3)) & "' " & _
'            "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' "
'
'            'strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
'            "zp4_addr1 = '" & Me.MSFlexGrid1.TextArray((frmDataErrii * 25) - (frmDataErrii - 1)) & "'," & _
'            "zp4_addr2 = '" & txtAddr2(frmDataErrii).Text & "'," & _
'            "zp4_city = '" & txtCity(frmDataErrii).Text & "'," & _
'            "zp4_state = '" & txtState(frmDataErrii).Text & "'," & _
'            "zp4_zip = '" & txtZip(frmDataErrii).Text & "'," & _
'            "zp4_zip4 = '" & txtZip4(frmDataErrii).Text & "'," & _
'            "[85_last_org] = '" & txtLast(frmDataErrii).Text & "'," & _
'            "[82_last_org] = '" & txtLast2(frmDataErrii).Text & "'," & _
'            "[82_first] = '" & txtFirst(frmDataErrii).Text & "'," & _
'            "[82_middle] = '" & txtMiddle(frmDataErrii).Text & "'," & _
'            "[82_suffix] = '" & txtSuffix(frmDataErrii).Text & "'," & _
'            "[PRV_Degree] = '" & txtDegree(frmDataErrii).Text & "'," & _
'            "[85_SSN_TIN] = '" & txtTIN(frmDataErrii).Text & "' " & _
'            "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
'            "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "'"
'
'           x = ExecuteSQL2(strQuery, spErr, sqlRow)
'
'            If flgIRoute = "Y" Then
'            '    strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
'                "zp4_addr1 = '" & txtAddr1(frmDataErrii).Text & "'," & _
'                "zp4_addr2 = '" & txtAddr2(frmDataErrii).Text & "'," & _
'                "zp4_city = '" & txtCity(frmDataErrii).Text & "'," & _
'                "zp4_state = '" & txtState(frmDataErrii).Text & "'," & _
'                "zp4_zip = '" & txtZip(frmDataErrii).Text & "'," & _
'                "zp4_zip4 = '" & txtZip4(frmDataErrii).Text & "'," & _
'                "[85_last_org] = '" & txtLast(frmDataErrii).Text & "'," & _
'                "[82_last_org] = '" & txtLast2(frmDataErrii).Text & "'," & _
'                "[82_first] = '" & txtFirst(frmDataErrii).Text & "'," & _
'                "[82_middle] = '" & txtMiddle(frmDataErrii).Text & "'," & _
'                "[82_suffix] = '" & txtSuffix(frmDataErrii).Text & "'," & _
'                "[PRV_Degree] = '" & txtDegree(frmDataErrii).Text & "'," & _
'                "[85_SSN_TIN] = '" & txtTIN(frmDataErrii).Text & "' " & _
'                "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
'                "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "'"
'
'          '      x = ExecuteSQL2(strQuery, spErr, sqlRow)
'
'                '20140310 - removing eff and term from here as well.  may or may not exist.
'                '"Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
'                '"Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
'            End If
'        End If
        
        
ReDoFlag = "N"
flgRecreateErrors = ""
        
'whaterrorrecord = (frmDataErrii * 25) - (frmDataErrii - 1)

While frmDataErrii <= cntErrors
whaterrorrecord = (frmDataErrii * 25) - (frmDataErrii - 1)
'20170719 - if the user does not select an action on how to handle, then we default it to repair, so it will have to come up again.
If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "" Then
    Me.MSFlexGrid1.TextArray(whaterrorrecord) = "REPAIR"
End If
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "REPAIR" Then
    ReDoFlag = "Y"
    If STRCLIENT_CODE = "pipeline" Then
        'then we dont care since we dont do pipeline
        'strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
        "zp4_addr1_fa = '" & txtAddr1(frmDataErrii).Text & "'," & _
        "zp4_city_fa = '" & txtCity(frmDataErrii).Text & "'," & _
        "zp4_state_fa = '" & txtState(frmDataErrii).Text & "'," & _
        "zp4_zip_fa = '" & txtZip(frmDataErrii).Text & "'," & _
        "zp4_zip4_fa = '" & txtZip4(frmDataErrii).Text & "'," & _
        "[85_last_org] = '" & txtLast(frmDataErrii).Text & "'," & _
        "[82_last_org] = '" & txtLast2(frmDataErrii).Text & "'," & _
        "[82_first] = '" & txtFirst(frmDataErrii).Text & "'," & _
        "[82_middle] = '" & txtMiddle(frmDataErrii).Text & "'," & _
        "[82_suffix] = '" & txtSuffix(frmDataErrii).Text & "'," & _
        "[PRV_Degree] = '" & txtDegree(frmDataErrii).Text & "'," & _
        "[85_SSN_TIN] = '" & txtTIN(frmDataErrii).Text & "' " & _
        "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
        'x = ExecuteSQL2(strQuery, spErr, sqlRow)
        If flgIRoute = "Y" Then
        '20170412 - removing ppo/eff/term from query
        '            "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
            "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
            "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"

            strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
            "zp4_addr1_fa = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 3)) & "'," & _
            "zp4_city_fa = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 5)) & "'," & _
            "zp4_state_fa = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 6)) & "'," & _
            "zp4_zip_fa = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 7)) & "'," & _
            "zp4_zip4_fa = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 8)) & "'," & _
            "[85_last_org] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 9)) & "'," & _
            "[82_last_org] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 16)) & "'," & _
            "[82_first] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 10)) & "'," & _
            "[82_middle] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11)) & "'," & _
            "[82_suffix] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 12)) & "'," & _
            "[PRV_Degree] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 14)) & "'," & _
            "[85_SSN_TIN] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 15)) & "' " & _
            "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' " & _
            " " & _
            " " & _
            " "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    Else
    '20170412 - removing the original_ppo from the query
    '        "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "'"

        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
            "zp4_addr1 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 3)) & "'," & _
            "zp4_addr2 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 4)) & "'," & _
            "zp4_city = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 5)) & "'," & _
            "zp4_state = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 6)) & "'," & _
            "zp4_zip = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 7)) & "'," & _
            "zp4_zip4 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 8)) & "'," & _
            "[85_last_org] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 9)) & "'," & _
            "[82_last_org] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 16)) & "' ," & _
            "[82_first] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 10)) & "'," & _
            "[82_middle] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11)) & "'," & _
            "[82_suffix] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 12)) & "' ," & _
            "[PRV_Degree] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 14)) & "', " & _
            "[85_SSN_TIN] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 15)) & "' " & _
            "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' " & _
        " "

        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        
        If flgIRoute = "Y" Then
        '20170412 - removing ppo from query
        '            "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "'"

            strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
            "zp4_addr1 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 3)) & "'," & _
            "zp4_addr2 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 4)) & "'," & _
            "zp4_city = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 5)) & "'," & _
            "zp4_state = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 6)) & "'," & _
            "zp4_zip = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 7)) & "'," & _
            "zp4_zip4 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 8)) & "'," & _
            "[85_last_org] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 9)) & "'," & _
            "[82_last_org] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 16)) & "' ," & _
            "[82_first] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 10)) & "'," & _
            "[82_middle] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11)) & "'," & _
            "[82_suffix] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 12)) & "' ," & _
            "[PRV_Degree] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 14)) & "', " & _
            "[85_SSN_TIN] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 15)) & "' " & _
            "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' " & _
            " "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)

            '20140310 - removing eff and term from here as well.  may or may not exist.
            '"Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
            '"Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
        End If
    End If
    End If
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "IGNORE" Then
'20170412 - removing the ppo/eff/term from query
'        "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"

    strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=1 " & _
        "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' " & _
        " " & _
        " " & _
        " "
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        If flgIRoute = "Y" Then
        '20170412 - removing the ppo/eff/term date
'            "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
'            "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
'            "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
        
            strQuery = "UPDATE ##reprocess SET Err_Resolution=1 " & _
            "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    End If
        
    '** 20090805 - Benesys needs an update for the FA address as well.  Going to have to do something here.
    '20170410 - removing ppo/eff/term from query
    '"Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
    '"Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
    '"Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
    
    'If optSwitch(frmDataErrii).Value = True Then
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "SWITCH" Then
    ReDoFlag = "Y"
'    If Len(lblLocFlag(frmDataErrii).Caption) > 0 Then
        '20170719 - adding additional zp4 confirm criteria
        If Len(UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 17))) > 0 And ((Me.MSFlexGrid1.TextMatrix(frmDataErrii, 23) <> "N") And (Me.MSFlexGrid1.TextMatrix(frmDataErrii, 23) <> "") And (Me.MSFlexGrid1.TextMatrix(frmDataErrii, 23) <> " ")) Then
            If STRCLIENT_CODE = "pipeline" Then
            'we dont care, we are not doing pipeline
            'strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
            "zp4_addr1_fa = '" & lblLocAddr(frmDataErrii).Caption & "'," & _
            "zp4_city_fa = '" & lblLocCity(frmDataErrii).Caption & "'," & _
            "zp4_state_fa = '" & lblLocState(frmDataErrii).Caption & "'," & _
            "zp4_zip_fa = '" & lblLocZip(frmDataErrii).Caption & "'," & _
            "zp4_county_fa = '" & lblLocCounty(frmDataErrii).Caption & "'," & _
            "zp4_zip4_fa = space(0)" & _
            "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
            " " & _
            " " & _
            " "
            'x = ExecuteSQL2(strQuery, spErr, sqlRow)
            '20130118 - djs adding info for VBA
            ElseIf flgClient_Export_Format = "VBA" Then

            'query 2 - where Office dont exists, apply it to the 85 if we are using the FA addr info
            '20170410 - removing PPO/eff/term from query
            '"Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
            '"Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
            '"Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"

            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
            "zp4_addr1 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 17)) & "'," & _
            "zp4_addr2 = space(0)" & "," & _
            "zp4_city = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 18)) & "'," & _
            "zp4_state = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 19)) & "'," & _
            "zp4_zip = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 20)) & "'," & _
            "zp4_county = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 22)) & "'," & _
            "zp4_zip4 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 21)) & "' ," & _
            "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' AND " & _
            " " & _
            "(len(ltrim(rtrim(FA_Last_Org))) = 0  or FA_Last_Org = BLI_Last_Org) AND " & _
            " " & _
            " "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        
        
        
            'query 1 - where Office exists, apply it to the 85 if we are using the FA addr info
            '20170410 - removing the PPO/eff/term dates
            '"Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
            '"Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
            '"Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
        
            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
            "zp4_addr1 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 17)) & "'," & _
            "zp4_addr2 = space(0)" & "," & _
            "zp4_city = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 18)) & "'," & _
            "zp4_state = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 19)) & "'," & _
            "zp4_zip = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 20)) & "'," & _
            "zp4_county = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 22)) & "'," & _
            "zp4_zip4 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 21)) & "' ," & _
            "BLI_Last_Org = FA_Last_Org " & _
            "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' AND " & _
            " " & _
            " " & _
            "(len(ltrim(rtrim(FA_Last_Org))) > 0  and FA_Last_Org <> BLI_Last_Org) AND " & _
            " "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        
                If flgIRoute = "Y" Then
                '20170410 - removing the PPO/eff/term from the query
                '"Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
                '"Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
                '"Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
                strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
                "zp4_addr1 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 17)) & "'," & _
                "zp4_addr2 = space(0)" & "," & _
                "zp4_city = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 18)) & "'," & _
                "zp4_state = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 19)) & "'," & _
                "zp4_zip = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 20)) & "'," & _
                "zp4_county = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 22)) & "'," & _
                "zp4_zip4 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 21)) & "' " & _
                "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' " & _
                " " & _
                " " & _
                " "
                x = ExecuteSQL2(strQuery, spErr, sqlRow)

                End If
        
            'end 20130118
            Else
            '20170410 - removing the PPO/eff/term info from query
            '"Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
            '"Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
            '"Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
        
            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
            "zp4_addr1 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 17)) & "'," & _
            "zp4_addr2 = space(0)" & "," & _
            "zp4_city = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 18)) & "'," & _
            "zp4_state = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 19)) & "'," & _
            "zp4_zip = '" & (Me.MSFlexGrid1.TextMatrix(frmDataErrii, 20)) & "'," & _
            "zp4_county = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 22)) & "'," & _
            "zp4_zip4 = '" & (Me.MSFlexGrid1.TextMatrix(frmDataErrii, 21)) & "' " & _
            "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' " & _
            " " & _
            "and (ZP4_Addr1_FA) = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 17)) & "' " & _
            "and ((ZP4_DPVConfirm_FA is not null) and (ZP4_DPVConfirm_FA <> 'N') and (ZP4_DPVConfirm_FA <> '') and (ZP4_DPVConfirm_FA <> ' ')) "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        
                If flgIRoute = "Y" Then
        
                '20150707 - if client code = PSE006 then do this...
                    If UCase(STRCLIENT_CODE) = "PSE006" Then
                    strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
                    "zp4_addr1 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 17)) & "'," & _
                    "zp4_addr2 = space(0)" & "," & _
                    "zp4_city = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 18)) & "'," & _
                    "zp4_state = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 19)) & "'," & _
                    "zp4_zip = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 20)) & "'," & _
                    "zp4_county = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 22)) & "'," & _
                    "zp4_zip4 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 21)) & "' " & _
                    "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' AND " & _
                    "zp4_addr1 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 17)) & "' "
                    x = ExecuteSQL2(strQuery, spErr, sqlRow)
                    End If
                    'end 20150707
                    '20150707 - for PSE006 statement
                    If UCase(STRCLIENT_CODE) = "PSE006" Then
                    strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
                    "zp4_addr1 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 17)) & "'," & _
                    "zp4_addr2 = space(0)" & "," & _
                    "zp4_city = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 18)) & "'," & _
                    "zp4_state = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 19)) & "'," & _
                    "zp4_zip = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 20)) & "'," & _
                    "zp4_county = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 22)) & "'," & _
                    "zp4_zip4 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 21)) & "' " & _
                    "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' AND " & _
                    "zp4_addr1 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 17)) & "' "
                    x = ExecuteSQL2(strQuery, spErr, sqlRow)
                    '20150707 - end PSE006 statement
        
                    Else
                    '20170410 - removing the ppo/eff/term date from the where
                    '"Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
                    '"Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
                    '"Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"

                    strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
                    "zp4_addr1 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 17)) & "'," & _
                    "zp4_addr2 = space(0)" & "," & _
                    "zp4_city = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 18)) & "'," & _
                    "zp4_state = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 19)) & "'," & _
                    "zp4_zip = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 20)) & "'," & _
                    "zp4_county = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 22)) & "'," & _
                    "zp4_zip4 = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 21)) & "' " & _
                    "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' " & _
                    " " & _
                    " " & _
                    " "
                    x = ExecuteSQL2(strQuery, spErr, sqlRow)
        
                    End If
                End If
            End If
        'x = ExecuteSQL2(strQuery, spErr, sqlRow)
    Else
        '20170410 - taking out PPO/eff/term info from where statement:
        '"PPO_Code = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
        '"Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
        '"Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
        '20170719 - added our bottom 2 ands for criteria
        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3 " & _
        "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' " & _
        " " & _
        "and (ZP4_Addr1_FA) = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 17)) & "' " & _
        "and ((ZP4_DPVConfirm_FA is null) or (ZP4_DPVConfirm_FA = 'N') or (ZP4_DPVConfirm_FA = '') or (ZP4_DPVConfirm_FA = ' ')) "
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        MsgBox ("Record with BLI Key " & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & " cannot switch location address, because the " & _
                " location address did not verify through ZP4.  When it comes back up on the potential error list, " & _
                " you must select ignore, error, or change the address manually")
    End If
    End If
        
        
        
    '20150630 - need to make a special case for TINs
    'If optErr(frmDataErrii).Value = True And (UCase(lblErr(frmDataErrii).Caption) Like "*TIN*") Then
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "ERROR" And (UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) Like "*TIN*") Then
        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=4 " & _
        "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' AND " & _
        " " & _
        "[85_SSN_TIN] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 12)) & "' " & _
        " "
        '20150102 - removed "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND "
        '20150102 - removed "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "' "
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        If flgIRoute = "Y" Then
            strQuery = "UPDATE ##reprocess SET Err_Resolution=4 " & _
            "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "' AND " & _
            "  " & _
            "[85_SSN_TIN] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 12)) & "' " & _
            " "
            '20150102 - removed "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND "
            '20150102 - removed "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "' "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    End If
    '20150630 - end special case for TINs
        
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "ERROR" And Not (UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) Like "*TIN*") Then
    'If optErr(frmDataErrii).Value = True And Not (UCase(lblErr(frmDataErrii).Caption) Like "*TIN*") Then
    '20170719 - i dont think we need this, as the query is no good and why are we comparing it to "repair"
    'removed the "AND Me.MSFlexGrid1.TextArray(whaterrorrecord) = 'REPAIR'" from the where
        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=4 " & _
        "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "'  " & _
        " " & _
        " " & _
        " "
        '20150102 - removed "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND "
        '20150102 - removed "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "' "
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        If flgIRoute = "Y" Then
        'we also had original_ppo as part of the where, but took it out:  Original_PPO = '" & lblPPO(frmDataErrii).Caption & "'
            strQuery = "UPDATE ##reprocess SET Err_Resolution=4 " & _
            "WHERE BLI_ID = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 2)) & "'   " & _
            " " & _
            "  " & _
            " "
            '20150102 - removed "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND "
            '20150102 - removed "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "' "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    End If
    
        
    frmDataErrii = frmDataErrii + 1
Wend

strQuery = "UPDATE s SET s.Err_resolution=i.Err_resolution " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID " & _
            "and i.[85_ssn_tin] = s.[85_ssn_tin] " & _
            "where s.Err_type not like 'FA%' and s.Err_Type like '%TIN%'"
            '20170718 - removed "AND i.Original_PPO=s.Original_PPO" after i.BLI_ID=s.BLI_ID
x = ExecuteSQL2(strQuery, spErr, sqlRow)

strQuery = "UPDATE i SET i.Err_type=s.Err_type " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID AND i.[85_ssn_tin] = s.[85_ssn_tin] " & _
            "where upper(s.err_type) like '%TIN%'"
            '20170718 - removed "i.Original_PPO=s.Original_PPO" after the bli_id
x = ExecuteSQL2(strQuery, spErr, sqlRow)

strQuery = "UPDATE i SET i.Err_type=s.Err_type " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID  " & _
            "where upper(s.err_type) not like '%TIN%'"
            '20170718 - removed "i.Original_PPO=s.Original_PPO"
x = ExecuteSQL2(strQuery, spErr, sqlRow)

If ReDoFlag = "Y" Then
    strQuery = "TRUNCATE TABLE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
End If
Loaded = 0


    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers drop column Operation "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    If spErr Like "*does not exist*" Then spErr = ""
    
    Unload frmDataErrors_2017
End Sub

Private Sub Command2_Click()
'we hit the refresh button.

Dim strQuery As String

'20170719 - lets lose the focus
'Call Text1_LostFocus

'drop our field if they exist:
    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers drop column Operation "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    If spErr Like "*does not exist*" Then spErr = ""
    
    
ReDoFlag = "Y"
flgRecreateErrors = "Y"
If ReDoFlag = "Y" Then
    strQuery = "TRUNCATE TABLE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
'20130208 - Do we need to call to repopulate secondary since we are dumping it?
End If
Loaded = 0
Unload frmDataErrors_2017
End Sub
'Private Sub Datagrid1_Scroll()
'ScrollViewer.ScrollChanged
'MSFlexGrid1.ScrollTrack

'End Sub
Private Sub DataGrid1_Click()
'Stop
'stopstopstop
Call Text1_LostFocus
End Sub



Private Sub Form_Load()

Dim theRows As Integer
Dim rsErrorData As New ADODB.Recordset
Dim strQuery  As String

Dim x, nRows
Dim SQL As String
Dim rsTV As ADODB.Recordset
Dim rsFLEX As ADODB.Recordset

'20170720
'Public lastrow As Integer
'Public lastcol As Integer

lastrow = "0"
lastcol = "0"
'20170720 - end

    Dim c As Integer
    Dim r As Integer
    
    Me.Combo1.Visible = False
    Me.Text1.Visible = False
    
    With Me.MSFlexGrid1
        'For c = 0 To 28
        '    .ColWidth(c) = 2000
        'Next c
        'For r = 0 To 28
        '    .RowHeight(r) = Me.Combo1.Height
        'Next r
    End With


frmDataErrii = 1
    lblClient.Caption = STRCLIENT_CODE
    lblFilename.Caption = inputFile
    
'drop our field if they exist:
    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers drop column Operation "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    If spErr Like "*does not exist*" Then spErr = ""
    
'    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers drop column Error "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
'    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers drop column Repair "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
'    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers drop column Switch "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)

'    spErr = ""
'end drop
    
    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers add Operation varchar(1) "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
'    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers add Error varchar(1) "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
'    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers add Repair varchar(1) "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
'    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers add Switch varchar(1) "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)

    

'20170405 - this will be our select to populate our datagrid
        SQL = "SELECT Operation, Err_Resolution, bli_id, original_ppo, effective_date, termination_date," & _
        "err_type, zp4_addr1, zp4_addr2, zp4_city, zp4_state, zp4_zip, zp4_zip4," & _
        "[85_last_org],[82_first],[82_middle],[82_suffix],[82_prefix],PRV_Degree,[85_ssn_tin],[82_last_org]," & _
        "zp4_addr1_fa, zp4_city_fa, zp4_state_fa, zp4_zip_fa, zp4_zip4_fa, zp4_county_fa, zp4_dpvconfirm_fa " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Secondary_edi_providers WHERE err_resolution = 2 and Err_Type not like 'Fa%' order by err_type"

        Set rsTV = New ADODB.Recordset
        rsTV.Open SQL, shConn, adOpenStatic, adLockOptimistic
        'txtRecords.Text = rsTV.RecordCount
        Set DataGrid1.DataSource = rsTV
        DataGrid1.AllowUpdate = True
        DataGrid1.AllowAddNew = False
        DataGrid1.AllowDelete = False


Dim i As Integer
Dim J As Integer

        SQL = "SELECT err_type, Operation, bli_id, " & _
        "zp4_addr1, zp4_addr2, zp4_city, zp4_state, zp4_zip, zp4_zip4," & _
        "[85_last_org],[82_first],[82_middle],[82_suffix],[82_prefix],PRV_Degree,[85_ssn_tin],[82_last_org]," & _
        "zp4_addr1_fa, zp4_city_fa, zp4_state_fa, zp4_zip_fa, zp4_zip4_fa, zp4_county_fa, zp4_dpvconfirm_fa " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Secondary_edi_providers WHERE err_resolution = 2 and Err_Type not like 'Fa%' order by err_type"

        Set rsFLEX = New ADODB.Recordset
        rsFLEX.Open SQL, shConn, adOpenStatic, adLockOptimistic
        
    'MSFlexGrid1.FixedRows = 1
    'MSFlexGrid1.FixedCols = 7
    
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
PopulateFlexGrid = True

'MSFlexGrid1.FixedCols = 1
MSFlexGrid1.FixedCols = 2


        DataGrid1.AllowUpdate = True
        DataGrid1.AllowAddNew = False
        DataGrid1.AllowDelete = False
        
'ResizeGrid MSFlexGrid1, Form1
ResizeGrid MSFlexGrid1, frmDataErrors_2017


'        Set MSFlexGrid1.DataSource = rsTV
'        MSFlexGrid1.AllowUpdate = True
'        MSFlexGrid1.AllowAddNew = False
'        MSFlexGrid1.AllowDelete = False
End Sub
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
                        .ColWidth(0) = 1750
                    End If
                Next
            Next
        End With
    End Sub
Private Sub MSFlexGrid1_Click()


'20170720, look at scrolltrack
Me.Combo1.Visible = False
'Stop
'If lastrow = 0 And lastcol = 0 Then
lastrow = Me.MSFlexGrid1.Row
lastcol = Me.MSFlexGrid1.Col
'End If

If Me.MSFlexGrid1.Row = MSFlexGrid1.Rows - 1 Then
Call Text1_LostFocus
GoTo GetMeOut
End If
'MSFlexGrid1.ScrollBars = flexScrollBarBoth
'MSFlexGrid1.ScrollTrack

If Me.MSFlexGrid1.Col <> 2 Then
    MSFlexGrid1.FixedCols = 2
    Me.Combo1.Visible = False

End If

    If Me.MSFlexGrid1.Col = 1 Then
        Me.Combo1.Width = Me.MSFlexGrid1.CellWidth + 15
        Me.Combo1.Top = Me.MSFlexGrid1.CellTop + Me.MSFlexGrid1.Top
        Me.Combo1.Left = Me.MSFlexGrid1.CellLeft + Me.MSFlexGrid1.Left
    
        Me.Combo1.Visible = True
    End If
    If Me.MSFlexGrid1.Col > 2 Then
    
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
    'MSFlexGrid1.FixedCols = 1
    Me.Combo1.Visible = True
    Me.Combo1.Top = Me.MSFlexGrid1.Top + Me.MSFlexGrid1.CellTop
    'Me.Combo1.Top = Me.MSFlexGrid1.Top + Me.MSFlexGrid1.CellTop
    
    Me.Combo1.Width = Me.MSFlexGrid1.CellWidth - 1100
    
    'Me.Combo1.Width = Me.MSFlexGrid1.CellWidth
    
    'Me.Combo1.Height = Me.MSFlexGrid1.CellHeight
    
    Me.Text1.Visible = False
'        'Me.Text1.SetFocus
'        Me.Text1.Text = Me.MSFlexGrid1.Text
'        Me.Text1.Left = Me.MSFlexGrid1.Left + Me.MSFlexGrid1.CellLeft
'        Me.Text1.Top = Me.MSFlexGrid1.Top + Me.MSFlexGrid1.CellTop
'        'Me.Text1.BackColor = vbYellow
'        Me.Text1.Width = Me.MSFlexGrid1.CellWidth
'        Me.Text1.Height = Me.MSFlexGrid1.CellHeight
'        Me.Text1.Visible = True
    End If
GetMeOut:
End Sub

 
'if you want to make the grid appear 'normal' again, set "Text1.Visible = False" on some other control on your form.

Private Sub Text1_Click() 'need to save where you are in the grid, as well as what is the original text of the cell
mRow = Me.MSFlexGrid1.Row   ' these variables are set during this click event and saved for future use (note, dim as public variables in Declarations) mCol = grid1.Col
mColSel = Me.MSFlexGrid1.ColSel
mText = Trim(Me.Text1.Text)
End Sub

Private Sub Text1_LostFocus()
'If mColSel = 2 Then   '''because I have AGE as a number in the third col (col2) --make sure  only numbers allowed:
'  If IsNumeric(Trim(Me.Text1.Text)) Then
'       Me.MSFlexGrid1.TextMatrix(mRow, mCol) = Me.Text1.Text
'   Else
'      MsgBox "Please enter an AGE using NUMBERS."
'      Text1.Text = mText  ''reset back to what was originally in text
'   End If
'Else

'   Me.MSFlexGrid1.TextMatrix(mrow, mCol) = Me.Text1.Text
'   Me.MSFlexGrid1.TextMatrix(Me.MSFlexGrid1.Row, Me.MSFlexGrid1.Col) = Me.Text1.Text

If lastrow > Me.MSFlexGrid1.Rows - 2 Then
    'do nothing
Else
   Me.MSFlexGrid1.TextMatrix(lastrow, lastcol) = Me.Text1.Text
End If

'End If
'20170720 - lets change to true
Me.Text1.Visible = False
End Sub


Private Sub Combo1_Click()
    'Me.MSFlexGrid1.TextMatrix(Me.MSFlexGrid1.Row, Me.MSFlexGrid1.Col) = Me.Combo1.Text
    Me.MSFlexGrid1.TextMatrix(Me.MSFlexGrid1.Row, 1) = Me.Combo1.Text
    Me.Combo1.Visible = False
    'Me.Combo1.Clear
End Sub

Private Sub Text1_Change()

'20170720
If Me.MSFlexGrid1.Row = MSFlexGrid1.Rows - 1 Then

    If Me.MSFlexGrid1.Col <> 2 Then
        'Me.MSFlexGrid1.TextMatrix(Me.MSFlexGrid1.Row, Me.MSFlexGrid1.Col) = Me.Text1.Text
        Me.MSFlexGrid1.TextMatrix(lastrow, lastcol) = Me.Text1.Text
    End If
'    Me.Text1.Visible = False

End If '20170720
End Sub
'Private Sub Text1_Click()
'    Me.MSFlexGrid1.TextMatrix(Me.MSFlexGrid1.Row, Me.MSFlexGrid1.Col) = Me.Text1.Text
'    Me.Text1.Visible = False
'End Sub
