VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmKeywords_no_GOVNPI_Match 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Unmatched Names and Offices"
   ClientHeight    =   8040
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   17355
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   MousePointer    =   1  'Arrow
   ScaleHeight     =   8040
   ScaleWidth      =   17355
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Instructions"
      Height          =   1935
      Left            =   4920
      TabIndex        =   11
      Top             =   5880
      Width           =   4695
      Begin VB.Label Label2 
         Caption         =   $"frmKeywords_no_GOVNPI_Match.frx":0000
         Height          =   1575
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   4335
      End
   End
   Begin VB.CommandButton cmdApplyChanges 
      Caption         =   "Apply Changes"
      Height          =   1215
      Left            =   14400
      TabIndex        =   5
      ToolTipText     =   "Click here to apply and clear the recs you've assigned."
      Top             =   6600
      Width           =   2415
   End
   Begin VB.PictureBox Picture1 
      Height          =   1215
      Left            =   0
      Picture         =   "frmKeywords_no_GOVNPI_Match.frx":01C9
      ScaleHeight     =   1155
      ScaleWidth      =   4635
      TabIndex        =   10
      Top             =   6840
      Width           =   4695
   End
   Begin VB.CommandButton cmdAlwaysAllow 
      Caption         =   $"frmKeywords_no_GOVNPI_Match.frx":5C08
      Height          =   1215
      Left            =   9840
      TabIndex        =   9
      ToolTipText     =   "Click here to default all recs not marked with GOV to be always allowed"
      Top             =   6600
      Width           =   3975
   End
   Begin VB.CommandButton btnLazy 
      Caption         =   $"frmKeywords_no_GOVNPI_Match.frx":5CC5
      Height          =   1095
      Left            =   1080
      TabIndex        =   7
      Top             =   5760
      Visible         =   0   'False
      Width           =   3375
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   1095
      Left            =   13440
      TabIndex        =   6
      Top             =   6720
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   4200
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   5520
      Width           =   855
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      ItemData        =   "frmKeywords_no_GOVNPI_Match.frx":5D71
      Left            =   960
      List            =   "frmKeywords_no_GOVNPI_Match.frx":5D78
      TabIndex        =   3
      Text            =   "Combo1"
      Top             =   5520
      Width           =   2055
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   3615
      Left            =   840
      TabIndex        =   2
      Top             =   1920
      Width           =   16215
      _ExtentX        =   28601
      _ExtentY        =   6376
      _Version        =   393216
      Cols            =   10
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   855
      Left            =   480
      TabIndex        =   1
      Top             =   1680
      Visible         =   0   'False
      Width           =   16335
      _ExtentX        =   28813
      _ExtentY        =   1508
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
   Begin VB.Label lblRecordSummary 
      Caption         =   "Label2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   9840
      TabIndex        =   8
      Top             =   5760
      Width           =   5295
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "A listing of Rendering Physicians that the name did not match the GOV NPI with the associated 82 NPI"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   22.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   1920
      TabIndex        =   0
      Top             =   240
      Width           =   12975
   End
End
Attribute VB_Name = "frmKeywords_no_GOVNPI_Match"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnLazy_Click()

    flgProcessAgain = "N"
    strShowOfficeOrNames = ""
    strWeAreLazy = "OFFICE"
    If strShowOfficeOrNames = "OFFICENOGOV" Then
        strWeAreLazy = "OFFICENOGOV"
    End If
    
    '20181119 - we dont want to roll back and show screens we've seen before:
    If Label1.Caption = "A listing of Offices that had no GOV NPI Office with the associated 85 NPI" Then
        strWeAreLazy = "OFFICENOGOV"
    End If
    
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match"
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    Unload frmKeywords_no_GOVNPI_Match

End Sub

Private Sub cmdAlwaysAllow_Click()
'Stop
'20181129 - We want it to work like the apply button, but we will be setting the non-selected items to always allow

cmdApplyChanges.SetFocus
    frmDataErrii = 1
    cntErrors = Me.MSFlexGrid1.Rows - 1 '(we have to say minus 2 b/c we have the gray space plus our blank line.)

whaterrorrecord = 1
While frmDataErrii <= cntErrors
frmDataErrii = frmDataErrii + 1

If strShowOfficeOrNames = "OFFICE" Then
'    whaterrorrecord = whaterrorrecord + 14
    whaterrorrecord = whaterrorrecord + 4
Else
    If strShowOfficeOrNames = "OFFICENOGOV" Then
        whaterrorrecord = whaterrorrecord + 9
    Else
        whaterrorrecord = whaterrorrecord + 12
    End If
End If

If LTrim(RTrim(UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)))) = "" Then
    Me.MSFlexGrid1.TextArray(whaterrorrecord) = "ALWALLOW"
    'Me.MSFlexGrid1.TextArray(whaterrorrecord) = ""
End If

    If LTrim(RTrim(UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)))) = "GOV" Then
    'we will update inbound with the GOVNPI value
    '20180625 - we also need to add this to the Full Name Xref as being the xref so we dont get asked again
    'Stop
    '20181023 - we are not parsing anything out from anything if we havea an office
    If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
    'nothing
    Else
    If UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11)) Like "*,*" Then
        Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11) = Left(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), (InStr(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), ",")) - 1)
    End If
    End If
    
If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
'we need to insert into our office_xref table
'20181017
'Stop

'20181023 - if the govnpi office is > 50, we are only getting 50, and the office's wont match, so we need to add it in
'with an always allow with that left 50 value.
    SQL = "INSERT INTO Office_Xref ( " & _
        "Office_In, " & _
        "Office_Out, " & _
        "Always_Allow , Add_Date, Approved_By, Approved_Date, User_Add, NPI) " & _
        "SELECT '" & Left(UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)), 50) & "' , " & _
        " '" & Left(UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)), 50) & "' , " & _
        " 'Y', getdate(), '', '', '" & SH_username & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
    x = ExecuteSQL2(SQL, spErr, sqlRow)

'20181211
If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If
'20181211 - end


'20181023 - end if

    SQL = "INSERT INTO Office_Xref ( " & _
        "Office_In, " & _
        "Office_Out, " & _
        "Always_Allow , Add_Date, Approved_By, Approved_Date, User_Add, NPI) " & _
        "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' , " & _
        " '" & Left(UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)), 50) & "' , " & _
        " '', getdate(), '', '', '" & SH_username & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "

    'SQL = "INSERT INTO Office_Xref ( " & _
          "Inbound_Last_Name, Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
          "Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
          "Always_Allow, " & _
          "AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
          "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 4)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', " & _
          " '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 7)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 8)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 9)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 10)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 11)) & "', " & _
          " '', " & _
          "getdate(), '" & SH_username & "', '', '','', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
Else
    SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
          "Inbound_Last_Name, Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
          "Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
          "Always_Allow, " & _
          "AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
          "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 4)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', " & _
          " '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 7)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 8)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 9)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 10)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 11)) & "', " & _
          " '', " & _
          "getdate(), '" & SH_username & "', '', '','', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
End If
'SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
"AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
"SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "', " & _
"UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(0).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(1).Value & "'), UPPER(isnull('" & frmTwoWordFirstNew.DataGrid2.Columns(2).Value & "',space(0))), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(3).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(4).Value & "'), " & _
"getdate(), '" & SH_username & "', '', '','', '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "' "

    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    '20181211
If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If
'20181211 - end

    'Stop
    'end adding to full name xref
    
    '20180923 - we should check for comma in the degree, if so, then get up to the first
                            'this finds the (:) and gets the left (minus -1) positions of the colon.
                        'this is pekin only
                        '20181023 - we are not parsing anything out if office
                        If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
                        'nothing
                        Else
                        If UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11)) Like "*,*" Then
                        Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11) = Left(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), (InStr(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), ",")) - 1)
                        End If
                        End If
                        
    'if UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11))
    '20180923 - end
    If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
    'Stop
    '20181021 - instead of doing this operation, and then rebuilding our set,
    'perhaps we should just do it on the records in question in our no match table
    'then do it all at once at after Office manipulation has been completed.
                strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & _
            "[85_Last_Org] = '" & Left(UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)), 50) & "' " & _
            " " & _
            " " & _
            " " & _
            " " & _
            " " & _
            " " & _
            " " & _
            "where [85_Last_Org] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' and " & _
            "  " & _
            "[NPI] =  '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' " & _
            " " & _
            " " & _
            " " & _
            " " & _
            " "
    'we need to update inbound with the rec from the gov_prvoffice
    Else
                strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & _
            "[82_Last_Org] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 7)) & "'," & _
            "[82_first] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 8)) & "'," & _
            "[82_middle] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 9)) & "'," & _
            "[82_suffix] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 10)) & "'," & _
            "[PRV_Degree] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 11)) & "' " & _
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
    End If
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
            'Stop
    End If
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "837" Then
    'we want to leave it alone.
    End If
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "ALWALLOW" Then
    '20180628 - we need to just update the "Y" if the last name, first name, and NPI match.
    'Stop
    
    '20181017 - we need to set the office_xref table
    If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
    'Stop
            mainQry = "UPDATE Office_Xref SET Always_Allow = 'Y' " & _
                  "where Office_In = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' and " & _
                  " " & _
                  "[NPI] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
    'Stop
    Else
        mainQry = "UPDATE Table_Full_Name_Xref SET Always_Allow = 'Y' " & _
                  "where Inbound_Last_Name = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' and " & _
                  "Inbound_First_Name = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "' and " & _
                  "[82_NPI] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
    End If
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
'Stop

        'SQL = "update Table_Full_Name_Xref set Always_Allow = 'Y' " & _
            "where bli_id in " & _
            "(select min(bli_id) from " & STRCLIENT_CODE & ".dbo.edi_providers " & _
            "group by [85_ssn_tin] " & _
            "having sum(cast(isnull(tin_flag,0) as int))=0) "
        'x = ExecuteSQL2(SQL, spErr, sqlRow)
    '20180628 - end
    '20180625 we want to add this to full name x-ref perhaps with an Always Allow flag
    'or we could just add it in as it is
    'Stop
    
    '20181017 - we need to add it to office_xref
    If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
    'Stop
        '20181218 - lets put in a check for blanks...
        If UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) <> "" Then
        '20181218 - end first line of if
        SQL = "INSERT INTO Office_Xref ( " & _
        "Office_In, " & _
        "Office_Out, " & _
        "Always_Allow , Add_Date, Approved_By, Approved_Date, User_Add, NPI) " & _
        "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' , " & _
        " '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' , " & _
        " 'Y', getdate(), '', '', '" & SH_username & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    'Stop
        Else
        'do nothing
        End If
        '20181218 - end if
    Else
    'we need to add it to table_full_name_xref
    '20181218 - we dont want to add blanks, start of if statement
    If UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) <> "" Then
    'end of start of if statement.
    SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
          "Inbound_Last_Name, Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
          "Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
          "Always_Allow, " & _
          "AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
          "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 4)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', " & _
          " '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 4)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', " & _
          " 'Y', " & _
          "getdate(), '" & SH_username & "', '', '','', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    End If
    '20181218 - end if statement of checking for blanks.
    End If
'SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
"AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
"SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "', " & _
"UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(0).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(1).Value & "'), UPPER(isnull('" & frmTwoWordFirstNew.DataGrid2.Columns(2).Value & "',space(0))), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(3).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(4).Value & "'), " & _
"getdate(), '" & SH_username & "', '', '','', '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "' "
    
    '20181218 - putting the execute with teh individual query here
    'x = ExecuteSQL2(SQL, spErr, sqlRow)

'20181211
If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If
'20181211 - end

    'Stop
    '20181010 - again, we are using the GOVNPI name data on an always allow, not good.  Comment out.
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
    'Stop
    '20180625 - end AlwAllow flag.
    End If
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "" Then 'this
    'we will worry about the manual adjustment later.
    'we will apply our first fields to inbound_edi_providers
    End If
    '20181022
    'If Me.MSFlexGrid1.Rows = 2 Then
    'Me.MSFlexGrid1.Rows = 1
    'Else
    'Me.MSFlexGrid1.RemoveItem Me.MSFlexGrid1.Row
    'Me.MSFlexGrid1.Refresh
  '"Removes Selected Row, Change this if using a Variable..
    'End If
    '20181022 - end
Wend
'Stop
'20180628 - If we could refresh the screen, that would be great.
'lets delete from our no match table, where we've made a full name xref
If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
'Stop
'can we just exit?
'GoTo getUsOutOfSub
'SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Office_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[NPI] " & _
      "and (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_Last_Org] = b.Office_Out " & _
      " ) " & _
      "or (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_Last_Org] = b.Office_In " & _
      "and b.always_allow = 'Y' ) " & _
      "  "
 SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Office_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[NPI] " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_Last_Org] = b.Office_Out "
      x = ExecuteSQL2(SQL, spErr, sqlRow)
 
 SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Office_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[NPI] " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_Last_Org] = b.Office_In "
      x = ExecuteSQL2(SQL, spErr, sqlRow)
      
      
      
      
      '20181024 - TOOK OUT THE B.ALWAYS_ALLOW = 'Y'
Else
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Table_Full_Name_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[82_NPI] " & _
      "and (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.Outbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.outbound_First_Name) " & _
      "or (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.inbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.inbound_First_Name) " & _
      "where b.always_allow = 'Y' "
      x = ExecuteSQL2(SQL, spErr, sqlRow)
      
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
"from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
"surehit.dbo.Table_Full_Name_Xref b " & _
"on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[82_NPI] " & _
"and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.Outbound_Last_Name " & _
"and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.outbound_First_Name "
 x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
"from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
"surehit.dbo.Table_Full_Name_Xref b " & _
"on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[82_NPI] " & _
"and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.inbound_Last_Name " & _
"and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.inbound_First_Name "
 x = ExecuteSQL2(SQL, spErr, sqlRow)
      'Stop
End If
'x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'now lets refresh our dataset
If strShowOfficeOrNames = "OFFICE" Then
'Stop
'20181219 - added : order by [85_last_org]
    SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org], GOV_PRVOFFice  FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [85_last_org] " & strSort

    'SQL = "SELECT [82_NPI], '        ' as Action,[85_Last_Org],[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & strSort

Else

    If strShowOfficeOrNames = "OFFICENOGOV" Then
    '20181219 - added :  order by [85_last_org]
        SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org], GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [85_last_org] " & strSort
    Else
    '20181219 - added : order by [PRV_Last_Name]
        SQL = "SELECT [82_NPI], '        ' as Action,[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [PRV_Last_Name] " & strSort
    End If
End If
        Set rsTV = New ADODB.Recordset
        rsTV.Open SQL, shConn, adOpenStatic, adLockOptimistic
        Set DataGrid1.DataSource = rsTV
        DataGrid1.AllowUpdate = True
        DataGrid1.AllowAddNew = False
        DataGrid1.AllowDelete = False

Dim i As Integer
Dim J As Integer

If strShowOfficeOrNames = "OFFICE" Then
'    SQL = "SELECT [82_NPI], '        ' as Action, [85_Last_Org], [PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
          "where ltrim(rtrim([82_NPI])) <> '' " & strSort
    '20181219 - added : order by [85_Last_Org]
    SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org], GOV_PRVOFFice  " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [85_Last_Org] " & strSort

Else
    If strShowOfficeOrNames = "OFFICENOGOV" Then
    '20181219 - added : order by [85_Last_Org]
    SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org], GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [85_Last_Org] " & strSort
    Else
    '20181219 - added : order by [PRV_Last_Name]
    SQL = "SELECT [82_NPI], '        ' as Action, [PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
          "where ltrim(rtrim([82_NPI])) <> '' and len(ltrim(rtrim([PRV_Last_Name]))) > 0 order by [PRV_Last_Name] " & strSort
    End If
End If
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
    '20181105 - i dont know why we are adding rows, i think we should bump to getusoutofsub
MSFlexGrid1.Rows = MSFlexGrid1.Rows + 1
PopulateFlexGrid = True

'MSFlexGrid1.FixedCols = 1
MSFlexGrid1.FixedCols = 1


        DataGrid1.AllowUpdate = True
        DataGrid1.AllowAddNew = False
        DataGrid1.AllowDelete = False
        
ResizeGrid MSFlexGrid1, frmKeywords_no_GOVNPI_Match

'Stop

'20180628 - end
getUsOutOfSub:
'20180705
    flgProcessAgain = "Y"
    'Stop '- lets get count
    'mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
    '    x = ExecuteSQL(mainQry, rscol, rsmodal)
    '    If Trim(rscol(0, 0)) > 0 Then
    '    'dont unload
    '    Else
    
If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
    '20181023 - we do the big update here against the office xref table
    'this does all of inbound vs the office_xref table
    Call Office_hit_Office_Xref_table
    '20181023 - end
Else
    '20181024
    Call check_for_full_name_xrefs
    'Stop
End If

'20181024
'20181024 - why does it matter if it has a name?
SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
x = ExecuteSQL(SQL, rscol, rsmodal)
lblRecordSummary.Caption = Trim(rscol(0, 0)) & " records"

If Trim(rscol(0, 0)) = 0 Then
    Unload frmKeywords_no_GOVNPI_Match
End If
'20181024 - END
'        Unload frmKeywords_no_GOVNPI_Match
    '    End If
'End Sub

    
End Sub

Private Sub cmdApplyChanges_Click()

cmdApplyChanges.SetFocus
    frmDataErrii = 1
    cntErrors = Me.MSFlexGrid1.Rows - 1 '(we have to say minus 2 b/c we have the gray space plus our blank line.)

whaterrorrecord = 1
While frmDataErrii <= cntErrors
frmDataErrii = frmDataErrii + 1

If strShowOfficeOrNames = "OFFICE" Then
'    whaterrorrecord = whaterrorrecord + 14
    whaterrorrecord = whaterrorrecord + 4
Else
    If strShowOfficeOrNames = "OFFICENOGOV" Then
        whaterrorrecord = whaterrorrecord + 9
    Else
        whaterrorrecord = whaterrorrecord + 12
    End If
End If
                '(frmDataErrii * 10) - (frmDataErrii * 2 - 1)

'whaterrorrecord = frmDataErrii
'we need 13,25,37
If LTrim(RTrim(UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)))) = "" Then
    Me.MSFlexGrid1.TextArray(whaterrorrecord) = ""
End If


    If LTrim(RTrim(UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)))) = "GOV" Then
    'we will update inbound with the GOVNPI value
    '20180625 - we also need to add this to the Full Name Xref as being the xref so we dont get asked again
    'Stop
    '20181023 - we are not parsing anything out from anything if we havea an office
    If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
    'nothing
    Else
    If UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11)) Like "*,*" Then
        Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11) = Left(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), (InStr(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), ",")) - 1)
    End If
    End If
    
If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
'we need to insert into our office_xref table
'20181017
'Stop

'20181023 - if the govnpi office is > 50, we are only getting 50, and the office's wont match, so we need to add it in
'with an always allow with that left 50 value.
    SQL = "INSERT INTO Office_Xref ( " & _
        "Office_In, " & _
        "Office_Out, " & _
        "Always_Allow , Add_Date, Approved_By, Approved_Date, User_Add, NPI) " & _
        "SELECT '" & Left(UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)), 50) & "' , " & _
        " '" & Left(UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)), 50) & "' , " & _
        " 'Y', getdate(), '', '', '" & SH_username & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
    x = ExecuteSQL2(SQL, spErr, sqlRow)

'20181211
If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If
'20181211 - end

'20181023 - end if

    SQL = "INSERT INTO Office_Xref ( " & _
        "Office_In, " & _
        "Office_Out, " & _
        "Always_Allow , Add_Date, Approved_By, Approved_Date, User_Add, NPI) " & _
        "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' , " & _
        " '" & Left(UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)), 50) & "' , " & _
        " '', getdate(), '', '', '" & SH_username & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "

    'SQL = "INSERT INTO Office_Xref ( " & _
          "Inbound_Last_Name, Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
          "Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
          "Always_Allow, " & _
          "AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
          "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 4)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', " & _
          " '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 7)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 8)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 9)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 10)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 11)) & "', " & _
          " '', " & _
          "getdate(), '" & SH_username & "', '', '','', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
Else
    SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
          "Inbound_Last_Name, Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
          "Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
          "Always_Allow, " & _
          "AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
          "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 4)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', " & _
          " '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 7)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 8)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 9)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 10)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 11)) & "', " & _
          " '', " & _
          "getdate(), '" & SH_username & "', '', '','', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
End If
'SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
"AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
"SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "', " & _
"UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(0).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(1).Value & "'), UPPER(isnull('" & frmTwoWordFirstNew.DataGrid2.Columns(2).Value & "',space(0))), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(3).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(4).Value & "'), " & _
"getdate(), '" & SH_username & "', '', '','', '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "' "

    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    '20181211
If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If
'20181211 - end

    'Stop
    'end adding to full name xref
    
    '20180923 - we should check for comma in the degree, if so, then get up to the first
                            'this finds the (:) and gets the left (minus -1) positions of the colon.
                        'this is pekin only
                        '20181023 - we are not parsing anything out if office
                        If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
                        'nothing
                        Else
                        If UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11)) Like "*,*" Then
                        Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11) = Left(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), (InStr(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), ",")) - 1)
                        End If
                        End If
                        
    'if UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11))
    '20180923 - end
    If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
    'Stop
    '20181021 - instead of doing this operation, and then rebuilding our set,
    'perhaps we should just do it on the records in question in our no match table
    'then do it all at once at after Office manipulation has been completed.
                strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & _
            "[85_Last_Org] = '" & Left(UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)), 50) & "' " & _
            " " & _
            " " & _
            " " & _
            " " & _
            " " & _
            " " & _
            " " & _
            "where [85_Last_Org] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' and " & _
            "  " & _
            "[NPI] =  '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' " & _
            " " & _
            " " & _
            " " & _
            " " & _
            " "
    'we need to update inbound with the rec from the gov_prvoffice
    Else
                strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & _
            "[82_Last_Org] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 7)) & "'," & _
            "[82_first] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 8)) & "'," & _
            "[82_middle] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 9)) & "'," & _
            "[82_suffix] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 10)) & "'," & _
            "[PRV_Degree] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 11)) & "' " & _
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
    End If
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
            'Stop
    End If
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "837" Then
    'we want to leave it alone.
    End If
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "ALWALLOW" Then
    '20180628 - we need to just update the "Y" if the last name, first name, and NPI match.
    'Stop
    
    '20181017 - we need to set the office_xref table
    If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
    'Stop
            mainQry = "UPDATE Office_Xref SET Always_Allow = 'Y' " & _
                  "where Office_In = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' and " & _
                  " " & _
                  "[NPI] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
    'Stop
    Else
        mainQry = "UPDATE Table_Full_Name_Xref SET Always_Allow = 'Y' " & _
                  "where Inbound_Last_Name = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' and " & _
                  "Inbound_First_Name = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "' and " & _
                  "[82_NPI] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
    End If
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
'Stop

        'SQL = "update Table_Full_Name_Xref set Always_Allow = 'Y' " & _
            "where bli_id in " & _
            "(select min(bli_id) from " & STRCLIENT_CODE & ".dbo.edi_providers " & _
            "group by [85_ssn_tin] " & _
            "having sum(cast(isnull(tin_flag,0) as int))=0) "
        'x = ExecuteSQL2(SQL, spErr, sqlRow)
    '20180628 - end
    '20180625 we want to add this to full name x-ref perhaps with an Always Allow flag
    'or we could just add it in as it is
    'Stop
    
    '20181017 - we need to add it to office_xref
    If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
    'Stop
        SQL = "INSERT INTO Office_Xref ( " & _
        "Office_In, " & _
        "Office_Out, " & _
        "Always_Allow , Add_Date, Approved_By, Approved_Date, User_Add, NPI) " & _
        "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' , " & _
        " '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' , " & _
        " 'Y', getdate(), '', '', '" & SH_username & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
    'Stop
    Else
    'we need to add it to table_full_name_xref
    SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
          "Inbound_Last_Name, Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
          "Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
          "Always_Allow, " & _
          "AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
          "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 4)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', " & _
          " '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 4)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', " & _
          " 'Y', " & _
          "getdate(), '" & SH_username & "', '', '','', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
    End If
'SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
"AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
"SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "', " & _
"UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(0).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(1).Value & "'), UPPER(isnull('" & frmTwoWordFirstNew.DataGrid2.Columns(2).Value & "',space(0))), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(3).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(4).Value & "'), " & _
"getdate(), '" & SH_username & "', '', '','', '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "' "

    x = ExecuteSQL2(SQL, spErr, sqlRow)

'20181211
If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If
'20181211 - end

    'Stop
    '20181010 - again, we are using the GOVNPI name data on an always allow, not good.  Comment out.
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
    'Stop
    '20180625 - end AlwAllow flag.
    End If
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "" Then
    'we will worry about the manual adjustment later.
    'we will apply our first fields to inbound_edi_providers
    End If
    '20181022
    'If Me.MSFlexGrid1.Rows = 2 Then
    'Me.MSFlexGrid1.Rows = 1
    'Else
    'Me.MSFlexGrid1.RemoveItem Me.MSFlexGrid1.Row
    'Me.MSFlexGrid1.Refresh
  '"Removes Selected Row, Change this if using a Variable..
    'End If
    '20181022 - end
Wend
'Stop
'20180628 - If we could refresh the screen, that would be great.
'lets delete from our no match table, where we've made a full name xref
If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
'Stop
'can we just exit?
'GoTo getUsOutOfSub
'SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Office_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[NPI] " & _
      "and (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_Last_Org] = b.Office_Out " & _
      " ) " & _
      "or (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_Last_Org] = b.Office_In " & _
      "and b.always_allow = 'Y' ) " & _
      "  "
 SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Office_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[NPI] " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_Last_Org] = b.Office_Out "
      x = ExecuteSQL2(SQL, spErr, sqlRow)
 
 SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Office_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[NPI] " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_Last_Org] = b.Office_In "
      x = ExecuteSQL2(SQL, spErr, sqlRow)
      
      
      
      
      '20181024 - TOOK OUT THE B.ALWAYS_ALLOW = 'Y'
Else
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Table_Full_Name_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[82_NPI] " & _
      "and (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.Outbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.outbound_First_Name) " & _
      "or (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.inbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.inbound_First_Name) " & _
      "where b.always_allow = 'Y' "
      x = ExecuteSQL2(SQL, spErr, sqlRow)
      
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
"from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
"surehit.dbo.Table_Full_Name_Xref b " & _
"on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[82_NPI] " & _
"and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.Outbound_Last_Name " & _
"and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.outbound_First_Name "
 x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
"from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
"surehit.dbo.Table_Full_Name_Xref b " & _
"on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[82_NPI] " & _
"and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.inbound_Last_Name " & _
"and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.inbound_First_Name "
 x = ExecuteSQL2(SQL, spErr, sqlRow)
      'Stop
End If
'x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'now lets refresh our dataset
If strShowOfficeOrNames = "OFFICE" Then
'Stop
'20181219 - added : order by [85_Last_Org]
    SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org], GOV_PRVOFFice  FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [85_Last_Org] " & strSort

    'SQL = "SELECT [82_NPI], '        ' as Action,[85_Last_Org],[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & strSort

Else

    If strShowOfficeOrNames = "OFFICENOGOV" Then
    '20181219 - added : order by [85_Last_Org]
        SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org], GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [85_Last_Org] " & strSort
    Else
    '20181219 - added : order by [PRV_Last_Name]
        SQL = "SELECT [82_NPI], '        ' as Action,[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [PRV_Last_Name] " & strSort
    End If
End If
        Set rsTV = New ADODB.Recordset
        rsTV.Open SQL, shConn, adOpenStatic, adLockOptimistic
        Set DataGrid1.DataSource = rsTV
        DataGrid1.AllowUpdate = True
        DataGrid1.AllowAddNew = False
        DataGrid1.AllowDelete = False

Dim i As Integer
Dim J As Integer

If strShowOfficeOrNames = "OFFICE" Then
'    SQL = "SELECT [82_NPI], '        ' as Action, [85_Last_Org], [PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
          "where ltrim(rtrim([82_NPI])) <> '' " & strSort
'20181219 - added : order by [85_Last_Org]
    SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org], GOV_PRVOFFice  " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [85_Last_Org] " & strSort

Else
    If strShowOfficeOrNames = "OFFICENOGOV" Then
    '20181219 - added : order by [85_Last_Org]
    SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org], GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [85_Last_Org] " & strSort
    Else
    '20181219 - added : order by [PRV_Last_Name]
    SQL = "SELECT [82_NPI], '        ' as Action, [PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
          "where ltrim(rtrim([82_NPI])) <> '' and len(ltrim(rtrim([PRV_Last_Name]))) > 0 order by [PRV_Last_Name] " & strSort
    End If
End If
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
    '20181105 - i dont know why we are adding rows, i think we should bump to getusoutofsub
MSFlexGrid1.Rows = MSFlexGrid1.Rows + 1
PopulateFlexGrid = True

'MSFlexGrid1.FixedCols = 1
MSFlexGrid1.FixedCols = 1


        DataGrid1.AllowUpdate = True
        DataGrid1.AllowAddNew = False
        DataGrid1.AllowDelete = False
        
ResizeGrid MSFlexGrid1, frmKeywords_no_GOVNPI_Match

'Stop

'20180628 - end
getUsOutOfSub:
'20180705
    flgProcessAgain = "Y"
    'Stop '- lets get count
    'mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
    '    x = ExecuteSQL(mainQry, rscol, rsmodal)
    '    If Trim(rscol(0, 0)) > 0 Then
    '    'dont unload
    '    Else
    
If strShowOfficeOrNames = "OFFICE" Or strShowOfficeOrNames = "OFFICENOGOV" Then
    '20181023 - we do the big update here against the office xref table
    'this does all of inbound vs the office_xref table
    Call Office_hit_Office_Xref_table
    '20181023 - end
Else
    '20181024
    Call check_for_full_name_xrefs
    'Stop
End If

'20181024
'20181024 - why does it matter if it has a name?
SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
x = ExecuteSQL(SQL, rscol, rsmodal)
lblRecordSummary.Caption = Trim(rscol(0, 0)) & " records"

If Trim(rscol(0, 0)) = 0 Then
    Unload frmKeywords_no_GOVNPI_Match
End If
'20181024 - END
'        Unload frmKeywords_no_GOVNPI_Match
    '    End If
End Sub

Private Sub cmdClose_Click()
'20181119 - i think that if the close button is clicked, it should do the same as the Lazy Button:
    flgProcessAgain = "N"
    strShowOfficeOrNames = ""
    strWeAreLazy = "OFFICE"
    If strShowOfficeOrNames = "OFFICENOGOV" Then
        strWeAreLazy = "OFFICENOGOV"
    End If
    
    '20181119 - we dont want to roll back and show screens we've seen before:
    If Label1.Caption = "A listing of Offices that had no GOV NPI Office with the associated 85 NPI" Then
        strWeAreLazy = "OFFICENOGOV"
    End If
    
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match"
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    Unload frmKeywords_no_GOVNPI_Match

'20181119 - end
    
'20181119 - this is what we were doing before:
'    flgProcessAgain = "Y"
''20180928 - end
'
'Unload frmKeywords_no_GOVNPI_Match
'strRefreshKeywordAfterFullNameXref = "N"

End Sub
Private Sub cmdClose_Click_old()

Dim theRows As Integer
Dim rsErrorData As New ADODB.Recordset
Dim strQuery  As String

Dim x, nRows
Dim SQL As String
Dim rsTV As ADODB.Recordset
Dim rsFLEX As ADODB.Recordset

Screen.MousePointer = vbDefault

Dim strCombo1Click As String
lastrow = "0"
lastcol = "0"

    Dim c As Integer
    Dim r As Integer
    
    Me.Combo1.Visible = False
    Me.Text1.Visible = False
    
'20180928 - we want it to do from the apply changes button also - 7:11pm
'cmdApplyChanges.SetFocus
    frmDataErrii = 1
    cntErrors = Me.MSFlexGrid1.Rows - 1 '(we have to say minus 2 b/c we have the gray space plus our blank line.)

whaterrorrecord = 1
While frmDataErrii <= cntErrors
frmDataErrii = frmDataErrii + 1
whaterrorrecord = whaterrorrecord + 12
                '(frmDataErrii * 10) - (frmDataErrii * 2 - 1)

'whaterrorrecord = frmDataErrii
'we need 13,25,37
If LTrim(RTrim(UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)))) = "" Then
    Me.MSFlexGrid1.TextArray(whaterrorrecord) = ""
End If


    If LTrim(RTrim(UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)))) = "GOV" Then
    'we will update inbound with the GOVNPI value
    '20180625 - we also need to add this to the Full Name Xref as being the xref so we dont get asked again
    'Stop
    '20181023 - we are not splitting anything out...comment this out
    If UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11)) Like "*,*" Then
        Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11) = Left(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), (InStr(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), ",")) - 1)
    End If
                        
    SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
          "Inbound_Last_Name, Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
          "Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
          "Always_Allow, " & _
          "AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
          "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 4)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', " & _
          " '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 7)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 8)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 9)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 10)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 11)) & "', " & _
          " '', " & _
          "getdate(), '" & SH_username & "', '', '','', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "

'SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
"AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
"SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "', " & _
"UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(0).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(1).Value & "'), UPPER(isnull('" & frmTwoWordFirstNew.DataGrid2.Columns(2).Value & "',space(0))), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(3).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(4).Value & "'), " & _
"getdate(), '" & SH_username & "', '', '','', '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "' "

    x = ExecuteSQL2(SQL, spErr, sqlRow)
    'Stop
    'end adding to full name xref
    
    '20180923 - we should check for comma in the degree, if so, then get up to the first
                            'this finds the (:) and gets the left (minus -1) positions of the colon.
                        'this is pekin only
                        If UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11)) Like "*,*" Then
                        Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11) = Left(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), (InStr(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), ",")) - 1)
                        End If
                        
    'if UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11))
    '20180923 - end
                strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & _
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
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
    End If
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "837" Then
    'we want to leave it alone.
    End If
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "ALWALLOW" Then
    '20180628 - we need to just update the "Y" if the last name, first name, and NPI match.
    'Stop
    
        mainQry = "UPDATE Table_Full_Name_Xref SET Always_Allow = 'Y' " & _
                  "where Inbound_Last_Name = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "' and " & _
                  "Inbound_First_Name = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "' and " & _
                  "[82_NPI] = '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)


        'SQL = "update Table_Full_Name_Xref set Always_Allow = 'Y' " & _
            "where bli_id in " & _
            "(select min(bli_id) from " & STRCLIENT_CODE & ".dbo.edi_providers " & _
            "group by [85_ssn_tin] " & _
            "having sum(cast(isnull(tin_flag,0) as int))=0) "
        'x = ExecuteSQL2(SQL, spErr, sqlRow)
    '20180628 - end
    '20180625 we want to add this to full name x-ref perhaps with an Always Allow flag
    'or we could just add it in as it is
    'Stop
    'we need to add it to table_full_name_xref
    SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
          "Inbound_Last_Name, Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
          "Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
          "Always_Allow, " & _
          "AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
          "SELECT '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 4)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', " & _
          " '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 2)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 3)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 4)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 5)) & "', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 6)) & "', " & _
          " 'Y', " & _
          "getdate(), '" & SH_username & "', '', '','', '" & UCase(Me.MSFlexGrid1.TextMatrix(frmDataErrii - 1, 0)) & "' "

'SQL = "INSERT INTO Table_Full_Name_Xref ( " & _
"Inbound_Last_Name,  Inbound_First_Name, Inbound_Middle_Init, Inbound_Suffix, Inbound_Degree, " & _
"Outbound_Last_Name, Outbound_First_Name, Outbound_Middle_Init, Outbound_Suffix, Outbound_Degree, " & _
"AddDate, User_Add, Approved_By, Approved_Date, Change_Date, [82_NPI]) " & _
"SELECT '" & strFrmLast & "', '" & strFrmFirst & "' , '" & strFrmMiddle & "', '" & strFrmSuffix & "', '" & strFrmDegree & "', " & _
"UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(0).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(1).Value & "'), UPPER(isnull('" & frmTwoWordFirstNew.DataGrid2.Columns(2).Value & "',space(0))), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(3).Value & "'), UPPER('" & frmTwoWordFirstNew.DataGrid2.Columns(4).Value & "'), " & _
"getdate(), '" & SH_username & "', '', '','', '" & frmTwoWordFirstNew.DataGrid2.Columns(5).Value & "' "

    x = ExecuteSQL2(SQL, spErr, sqlRow)

    'Stop
    '20181010 - this takes the GOVNPI name info even if we select always allow, commenting out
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
    'Stop
    '20180625 - end AlwAllow flag.
    End If
    If UCase(Me.MSFlexGrid1.TextArray(whaterrorrecord)) = "" Then
    'we will worry about the manual adjustment later.
    'we will apply our first fields to inbound_edi_providers
    End If
Wend

'20180628 - If we could refresh the screen, that would be great.
'lets delete from our no match table, where we've made a full name xref
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Table_Full_Name_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[82_NPI] " & _
      "and (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.Outbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.outbound_First_Name) " & _
      "or (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.inbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.inbound_First_Name) " & _
      "where b.always_allow = 'Y' "
x = ExecuteSQL2(SQL, spErr, sqlRow)

'now lets refresh our dataset
'20181219 - added : order by [PRV_Last_Name]
    SQL = "SELECT [82_NPI], '        ' as Action,[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [PRV_Last_Name] " & strSort
        Set rsTV = New ADODB.Recordset
        rsTV.Open SQL, shConn, adOpenStatic, adLockOptimistic
        Set DataGrid1.DataSource = rsTV
        DataGrid1.AllowUpdate = True
        DataGrid1.AllowAddNew = False
        DataGrid1.AllowDelete = False
Dim i As Integer
Dim J As Integer

'20181219 - added : order by [PRV_Last_Name]
    SQL = "SELECT [82_NPI], '        ' as Action, [PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
          "where ltrim(rtrim([82_NPI])) <> '' and len(ltrim(rtrim([PRV_Last_Name]))) > 0 order by [PRV_Last_Name] " & strSort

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
PopulateFlexGrid = True

'MSFlexGrid1.FixedCols = 1
MSFlexGrid1.FixedCols = 1


        DataGrid1.AllowUpdate = True
        DataGrid1.AllowAddNew = False
        DataGrid1.AllowDelete = False
        
ResizeGrid MSFlexGrid1, frmKeywords_no_GOVNPI_Match

'Stop

'20180628 - end

'20180705
    flgProcessAgain = "Y"
'20180928 - end

Unload frmKeywords_no_GOVNPI_Match
strRefreshKeywordAfterFullNameXref = "N"
End Sub

Private Sub Form_Load()

Dim rscol, rsmodal

Dim theRows As Integer
Dim rsErrorData As New ADODB.Recordset
Dim strQuery  As String

Dim x, nRows
Dim SQL As String
Dim rsTV As ADODB.Recordset
Dim rsFLEX As ADODB.Recordset

Screen.MousePointer = vbDefault

Dim strCombo1Click As String
lastrow = "0"
lastcol = "0"

    Dim c As Integer
    Dim r As Integer
    
    Me.Combo1.Visible = False
    Me.Text1.Visible = False
    
    With Me.MSFlexGrid1
        .FixedCols = 1
        'For c = 0 To 28
        '    .ColWidth(c) = 2000
        'Next c
        'For r = 0 To 28
        '    .RowHeight(r) = Me.Combo1.Height
        'Next r
    End With
    
    
'20181023 - lets show the record count:
'SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match where len(ltrim(rtrim(prv_last_name))) > 0 "
'20181024 - why does it matter if it has a name?
SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "

'x = ExecuteSQL2(SQL, spErr, sqlRow)
x = ExecuteSQL(SQL, rscol, rsmodal)
lblRecordSummary.Caption = Trim(rscol(0, 0)) & " records"
'20181023 - end

'20181017 - make it say offices at the top if strShowOfficeOrNames = "OFFICE"
If strShowOfficeOrNames = "OFFICE" Then
    Label1.Caption = "A listing of Billing Offices that did not match the GOV NPI with the associated 85 NPI"
Else
    Label1.Caption = "A listing of Rendering Physicians that the name did not match the GOV NPI with the associated 82 NPI"
End If

'20181030 - Show the offices that have an NPI match, but no office name
If strShowOfficeOrNames = "OFFICENOGOV" Then
    Label1.Caption = "A listing of Offices that had no GOV NPI Office with the associated 85 NPI"
End If
'20181030 - end
frmDataErrii = 1
'20180607 - we dont care about these
'    lblClient.Caption = STRCLIENT_CODE
'    lblFilename.Caption = inputFile
'
''drop our field if they exist:
'    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers drop column Operation "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
'
'    If spErr Like "*does not exist*" Then spErr = ""
'
'    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers add Operation varchar(1) "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
'20180607 - done not caring
'20180607 - this will be our select to populate our datagrid
'we will get this to be what our datagrid2 on the other screen was using
'        SQL = "SELECT Operation, Err_Resolution, bli_id, original_ppo, effective_date, termination_date," & _
        "err_type, zp4_addr1, zp4_addr2, zp4_city, zp4_state, zp4_zip, zp4_zip4," & _
        "[85_last_org],[82_first],[82_middle],[82_suffix],[82_prefix],PRV_Degree,[85_ssn_tin],[82_last_org]," & _
        "zp4_addr1_fa, zp4_city_fa, zp4_state_fa, zp4_zip_fa, zp4_zip4_fa, zp4_county_fa, zp4_dpvconfirm_fa " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Secondary_edi_providers WHERE err_resolution = 2 and Err_Type not like 'Fa%' order by err_type"
'left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10)
'    SQL = "SELECT [82_NPI], '        ' as Action,[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & strSort
    
'20181015 - our dups are gone already
'    '20180920 - we want to delete our dups
'    '20180712 - lets delete our dups
'    SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
'      "WHERE (BLI_Key not IN ( " & _
'      "SELECT MIN(BLI_Key) AS bli_key " & _
'      "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match AS Temp_Table_Inbound_No_GOVNPI_Match_1 " & _
'      "GROUP BY [85_Last_Org], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name, PRV_SUffix, PRV_Degree)) "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
'    '20180712 - done deleting dups
'    '20180920 - end
'20181015 - end
    
'20181015 - lets make an if statement to distinguish between office and names
If UCase(strShowOfficeOrNames) = "OFFICE" Then
'20181219 - added : order by [85_Last_Org]
    SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org], GOV_PRVOFFice  FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [85_Last_Org] " & strSort
    'SQL = "SELECT [82_NPI], '        ' as Action,[85_Last_Org],[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & strSort

Else

'20181030 - Show the offices that have an NPI match, but no office name
If strShowOfficeOrNames = "OFFICENOGOV" Then
    'SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org], GOV_PRVOFFice  FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & strSort
    'SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org],[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & strSort
    'SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org], GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & strSort
'20181219 - added : order by [85_Last_Org]
SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action,[85_Last_Org], GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [85_Last_Org] " & strSort

'Left(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), (InStr(Me.MSFlexGrid1.TextMatrix(frmDataErrii, 11), ",")) - 1)
Else
'20181219 - added : order by [PRV_Last_Name]
    SQL = "SELECT [82_NPI], '        ' as Action,[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match order by [PRV_Last_Name] " & strSort
'    SQL = "SELECT '        ' as Action, [85_Last_Org],[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & strSort
End If
End If
        Set rsTV = New ADODB.Recordset
        rsTV.Open SQL, shConn, adOpenStatic, adLockOptimistic
        'txtRecords.Text = rsTV.RecordCount
        Set DataGrid1.DataSource = rsTV
        DataGrid1.AllowUpdate = True
        DataGrid1.AllowAddNew = False
        DataGrid1.AllowDelete = False
        'DataGrid1.AllowRowSizing = True
        
    
'20180928 - commenting out
'Dim i As Integer
'Dim J As Integer

'        SQL = "SELECT err_type, Operation, bli_id, " & _
        "zp4_addr1, zp4_addr2, zp4_city, zp4_state, zp4_zip, zp4_zip4," & _
        "[85_last_org],[82_first],[82_middle],[82_suffix],[82_prefix],PRV_Degree,[85_ssn_tin],[82_last_org]," & _
        "zp4_addr1_fa, zp4_city_fa, zp4_state_fa, zp4_zip_fa, zp4_zip4_fa, zp4_county_fa, zp4_dpvconfirm_fa " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Secondary_edi_providers WHERE err_resolution = 2 and Err_Type not like 'Fa%' order by err_type"
    
'20181015 - lets make an if statement to distinguish between office and names
If UCase(strShowOfficeOrNames) = "OFFICE" Then
'20181023

    SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action, [85_Last_Org], GOV_PRVOFFice " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
          "where ltrim(rtrim([82_NPI])) <> '' order by [85_last_org] " & strSort

    
'    SQL = "SELECT [82_NPI], '        ' as Action, [85_Last_Org], [PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
          "where ltrim(rtrim([82_NPI])) <> '' " & strSort
          '20181017 - taking the name > 0 bit out, we dont care.
          'and len(ltrim(rtrim([PRV_Last_Name]))) > 0
Else

'20181030 - Show the offices that have an NPI match, but no office name
    If strShowOfficeOrNames = "OFFICENOGOV" Then
    '20181219 - added : order by [85_Last_Org]
        SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action, [85_Last_Org], GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
          "where ltrim(rtrim([82_NPI])) <> '' order by [85_Last_Org] " & strSort
        
        'SQL = "SELECT [82_NPI] as [85_NPI], '        ' as Action, [85_Last_Org], [PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRVOFFice, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
          "where ltrim(rtrim([82_NPI])) <> '' " & strSort
          '20181017 - taking the name > 0 bit out, we dont care.
          'and len(ltrim(rtrim([PRV_Last_Name]))) > 0
    Else
    '20181105 - but what if there is no NPI, we still want to give it a go to make a fix
        SQL = "SELECT [82_NPI], '        ' as Action, [PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
          "where len(ltrim(rtrim([PRV_Last_Name]))) > 0 " & _
          "order by [PRV_Last_Name] " & strSort
          '20181105 - took out the following from there "where"
            ' ltrim(rtrim([82_NPI])) <> '' and
    End If
End If
'    SQL = "SELECT '        ' as Action, [85_Last_Org],[PRV_Last_Name],[PRV_First_Name],[PRV_Middle_Name],[PRV_Suffix],PRV_Degree, GOV_PRV_Last_name,GOV_PRV_First_Name,GOV_PRV_Middle_Name,GOV_PRV_Suffix,GOV_PRV_Credential FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & strSort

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
PopulateFlexGrid = True

'MSFlexGrid1.FixedCols = 1
MSFlexGrid1.FixedCols = 1


        DataGrid1.AllowUpdate = True
        DataGrid1.AllowAddNew = False
        DataGrid1.AllowDelete = False
        
'ResizeGrid MSFlexGrid1, Form1
ResizeGrid MSFlexGrid1, frmKeywords_no_GOVNPI_Match
    
    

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
                        '.ColWidth(0) = 1750
                        .ColWidth(0) = 1100
                    End If
                    If intCol = 4 Then
                        '.ColWidth(0) = 1750
                        .ColWidth(4) = 1050
                    End If
                    If intCol = 9 Then
                        '.ColWidth(0) = 1750
                        .ColWidth(9) = 1050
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
    frmKeywords_no_GOVNPI_Match.cmdApplyChanges.SetFocus
    'Me.Combo1.Clear
End Sub

Private Sub DataGrid1_Click()
'Stop
Call Text1_LostFocus
End Sub

Private Sub Text1_Click() 'need to save where you are in the grid, as well as what is the original text of the cell
Me.Text1.SetFocus
mRow = Me.MSFlexGrid1.Row   ' these variables are set during this click event and saved for future use (note, dim as public variables in Declarations) mCol = grid1.Col
mColSel = Me.MSFlexGrid1.ColSel
mText = Trim(Me.Text1.Text)
End Sub
Private Sub Text1_LostFocus()
If strCombo1Click = "Y" Then
    strCombo1Click = ""
Else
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
    If lastcol <> 1 Then
    
   Me.MSFlexGrid1.TextMatrix(lastrow, lastcol) = Me.Text1.Text
   Else
   Me.MSFlexGrid1.TextMatrix(lastrow, lastcol) = Me.Combo1.Text
   End If
End If

'End If
'20170720 - lets change to true
Me.Text1.Visible = False
End If
End Sub
Private Sub Text1_DblClick()
'Stop
'we doubleclicked
'we need to show frmTwoWordFirstNew
'Stop

If Label1.Caption Like "*No GOV NPI*" Then
strShowOfficeOrNames = "OFFICENOGOV"
End If

Dim x As Integer
    Dim puttin, tellin As String
    '20121203
    Dim column_clicked As String
    mRow = Me.MSFlexGrid1.Row   ' these variables are set during this click event and saved for future use (note, dim as public variables in Declarations) mCol = grid1.Col
    mColSel = Me.MSFlexGrid1.ColSel
    lastrow = Me.MSFlexGrid1.Row
    lastcol = Me.MSFlexGrid1.Col
    'lastcol = 3
    'column_clicked = frmKeywords.DataGrid1.Col
    'column_clicked = Me.DataGrid1.Col
    column_clicked = mColSel
    'column_clicked = 4
    'intKeywordRowSelect = frmKeywords.DataGrid1.Row
    'intKeywordRowSelect = Me.DataGrid1.Row
    intKeywordRowSelect = mRow
    'puttin = UCase(frmKeywords.DataGrid1.Columns(frmKeywords.DataGrid1.Col).Value)
    'puttin = UCase(frmKeywords_no_GOVNPI_Match.DataGrid1.Columns(lastcol).Value)
    puttin = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, lastcol))
    '20180516 show our new form:
    'frmAddr_Xref.Show 1
    'strFrmLast = UCase(frmKeywords.DataGrid1.Columns(1).Value)
    'Me.MSFlexGrid1.TextMatrix(lastrow, lastcol)
    'strFrmLast = UCase(Me.DataGrid1.Columns(2).Value)
    If UCase(strShowOfficeOrNames) = "OFFICE" Then
    strFrmOffice = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 2))
    'strFrmLast = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 3))
    'strFrmFirst = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 4))
    'strFrmMiddle = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 5))
    'strFrmSuffix = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 6))
    'strFrmDegree = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 7))
    strFrmNPI = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 0))
    Else
        If UCase(strShowOfficeOrNames) = "OFFICENOGOV" Then
            strFrmOffice = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 2))
            strFrmLast = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 3))
            strFrmFirst = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 4))
            strFrmMiddle = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 5))
            strFrmSuffix = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 6))
            strFrmDegree = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 7))
            strFrmNPI = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 0))
        Else
        strFrmLast = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 2))
        'strFrmFirst = UCase(frmKeywords.DataGrid1.Columns(2).Value)
        'strFrmFirst = UCase(Me.DataGrid1.Columns(3).Value)
        strFrmFirst = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 3))
    
        'strFrmMiddle = UCase(frmKeywords.DataGrid1.Columns(3).Value)
        'strFrmMiddle = UCase(Me.DataGrid1.Columns(4).Value)
        strFrmMiddle = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 4))
    
        'strFrmSuffix = UCase(frmKeywords.DataGrid1.Columns(4).Value)
        'strFrmSuffix = UCase(Me.DataGrid1.Columns(5).Value)
        strFrmSuffix = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 5))
    
        'strFrmDegree = UCase(frmKeywords.DataGrid1.Columns(5).Value)
        'strFrmDegree = UCase(Me.DataGrid1.Columns(6).Value)
        strFrmDegree = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 6))
    
        'strFrmNPI = frmKeywords.DataGrid1.Columns(6).Value
        'strFrmNPI = UCase(Me.DataGrid1.Columns(0).Value)
        'strFrmNPI = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, lastcol - 3))
        strFrmNPI = UCase(Me.MSFlexGrid1.TextMatrix(lastrow, 0))
    End If
    End If
    strFromKeyWords_No_GOVNPI_Match = "Y"
    
    '20181113 - lets go off the Label
    If Label1.Caption Like "*Office*" Then
    'If UCase(strShowOfficeOrNames) = "OFFICE" Or UCase(strShowOfficeOrNames) = "OFFICENOGOV" Then
    frmOffice_Xref.Show 1
    Else
    'Stop '  we dont want the next call
    '20181113 - since we know that we are not an office, then lets blank our variable
    'strShowOfficeOrNames = ""
    frmTwoWordFirstNew.Show 1
    End If
    'Stop
    
    lastcol = Me.MSFlexGrid1.Col
    
    '20180710 - commenting this out
    'frmTwoWordFirstNew.Show 1
    '20180710 - done commenting
    
    '20180628 - we should refresh our screen.  We will have to keep an eye on
    '           refresh times, if this is too slow then we wont, itll have to be manual
    If strRefreshKeywordAfterFullNameXref = "Y" Then
    If UCase(strShowOfficeOrNames) = "OFFICE" Then
    'this does all of inbound vs the office_xref table
    '20181023 - nice, but a bit overkill for every single change, do it at the end.
    'Call Office_hit_Office_Xref_table
    'Stop
    '20180711
    Else
    'this does all of inbound vs the table_full_name_xref table
    '20181023 - nice but a bit overkill for every single change, do it at the end.
    'Stop
    'Call check_for_full_name_xrefs
    '20180711 - end
    End If
    
    '20181023
    If UCase(strShowOfficeOrNames) = "OFFICE" Then
        If strGlobalMadeOfficeXref = "Y" Then
            strGlobalMadeOfficeXref = ""
            Me.MSFlexGrid1.RemoveItem (mRow)
            'Me.MSFlexGrid1.TextMatrix(lastrow, 2)
            'dataGridView1.Rows.Remove (Row)
        GoTo BustinOut
        End If
    Else
        If strGlobalMadeNameXref = "Y" Then
            strGlobalMadeNameXref = ""
            Me.MSFlexGrid1.RemoveItem (mRow)
        GoTo BustinOut
        End If
    End If
    '20181023 - end
    If strGlobalMadeOfficeXref = "Y" Then
        strGlobalMadeOfficeXref = ""
        Me.MSFlexGrid1.RemoveItem (mRow)
        GoTo BustinOut
    End If
        strRefreshKeywordAfterFullNameXref = ""
        'this is a call from --> cmdCloseProcess_Click()
        'cmdCloseProcess.SetFocus
        'DataGrid1.DataChanged = True
        'Unload frmKeywords
        Unload frmKeywords_no_GOVNPI_Match
        
        viewTable = ""
        'flgDoKeyword = "Y"
        flgDoKeyword = ""
        flgShowAgain = "Y"
        'djs added via jf code 11/24/2008
        'flgProcessAgain = "Y"
        flgProcessAgain = ""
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
    
'20190917
'20190625 - we should call keywords here
'Stop
Keywords_on_Inbound

'Call cmdApplyChanges_Click
'Stop

'20190625 - end
'20190917 - end


BustinOut:
'20181023 - lets show the record count:
'int rowCount = myGrid.Items.Count;
'why do we care if it has a name if it's an office?
If UCase(strShowOfficeOrNames) = "OFFICE" Or UCase(strShowOfficeOrNames) = "OFFICENOGOV" Then
    SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
    'x = ExecuteSQL2(SQL, spErr, sqlRow)
    x = ExecuteSQL(SQL, rscol, rsmodal)
Else
    SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match where len(ltrim(rtrim(prv_last_name))) > 0 "
    'x = ExecuteSQL2(SQL, spErr, sqlRow)
    x = ExecuteSQL(SQL, rscol, rsmodal)
End If
lblRecordSummary.Caption = Trim(rscol(0, 0)) & " records"
If Trim(rscol(0, 0)) = "0" Then
    strShowOfficeOrNames = ""
    '20181024 - lets make our call and do all our updates:
    Call check_for_full_name_xrefs
    Unload frmKeywords_no_GOVNPI_Match
End If
'20181023 - end

'Stop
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
