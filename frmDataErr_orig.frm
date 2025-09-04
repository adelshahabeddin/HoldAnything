VERSION 5.00
Begin VB.Form frmDataErr 
   Caption         =   "SureHit Slim - Potential Errors"
   ClientHeight    =   8550
   ClientLeft      =   -540
   ClientTop       =   555
   ClientWidth     =   12375
   LinkTopic       =   "Form1"
   ScaleHeight     =   8550
   ScaleWidth      =   12375
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BorderStyle     =   0  'None
      Height          =   1335
      Left            =   0
      TabIndex        =   28
      Top             =   0
      Width           =   12375
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   "Switch Loc Addr"
         Height          =   615
         Left            =   1560
         TabIndex        =   41
         Top             =   720
         Width           =   495
      End
      Begin VB.Label Label5 
         Caption         =   "File"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   35
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label Label4 
         Caption         =   "Client"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   34
         Top             =   0
         Width           =   1935
      End
      Begin VB.Label lblTitle 
         Alignment       =   2  'Center
         Caption         =   "Potential Error Records"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   24
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   615
         Left            =   120
         TabIndex        =   32
         Top             =   0
         Width           =   12255
      End
      Begin VB.Label Label3 
         Caption         =   "Re pair"
         Height          =   495
         Left            =   2160
         TabIndex        =   31
         Top             =   840
         Width           =   255
      End
      Begin VB.Label Label2 
         Caption         =   "Error File"
         Height          =   495
         Left            =   1080
         TabIndex        =   30
         Top             =   840
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "Ig nore"
         Height          =   495
         Left            =   600
         TabIndex        =   29
         Top             =   840
         Width           =   375
      End
   End
   Begin VB.Frame Frame4 
      Height          =   855
      Left            =   0
      TabIndex        =   21
      Top             =   7680
      Width           =   12375
      Begin VB.CommandButton cmdUpdater 
         Caption         =   "Update Records"
         Height          =   615
         Left            =   6120
         TabIndex        =   22
         Top             =   120
         Width           =   1455
      End
   End
   Begin VB.Frame Frame5 
      BorderStyle     =   0  'None
      Height          =   59550
      Left            =   0
      TabIndex        =   23
      Top             =   1440
      Width           =   2655
      Begin VB.Frame optAction 
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   645
         TabIndex        =   24
         Top             =   0
         Width           =   2055
         Begin VB.OptionButton optSwitch 
            Caption         =   "Option1"
            Height          =   195
            Index           =   0
            Left            =   1080
            TabIndex        =   40
            Top             =   0
            Width           =   255
         End
         Begin VB.OptionButton optFix 
            Caption         =   "Option3"
            Height          =   195
            Index           =   0
            Left            =   1560
            TabIndex        =   27
            Top             =   0
            Width           =   255
         End
         Begin VB.OptionButton optErr 
            Caption         =   "Option2"
            Height          =   195
            Index           =   0
            Left            =   600
            TabIndex        =   26
            Top             =   0
            Width           =   255
         End
         Begin VB.OptionButton optNone 
            Caption         =   "Option1"
            Height          =   195
            Index           =   0
            Left            =   120
            TabIndex        =   25
            Top             =   0
            Width           =   255
         End
      End
   End
   Begin VB.VScrollBar VScroll1 
      Height          =   5775
      LargeChange     =   500
      Left            =   12000
      SmallChange     =   100
      TabIndex        =   2
      Top             =   1560
      Width           =   255
   End
   Begin VB.Frame Frame3 
      BorderStyle     =   0  'None
      Height          =   7575
      Left            =   12000
      TabIndex        =   20
      Top             =   120
      Width           =   375
   End
   Begin VB.HScrollBar HScroll1 
      Height          =   255
      LargeChange     =   500
      Left            =   2640
      SmallChange     =   100
      TabIndex        =   4
      Top             =   7440
      Width           =   9375
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   59550
      Left            =   2760
      TabIndex        =   0
      Top             =   1440
      Width           =   31000
      Begin VB.TextBox txtLast2 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   33
         Text            =   "82_Last_Org"
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox txtFirst 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   15
         Text            =   "82_First"
         Top             =   1320
         Width           =   1575
      End
      Begin VB.TextBox txtMiddle 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   14
         Text            =   "82_Middle"
         Top             =   1680
         Width           =   1575
      End
      Begin VB.TextBox txtSuffix 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   13
         Text            =   "82_Suffix"
         Top             =   2040
         Width           =   1575
      End
      Begin VB.TextBox txtDegree 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   12
         Text            =   "PRV_Degree"
         Top             =   2400
         Width           =   1575
      End
      Begin VB.TextBox txtAddr1 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   11
         Text            =   "ZP4_Addr1"
         Top             =   2760
         Width           =   1575
      End
      Begin VB.TextBox txtAddr2 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   10
         Text            =   "ZP4_Addr2"
         Top             =   3120
         Width           =   1575
      End
      Begin VB.TextBox txtCity 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   9
         Text            =   "ZP4_City"
         Top             =   3480
         Width           =   1575
      End
      Begin VB.TextBox txtState 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   8
         Text            =   "ZP4_State"
         Top             =   3840
         Width           =   1575
      End
      Begin VB.TextBox txtZip 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   7
         Text            =   "ZP4_Zip"
         Top             =   4200
         Width           =   1575
      End
      Begin VB.TextBox txtZip4 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   6
         Text            =   "ZP4_Zip4"
         Top             =   4560
         Width           =   1575
      End
      Begin VB.TextBox txtTIN 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   5
         Text            =   "85_SSN_TIN"
         Top             =   4920
         Width           =   1575
      End
      Begin VB.TextBox txtLast 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   4320
         TabIndex        =   3
         Text            =   "85_Last_Org"
         Top             =   960
         Width           =   1575
      End
      Begin VB.Label lblLocFlag 
         Caption         =   "Loc Flag"
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   43
         Top             =   4200
         Width           =   735
      End
      Begin VB.Label lblLocCounty 
         Caption         =   "Loc County"
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   42
         Top             =   3840
         Width           =   1000
      End
      Begin VB.Label lblLocAddr 
         Caption         =   "Loc Addr"
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   39
         Top             =   2400
         Width           =   1095
      End
      Begin VB.Label lblLocCity 
         Caption         =   "Loc City"
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   38
         Top             =   2760
         Width           =   1095
      End
      Begin VB.Label lblLocState 
         Caption         =   "Loc State"
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   37
         Top             =   3120
         Width           =   1095
      End
      Begin VB.Label lblLocZip 
         Caption         =   "Loc Zip"
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   36
         Top             =   3480
         Width           =   1095
      End
      Begin VB.Label lblErr 
         Caption         =   "Error Type"
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   19
         Top             =   840
         Width           =   1395
      End
      Begin VB.Label lblPPO 
         Caption         =   "PPO"
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   18
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label lblEff 
         Caption         =   "Eff Date"
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   17
         Top             =   1560
         Width           =   1095
      End
      Begin VB.Label lblTerm 
         Caption         =   "Term Date"
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   16
         Top             =   1920
         Width           =   1095
      End
      Begin VB.Label lblBLI 
         Caption         =   "BLI ID"
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   1
         Top             =   360
         Width           =   1575
         WordWrap        =   -1  'True
      End
   End
End
Attribute VB_Name = "frmDataErr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function PlaySound Lib "winmm.dll" Alias "PlaySoundA" _
    (lpData As Any, _
    ByVal hModule As Long, _
    ByVal dwFlags As Long) As Long

Const SND_ASYNC = &H1 'play asynchronously
Dim Loaded As Integer

Private Sub cmdUpdater_Click()
Dim strQuery, ReDoFlag  As String
Dim ii As Integer

ii = 1
ReDoFlag = "N"

While ii <= cntErrors
    If optFix(ii).Value = True Then
    ReDoFlag = "Y"
    If STRCLIENT_CODE = "pipeline" Then
        strQuery = "UPDATE Inbound_EDI_Providers SET Err_Resolution=3," & _
        "zp4_addr1_fa = '" & txtAddr1(ii).Text & "'," & _
        "zp4_city_fa = '" & txtCity(ii).Text & "'," & _
        "zp4_state_fa = '" & txtState(ii).Text & "'," & _
        "zp4_zip_fa = '" & txtZip(ii).Text & "'," & _
        "zp4_zip4_fa = '" & txtZip4(ii).Text & "'," & _
        "[85_last_org] = '" & txtLast(ii).Text & "'," & _
        "[82_last_org] = '" & txtLast2(ii).Text & "'," & _
        "[82_first] = '" & txtFirst(ii).Text & "'," & _
        "[82_middle] = '" & txtMiddle(ii).Text & "'," & _
        "[82_suffix] = '" & txtSuffix(ii).Text & "'," & _
        "[PRV_Degree] = '" & txtDegree(ii).Text & "'," & _
        "[85_SSN_TIN] = '" & txtTIN(ii).Text & "' " & _
        "WHERE BLI_ID = '" & lblBLI(ii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(ii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(ii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(ii).Caption & "'"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        If flgIRoute = "Y" Then
            strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
            "zp4_addr1_fa = '" & txtAddr1(ii).Text & "'," & _
            "zp4_city_fa = '" & txtCity(ii).Text & "'," & _
            "zp4_state_fa = '" & txtState(ii).Text & "'," & _
            "zp4_zip_fa = '" & txtZip(ii).Text & "'," & _
            "zp4_zip4_fa = '" & txtZip4(ii).Text & "'," & _
            "[85_last_org] = '" & txtLast(ii).Text & "'," & _
            "[82_last_org] = '" & txtLast2(ii).Text & "'," & _
            "[82_first] = '" & txtFirst(ii).Text & "'," & _
            "[82_middle] = '" & txtMiddle(ii).Text & "'," & _
            "[82_suffix] = '" & txtSuffix(ii).Text & "'," & _
            "[PRV_Degree] = '" & txtDegree(ii).Text & "'," & _
            "[85_SSN_TIN] = '" & txtTIN(ii).Text & "' " & _
            "WHERE BLI_ID = '" & lblBLI(ii).Caption & "' AND " & _
            "Original_PPO = '" & lblPPO(ii).Caption & "' AND " & _
            "Effective_Date = '" & lblEff(ii).Caption & "' AND " & _
            "Termination_Date = '" & lblTerm(ii).Caption & "'"
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    Else
        strQuery = "UPDATE Inbound_EDI_Providers SET Err_Resolution=3," & _
        "zp4_addr1 = '" & txtAddr1(ii).Text & "'," & _
        "zp4_addr2 = '" & txtAddr2(ii).Text & "'," & _
        "zp4_city = '" & txtCity(ii).Text & "'," & _
        "zp4_state = '" & txtState(ii).Text & "'," & _
        "zp4_zip = '" & txtZip(ii).Text & "'," & _
        "zp4_zip4 = '" & txtZip4(ii).Text & "'," & _
        "[85_last_org] = '" & txtLast(ii).Text & "'," & _
        "[82_last_org] = '" & txtLast2(ii).Text & "'," & _
        "[82_first] = '" & txtFirst(ii).Text & "'," & _
        "[82_middle] = '" & txtMiddle(ii).Text & "'," & _
        "[82_suffix] = '" & txtSuffix(ii).Text & "'," & _
        "[PRV_Degree] = '" & txtDegree(ii).Text & "'," & _
        "[85_SSN_TIN] = '" & txtTIN(ii).Text & "' " & _
        "WHERE BLI_ID = '" & lblBLI(ii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(ii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(ii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(ii).Caption & "'"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        If flgIRoute = "Y" Then
            strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
            "zp4_addr1 = '" & txtAddr1(ii).Text & "'," & _
            "zp4_addr2 = '" & txtAddr2(ii).Text & "'," & _
            "zp4_city = '" & txtCity(ii).Text & "'," & _
            "zp4_state = '" & txtState(ii).Text & "'," & _
            "zp4_zip = '" & txtZip(ii).Text & "'," & _
            "zp4_zip4 = '" & txtZip4(ii).Text & "'," & _
            "[85_last_org] = '" & txtLast(ii).Text & "'," & _
            "[82_last_org] = '" & txtLast2(ii).Text & "'," & _
            "[82_first] = '" & txtFirst(ii).Text & "'," & _
            "[82_middle] = '" & txtMiddle(ii).Text & "'," & _
            "[82_suffix] = '" & txtSuffix(ii).Text & "'," & _
            "[PRV_Degree] = '" & txtDegree(ii).Text & "'," & _
            "[85_SSN_TIN] = '" & txtTIN(ii).Text & "' " & _
            "WHERE BLI_ID = '" & lblBLI(ii).Caption & "' AND " & _
            "Original_PPO = '" & lblPPO(ii).Caption & "' AND " & _
            "Effective_Date = '" & lblEff(ii).Caption & "' AND " & _
            "Termination_Date = '" & lblTerm(ii).Caption & "'"
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    End If
    End If
    If optNone(ii).Value = True Then
    strQuery = "UPDATE Inbound_EDI_Providers SET Err_Resolution=1 " & _
        "WHERE BLI_ID = '" & lblBLI(ii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(ii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(ii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(ii).Caption & "'"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        If flgIRoute = "Y" Then
            strQuery = "UPDATE ##reprocess SET Err_Resolution=1 " & _
            "WHERE BLI_ID = '" & lblBLI(ii).Caption & "' AND " & _
            "Original_PPO = '" & lblPPO(ii).Caption & "' AND " & _
            "Effective_Date = '" & lblEff(ii).Caption & "' AND " & _
            "Termination_Date = '" & lblTerm(ii).Caption & "'"
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    End If
    
    If optSwitch(ii).Value = True Then
    ReDoFlag = "Y"
    If Len(lblLocFlag(ii).Caption) > 0 Then
    If STRCLIENT_CODE = "pipeline" Then
        strQuery = "UPDATE Inbound_EDI_Providers SET Err_Resolution=3," & _
        "zp4_addr1_fa = '" & lblLocAddr(ii).Caption & "'," & _
        "zp4_city_fa = '" & lblLocCity(ii).Caption & "'," & _
        "zp4_state_fa = '" & lblLocState(ii).Caption & "'," & _
        "zp4_zip_fa = '" & lblLocZip(ii).Caption & "'," & _
        "zp4_county_fa = '" & lblLocCounty(ii).Caption & "'," & _
        "zp4_zip4_fa = space(0)" & _
        "WHERE BLI_ID = '" & lblBLI(ii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(ii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(ii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(ii).Caption & "'"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)

    Else
        strQuery = "UPDATE Inbound_EDI_Providers SET Err_Resolution=3," & _
        "zp4_addr1 = '" & lblLocAddr(ii).Caption & "'," & _
        "zp4_addr2 = space(0)" & "," & _
        "zp4_city = '" & lblLocCity(ii).Caption & "'," & _
        "zp4_state = '" & lblLocState(ii).Caption & "'," & _
        "zp4_zip = '" & lblLocZip(ii).Caption & "'," & _
        "zp4_county = '" & lblLocCounty(ii).Caption & "'," & _
        "zp4_zip4 = space(0)" & _
        "WHERE BLI_ID = '" & lblBLI(ii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(ii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(ii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(ii).Caption & "'"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)

        If flgIRoute = "Y" Then
            strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
            "zp4_addr1 = '" & lblLocAddr(ii).Caption & "'," & _
            "zp4_addr2 = space(0)" & "," & _
            "zp4_city = '" & lblLocCity(ii).Caption & "'," & _
            "zp4_state = '" & lblLocState(ii).Caption & "'," & _
            "zp4_zip = '" & lblLocZip(ii).Caption & "'," & _
            "zp4_county = '" & lblLocCounty(ii).Caption & "'," & _
            "zp4_zip4 = space(0)" & _
            "WHERE BLI_ID = '" & lblBLI(ii).Caption & "' AND " & _
            "Original_PPO = '" & lblPPO(ii).Caption & "' AND " & _
            "Effective_Date = '" & lblEff(ii).Caption & "' AND " & _
            "Termination_Date = '" & lblTerm(ii).Caption & "'"
            x = ExecuteSQL2(strQuery, spErr, sqlRow)

        End If
    End If
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
    Else
        strQuery = "UPDATE Inbound_EDI_Providers SET Err_Resolution=3 " & _
        "WHERE BLI_ID = '" & lblBLI(ii).Caption & "' AND " & _
        "PPO_Code = '" & lblPPO(ii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(ii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(ii).Caption & "'"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        MsgBox ("Record with BLI Key " & lblBLI(ii).Caption & " cannot switch location address, because the " & _
                " location address did not verify through ZP4.  When it comes back up on the potential error list, " & _
                " you must select ignore, error, or change the address manually")
    End If
    End If


    If optErr(ii).Value = True Then
    strQuery = "UPDATE Inbound_EDI_Providers SET Err_Resolution=4 " & _
        "WHERE BLI_ID = '" & lblBLI(ii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(ii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(ii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(ii).Caption & "'"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
        If flgIRoute = "Y" Then
            strQuery = "UPDATE ##reprocess SET Err_Resolution=4 " & _
            "WHERE BLI_ID = '" & lblBLI(ii).Caption & "' AND " & _
            "Original_PPO = '" & lblPPO(ii).Caption & "' AND " & _
            "Effective_Date = '" & lblEff(ii).Caption & "' AND " & _
            "Termination_Date = '" & lblTerm(ii).Caption & "'"
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    End If

    ii = ii + 1
Wend

strQuery = "UPDATE s SET s.Err_resolution=i.Err_resolution " & _
            "FROM Inbound_EDI_Providers i JOIN Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID AND i.Original_PPO=s.Original_PPO AND i.Effective_Date=s.Effective_Date AND i.Termination_Date=s.Termination_Date"
x = ExecuteSQL2(strQuery, spErr, sqlRow)
strQuery = "UPDATE i SET i.Err_type=s.Err_type " & _
            "FROM Inbound_EDI_Providers i JOIN Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID AND i.Original_PPO=s.Original_PPO AND i.Effective_Date=s.Effective_Date AND i.Termination_Date=s.Termination_Date"
x = ExecuteSQL2(strQuery, spErr, sqlRow)

If ReDoFlag = "Y" Then
    strQuery = "TRUNCATE TABLE Secondary_EDI_Providers"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
End If
Loaded = 0
Unload frmDataErr
End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsErrorData As New ADODB.Recordset
Dim strQuery  As String

PlaySound ByVal "heh-heh.wav", 0&, SND_ASYNC

ii = 1
    
    With lblErr(0)
        .Width = 1100
        .Top = 0
        .Left = 30
    
    End With
    With lblBLI(0)
        .Width = 2200
        .Top = 0
        .Left = 1150
    
    End With
    With txtLast(0)
        .Width = 2000
        .Top = 0
        .Left = 3400
    
    End With
    With txtAddr1(0)
        .Width = 2000
        .Top = 0
        .Left = 5450
    
    End With
    With txtAddr2(0)
        .Width = 1000
        .Top = 0
        .Left = 7500
    
    End With
    With txtCity(0)
        .Width = 1000
        .Top = 0
        .Left = 8550
    
    End With
    With txtState(0)
        .Width = 1000
        .Top = 0
        .Left = 9600
    
    End With
    With txtZip(0)
        .Width = 1000
        .Top = 0
        .Left = 10650
    
    End With
    With txtZip4(0)
        .Width = 1000
        .Top = 0
        .Left = 11700
    
    End With
    With txtFirst(0)
        .Width = 1000
        .Top = 0
        .Left = 12750
    
    End With
    With txtMiddle(0)
        .Width = 1000
        .Top = 0
        .Left = 13800
    
    End With
    With txtLast2(0)
        .Width = 1000
        .Top = 0
        .Left = 14850
    
    End With

    With txtSuffix(0)
        .Width = 1000
        .Top = 0
        .Left = 15900
    
    End With
    With txtDegree(0)
        .Width = 1000
        .Top = 0
        .Left = 16950
    
    End With
    With txtTIN(0)
        .Width = 1000
        .Top = 0
        .Left = 18000
    
    End With
    With lblPPO(0)
        .Width = 1000
        .Top = 0
        .Left = 19050
    
    End With
    With lblEff(0)
        .Width = 1000
        .Top = 0
        .Left = 20100
    
    End With
    With lblTerm(0)
        .Width = 1000
        .Top = 0
        .Left = 21150
    End With
    
    With lblLocAddr(0)
        .Width = 2000
        .Top = 0
        .Left = 22150
    End With
    
    With lblLocCity(0)
        .Width = 1000
        .Top = 0
        .Left = 24150
    End With

    With lblLocState(0)
        .Width = 1000
        .Top = 0
        .Left = 25150
    End With

    With lblLocZip(0)
        .Width = 1000
        .Top = 0
        .Left = 26150
    End With
    
    With lblLocCounty(0)
        .Width = 1000
        .Top = 0
        .Left = 27150
    End With

    With lblLocFlag(0)
        .Width = 1000
        .Top = 0
        .Left = 28150
    End With


    Label4.Caption = STRCLIENT_CODE
    Label5.Caption = inputFile
    
    If STRCLIENT_CODE = "pipeline" Then
        txtAddr1(0).Text = "ZP4_Addr1_FA"
        txtAddr2(0).Text = "ZP4_Addr2_FA"
        txtCity(0).Text = "ZP4_City_FA"
        txtState(0).Text = "ZP4_State_FA"
        txtZip(0).Text = "ZP4_Zip_FA"
        txtZip4(0).Text = "ZP4_Zip4_FA"
        strQuery = "SELECT Err_Resolution, bli_id, original_ppo, effective_date, termination_date," & _
        "err_type, zp4_addr1_fa, ' ', zp4_city_fa, zp4_state_fa, zp4_zip_fa, zp4_zip4_fa," & _
        "[85_last_org],[82_first],[82_middle],[82_suffix],[82_prefix],PRV_Degree,[85_ssn_tin],[82_last_org]," & _
        "zp4_addr1, zp4_addr2, zp4_city, zp4_state, zp4_zip, zp4_zip4, zp4_county, zp4_dpvconfirm " & _
        "FROM Secondary_edi_providers WHERE err_resolution = 2 order by err_type"

    Else
        strQuery = "SELECT Err_Resolution, bli_id, original_ppo, effective_date, termination_date," & _
        "err_type, zp4_addr1, zp4_addr2, zp4_city, zp4_state, zp4_zip, zp4_zip4," & _
        "[85_last_org],[82_first],[82_middle],[82_suffix],[82_prefix],PRV_Degree,[85_ssn_tin],[82_last_org]," & _
        "zp4_addr1_fa, zp4_city_fa, zp4_state_fa, zp4_zip_fa, zp4_zip4_fa, zp4_county_fa, zp4_dpvconfirm_fa " & _
        "FROM Secondary_edi_providers WHERE err_resolution = 2 order by err_type"
    End If
    
rsErrorData.Open strQuery, shConn, adOpenStatic, adLockOptimistic

theRows = rsErrorData.RecordCount

While Not rsErrorData.EOF
    
    Load optAction(ii)
    optAction(ii).Top = optAction(ii - 1).Top + 1.5 * optAction(0).Height
    optAction(ii).Left = optAction(0).Left
    optAction(ii).Visible = True

    Load optNone(ii)
    Set optNone(ii).Container = optAction(ii)
    optNone(ii).Top = optNone(ii - 1).Top
    optNone(ii).Left = optNone(0).Left
    optNone(ii).Visible = True

    Load optFix(ii)
    Set optFix(ii).Container = optAction(ii)
    optFix(ii).Top = optFix(ii - 1).Top
    optFix(ii).Left = optFix(0).Left
    optFix(ii).Visible = True
    optFix(ii).Value = True
   
    Load optErr(ii)
    Set optErr(ii).Container = optAction(ii)
    optErr(ii).Top = optErr(ii - 1).Top
    optErr(ii).Left = optErr(0).Left
    optErr(ii).Visible = True
        
    Load optSwitch(ii)
    Set optSwitch(ii).Container = optAction(ii)
    optSwitch(ii).Top = optSwitch(ii - 1).Top
    optSwitch(ii).Left = optSwitch(0).Left
    optSwitch(ii).Visible = True

    Load lblErr(ii)
    With lblErr(ii)
        .Top = lblErr(ii - 1).Top + 1.5 * lblErr(0).Height
        .Left = lblErr(0).Left
        .Caption = rsErrorData(5)
        .Visible = True
    End With

    Load lblBLI(ii)
    With lblBLI(ii)
        .Top = lblBLI(ii - 1).Top + 1.5 * lblBLI(0).Height
        .Left = lblBLI(0).Left
        .Caption = "" & rsErrorData(1)
        .Visible = True
    End With

    Load txtLast(ii)
    With txtLast(ii)
        .Top = txtLast(ii - 1).Top + 1.5 * txtLast(0).Height
        .Left = txtLast(0).Left
        .Text = "" & rsErrorData(12)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 2000
        .Visible = True
    End With
    
    Load txtLast2(ii)
    With txtLast2(ii)
        .Top = txtLast2(ii - 1).Top + 1.5 * txtLast2(0).Height
        .Left = txtLast2(0).Left
        .Text = "" & rsErrorData(19)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    
    Load txtAddr1(ii)
    With txtAddr1(ii)
        .Top = txtAddr1(ii - 1).Top + 1.5 * txtAddr1(0).Height
        .Left = txtAddr1(0).Left
        .Text = "" & rsErrorData(6)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 2000
        .Visible = True
    End With

    Load txtAddr2(ii)
    With txtAddr2(ii)
        .Top = txtAddr2(ii - 1).Top + 1.5 * txtAddr2(0).Height
        .Left = txtAddr2(0).Left
        .Text = "" & rsErrorData(7)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtCity(ii)
    With txtCity(ii)
        .Top = txtCity(ii - 1).Top + 1.5 * txtCity(0).Height
        .Left = txtCity(0).Left
        .Text = "" & rsErrorData(8)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With
    
    Load txtState(ii)
    With txtState(ii)
        .Top = txtState(ii - 1).Top + 1.5 * txtState(0).Height
        .Left = txtState(0).Left
        .Text = "" & rsErrorData(9)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtZip(ii)
    With txtZip(ii)
        .Top = txtZip(ii - 1).Top + 1.5 * txtZip(0).Height
        .Left = txtZip(0).Left
        .Text = "" & rsErrorData(10)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtZip4(ii)
    With txtZip4(ii)
        .Top = txtZip4(ii - 1).Top + 1.5 * txtZip4(0).Height
        .Left = txtZip4(0).Left
        .Text = "" & rsErrorData(11)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtFirst(ii)
    With txtFirst(ii)
        .Top = txtFirst(ii - 1).Top + 1.5 * txtFirst(0).Height
        .Left = txtFirst(0).Left
        .Text = "" & rsErrorData(13)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtMiddle(ii)
    With txtMiddle(ii)
        .Top = txtMiddle(ii - 1).Top + 1.5 * txtMiddle(0).Height
        .Left = txtMiddle(0).Left
        .Text = "" & rsErrorData(14)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtSuffix(ii)
    With txtSuffix(ii)
        .Top = txtSuffix(ii - 1).Top + 1.5 * txtSuffix(0).Height
        .Left = txtSuffix(0).Left
        .Text = "" & rsErrorData(15)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtDegree(ii)
    With txtDegree(ii)
        .Top = txtDegree(ii - 1).Top + 1.5 * txtDegree(0).Height
        .Left = txtDegree(0).Left
        .Text = "" & rsErrorData(17)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtTIN(ii)
    With txtTIN(ii)
        .Top = txtTIN(ii - 1).Top + 1.5 * txtTIN(0).Height
        .Left = txtTIN(0).Left
        .Text = "" & rsErrorData(18)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load lblPPO(ii)
    With lblPPO(ii)
        .Top = lblPPO(ii - 1).Top + 1.5 * lblPPO(0).Height
        .Left = lblPPO(0).Left
        .Caption = "" & rsErrorData(2)
        .Visible = True
    End With

    Load lblEff(ii)
    With lblEff(ii)
        .Top = lblEff(ii - 1).Top + 1.5 * lblEff(0).Height
        .Left = lblEff(0).Left
        .Caption = "" & rsErrorData(3)
        .Visible = True
    End With

    Load lblTerm(ii)
    With lblTerm(ii)
        .Top = lblTerm(ii - 1).Top + 1.5 * lblTerm(0).Height
        .Left = lblTerm(0).Left
        .Caption = "" & rsErrorData(4)
        .Visible = True
    End With

    Load lblLocAddr(ii)
    With lblLocAddr(ii)
        .Top = lblLocAddr(ii - 1).Top + 1.5 * lblLocAddr(0).Height
        .Left = lblLocAddr(0).Left
        .Caption = "" & rsErrorData(20)
        .Visible = True
    End With
    
    Load lblLocCity(ii)
    With lblLocCity(ii)
        .Top = lblLocCity(ii - 1).Top + 1.5 * lblLocCity(0).Height
        .Left = lblLocCity(0).Left
        .Caption = "" & rsErrorData(21)
        .Visible = True
    End With

    Load lblLocState(ii)
    With lblLocState(ii)
        .Top = lblLocState(ii - 1).Top + 1.5 * lblLocState(0).Height
        .Left = lblLocState(0).Left
        .Caption = "" & rsErrorData(22)
        .Visible = True
    End With

    Load lblLocZip(ii)
    With lblLocZip(ii)
        .Top = lblLocZip(ii - 1).Top + 1.5 * lblLocZip(0).Height
        .Left = lblLocZip(0).Left
        .Caption = "" & rsErrorData(23)
        .Visible = True
    End With
    
    Load lblLocCounty(ii)
    With lblLocCounty(ii)
        .Top = lblLocCounty(ii - 1).Top + 1.5 * lblLocCounty(0).Height
        .Left = lblLocCounty(0).Left
        .Caption = "" & rsErrorData(25)
        .Visible = True
    End With
    
    Load lblLocFlag(ii)
    With lblLocFlag(ii)
        .Top = lblLocFlag(ii - 1).Top + 1.5 * lblLocFlag(0).Height
        .Left = lblLocFlag(0).Left
        .Caption = "" & rsErrorData(26)
        .Visible = True
    End With


    ii = ii + 1
    rsErrorData.MoveNext
Wend
cntErrors = ii - 1
Loaded = 1
End Sub

Private Sub HScroll1_Change()
   Frame1.Left = 2600 - HScroll1.Value
End Sub



Private Sub txtAddr1_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub

Private Sub txtAddr1_DblClick(Index As Integer)
    Dim orig_str As String
    
    orig_str = txtAddr1(Index).Text
    If Len(orig_str) > 0 Then
        txtAddr1(Index).Text = InputBox("Update if needed:", , orig_str)
    End If
    If Len(txtAddr1(Index).Text) = 0 Then
        txtAddr1(Index).Text = orig_str
    End If

End Sub

Private Sub txtAddr2_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub
Private Sub txtAddr2_DblClick(Index As Integer)
    Dim orig_str As String
    
    orig_str = txtAddr2(Index).Text
    If Len(orig_str) > 0 Then
        txtAddr2(Index).Text = InputBox("Update if needed:", , orig_str)
    End If
    If Len(txtAddr2(Index).Text) = 0 Then
        txtAddr2(Index).Text = orig_str
    End If
End Sub

Private Sub txtCity_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub

Private Sub txtCity_DblClick(Index As Integer)
    Dim orig_str As String
    
    orig_str = txtCity(Index).Text
    If Len(orig_str) > 0 Then
        txtCity(Index).Text = InputBox("Update if needed:", , orig_str)
    End If
    If Len(txtCity(Index).Text) = 0 Then
        txtCity(Index).Text = orig_str
    End If
End Sub

Private Sub txtDegree_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub

Private Sub txtFirst_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub

Private Sub txtFirst_DblClick(Index As Integer)
    Dim orig_str As String
    
    orig_str = txtFirst(Index).Text
    If Len(orig_str) > 0 Then
        txtFirst(Index).Text = InputBox("Update if needed:", , orig_str)
    End If
    If Len(txtFirst(Index).Text) = 0 Then
        txtFirst(Index).Text = orig_str
    End If
End Sub

Private Sub txtLast_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub

Private Sub txtLast2_DblClick(Index As Integer)
    Dim orig_str As String
    
    orig_str = txtLast2(Index).Text
    If Len(orig_str) > 0 Then
        txtLast2(Index).Text = InputBox("Update if needed:", , orig_str)
    End If
    If Len(txtLast2(Index).Text) = 0 Then
        txtLast2(Index).Text = orig_str
    End If
End Sub

Private Sub txtLast2_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub

Private Sub txtLast_DblClick(Index As Integer)
    Dim orig_str As String
    orig_str = txtLast(Index).Text
    If Len(orig_str) > 0 Then
        txtLast(Index).Text = InputBox("Update if needed:", , orig_str)
    End If
    If Len(txtLast(Index).Text) = 0 Then
        txtLast(Index).Text = orig_str
    End If
End Sub

Private Sub txtMiddle_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub

Private Sub txtState_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub

Private Sub txtSuffix_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub

Private Sub txtTIN_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub

Private Sub txtZip_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub

Private Sub txtZip4_Change(Index As Integer)
    If Loaded = 1 Then
        optFix(Index).Value = True
    End If
End Sub

Private Sub VScroll1_Change()
   Frame1.Top = 1600 - VScroll1.Value
   Frame5.Top = 1600 - VScroll1.Value
End Sub
