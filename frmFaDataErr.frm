VERSION 5.00
Begin VB.Form frmFaDataErr 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SureHit Slim - Potential Errors"
   ClientHeight    =   8565
   ClientLeft      =   -615
   ClientTop       =   480
   ClientWidth     =   12375
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8565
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
         Caption         =   "Location Address Issues"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   24
            Charset         =   0
            Weight          =   900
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
      Begin VB.CommandButton cmdRefreshErrorsFA 
         Caption         =   "Refresh FA Errors"
         Height          =   615
         Left            =   7800
         TabIndex        =   44
         Top             =   120
         Width           =   1335
      End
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
      Begin VB.Label lblLocAddr2 
         Caption         =   "Loc Addr2"
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   45
         Top             =   4560
         Width           =   1095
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
Attribute VB_Name = "frmFaDataErr"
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

Private Sub cmdRefreshErrorsFA_Click()
'20130214 - making redoflag a public
'Dim strQuery, ReDoFlag  As String
Dim strQuery As String

ReDoFlag = "Y"
flgFaRecreateErrors = "Y"
'20121005 - setting to only check for FA errors, we did have flgRecreateErrors = "Y"
If ReDoFlag = "Y" Then
    strQuery = "TRUNCATE TABLE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
End If
Loaded = 0
Unload frmFaDataErr
End Sub

Private Sub cmdUpdater_Click()
'20130214 - making redoflag a public
'Dim strQuery, ReDoFlag  As String
Dim strQuery As String

'20121005
'Dim frmDataErrii As Integer
frmDataErrii = 1



ReDoFlag = "N"
flgFaRecreateErrors = ""

'While frmDataErrii <= cntErrors
'WAS THIS, changed 20130205:
'While frmDataErrii <= cntErrors
While frmDataErrii <= cntErrors

    'If optFix(frmDataErrii).Value = True Then
    If optFix(frmDataErrii).Value = True Then
    ReDoFlag = "Y"
    If flgClientBilling = "3" Then
        '20190923 - if UnitedAg, then we want to update the FA_Last_Org
        If UCase(STRCLIENT_CODE) = "UNITEDAG" Then
        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
        "zp4_addr1_fa = '" & txtAddr1(frmDataErrii).Text & "'," & _
        "zp4_leftovers_fa = '" & txtAddr2(frmDataErrii).Text & "'," & _
        "zp4_city_fa = '" & txtCity(frmDataErrii).Text & "'," & _
        "zp4_state_fa = '" & txtState(frmDataErrii).Text & "'," & _
        "zp4_zip_fa = '" & txtZip(frmDataErrii).Text & "'," & _
        "zp4_zip4_fa = '" & txtZip4(frmDataErrii).Text & "'," & _
        "[FA_last_org] = '" & txtLast(frmDataErrii).Text & "'," & _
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
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        Else
        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
        "zp4_addr1_fa = '" & txtAddr1(frmDataErrii).Text & "'," & _
        "zp4_leftovers_fa = '" & txtAddr2(frmDataErrii).Text & "'," & _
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
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
        If flgIRoute = "Y" Then
            strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
            "zp4_addr1_fa = '" & txtAddr1(frmDataErrii).Text & "'," & _
            "zp4_leftovers_fa = '" & txtAddr2(frmDataErrii).Text & "'," & _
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
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    Else
        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
        "zp4_addr1 = '" & txtAddr1(frmDataErrii).Text & "'," & _
        "zp4_addr2 = '" & txtAddr2(frmDataErrii).Text & "'," & _
        "zp4_city = '" & txtCity(frmDataErrii).Text & "'," & _
        "zp4_state = '" & txtState(frmDataErrii).Text & "'," & _
        "zp4_zip = '" & txtZip(frmDataErrii).Text & "'," & _
        "zp4_zip4 = '" & txtZip4(frmDataErrii).Text & "'," & _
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
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        If flgIRoute = "Y" Then
            strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
            "zp4_addr1 = '" & txtAddr1(frmDataErrii).Text & "'," & _
            "zp4_addr2 = '" & txtAddr2(frmDataErrii).Text & "'," & _
            "zp4_city = '" & txtCity(frmDataErrii).Text & "'," & _
            "zp4_state = '" & txtState(frmDataErrii).Text & "'," & _
            "zp4_zip = '" & txtZip(frmDataErrii).Text & "'," & _
            "zp4_zip4 = '" & txtZip4(frmDataErrii).Text & "'," & _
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
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    End If
    End If
    If optNone(frmDataErrii).Value = True Then
    strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=1 " & _
        "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        If flgIRoute = "Y" Then
            strQuery = "UPDATE ##reprocess SET Err_Resolution=1 " & _
            "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
            "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
            "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
            "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    End If
    'just added the zp4_zip4
    '** 20090805 - Benesys needs an update for the FA address as well.  Going to have to do something here.
    If optSwitch(frmDataErrii).Value = True Then
    ReDoFlag = "Y"
    If Len(lblLocFlag(frmDataErrii).Caption) > 0 Then
    '20130207 - added:
    '        "zp4_leftovers_fa = '" & lblLocAddr2(frmDataErrii).Caption & "',"
    If flgClientBilling = "3" Then
        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
        "zp4_addr1_fa = '" & lblLocAddr(frmDataErrii).Caption & "'," & _
        "zp4_leftovers_fa = '" & lblLocAddr2(frmDataErrii).Caption & "'," & _
        "zp4_city_fa = '" & lblLocCity(frmDataErrii).Caption & "'," & _
        "zp4_state_fa = '" & lblLocState(frmDataErrii).Caption & "'," & _
        "zp4_zip_fa = '" & lblLocZip(frmDataErrii).Caption & "'," & _
        "zp4_county_fa = '" & lblLocCounty(frmDataErrii).Caption & "'," & _
        "zp4_zip4_fa = space(0)" & _
        "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
'changed this else
'Else
'        strQuery = "UPDATE Inbound_EDI_Providers SET Err_Resolution=3," & _
'        "zp4_addr1 = '" & lblLocAddr(frmDataErrii).Caption & "'," & _
'        "zp4_addr2 = space(0)" & "," & _
'        "zp4_city = '" & lblLocCity(frmDataErrii).Caption & "'," & _
'        "zp4_state = '" & lblLocState(frmDataErrii).Caption & "'," & _
'        "zp4_zip = '" & lblLocZip(frmDataErrii).Caption & "'," & _
'        "zp4_county = '" & lblLocCounty(frmDataErrii).Caption & "'," & _
'        "zp4_zip4 = space(0)" & _
'        "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
'        "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
'        "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
'        "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
'        x = ExecuteSQL2(strQuery, spErr, sqlRow)

'        If flgIRoute = "Y" Then
'            strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
'            "zp4_addr1 = '" & lblLocAddr(frmDataErrii).Caption & "'," & _
'            "zp4_addr2 = space(0)" & "," & _
'            "zp4_city = '" & lblLocCity(frmDataErrii).Caption & "'," & _
'            "zp4_state = '" & lblLocState(frmDataErrii).Caption & "'," & _
'            "zp4_zip = '" & lblLocZip(frmDataErrii).Caption & "'," & _
'            "zp4_county = '" & lblLocCounty(frmDataErrii).Caption & "'," & _
'            "zp4_zip4 = space(0)" & _
'            "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
'            "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
'            "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
'           "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
'           x = ExecuteSQL2(strQuery, spErr, sqlRow)
    Else
    '20130207 - was this:         "zp4_addr2 = space(0)" & ","
    'replaced with:             '" & lblLocAddr2(frmDataErrii).Caption & "',"
        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3," & _
        "zp4_addr1 = '" & lblLocAddr(frmDataErrii).Caption & "'," & _
        "zp4_addr2 = '" & lblLocAddr2(frmDataErrii).Caption & "'," & _
        "zp4_city = '" & lblLocCity(frmDataErrii).Caption & "'," & _
        "zp4_state = '" & lblLocState(frmDataErrii).Caption & "'," & _
        "zp4_zip = '" & lblLocZip(frmDataErrii).Caption & "'," & _
        "zp4_county = '" & lblLocCounty(frmDataErrii).Caption & "'," & _
        "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)

        If flgIRoute = "Y" Then
            strQuery = "UPDATE ##reprocess SET Err_Resolution=3," & _
            "zp4_addr1 = '" & lblLocAddr(frmDataErrii).Caption & "'," & _
            "zp4_addr2 = space(0)" & "," & _
            "zp4_city = '" & lblLocCity(frmDataErrii).Caption & "'," & _
            "zp4_state = '" & lblLocState(frmDataErrii).Caption & "'," & _
            "zp4_zip = '" & lblLocZip(frmDataErrii).Caption & "'," & _
            "zp4_zip4 = space(0)" & _
            "zp4_county = '" & lblLocCounty(frmDataErrii).Caption & "'," & _
            "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
            "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
            "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
            "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
            x = ExecuteSQL2(strQuery, spErr, sqlRow)

        End If
    End If
        '20130212 - commented out, already did this
        'x = ExecuteSQL2(strQuery, spErr, sqlRow)
    Else
        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=3 " & _
        "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
        "PPO_Code = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        MsgBox ("Record with BLI Key " & lblBLI(frmDataErrii).Caption & " cannot switch location address, because the " & _
                " location address did not verify through ZP4.  When it comes back up on the potential error list, " & _
                " you must select ignore, error, or change the address manually")
    End If
    End If

'20150630 - making change for TIN here as well.
'orig
    'If optErr(frmDataErrii).Value = True Then
    'strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=4 " & _
        "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
        "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
        "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
    'x = ExecuteSQL2(strQuery, spErr, sqlRow)
    '    If flgIRoute = "Y" Then
    '        strQuery = "UPDATE ##reprocess SET Err_Resolution=4 " & _
            "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
            "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
            "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND " & _
            "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "'"
    '        x = ExecuteSQL2(strQuery, spErr, sqlRow)
    '    End If
    'End If
    
'20150630 - make it the same as the frmDataErr screen.
'20150630 - need to make a special case for TINs
    If optErr(frmDataErrii).Value = True And (UCase(lblErr(frmDataErrii).Caption) Like "*TIN*") Then
    strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=4 " & _
        "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
        "[85_SSN_TIN] = '" & txtTIN(frmDataErrii) & "' " & _
        " "
        '20150102 - removed "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND "
        '20150102 - removed "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "' "
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
        If flgIRoute = "Y" Then
            strQuery = "UPDATE ##reprocess SET Err_Resolution=4 " & _
            "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
            "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' AND " & _
            "[85_SSN_TIN] = '" & txtTIN(frmDataErrii) & "' " & _
            " "
            '20150102 - removed "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND "
            '20150102 - removed "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "' "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    End If
    '20150630 - end special case for TINs
    
    If optErr(frmDataErrii).Value = True And Not (UCase(lblErr(frmDataErrii).Caption) Like "*TIN*") Then
    strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Err_Resolution=4 " & _
        "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
        "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' " & _
        " " & _
        " "
        '20150102 - removed "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND "
        '20150102 - removed "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "' "
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
        If flgIRoute = "Y" Then
            strQuery = "UPDATE ##reprocess SET Err_Resolution=4 " & _
            "WHERE BLI_ID = '" & lblBLI(frmDataErrii).Caption & "' AND " & _
            "Original_PPO = '" & lblPPO(frmDataErrii).Caption & "' " & _
            "  " & _
            " "
            '20150102 - removed "Effective_Date = '" & lblEff(frmDataErrii).Caption & "' AND "
            '20150102 - removed "Termination_Date = '" & lblTerm(frmDataErrii).Caption & "' "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
    End If

    frmDataErrii = frmDataErrii + 1
Wend
'20150630 - end

'20121005 - added this to bring it back to what it was.
'frmDataErrii = frmDataErrii - 1

'20150701 - do it here too?
strQuery = "UPDATE s SET s.Err_resolution=i.Err_resolution " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID AND i.Original_PPO=s.Original_PPO AND i.Effective_Date=s.Effective_Date AND i.Termination_Date=s.Termination_Date"
x = ExecuteSQL2(strQuery, spErr, sqlRow)
strQuery = "UPDATE i SET i.Err_type=s.Err_type " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID AND i.Original_PPO=s.Original_PPO AND i.Effective_Date=s.Effective_Date AND i.Termination_Date=s.Termination_Date"
x = ExecuteSQL2(strQuery, spErr, sqlRow)

If ReDoFlag = "Y" Then
    strQuery = "TRUNCATE TABLE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers"
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
End If
Loaded = 0
Unload frmFaDataErr
End Sub

Private Sub Form_Load()
Dim frmDataErrii, theRows As Integer
Dim rsErrorData As New ADODB.Recordset
Dim strQuery  As String

'20130613 - taking out the sound
'PlaySound ByVal "heh-heh.wav", 0&, SND_ASYNC

frmDataErrii = 1
    '1
    With lblErr(0)
        .Width = 1100
        .Top = 0
        .Left = 30
    '2
    End With
    With lblBLI(0)
        .Width = 2200
        .Top = 0
        .Left = 1150
    '3
    End With
    With txtLast(0)
        .Width = 2000
        .Top = 0
        .Left = 3400
    '4
    End With
    With txtAddr1(0)
        .Width = 2000
        .Top = 0
        .Left = 5450
    '5
    End With
    With txtAddr2(0)
        .Width = 1000
        .Top = 0
        .Left = 7500
    '6
    End With
    With txtCity(0)
        .Width = 1000
        .Top = 0
        .Left = 8550
    '7
    End With
    With txtState(0)
        .Width = 1000
        .Top = 0
        .Left = 9600
    '8
    End With
    With txtZip(0)
        .Width = 1000
        .Top = 0
        .Left = 10650
    '9
    End With
    With txtZip4(0)
        .Width = 1000
        .Top = 0
        .Left = 11700
    '10
    End With
    With txtFirst(0)
        .Width = 1000
        .Top = 0
        .Left = 12750
    '11
    End With
    With txtMiddle(0)
        .Width = 1000
        .Top = 0
        .Left = 13800
    '12
    End With
    With txtLast2(0)
        .Width = 1000
        .Top = 0
        .Left = 14850
    
    End With
    '13
    With txtSuffix(0)
        .Width = 1000
        .Top = 0
        .Left = 15900
    '14
    End With
    With txtDegree(0)
        .Width = 1000
        .Top = 0
        .Left = 16950
    '15
    End With
    With txtTIN(0)
        .Width = 1000
        .Top = 0
        .Left = 18000
    '16
    End With
    With lblPPO(0)
        .Width = 1000
        .Top = 0
        .Left = 19050
    '17
    End With
    With lblEff(0)
        .Width = 1000
        .Top = 0
        .Left = 20100
    '18
    End With
    With lblTerm(0)
        .Width = 1000
        .Top = 0
        .Left = 21150
    End With
    '19
    With lblLocAddr(0)
        .Width = 2000
        .Top = 0
        .Left = 22150
    End With
    '20130207
    '25
    With lblLocAddr2(0)
        .Width = 1000
        .Top = 0
        .Left = 30150
    End With
    'end 20130207
    '20
    With lblLocCity(0)
        .Width = 1000
        .Top = 0
        .Left = 24150
    End With
    '21
    With lblLocState(0)
        .Width = 1000
        .Top = 0
        .Left = 25150
    End With
    '22
    With lblLocZip(0)
        .Width = 1000
        .Top = 0
        .Left = 26150
    End With
    '23
    With lblLocCounty(0)
        .Width = 1000
        .Top = 0
        .Left = 27150
    End With
    '24
    With lblLocFlag(0)
        .Width = 1000
        .Top = 0
        .Left = 28150
    End With


    Label4.Caption = STRCLIENT_CODE
    Label5.Caption = inputFile
    
    If flgClientBilling = "3" Then
        txtAddr1(0).Text = "ZP4_Addr1_FA"
        txtAddr2(0).Text = "ZP4_leftovers_FA"
        txtCity(0).Text = "ZP4_City_FA"
        txtState(0).Text = "ZP4_State_FA"
        txtZip(0).Text = "ZP4_Zip_FA"
        txtZip4(0).Text = "ZP4_Zip4_FA"
        
        '20190920 - This will show us the FA office name for United Ag.  Built around the If statement.
        If UCase(STRCLIENT_CODE) = "UNITEDAG" Then
            strQuery = "SELECT Err_Resolution, bli_id, original_ppo, effective_date, termination_date," & _
            "err_type, zp4_addr1_fa, zp4_leftovers_fa, zp4_city_fa, zp4_state_fa, zp4_zip_fa, zp4_zip4_fa," & _
            "[FA_last_org],[82_first],[82_middle],[82_suffix],[82_prefix],PRV_Degree,[85_ssn_tin],[82_last_org]," & _
            "zp4_addr1, zp4_addr2, zp4_city, zp4_state, zp4_zip, zp4_zip4, zp4_county, zp4_dpvconfirm " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Secondary_edi_providers WHERE err_resolution = 2 and Err_Type like 'Fa%' order by err_type"
        Else
            strQuery = "SELECT Err_Resolution, bli_id, original_ppo, effective_date, termination_date," & _
            "err_type, zp4_addr1_fa, zp4_leftovers_fa, zp4_city_fa, zp4_state_fa, zp4_zip_fa, zp4_zip4_fa," & _
            "[85_last_org],[82_first],[82_middle],[82_suffix],[82_prefix],PRV_Degree,[85_ssn_tin],[82_last_org]," & _
            "zp4_addr1, zp4_addr2, zp4_city, zp4_state, zp4_zip, zp4_zip4, zp4_county, zp4_dpvconfirm " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Secondary_edi_providers WHERE err_resolution = 2 and Err_Type like 'Fa%' order by err_type"
        End If
        '20190920 - end if
    Else
        strQuery = "SELECT Err_Resolution, bli_id, original_ppo, effective_date, termination_date," & _
        "err_type, zp4_addr1, zp4_addr2, zp4_city, zp4_state, zp4_zip, zp4_zip4," & _
        "[85_last_org],[82_first],[82_middle],[82_suffix],[82_prefix],PRV_Degree,[85_ssn_tin],[82_last_org]," & _
        "zp4_addr1_fa, zp4_city_fa, zp4_state_fa, zp4_zip_fa, zp4_zip4_fa, zp4_county_fa, zp4_dpvconfirm_fa " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Secondary_edi_providers WHERE err_resolution = 2 order by err_type"
    End If
    
rsErrorData.Open strQuery, shConn, adOpenStatic, adLockOptimistic

theRows = rsErrorData.RecordCount

While Not rsErrorData.EOF
    
    Load optAction(frmDataErrii)
    optAction(frmDataErrii).Top = optAction(frmDataErrii - 1).Top + 1.5 * optAction(0).Height
    optAction(frmDataErrii).Left = optAction(0).Left
    optAction(frmDataErrii).Visible = True

    Load optNone(frmDataErrii)
    Set optNone(frmDataErrii).Container = optAction(frmDataErrii)
    optNone(frmDataErrii).Top = optNone(frmDataErrii - 1).Top
    optNone(frmDataErrii).Left = optNone(0).Left
    optNone(frmDataErrii).Visible = True

    Load optFix(frmDataErrii)
    Set optFix(frmDataErrii).Container = optAction(frmDataErrii)
    optFix(frmDataErrii).Top = optFix(frmDataErrii - 1).Top
    optFix(frmDataErrii).Left = optFix(0).Left
    optFix(frmDataErrii).Visible = True
    optFix(frmDataErrii).Value = True
   
    Load optErr(frmDataErrii)
    Set optErr(frmDataErrii).Container = optAction(frmDataErrii)
    optErr(frmDataErrii).Top = optErr(frmDataErrii - 1).Top
    optErr(frmDataErrii).Left = optErr(0).Left
    optErr(frmDataErrii).Visible = True
        
    Load optSwitch(frmDataErrii)
    Set optSwitch(frmDataErrii).Container = optAction(frmDataErrii)
    optSwitch(frmDataErrii).Top = optSwitch(frmDataErrii - 1).Top
    optSwitch(frmDataErrii).Left = optSwitch(0).Left
    optSwitch(frmDataErrii).Visible = True

    Load lblErr(frmDataErrii)
    With lblErr(frmDataErrii)
        .Top = lblErr(frmDataErrii - 1).Top + 1.5 * lblErr(0).Height
        .Left = lblErr(0).Left
        .Caption = rsErrorData(5)
        .Visible = True
    End With

    Load lblBLI(frmDataErrii)
    With lblBLI(frmDataErrii)
        .Top = lblBLI(frmDataErrii - 1).Top + 1.5 * lblBLI(0).Height
        .Left = lblBLI(0).Left
        .Caption = "" & rsErrorData(1)
        .Visible = True
    End With

    Load txtLast(frmDataErrii)
    With txtLast(frmDataErrii)
        .Top = txtLast(frmDataErrii - 1).Top + 1.5 * txtLast(0).Height
        .Left = txtLast(0).Left
        .Text = "" & rsErrorData(12)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 2000
        .Visible = True
    End With
    
    Load txtLast2(frmDataErrii)
    With txtLast2(frmDataErrii)
        .Top = txtLast2(frmDataErrii - 1).Top + 1.5 * txtLast2(0).Height
        .Left = txtLast2(0).Left
        .Text = "" & rsErrorData(19)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    
    Load txtAddr1(frmDataErrii)
    With txtAddr1(frmDataErrii)
        .Top = txtAddr1(frmDataErrii - 1).Top + 1.5 * txtAddr1(0).Height
        .Left = txtAddr1(0).Left
        .Text = "" & rsErrorData(6)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 2000
        .Visible = True
    End With

    Load txtAddr2(frmDataErrii)
    With txtAddr2(frmDataErrii)
        .Top = txtAddr2(frmDataErrii - 1).Top + 1.5 * txtAddr2(0).Height
        .Left = txtAddr2(0).Left
        .Text = "" & rsErrorData(7)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtCity(frmDataErrii)
    With txtCity(frmDataErrii)
        .Top = txtCity(frmDataErrii - 1).Top + 1.5 * txtCity(0).Height
        .Left = txtCity(0).Left
        .Text = "" & rsErrorData(8)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With
    
    Load txtState(frmDataErrii)
    With txtState(frmDataErrii)
        .Top = txtState(frmDataErrii - 1).Top + 1.5 * txtState(0).Height
        .Left = txtState(0).Left
        .Text = "" & rsErrorData(9)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtZip(frmDataErrii)
    With txtZip(frmDataErrii)
        .Top = txtZip(frmDataErrii - 1).Top + 1.5 * txtZip(0).Height
        .Left = txtZip(0).Left
        .Text = "" & rsErrorData(10)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtZip4(frmDataErrii)
    With txtZip4(frmDataErrii)
        .Top = txtZip4(frmDataErrii - 1).Top + 1.5 * txtZip4(0).Height
        .Left = txtZip4(0).Left
        .Text = "" & rsErrorData(11)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtFirst(frmDataErrii)
    With txtFirst(frmDataErrii)
        .Top = txtFirst(frmDataErrii - 1).Top + 1.5 * txtFirst(0).Height
        .Left = txtFirst(0).Left
        .Text = "" & rsErrorData(13)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtMiddle(frmDataErrii)
    With txtMiddle(frmDataErrii)
        .Top = txtMiddle(frmDataErrii - 1).Top + 1.5 * txtMiddle(0).Height
        .Left = txtMiddle(0).Left
        .Text = "" & rsErrorData(14)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtSuffix(frmDataErrii)
    With txtSuffix(frmDataErrii)
        .Top = txtSuffix(frmDataErrii - 1).Top + 1.5 * txtSuffix(0).Height
        .Left = txtSuffix(0).Left
        .Text = "" & rsErrorData(15)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtDegree(frmDataErrii)
    With txtDegree(frmDataErrii)
        .Top = txtDegree(frmDataErrii - 1).Top + 1.5 * txtDegree(0).Height
        .Left = txtDegree(0).Left
        .Text = "" & rsErrorData(17)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load txtTIN(frmDataErrii)
    With txtTIN(frmDataErrii)
        .Top = txtTIN(frmDataErrii - 1).Top + 1.5 * txtTIN(0).Height
        .Left = txtTIN(0).Left
        .Text = "" & rsErrorData(18)
        .BackColor = vbWindowBackground
        .BorderStyle = 1
        .Appearance = 1
        .Width = 1000
        .Visible = True
    End With

    Load lblPPO(frmDataErrii)
    With lblPPO(frmDataErrii)
        .Top = lblPPO(frmDataErrii - 1).Top + 1.5 * lblPPO(0).Height
        .Left = lblPPO(0).Left
        .Caption = "" & rsErrorData(2)
        .Visible = True
    End With

    Load lblEff(frmDataErrii)
    With lblEff(frmDataErrii)
        .Top = lblEff(frmDataErrii - 1).Top + 1.5 * lblEff(0).Height
        .Left = lblEff(0).Left
        .Caption = "" & rsErrorData(3)
        .Visible = True
    End With

    Load lblTerm(frmDataErrii)
    With lblTerm(frmDataErrii)
        .Top = lblTerm(frmDataErrii - 1).Top + 1.5 * lblTerm(0).Height
        .Left = lblTerm(0).Left
        .Caption = "" & rsErrorData(4)
        .Visible = True
    End With

    Load lblLocAddr(frmDataErrii)
    With lblLocAddr(frmDataErrii)
        .Top = lblLocAddr(frmDataErrii - 1).Top + 1.5 * lblLocAddr(0).Height
        .Left = lblLocAddr(0).Left
        .Caption = "" & rsErrorData(20)
        .Visible = True
    End With

'20130207
    Load lblLocAddr2(frmDataErrii)
    With lblLocAddr2(frmDataErrii)
        .Top = lblLocAddr2(frmDataErrii - 1).Top + 1.5 * lblLocAddr2(0).Height
        .Left = lblLocAddr2(0).Left
        .Caption = "" & rsErrorData(21)
        .Visible = True
    End With
'end 20130207
    
    Load lblLocCity(frmDataErrii)
    With lblLocCity(frmDataErrii)
        .Top = lblLocCity(frmDataErrii - 1).Top + 1.5 * lblLocCity(0).Height
        .Left = lblLocCity(0).Left
        .Caption = "" & rsErrorData(22)
        .Visible = True
    End With

    Load lblLocState(frmDataErrii)
    With lblLocState(frmDataErrii)
        .Top = lblLocState(frmDataErrii - 1).Top + 1.5 * lblLocState(0).Height
        .Left = lblLocState(0).Left
        .Caption = "" & rsErrorData(23)
        .Visible = True
    End With

    Load lblLocZip(frmDataErrii)
    With lblLocZip(frmDataErrii)
        .Top = lblLocZip(frmDataErrii - 1).Top + 1.5 * lblLocZip(0).Height
        .Left = lblLocZip(0).Left
        .Caption = "" & rsErrorData(24)
        .Visible = True
    End With
    
    Load lblLocCounty(frmDataErrii)
    With lblLocCounty(frmDataErrii)
        .Top = lblLocCounty(frmDataErrii - 1).Top + 1.5 * lblLocCounty(0).Height
        .Left = lblLocCounty(0).Left
        .Caption = "" & rsErrorData(26)
        .Visible = True
    End With
    
    Load lblLocFlag(frmDataErrii)
    With lblLocFlag(frmDataErrii)
        .Top = lblLocFlag(frmDataErrii - 1).Top + 1.5 * lblLocFlag(0).Height
        .Left = lblLocFlag(0).Left
        .Caption = "" & rsErrorData(27)
        .Visible = True
    End With


    frmDataErrii = frmDataErrii + 1
    rsErrorData.MoveNext
Wend
cntErrors = frmDataErrii - 1
'20121005 - Aded the minus to get back to what it is.
frmDataErrii = frmDataErrii - 1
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
    '20120727 - Error_value_to_fix will be public
    Error_value_to_fix = txtAddr1(Index).Text
    strShort2 = txtAddr2(Index).Text
    If Len(orig_str) > 0 Then
        'txtAddr1(Index).Text = InputBox("Update if needed:", , orig_str)
        frmFaAddr_Xref.Show 1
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
