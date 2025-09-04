VERSION 5.00
Begin VB.Form frmReport 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SureHit Slim - Processor Report"
   ClientHeight    =   10320
   ClientLeft      =   -15
   ClientTop       =   375
   ClientWidth     =   12030
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10320
   ScaleWidth      =   12030
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Save to File"
      Height          =   375
      Left            =   8880
      TabIndex        =   69
      Top             =   5040
      Width           =   1095
   End
   Begin VB.CommandButton cmdShowErrors 
      Caption         =   "Errors"
      Height          =   375
      Left            =   8880
      TabIndex        =   65
      Top             =   2280
      Width           =   1095
   End
   Begin VB.CommandButton cmdShowFiles 
      Caption         =   "File List"
      Height          =   375
      Left            =   8880
      TabIndex        =   62
      Top             =   1800
      Width           =   1095
   End
   Begin VB.CommandButton cmdBackOut 
      Caption         =   "Back Out"
      Height          =   375
      Left            =   8880
      TabIndex        =   61
      Top             =   5640
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   8880
      TabIndex        =   60
      Top             =   6240
      Width           =   1095
   End
   Begin VB.CommandButton cmdPrevious 
      Caption         =   "Previous"
      Height          =   375
      Left            =   8880
      TabIndex        =   59
      Top             =   3960
      Width           =   1095
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next"
      Height          =   375
      Left            =   8880
      TabIndex        =   58
      Top             =   3360
      Width           =   1095
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "Print"
      Height          =   375
      Left            =   8880
      TabIndex        =   57
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ext_NP"
      Height          =   255
      Index           =   32
      Left            =   1800
      TabIndex        =   75
      Top             =   9360
      Width           =   1815
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "External No Match:"
      Height          =   255
      Index           =   32
      Left            =   120
      TabIndex        =   74
      Top             =   9360
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Outbound Pct:"
      Height          =   495
      Index           =   33
      Left            =   10080
      TabIndex        =   73
      Top             =   3120
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Date:"
      Height          =   255
      Index           =   2
      Left            =   10080
      TabIndex        =   72
      Top             =   2640
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Client:"
      Height          =   255
      Index           =   1
      Left            =   10080
      TabIndex        =   71
      Top             =   2040
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "In File:"
      Height          =   255
      Index           =   0
      Left            =   10080
      TabIndex        =   70
      Top             =   1560
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "External Update:"
      Height          =   255
      Index           =   31
      Left            =   120
      TabIndex        =   68
      Top             =   8760
      Width           =   1335
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ext_demo"
      Height          =   255
      Index           =   31
      Left            =   1800
      TabIndex        =   67
      Top             =   8760
      Width           =   1815
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "outbound pct"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0.0%"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   5
      EndProperty
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   375
      Index           =   33
      Left            =   6120
      TabIndex        =   66
      Top             =   360
      Width           =   2295
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "errors"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   30
      Left            =   1800
      TabIndex        =   64
      Top             =   7560
      Width           =   1695
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "BLI Key Errors:"
      Height          =   255
      Index           =   30
      Left            =   120
      TabIndex        =   63
      Top             =   7560
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ZP4 PRV File (output):"
      Height          =   255
      Index           =   29
      Left            =   3840
      TabIndex        =   56
      Top             =   9360
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "PRV File (output):"
      Height          =   255
      Index           =   28
      Left            =   3840
      TabIndex        =   55
      Top             =   8760
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Claims File (output):"
      Height          =   255
      Index           =   27
      Left            =   3840
      TabIndex        =   54
      Top             =   8160
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Unwrapped File:"
      Height          =   255
      Index           =   26
      Left            =   3840
      TabIndex        =   53
      Top             =   7560
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Original File:"
      Height          =   255
      Index           =   25
      Left            =   3840
      TabIndex        =   52
      Top             =   6960
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Outbound Providers:"
      Height          =   255
      Index           =   24
      Left            =   3840
      TabIndex        =   51
      Top             =   6360
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "BLI Key Written to File:"
      Height          =   255
      Index           =   23
      Left            =   3840
      TabIndex        =   50
      Top             =   5760
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Grouped Claims:"
      Height          =   255
      Index           =   22
      Left            =   3840
      TabIndex        =   49
      Top             =   5160
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "PRV Claims in Out File:"
      Height          =   255
      Index           =   21
      Left            =   3840
      TabIndex        =   48
      Top             =   4560
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Specialty Code Xref:"
      Height          =   255
      Index           =   20
      Left            =   3840
      TabIndex        =   47
      Top             =   3960
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "PPO Acronym Xref:"
      Height          =   255
      Index           =   19
      Left            =   3840
      TabIndex        =   46
      Top             =   3360
      Width           =   2055
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Added to Virtual PRV:"
      Height          =   255
      Index           =   18
      Left            =   3840
      TabIndex        =   45
      Top             =   2760
      Width           =   2055
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Added to Virtual Network:"
      Height          =   255
      Index           =   17
      Left            =   3840
      TabIndex        =   44
      Top             =   2160
      Width           =   2055
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Added to Client PRV:"
      Height          =   255
      Index           =   16
      Left            =   3840
      TabIndex        =   43
      Top             =   1560
      Width           =   2055
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Added to Client Network:"
      Height          =   255
      Index           =   15
      Left            =   3840
      TabIndex        =   42
      Top             =   960
      Width           =   2055
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "External Lookup:"
      Height          =   255
      Index           =   14
      Left            =   120
      TabIndex        =   41
      Top             =   8160
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Secondary Count:"
      Height          =   255
      Index           =   13
      Left            =   120
      TabIndex        =   40
      Top             =   6960
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "BLI Key:"
      Height          =   255
      Index           =   12
      Left            =   120
      TabIndex        =   39
      Top             =   6360
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Degree Xref:"
      Height          =   255
      Index           =   11
      Left            =   120
      TabIndex        =   38
      Top             =   5760
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Parse && Keyword:"
      Height          =   255
      Index           =   10
      Left            =   120
      TabIndex        =   37
      Top             =   5160
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "No ZP4  Confirm:"
      Height          =   255
      Index           =   9
      Left            =   120
      TabIndex        =   36
      Top             =   4560
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ZP4  Confirm ""Y"":"
      Height          =   255
      Index           =   8
      Left            =   120
      TabIndex        =   35
      Top             =   3960
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ZP4  Confirm ""S"":"
      Height          =   255
      Index           =   7
      Left            =   120
      TabIndex        =   34
      Top             =   3360
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ZP4  Confirm ""N"":"
      Height          =   255
      Index           =   6
      Left            =   120
      TabIndex        =   33
      Top             =   2760
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ZP4  Confirm ""D"":"
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   32
      Top             =   2160
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Records Imported:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   31
      Top             =   1560
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Unwrap Step:"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   30
      Top             =   960
      Width           =   1455
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "zp4_prv_file"
      Height          =   495
      Index           =   29
      Left            =   6000
      TabIndex        =   29
      Top             =   9360
      Width           =   5895
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "prv_file"
      Height          =   495
      Index           =   28
      Left            =   6000
      TabIndex        =   28
      Top             =   8760
      Width           =   5775
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "claim_file"
      Height          =   495
      Index           =   27
      Left            =   6000
      TabIndex        =   27
      Top             =   8160
      Width           =   5775
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "unwrap_file"
      Height          =   495
      Index           =   26
      Left            =   6000
      TabIndex        =   26
      Top             =   7560
      Width           =   5775
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "orig_file"
      Height          =   495
      Index           =   25
      Left            =   6000
      TabIndex        =   25
      Top             =   6960
      Width           =   5775
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "outbound"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   24
      Left            =   6000
      TabIndex        =   24
      Top             =   6360
      Width           =   2295
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "pop_claim_prv"
      Height          =   255
      Index           =   23
      Left            =   6000
      TabIndex        =   23
      Top             =   5760
      Width           =   2295
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "pop_claim_grp"
      Height          =   255
      Index           =   22
      Left            =   6000
      TabIndex        =   22
      Top             =   5160
      Width           =   2295
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "client_prv"
      Height          =   255
      Index           =   21
      Left            =   6000
      TabIndex        =   21
      Top             =   4560
      Width           =   2295
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "virtual_net"
      Height          =   255
      Index           =   20
      Left            =   6000
      TabIndex        =   20
      Top             =   3960
      Width           =   2295
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "virtual_prv"
      Height          =   255
      Index           =   19
      Left            =   6000
      TabIndex        =   19
      Top             =   3360
      Width           =   2295
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ppo"
      Height          =   255
      Index           =   18
      Left            =   6000
      TabIndex        =   18
      Top             =   2760
      Width           =   2295
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "spec"
      Height          =   255
      Index           =   17
      Left            =   6000
      TabIndex        =   17
      Top             =   2160
      Width           =   2295
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "pop_claim_clm"
      Height          =   255
      Index           =   16
      Left            =   6000
      TabIndex        =   16
      Top             =   1560
      Width           =   2295
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "client_net"
      Height          =   255
      Index           =   15
      Left            =   6000
      TabIndex        =   15
      Top             =   960
      Width           =   2295
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ext_look"
      Height          =   255
      Index           =   14
      Left            =   1800
      TabIndex        =   14
      Top             =   8160
      Width           =   1815
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "secondary"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   13
      Left            =   1800
      TabIndex        =   13
      Top             =   6960
      Width           =   1695
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "create_key"
      Height          =   255
      Index           =   12
      Left            =   1800
      TabIndex        =   12
      Top             =   6360
      Width           =   1815
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "degree"
      Height          =   255
      Index           =   11
      Left            =   1800
      TabIndex        =   11
      Top             =   5760
      Width           =   1815
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "parsing"
      Height          =   255
      Index           =   10
      Left            =   1800
      TabIndex        =   10
      Top             =   5160
      Width           =   1815
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "address_no"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   9
      Left            =   1800
      TabIndex        =   9
      Top             =   4560
      Width           =   1815
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "address_y"
      Height          =   255
      Index           =   8
      Left            =   1800
      TabIndex        =   8
      Top             =   3960
      Width           =   1815
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "address_s"
      Height          =   255
      Index           =   7
      Left            =   1800
      TabIndex        =   7
      Top             =   3360
      Width           =   1815
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "address_n"
      Height          =   255
      Index           =   6
      Left            =   1800
      TabIndex        =   6
      Top             =   2760
      Width           =   1815
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "address_d"
      Height          =   255
      Index           =   5
      Left            =   1800
      TabIndex        =   5
      Top             =   2160
      Width           =   1815
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "import"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   4
      Left            =   1800
      TabIndex        =   4
      Top             =   1560
      Width           =   1815
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "unwrap"
      Height          =   255
      Index           =   3
      Left            =   1800
      TabIndex        =   3
      Top             =   960
      Width           =   1815
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "add_date"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Index           =   2
      Left            =   8880
      TabIndex        =   2
      Top             =   360
      Width           =   2055
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "client_code"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   2055
   End
   Begin VB.Label lblRptData 
      BackColor       =   &H00FFFFFF&
      Caption         =   "in_file"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   5775
   End
End
Attribute VB_Name = "frmReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public Sub cmdBackOut_Click()
Dim strPass, SQL As String
Dim ret1, ret2, ret3, ret4, ret5, ret6, ret7, ret8, ret9

'20180814
Dim mainQry As String
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'20180814 - end

'20231106 - set the status of cmdBackOut button based on if a SH_Administrator
    If SH_Administrator = "Y" Then
        cmdBackOut.Enabled = True
    Else
        cmdBackOut.ToolTipText = "See a Surehit Administrator to back out a file."
        GoTo Only_Admins_Can_Backout
    End If
'20231106 - end

    strPass = InputBox("If you are sure that you want to PERMANENTLY back out " & lblRptData(1).Caption & _
        " file " & lblRptData(0).Caption & ".  Then enter the password below:")
    If strPass = "mooses" Then
        Screen.MousePointer = vbHourglass
        
        '20180814 - delete from Table_Provider_Frequency_Total by getting the key and totals we are about to delete.
         If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select a.bli_id, a.in_file_frequency from " & _
        " " & lblRptData(1).Caption & ".dbo.table_provider_frequency a " & _
        "  JOIN " & lblRptData(1).Caption & ".dbo.table_provider_frequency_total b ON a.bli_id = b.bli_id " & _
        " where In_File='" & lblRptData(0).Caption & "' " & _
        " group by a.bli_id, a.in_file_frequency  " & _
        "  "
        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close
        mainQry = "update " & lblRptData(1).Caption & ".dbo.table_provider_frequency_total " & _
        "set in_file_frequency = " & lblRptData(1).Caption & ".dbo.table_provider_frequency_total.in_file_frequency - '" & GOVTIN(1) & "'  " & _
        "where " & lblRptData(1).Caption & ".dbo.table_provider_frequency_total.bli_id =  '" & GOVTIN(0) & "' " & _
        " "

        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        'Stop

        GOVTIN.MoveNext
        Wend

        '20180814 - now lets delete from our history table where we have 0 counts
        mainQry = "delete from " & lblRptData(1).Caption & ".dbo.table_provider_frequency_total " & _
        "where " & lblRptData(1).Caption & ".dbo.table_provider_frequency_total.in_file_frequency = 0 " & _
        " "

        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        '20180814 - end
        
        '20220307 - delete from bli_claim_archive
        'mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
        'x = ExecuteSQL2(mainQry, spErr, sqlRow)
        'mainQry = "IF OBJECT_ID('*objectName*', 'U') IS NOT NULL
        'orig:  mainQry = "delete from " & lblRptData(1).Caption & ".dbo.bli_claim_archive " & _

        mainQry = "IF OBJECT_ID('" & lblRptData(1).Caption & ".dbo.bli_claim_archive', 'U') IS NOT NULL delete from " & lblRptData(1).Caption & ".dbo.bli_claim_archive " & _
        "where " & lblRptData(1).Caption & ".dbo.bli_claim_archive.file_id in " & _
        "(select File_ID from " & lblRptData(1).Caption & ".dbo.bli_claim " & _
        "where " & lblRptData(1).Caption & ".dbo.bli_claim.in_file = '" & lblRptData(0).Caption & "' )" & _
        " "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
        'now we need to delete from the claim file we joined to above
        'orig:  mainQry = "delete from " & lblRptData(1).Caption & ".dbo.bli_claim "
        
        mainQry = "IF OBJECT_ID('" & lblRptData(1).Caption & ".dbo.bli_claim', 'U') IS NOT NULL delete from " & lblRptData(1).Caption & ".dbo.bli_claim " & _
        "where in_file = '" & lblRptData(0).Caption & "' " & _
        " "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
        'now we need to delete from [BLI_Providers_Tracking_History]
        'orig:  mainQry = "delete from " & lblRptData(1).Caption & ".dbo.[BLI_Providers_Tracking_History] "
        
        mainQry = "IF OBJECT_ID('" & lblRptData(1).Caption & ".dbo.BLI_Providers_Tracking_History', 'U') IS NOT NULL delete from " & lblRptData(1).Caption & ".dbo.[BLI_Providers_Tracking_History] " & _
        "where in_file = '" & lblRptData(0).Caption & "' " & _
        " "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
        
        
        '20220307 - end
'Stop

                 
        '20180814 - delete from Table_Provider_Frequency
         SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.Table_Provider_Frequency WHERE In_File='" & lblRptData(0).Caption & "'"
         'x = shConn.Execute(SQL)
         x = ExecuteSQL2(SQL, spErr, sqlRow)
         
         If spErr Like "*does not exist*" Then spErr = ""
         
         
        '20180814
        
        '20160913 - delete from Table_Claim_Key
         SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.Table_Claim_Key WHERE InFile='" & lblRptData(0).Caption & "'"
            x = shConn.Execute(SQL)
        '20160913
        
        SQL = "DELETE FROM tbl_claims_count WHERE client_code='" & lblRptData(1).Caption & _
            "' AND file_name='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret1)
        SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.claims_count WHERE " & _
            "file_name='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret2)
        
        '20150309 - checking edi_networks_BLUE and edi_providers_BLUE if it's a BLUE file.
        If UCase(lblRptData(1).Caption) = "ACS158" Then
        SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.edi_networks_blue WHERE " & _
            "in_file='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret3)
        SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.edi_providers_blue WHERE " & _
            "in_file='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret4)

        End If 'end 20150309
        
         '20190916 - note: this is new to Universal update, it was just in UnitedAg implementation, it will delete from BLI_Key_Xref where the table exists, if not, it blanks the error
         '20190401 - delete from BLI_Xref table where it exists
         SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.BLI_Key_Xref WHERE In_File='" & lblRptData(0).Caption & "'"
         'x = ExecuteSQL2(SQL, spErr, sqlRow)
         x = shConn.Execute(SQL, ret10)
         
         If spErr Like "*does not exist*" Then spErr = ""
        '20190401/20190530
        '20190916 - end notes
        
        If lblRptData(1).Caption = "BENESYS_TROY" Then
        SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.BLI_Key_Xref WHERE " & _
            " In_file ='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret10)
        End If
        
        SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.edi_networks WHERE " & _
            "in_file='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret3)
        SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.edi_providers WHERE " & _
            "in_file='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret4)
        
        SQL = "DELETE FROM VirtualNetwork.dbo.edi_networks WHERE " & _
            "in_file='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret5)
        SQL = "DELETE FROM VirtualNetwork.dbo.edi_providers WHERE " & _
            "in_file='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret6)
        SQL = "DELETE FROM Process_Report WHERE client_code='" & lblRptData(1).Caption & _
            "' AND in_file='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret7)
        SQL = "DELETE FROM BLIerror WHERE client_code='" & lblRptData(1).Caption & _
            "' AND in_file='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret8)
        
        '20161025
        '20160607 20160421
        SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.Export_History WHERE " & _
            "in_file='" & lblRptData(0).Caption & "'"
        'x = shConn.Execute(SQL, ret4)
        x = shConn.Execute(SQL)
        '20160607 20160421
        '20161025
        
        '20161025
        '20160607
        If UCase(lblRptData(1)) = "ALLEGIANCE" Or UCase(lblRptData(1)) = "ADVANTEK" Then
        SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.LXBLICPV_History WHERE " & _
            "in_file='" & lblRptData(0).Caption & "'"
        'x = shConn.Execute(SQL, ret4)
        x = shConn.Execute(SQL)
        'Stop
        End If
        '20160607
        '20161025
        
        '20161025
        '20160607
        '20170227 / 20161227 - adding BAC to this as well
        ''20170316 - Adding PERFORMANCEHEALTH to this as well
        '20170725 - adding allegeant to this as well
        'If UCase(lblRptData(1)) = "PARAGON" Or UCase(lblRptData(1)) = "BAC" Or UCase(lblRptData(1)) = "PERFORMANCEHEALTH" Then
        '20171018 - adding IBA182_VBA to this as well
         If UCase(lblRptData(1)) = "PARAGON" Or UCase(lblRptData(1)) = "BAC" Or UCase(lblRptData(1)) = "PERFORMANCEHEALTH" Or UCase(lblRptData(1)) = "ALLEGEANT" Or UCase(STRCLIENT_CODE) = "IBA182_VBA" Then

        'If UCase(lblRptData(1)) = "PARAGON" Then
        SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.Claim_History WHERE " & _
            "in_file='" & lblRptData(0).Caption & "'"
        'x = shConn.Execute(SQL, ret4)
        x = shConn.Execute(SQL)
        'Stop
        End If
        '20160607
        '20161025
        
'20130122
'        SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.Claim_Dollars WHERE client='" & lblRptData(1).Caption & _
'            "' AND Filename='" & lblRptData(0).Caption & "'"
'        x = shConn.Execute(SQL, ret9)
'20190905 - added UNITEDAG
'20210317 - added Indecs
'20240918 - added Vault
        If UCase(lblRptData(1).Caption) = "KYH149" Or UCase(lblRptData(1).Caption) = "OGDEN" Or UCase(lblRptData(1).Caption) = "UNITEDAG" Or UCase(lblRptData(1).Caption) = "INDECS" Or UCase(lblRptData(1).Caption) = "VAULT" Then
        SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.Tin_List_No_Master_Rec WHERE " & _
            " In_file ='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret10)
        End If

        '20161025
        '20160607 20160511 - back out of WLT_PPO_History as well
        '20190905 - added UNITEDAG
        '20240918 - added Vault
        If UCase(lblRptData(1)) = "KYH149" Or UCase(lblRptData(1)) = "OGDEN" Or UCase(lblRptData(1).Caption) = "UNITEDAG" Or UCase(lblRptData(1).Caption) = "VAULT" Then
        SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.WLT_PPO_History WHERE " & _
            " In_file ='" & lblRptData(0).Caption & "'"
        x = shConn.Execute(SQL, ret10)
        End If
        '20160607 20160511
        '20161025
        
        If lblRptData(1).Caption = "ECB097" Then
             SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.NoName_EDI_Providers WHERE client_code='" & lblRptData(1).Caption & _
            "' AND in_file='" & lblRptData(0).Caption & "'"
            x = shConn.Execute(SQL)
        End If

        '20140915
        If UCase(lblRptData(1).Caption) = "JPFARLEY" Then
             SQL = "DELETE FROM " & lblRptData(1).Caption & ".dbo.RetePay_Providers WHERE in_file='" & lblRptData(0).Caption & "'"
            x = shConn.Execute(SQL)
        End If
        '20140915 - end

        If lblRptData(1).Caption = "PSE006" Then
             SQL = "UPDATE ExternalDBs.dbo.Combined_ALL_Providers SET Release_Flag='Not_Released' WHERE Release_Flag='" & Left(lblRptData(0).Caption, 20) & "'"
            x = shConn.Execute(SQL)
             SQL = "UPDATE ExternalDBs.dbo.Combined_ALL_Providers SET Changed_Rec='Y' WHERE Changed_Rec='" & lblRptData(0).Caption & "'"
            x = shConn.Execute(SQL)
        End If


        MsgBox ("You have deleted " & ret1 & " records from TBL_Claims_Count." & vbCrLf & _
                "You have deleted " & ret2 & " records from Client Claims_Count." & vbCrLf & _
                "You have deleted " & ret3 & " records from Client Networks." & vbCrLf & _
                "You have deleted " & ret4 & " records from Client Providers." & vbCrLf & _
                "You have deleted " & ret5 & " records from Virtual Networks." & vbCrLf & _
                "You have deleted " & ret6 & " records from Virtual Providers." & vbCrLf & _
                "You have deleted " & ret8 & " records from BLIerror." & vbCrLf & _
                "You have deleted " & ret7 & " records from Process_Reports.")
'                "You have deleted " & ret9 & " records from Claim_Dollars." & vbCrLf & _

        Screen.MousePointer = vbDefault
    Else
        MsgBox ("Incorrect password entered, no files backed out")
    End If
'20231106
Only_Admins_Can_Backout:
End Sub

Public Sub cmdClose_Click()
    Unload frmReport
End Sub

Public Sub cmdNext_Click()
    REPORT_curr = REPORT_curr + 1
    If REPORT_curr <= REPORT_rows Then
        rsReport.MoveNext
        Call ShowReport
    Else
        MsgBox ("This is the Last Record")
        REPORT_curr = REPORT_curr - 1
    End If

End Sub

Public Sub cmdPrevious_Click()
    REPORT_curr = REPORT_curr - 1
    If REPORT_curr >= 1 Then
        rsReport.MovePrevious
        Call ShowReport
    Else
        MsgBox ("This is the First Record")
        REPORT_curr = REPORT_curr + 1
    End If
End Sub

Public Sub cmdPrint_Click()
    frmReport.PrintForm
End Sub

Private Sub cmdShowErrors_Click()
    frmBLIerror.Show 1
End Sub

Private Sub cmdShowFiles_Click()
    frmListing.Show 1
End Sub

Private Sub Command1_Click()
    Dim fcnt As Integer
    Dim filly, willy As String
    Dim wdApp As Word.Application
    Set wdApp = New Word.Application

    SQL = "SELECT Client_Directory FROM Client where Client_Code = " & "'" & Trim(lblRptData(1).Caption) & "'"
    x = ExecuteSQL(SQL, rscol, rsmodal)
    willy = rscol(0, 0)

    wdApp.Documents.Add
    wdApp.Documents(1).Select


    fcnt = 0
    While fcnt < REPORT_cols + 1
        wdApp.Selection.TypeText Text:=frmReport.Label1(fcnt).Caption & ":  "
        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeText Text:=frmReport.lblRptData(fcnt).Caption
        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeParagraph
        fcnt = fcnt + 1
    Wend

    filly = willy & "\Rpt_" & frmReport.lblRptData(0).Caption & ".doc"
    wdApp.Documents(1).SaveAs (filly)
    wdApp.Documents(1).Close
    wdApp.Quit


End Sub

Public Sub Form_Activate()
    If failFrmReport = 1 Then
        Unload frmReport
        failFrmReport = 13
    End If
End Sub

Public Sub Form_Load()
Dim SQL As String

    '20231106 - set the status of cmdBackOut button based on if a SH_Administrator
    If SH_Administrator = "Y" Then
        cmdBackOut.Enabled = True
    Else
        cmdBackOut.ToolTipText = "See a Surehit Administrator to back out a file."
    End If
    '20231106 - end


    'djs - 20090824 - changed 80 to 300 below.  This is number or reports you can go back to view.
    If ChooseClient = "All" Then
        SQL = "SELECT TOP 300 * FROM Process_Report ORDER BY add_date DESC"
    Else
        SQL = "SELECT TOP 300 * FROM Process_Report WHERE (client_code = '" & ChooseClient & "') ORDER BY add_date DESC"
    End If
    Set rsReport = New ADODB.Recordset
    rsReport.Open SQL, shConn, adOpenStatic, adLockOptimistic

    REPORT_rows = rsReport.RecordCount
    If REPORT_rows > 0 Then
        REPORT_curr = 1
        rsReport.MoveFirst
        Call ShowReport
        failFrmReport = 13
    Else
        MsgBox ("No Reports Ready to View")
        failFrmReport = 1
    End If
End Sub



