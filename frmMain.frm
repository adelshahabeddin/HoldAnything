VERSION 5.00
Begin VB.Form frmMain 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SureHit Slim     (version 1.00)"
   ClientHeight    =   9210
   ClientLeft      =   -15
   ClientTop       =   375
   ClientWidth     =   11985
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   9210
   ScaleWidth      =   11985
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtLocationPath 
      Height          =   375
      Left            =   6480
      TabIndex        =   46
      Text            =   "Paste Your Directory Here and click Select All Files"
      Top             =   6240
      Width           =   5055
   End
   Begin VB.CommandButton cmdSelectAll 
      Caption         =   "Select All Files"
      Height          =   735
      Left            =   6240
      TabIndex        =   45
      Top             =   7800
      Width           =   735
   End
   Begin VB.CommandButton cmdKickoffAlt 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Alternate Kick Off"
      Height          =   375
      Left            =   5640
      MaskColor       =   &H00C0FFFF&
      Style           =   1  'Graphical
      TabIndex        =   44
      ToolTipText     =   $"frmMain.frx":0000
      Top             =   8640
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CheckBox Check2 
      Caption         =   "Check2"
      Height          =   255
      Left            =   9360
      TabIndex        =   41
      Top             =   240
      Width           =   255
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Check1"
      Height          =   255
      Left            =   6480
      TabIndex        =   39
      Top             =   840
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.CommandButton cmdWeb 
      Caption         =   "Surehit Viewer"
      Height          =   375
      Left            =   9960
      TabIndex        =   38
      Top             =   8640
      Width           =   1575
   End
   Begin VB.CommandButton cmdProcRpt 
      Caption         =   "Process Rpts"
      Height          =   375
      Left            =   7440
      TabIndex        =   37
      Top             =   8640
      Width           =   1815
   End
   Begin VB.CommandButton cmdOutbound 
      Caption         =   "View Last Outbound"
      Height          =   375
      Left            =   7680
      TabIndex        =   36
      Top             =   7440
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.CommandButton cmdSecondary 
      Caption         =   "View Last Secondary"
      Height          =   375
      Left            =   7680
      TabIndex        =   35
      Top             =   6960
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.CommandButton cmdInbound 
      Caption         =   "View Last Inbound"
      Height          =   375
      Left            =   7680
      TabIndex        =   34
      Top             =   6480
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "Exit"
      Height          =   375
      Left            =   9960
      TabIndex        =   27
      Top             =   8160
      Width           =   1575
   End
   Begin VB.TextBox txtInput 
      Height          =   285
      Left            =   240
      TabIndex        =   26
      Top             =   7560
      Visible         =   0   'False
      Width           =   5535
   End
   Begin VB.CommandButton cmdKickoff 
      Caption         =   "Kick Off"
      Height          =   375
      Left            =   7440
      TabIndex        =   5
      Top             =   8160
      Width           =   1815
   End
   Begin VB.FileListBox File1 
      Height          =   2040
      Left            =   6480
      MultiSelect     =   2  'Extended
      TabIndex        =   4
      Top             =   3840
      Width           =   5055
   End
   Begin VB.DirListBox Dir1 
      Height          =   1665
      Left            =   6480
      TabIndex        =   3
      Top             =   2040
      Width           =   5055
   End
   Begin VB.DriveListBox Drive1 
      Height          =   315
      Left            =   6480
      TabIndex        =   2
      Top             =   1560
      Width           =   5055
   End
   Begin VB.ListBox lstFileList 
      BeginProperty Font 
         Name            =   "Microsoft Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4545
      ItemData        =   "frmMain.frx":0089
      Left            =   6480
      List            =   "frmMain.frx":008B
      TabIndex        =   43
      Top             =   1560
      Visible         =   0   'False
      Width           =   5295
   End
   Begin VB.Label lblFileOfFile 
      Caption         =   "File Tracker"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8400
      TabIndex        =   42
      Top             =   1200
      Width           =   1935
   End
   Begin VB.Label Label2 
      Caption         =   "Stop to View Names (all files)"
      Height          =   255
      Left            =   6840
      TabIndex        =   40
      Top             =   840
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.Label lblExpFile2 
      Height          =   255
      Left            =   1560
      TabIndex        =   33
      Top             =   8040
      Visible         =   0   'False
      Width           =   4335
   End
   Begin VB.Label lblExpFile1 
      Height          =   255
      Left            =   1560
      TabIndex        =   32
      Top             =   7680
      Visible         =   0   'False
      Width           =   4335
   End
   Begin VB.Label lblExport2 
      Caption         =   "Export2:"
      Height          =   255
      Left            =   120
      TabIndex        =   31
      Top             =   8040
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label lblExport1 
      Caption         =   "Export1:"
      Height          =   255
      Left            =   120
      TabIndex        =   30
      Top             =   7680
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label lblClientCode 
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   11.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   29
      Top             =   840
      Width           =   2055
   End
   Begin VB.Label Label1 
      Caption         =   "Current File:"
      Height          =   255
      Left            =   120
      TabIndex        =   28
      Top             =   1320
      Width           =   975
   End
   Begin VB.Label lblStep 
      Caption         =   "Check for Data Errors"
      Height          =   615
      Index           =   15
      Left            =   600
      TabIndex        =   25
      Top             =   6840
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Not Used"
      Height          =   615
      Index           =   14
      Left            =   3600
      TabIndex        =   24
      Top             =   6840
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Export Providers"
      Height          =   615
      Index           =   13
      Left            =   3600
      TabIndex        =   23
      Top             =   6120
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Populate BLI Key to Claims File"
      Height          =   615
      Index           =   12
      Left            =   3600
      TabIndex        =   22
      Top             =   5400
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Specialty Codes Cross Reference"
      Height          =   615
      Index           =   11
      Left            =   3600
      TabIndex        =   21
      Top             =   4680
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "PPO Acronym Cross Reference"
      Height          =   615
      Index           =   10
      Left            =   3600
      TabIndex        =   20
      Top             =   3960
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Check and Update Virtual DB"
      Height          =   615
      Index           =   9
      Left            =   3600
      TabIndex        =   19
      Top             =   3240
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Check and Update Client DB"
      Height          =   615
      Index           =   8
      Left            =   3600
      TabIndex        =   18
      Top             =   2520
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Check External Database"
      Height          =   615
      Index           =   7
      Left            =   3600
      TabIndex        =   17
      Top             =   1800
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Populate Secondary"
      Height          =   615
      Index           =   6
      Left            =   600
      TabIndex        =   16
      Top             =   6120
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Create BLI Key"
      Height          =   615
      Index           =   5
      Left            =   600
      TabIndex        =   15
      Top             =   5400
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Degree Cross Reference"
      Height          =   615
      Index           =   4
      Left            =   600
      TabIndex        =   14
      Top             =   4680
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Parsing and Keyword Update"
      Height          =   615
      Index           =   3
      Left            =   600
      TabIndex        =   13
      Top             =   3960
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Address Validation"
      Height          =   615
      Index           =   2
      Left            =   600
      TabIndex        =   12
      Top             =   3240
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Import Records"
      Height          =   615
      Index           =   1
      Left            =   600
      TabIndex        =   11
      Top             =   2520
      Width           =   2535
   End
   Begin VB.Label lblStep 
      Caption         =   "Unwrap File"
      Height          =   615
      Index           =   0
      Left            =   600
      TabIndex        =   10
      Top             =   1800
      Width           =   2535
   End
   Begin VB.Label lblFileListHdr 
      Caption         =   "Input File List:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6600
      TabIndex        =   9
      Top             =   1200
      Visible         =   0   'False
      Width           =   2895
   End
   Begin VB.Label lblFileList 
      BorderStyle     =   1  'Fixed Single
      Height          =   4575
      Left            =   6480
      TabIndex        =   8
      Top             =   1560
      Visible         =   0   'False
      Width           =   3975
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblInFile 
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   9.75
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1080
      TabIndex        =   7
      Top             =   1320
      Visible         =   0   'False
      Width           =   5295
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   15
      Left            =   240
      Top             =   6840
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   14
      Left            =   3360
      Top             =   6840
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   13
      Left            =   3360
      Top             =   6120
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   12
      Left            =   3360
      Top             =   5400
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   11
      Left            =   3360
      Top             =   4680
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   10
      Left            =   3360
      Top             =   3960
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   9
      Left            =   3360
      Top             =   3240
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   8
      Left            =   3360
      Top             =   2520
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   7
      Left            =   3360
      Top             =   1800
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   6
      Left            =   240
      Top             =   6120
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   5
      Left            =   240
      Top             =   5400
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   4
      Left            =   240
      Top             =   4680
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   3
      Left            =   240
      Top             =   3960
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   2
      Left            =   240
      Top             =   3240
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   1
      Left            =   240
      Top             =   2520
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Checky 
      Height          =   195
      Index           =   0
      Left            =   240
      Top             =   1800
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Label lblDestination 
      Caption         =   "Choose Unwrapped File Folder:"
      Height          =   255
      Left            =   6480
      TabIndex        =   6
      Top             =   5400
      Width           =   2415
   End
   Begin VB.Label lblImport 
      Caption         =   "Choose File(s) to Import:"
      Height          =   255
      Left            =   6480
      TabIndex        =   1
      Top             =   1200
      Width           =   2655
   End
   Begin VB.Label lblTitle 
      Alignment       =   2  'Center
      Caption         =   "SureHit Slim 1.70.01"
      BeginProperty Font 
         Name            =   "Comic Sans MS"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   9255
   End
   Begin VB.Menu mnuTop 
      Caption         =   "Extra"
      Visible         =   0   'False
      Begin VB.Menu mnuRefresh 
         Caption         =   "Refresh"
      End
      Begin VB.Menu mnuExplore 
         Caption         =   "Explore"
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdEnd_Click()
    Unload frmMain
End Sub

Private Sub cmdInbound_Click()
    viewTable = "Inbound_EDI_Providers"
    frmViewer.Show 1
End Sub



Private Sub cmdKickoff_Click()
'20250611 - this program is saved and compiled now as the live Universal version.  There was no code changes.
'20250603 - this program is saved and compiled just for ArrayHealth.  We will make it for universal after ArrayHealth kinks get worked out.

'20250303 - made UHA logic live in the Universal program.  This is making this program live.
'this was to be able to add a 3rd network of PRIME (search for PRIME)
'coded around 20250211, and tested throught the month.

'20240524 - purpose of this update is to apply tracking of user logins.  This was a SOC request. #SOCREQ

'20240502 - save was made after opening on RDS02.
'20200402 - this save was made to confirm the Universal Program.
'This has the ACS dup office logic in place from 201912 and is merged in
'with the pre-existing universal program.

'20231106 - we want to disable the backout button except for certain users.  SH_Administrator

'20120711 - djs - make i something that it really is.
'Dim i,
'this is now called integerOfFileSelected

'20200506 - begin coding for UAG_Portal_NPI_TIN_Addr table for UnitedAg
'20200602 - Live implementation for UAG, UHA (CLMWR request), ShastaAdmin error accomodation, enhanced error reporting.
'20200604 - notation for bit bucket update.
'20220112 - coding for UHA CLMDC, like CLMWR, slightly different
'20200629 - adjuste the retepay update to allow the first char for the middle init.  We had truncation issue.
Dim cntSecondary1 As Integer
Dim mainQry, strUpdateQry, strTemp As String

'20201223 - attempting to declare our new Address Validation #WinBook logic at the beginning
'Public myValidator As Object
'20211208 - commenting out our original ComAddressValidator - now we are bypassing the PO BOX STE Dept special address handling
'Set myValidator = CreateObject("AddressValidationCom.ComAddressValidator")
'Set myValidator = CreateObject("AddressValidationCom2.ComAddressValidator2")
'20220117
'Set myValidator = CreateObject("AddressValidationCom2_0_20.ComAddressValidator2")
'20220517
'Set myValidator = CreateObject("AddressValidationCom2_0_21.ComAddressValidator2")
'20220721
'Set myValidator = CreateObject("AddressValidationCom2_0_23.ComAddressValidator2")
'20230612 - we are now using ZipService
'Set myValidator = CreateObject("AddressValidationCom2_0_24.ComAddressValidator2")
'20230630 - new address valdation call (not cycle-o just yet)
'Set myValidator = CreateObject("AddressValidationCom2_0_25.ComAddressValidator2")
'20230816 (going live 20230817) - new address valdation call (Cycle-O)
'Set myValidator = CreateObject("AddressValidationCom2_3_0.ComAddressValidator2")
'20231102
'Set myValidator = CreateObject("AddressValidationCom2_4_0.ComAddressValidator2")
'20241104
Set myValidator = CreateObject("AddressValidationCom2_6_0.ComAddressValidator2")

'20201214
'GoTo WeAreJustDoingZip4



spErr = ""
spCount = 0
sqlRow = 0



Call frmMain_update1

'shConn.Execute "TRUNCATE TABLE " & STRCLIENT_CODE & ".dbo.Chekka"

'20120711 - orig
'For i = 0 To File1.ListCount - 1
'    If File1.Selected(i) Then
'end 20120711 - orig

For integerOfFileSelected = 0 To File1.ListCount - 1
    If File1.Selected(integerOfFileSelected) Then

Call frmMain_update2

'20160824 - request from Genine - alert user they are running Advantek, and this is not the right program
If UCase(frmMain.Dir1) Like "*ADVANTEK*" Then
'20220801 - comment this out
'MsgBox "It looks like you are trying to run Advantek in the Universal Program.  Please run Advantek in the latest Adventek - V4R1 program.  Program will now quit.", vbOKOnly, "Not in here you don't!"
'       Screen.MousePointer = vbDefault
'       integerOfFileSelected = File1.ListCount - 1
'Exit Sub
End If
'20160824 - end
'20170328 - request from Genine - alert user they are running EBMS, and this is not the right program
If UCase(frmMain.Dir1) Like "*EBMS*" Then
MsgBox "It looks like you are trying to run EBMS in the Universal Program.  Please run EBMS in the latest Universal - EBMS program.  Program will now quit.", vbOKOnly, "Not in here you don't!"
       Screen.MousePointer = vbDefault
       integerOfFileSelected = File1.ListCount - 1
Exit Sub
End If
'20170328 - end

'20170731
StartTime1 = Now
'20170731

Call openAndReadWriteFile
        If Len(spErr) > 0 Then GoTo SP_SQL_Error

Call frmMain_update3
'20170731
EndTime1 = Now
StartTime2 = Now
'20170731

Call ImportData


'Call FA_85_same_if_missing

'need to acct for SP_SQL_Err and Import_Failed.
        If Len(spErr) > 0 Then GoTo SP_SQL_Error
        If strImportFailed = "Y" Then GoTo Import_Failed

'20231016 - going live
If flgVBAoverwriteLocNameAddrWithBill = "Y" Then
    Call VBAoverwriteLocNameAddrWithBill
End If
'20231016

'20200506 - begin UnitedAg UAG_Portal_NPI_TIN_Addr logic
Dim rsUnitedAgPortal As New ADODB.Recordset
If UCase(STRCLIENT_CODE) = "UNITEDAG" Then
        SQL = "SELECT [Client_Code], isnull([Bill_Tin],space(0)), isnull([Bill_NPI],space(0)), isnull([Bill_Name],space(0)), " & _
        "isnull([In_Addr1],space(0)), isnull([In_Addr2],space(0)), isnull([In_City],space(0)),isnull([In_State],space(0)), isnull([In_Zip],space(0)), " & _
        "isnull([Out_Addr1],space(0)), isnull([Out_Addr2],space(0)), isnull([Out_City],space(0)),isnull([Out_State],space(0)), isnull([Out_Zip],space(0)), " & _
        "isnull([BLI_Key],space(0)) " & _
        "FROM " & STRCLIENT_CODE & ".dbo.UAG_Portal_NPI_TIN_Addr WHERE client_code = '" & STRCLIENT_CODE & "'"
    
    If rsUnitedAgPortal.State = 1 Then rsUnitedAgPortal.Close

    rsUnitedAgPortal.Open SQL, shConn, adOpenStatic, adLockOptimistic

    While Not rsUnitedAgPortal.EOF
    
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET "
        
'start of our fields to be updated
'we will have to do BLIKey at the end, after the key is created
       Select Case Len(rsUnitedAgPortal(9))
            Case Is > 0
                'If Len(rsUnitedAgPortal(9)) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    'SQLupdate = SQLupdate & " and [85_Last_Org] = '" & rsUnitedAgPortal(3) & "' "
                    sqlupdate = " [85_Addr1] = '" & rsUnitedAgPortal(9) & "' "
                'Else
                '    If Len(rsUnitedAgPortal(3)) > 0 And Len(SQLwhere) = 0 Then
                '        SQLwhere = SQL & " where [85_Last_org] = '" & rsUnitedAgPortal(3) & "' "
                '    End If
                'End If
            Case Else
                'bla = bla
        End Select
        
       Select Case Len(rsUnitedAgPortal(10))
            Case Is > 0
                If Len(rsUnitedAgPortal(10)) > 0 And Len(sqlupdate) > 0 Then
                sqlupdate = sqlupdate & " , [85_Addr2] = '" & rsUnitedAgPortal(10) & "' "
                    'SQLupdate = " [85_Addr2] = '" & rsUnitedAgPortal(10) & "' "
                ElseIf Len(rsUnitedAgPortal(10)) > 0 And Len(sqlupdate) = 0 Then
                        sqlupdate = " [85_Addr2] = '" & rsUnitedAgPortal(10) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
        
       Select Case Len(rsUnitedAgPortal(11))
            Case Is > 0
                If Len(rsUnitedAgPortal(11)) > 0 And Len(sqlupdate) > 0 Then
                sqlupdate = sqlupdate & " , [85_City] = '" & rsUnitedAgPortal(11) & "' "
                    'SQLupdate = " [85_Addr2] = '" & rsUnitedAgPortal(10) & "' "
                ElseIf Len(rsUnitedAgPortal(11)) > 0 And Len(sqlupdate) = 0 Then
                        sqlupdate = " [85_City] = '" & rsUnitedAgPortal(11) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
        
        Select Case Len(rsUnitedAgPortal(12))
            Case Is > 0
                If Len(rsUnitedAgPortal(12)) > 0 And Len(sqlupdate) > 0 Then
                sqlupdate = sqlupdate & " , [85_State] = '" & rsUnitedAgPortal(12) & "' "
                    'SQLupdate = " [85_Addr2] = '" & rsUnitedAgPortal(10) & "' "
                ElseIf Len(rsUnitedAgPortal(12)) > 0 And Len(sqlupdate) = 0 Then
                        sqlupdate = " [85_State] = '" & rsUnitedAgPortal(12) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
        
        Select Case Len(rsUnitedAgPortal(13))
            Case Is > 0
                If Len(rsUnitedAgPortal(13)) > 0 And Len(sqlupdate) > 0 Then
                sqlupdate = sqlupdate & " , [85_Zip] = '" & rsUnitedAgPortal(13) & "' "
                    'SQLupdate = " [85_Addr2] = '" & rsUnitedAgPortal(10) & "' "
                ElseIf Len(rsUnitedAgPortal(13)) > 0 And Len(sqlupdate) = 0 Then
                        sqlupdate = " [85_Zip] = '" & rsUnitedAgPortal(13) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
'start of our where clause
        Select Case Len(rsUnitedAgPortal(1))
            Case Is > 0
                If Len(rsUnitedAgPortal(1)) > 0 Then 'And Len(rsUnitedAgPortal(2)) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    'SQLWhere = SQL & " where [85_SSN_TIN] = '" & rsUnitedAgPortal(1) & "' " '  And [85_NPI] = " '" & rsUnitedAgPortal(2) & "' "
                    sqlwhere = " where [85_SSN_TIN] = '" & rsUnitedAgPortal(1) & "' " '  And [85_NPI] = " '" & rsUnitedAgPortal(2) & "' "
                'ElseIf Len(rsUnitedAgPortal(1)) > 0 And Len(rsUnitedAgPortal(2)) = 0 Then
                '        SQLWhere = SQL & " where [85_SSN_TIN] = '" & rsUnitedAgPortal(1) & "' "
                '    'End If
                'ElseIf Len(rsUnitedAgPortal(1)) = 0 And Len(rsUnitedAgPortal(2)) < 0 Then
                '        SQLWhere = SQL & " where [85_NPI] = '" & rsUnitedAgPortal(2) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
        
       'npi start
        Select Case Len(rsUnitedAgPortal(2))
            Case Is > 0
                If Len(rsUnitedAgPortal(2)) > 0 And Len(sqlwhere) > 0 Then  'And Len(rsUnitedAgPortal(2)) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    'SQLWhere = SQL & " where [85_SSN_TIN] = '" & rsUnitedAgPortal(1) & "' " And [85_NPI] = " '" & rsUnitedAgPortal(2) & "' "
                    sqlwhere = sqlwhere & " And [85_NPI] = '" & rsUnitedAgPortal(2) & "' "
                
                'ElseIf Len(rsUnitedAgPortal(2)) > 0 And Len(rsUnitedAgPortal(2)) = 0 Then
                    ElseIf Len(rsUnitedAgPortal(2)) > 0 And Len(sqlwhere) = 0 Then
                    
                        sqlwhere = " where [85_NPI] = '" & rsUnitedAgPortal(2) & "' "
                    'End If
                'ElseIf Len(rsUnitedAgPortal(1)) = 0 And Len(rsUnitedAgPortal(2)) < 0 Then
                 '       SQLwhere = SQL & " where [85_NPI] = '" & rsUnitedAgPortal(2) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
       'npi end
        
       Select Case Len(rsUnitedAgPortal(3))
            Case Is > 0
                If Len(rsUnitedAgPortal(3)) > 0 And Len(sqlwhere) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    sqlwhere = sqlwhere & " and [85_Last_Org] = '" & rsUnitedAgPortal(3) & "' "
                ElseIf Len(rsUnitedAgPortal(3)) > 0 And Len(sqlwhere) = 0 Then
                    sqlwhere = " where [85_Last_org] = '" & rsUnitedAgPortal(3) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
        
       Select Case Len(rsUnitedAgPortal(4))
            Case Is > 0
                If Len(rsUnitedAgPortal(4)) > 0 And Len(sqlwhere) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    sqlwhere = sqlwhere & " and [85_Addr1] = '" & rsUnitedAgPortal(4) & "' "
                ElseIf Len(rsUnitedAgPortal(4)) > 0 And Len(sqlwhere) = 0 Then
                    sqlwhere = " where [85_Addr1] = '" & rsUnitedAgPortal(4) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
        
       Select Case Len(rsUnitedAgPortal(5))
            Case Is > 0
                If Len(rsUnitedAgPortal(5)) > 0 And Len(sqlwhere) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    sqlwhere = sqlwhere & " and [85_Addr2] = '" & rsUnitedAgPortal(5) & "' "
                ElseIf Len(rsUnitedAgPortal(5)) > 0 And Len(sqlwhere) = 0 Then
                        sqlwhere = " where [85_Addr2] = '" & rsUnitedAgPortal(5) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
        
       Select Case Len(rsUnitedAgPortal(6))
            Case Is > 0
                If Len(rsUnitedAgPortal(6)) > 0 And Len(sqlwhere) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    sqlwhere = sqlwhere & " and [85_City] = '" & rsUnitedAgPortal(6) & "' "
                ElseIf Len(rsUnitedAgPortal(6)) > 0 And Len(sqlwhere) = 0 Then
                        sqlwhere = " where [85_City] = '" & rsUnitedAgPortal(6) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
                
       Select Case Len(rsUnitedAgPortal(7))
            Case Is > 0
                If Len(rsUnitedAgPortal(7)) > 0 And Len(sqlwhere) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    sqlwhere = sqlwhere & " and [85_State] = '" & rsUnitedAgPortal(7) & "' "
                ElseIf Len(rsUnitedAgPortal(7)) > 0 And Len(sqlwhere) = 0 Then
                        sqlwhere = " where [85_State] = '" & rsUnitedAgPortal(7) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
                
       Select Case Len(rsUnitedAgPortal(8))
            Case Is > 0
                If Len(rsUnitedAgPortal(8)) > 0 And Len(sqlwhere) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    sqlwhere = sqlwhere & " and [85_Zip] = '" & rsUnitedAgPortal(8) & "' "
                ElseIf Len(rsUnitedAgPortal(8)) > 0 And Len(sqlwhere) = 0 Then
                        sqlwhere = " where [85_Zip] = '" & rsUnitedAgPortal(8) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
                
        SQL = SQL & sqlupdate & sqlwhere
        
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        rsUnitedAgPortal.MoveNext
    Wend
    
End If
'20200506 - end UnitedAg UAG_Portal_NPI_TIN_Addr logic

'20171128
Dim rsOverwrite As New ADODB.Recordset
        SQL = "SELECT client, isnull(field1,space(0)), isnull(value1,space(0)), isnull(field2,space(0)), isnull(value2,space(0)), " & _
        "isnull(field3,space(0)), isnull(value3,space(0)),isnull(field4,space(0)), isnull(value4,space(0)), isnull(field5,space(0)), isnull(value5,space(0)),criteria " & _
        "FROM Change_inbound_Default WHERE client='" & STRCLIENT_CODE & "'"
        
        If rsOverwrite.State = 1 Then rsOverwrite.Close
        
        rsOverwrite.Open SQL, shConn, adOpenStatic, adLockOptimistic
    While Not rsOverwrite.EOF
            SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & rsOverwrite(1) & "='" & rsOverwrite(2) & "' "
        If Len(rsOverwrite(3)) > 0 Then
            SQL = SQL & ", " & rsOverwrite(3) & "='" & rsOverwrite(4) & "' "
        End If
        If Len(rsOverwrite(5)) > 0 Then
            SQL = SQL & ", " & rsOverwrite(5) & "='" & rsOverwrite(6) & "' "
        End If
        If Len(rsOverwrite(7)) > 0 Then
            SQL = SQL & ", " & rsOverwrite(7) & "='" & rsOverwrite(8) & "' "
        End If
        If Len(rsOverwrite(9)) > 0 Then
            SQL = SQL & ", " & rsOverwrite(9) & "='" & rsOverwrite(10) & "' "
        End If
        SQL = SQL & "WHERE " & rsOverwrite(11)
        
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        rsOverwrite.MoveNext
    Wend
    
'20171128

'20230818 - we want to do new key export for ACS dental files, so we want the 77 to be the important office if present:
If UCase(STRCLIENT_CODE) = "ACS158" And Left(Right(GS_8, 5), 3) = "224" Then
        'iret = ExecuteSP("Create_New_BLIKey_Loc_FAC_Office" & "'" & strDB & "'", spErr)
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_last_org] = FA_Last_Org " & _
              " "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20230818 - end

'20210201
'we have run into cases where the address comes in as BVLD instead of BLVD, giving us a validated address with a suite # BVLD
SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_Addr1] = replace([85_Addr1], 'BVLD', 'BLVD') " & _
    "where [85_Addr1] like '% BVLD%'"
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_Addr2] = replace([85_Addr2], 'BVLD', 'BLVD') " & _
    "where [85_Addr2] like '% BVLD%'"
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [FA_Addr1] = replace([FA_Addr1], 'BVLD', 'BLVD') " & _
    "where [FA_Addr1] like '% BVLD%'"
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [FA_Addr2] = replace([FA_Addr2], 'BVLD', 'BLVD') " & _
    "where [FA_Addr2] like '% BVLD%'"
x = ExecuteSQL2(SQL, spErr, sqlRow)

'billing

'billing - this method works
SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL SET [BillingAddress1] = replace([BillingAddress1], 'BVLD', 'BLVD') " & _
      "where [BillingAddress1] like '% BVLD%' " & _
      "and (EXISTS (SELECT * " & _
      "From INFORMATION_SCHEMA.Tables " & _
      "WHERE TABLE_SCHEMA = 'dbo' " & _
      "AND  TABLE_NAME = 'inbound_edi_providers_SHL')) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
If spErr Like "*Invalid object name*" Then
    spErr = ""
End If
'removing the "use " & STRCLIENT_CODE & " " at the beginning of the query

SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL SET [BillingAddress2] = replace([BillingAddress2], 'BVLD', 'BLVD') " & _
      "where [BillingAddress2] like '% BVLD%' " & _
      "and (EXISTS (SELECT * " & _
      "From INFORMATION_SCHEMA.Tables " & _
      "WHERE TABLE_SCHEMA = 'dbo' " & _
      "AND  TABLE_NAME = 'inbound_edi_providers_SHL')) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
If spErr Like "*Invalid object name*" Then
    spErr = ""
End If

'payto
SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL SET [PayToAddress1] = replace([PayToAddress1], 'BVLD', 'BLVD') " & _
      "where [PayToAddress1] like '% BVLD%' " & _
      "and (EXISTS (SELECT * " & _
      "From INFORMATION_SCHEMA.Tables " & _
      "WHERE TABLE_SCHEMA = 'dbo' " & _
      "AND  TABLE_NAME = 'inbound_edi_providers_SHL')) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
If spErr Like "*Invalid object name*" Then
    spErr = ""
End If

SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL SET [PayToAddress2] = replace([PayToAddress2], 'BVLD', 'BLVD') " & _
      "where [PayToAddress2] like '% BVLD%' " & _
      "and (EXISTS (SELECT * " & _
      "From INFORMATION_SCHEMA.Tables " & _
      "WHERE TABLE_SCHEMA = 'dbo' " & _
      "AND  TABLE_NAME = 'inbound_edi_providers_SHL')) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
If spErr Like "*Invalid object name*" Then
    spErr = ""
End If

'Location
SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL SET [LocationAddress1] = replace([LocationAddress1], 'BVLD', 'BLVD') " & _
      "where [LocationAddress1] like '% BVLD%' " & _
      "and (EXISTS (SELECT * " & _
      "From INFORMATION_SCHEMA.Tables " & _
      "WHERE TABLE_SCHEMA = 'dbo' " & _
      "AND  TABLE_NAME = 'inbound_edi_providers_SHL')) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
If spErr Like "*Invalid object name*" Then
    spErr = ""
End If

SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL SET [LocationAddress2] = replace([LocationAddress2], 'BVLD', 'BLVD') " & _
      "where [LocationAddress2] like '% BVLD%' " & _
      "and (EXISTS (SELECT * " & _
      "From INFORMATION_SCHEMA.Tables " & _
      "WHERE TABLE_SCHEMA = 'dbo' " & _
      "AND  TABLE_NAME = 'inbound_edi_providers_SHL')) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
If spErr Like "*Invalid object name*" Then
    spErr = ""
End If
'20210201 - end




'20130827 - benesys - update ppos
Call Benesys_xref_ppos_on_import
'20130827 - end

Call Check_unmatched_ppos_on_import
If flgIgnoreT1 = "Y" Then
    Call Check_unmatched_ppos_on_import_Benesys
End If
'20130523 - if we skipped the file due to unmatched PPOs then we need to call to skip to next file.
If flgAbort = "S" Then
flgAbort = ""
GoTo NextFile:
'GoTo SkippedDuplicateFile
End If
If flgAbort = "E" Then
'flgAbort = ""
GoTo NextFile:
'GoTo SkippedDuplicateFile
End If
'20130523 - end

' check stuff
'20110908 - would appear we dont need this. This was an EBS thing.
'mainQry = "DELETE FROM ExternalDBs.dbo.Combined_All_Providers WHERE In_File='" & inputFile & "'"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'If Len(spErr) > 0 Then GoTo SP_SQL_Error

'20131120 - these were here, moving to after we update the names, to make sure we only use the 82 NPI when we
'are keeping the 82 Name
'Call Update_85_NPI_with_82_NPI
'
'Call Populate_Specs_on_import
'20131120 - done with comment and move

'20140117
Call PSE_xref_ppos_on_import

Call InboundCounts '20110913 - not too sure why we get the counts so many times.
'need to confirm diff in counts w/ PPO Routing flag.
Call frmMain_inbound_counts

'20121004 - djs - if there was a duplicate file being processed, we need to go to next.
If flgDuplicateFileDetected = "Y" Then
 GoTo SkippedDuplicateFile
End If
'end 20121004

'20170731
EndTime2 = Now
StartTime3 = Now
'20170731

'********ULL018***********************
' if there are multiple claims under one NM1*85, remove the 82 name data and use the 85 name if all 82s are NOT the same
If STRCLIENT_CODE = "ULL018" Then
    mainQry = "update inbound_edi_providers set [82_last_org]=space(0),[82_First]=space(0),[82_middle]=space(0),[82_prefix]=space(0),[82_suffix]=space(0) " & _
        "where nm185_pos in " & _
        "(select nm185_pos from " & _
        "(select nm185_pos from inbound_edi_providers where nm185_pos in " & _
        "(select nm185_pos from inbound_edi_providers group by nm185_pos,[82_last_org],[82_First] " & _
        "having count(*)>1)group by nm185_pos,[82_last_org],[82_First]) a " & _
        "group by nm185_pos having count(*)>1)"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    If Len(spErr) > 0 Then GoTo SP_SQL_Error
End If
'******** end ULL018 ***********************

'20110909 - why do we need this?  we are not doing anything with it.
'        mainQry = "select count([85_ID_CODE_QUAL]) FROM inbound_edi_providers where [85_ID_CODE_QUAL]='XX'"
'        x = ExecuteSQL(mainQry, rscol, rsmodal)

Call Populate_Bill_Street
        If Len(spErr) > 0 Then GoTo SP_SQL_Error
        txtInput.Visible = True

'20121016V - DJS - call to hit offices vs office_xref table.
Call Office_hit_Office_Xref_table

'20140109
Call Tin_Addr_Switch
'20140109 - end

Call Tin_Office_Addr_Xref

'20130614 - moved up here
Call Address_hit_Address_Xref_table

'20150225
'Call Populate_Bill_Street
'        If Len(spErr) > 0 Then GoTo SP_SQL_Error
'        txtInput.Visible = True
'20150225

'20160825 - paragon logic
'20160712 - paragon, do payto address first
'If UCase(STRCLIENT_CODE) = "PARAGON" Then
'20170227 / 20161227 - adding BAC to this as well
'20170316 - Adding PERFORMANCEHEALTH to this as well
'20170725 - Adding Allegeant to this as well
'If UCase(STRCLIENT_CODE) = "PARAGON" Or UCase(STRCLIENT_CODE) = "BAC" Or UCase(STRCLIENT_CODE) = "PERFORMANCEHEALTH" Then
'20171018 - adding IBA182_VBA to this as well
If UCase(STRCLIENT_CODE) = "PARAGON" Or UCase(STRCLIENT_CODE) = "BAC" Or UCase(STRCLIENT_CODE) = "PERFORMANCEHEALTH" Or UCase(STRCLIENT_CODE) = "ALLEGEANT" Or UCase(STRCLIENT_CODE) = "IBA182_VBA" Then
    
    mainQry = "UPDATE i SET i.ZP4_Addr1 = '', i.ZP4_Leftovers = '', i.ZP4_Addr2 = '', " & _
        "i.ZP4_City = '', i.ZP4_State = '', i.ZP4_Zip = '', i.ZP4_Zip4 = '' , i.ZP4_County = '', i.ZP4_DPVConfirm = ''," & _
        "i.[85_Addr1] = left(p.PayToAddress1,50), i.[85_Addr2] = left(p.PayToAddress2,50), " & _
        "i.[85_City] = p.PayToCity, i.[85_State] = p.PayToState, i.[85_Zip] = p.PayToZip, i.[85_Country] = '' " & _
        "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL p ON i.bli_key=p.bli_key"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20160712 - end
'20160825 - end

'20210125 - we need to make sure that our address fields are not null
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_addr2] = '' " & _
            " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_addr2] is null " & _
            " "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_addr1] = '' " & _
            " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_addr1] is null " & _
            " "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_city] = '' " & _
            " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_city] is null " & _
            " "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_state] = '' " & _
            " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_state] is null " & _
            " "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_zip] = '' " & _
            " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_zip] is null " & _
            " "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
    'now to do the FA addresses
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_addr2] = '' " & _
            " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_addr2] is null " & _
            " "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_addr1] = '' " & _
            " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_addr1] is null " & _
            " "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_city] = '' " & _
            " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_city] is null " & _
            " "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_state] = '' " & _
            " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_state] is null " & _
            " "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_zip] = '' " & _
            " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_zip] is null " & _
            " "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20210125 - done
WeAreJustDoingZip4:
'STRCLIENT_CODE = "Summit"
'Run_ZP4_SH
'20220802 - emergency bypass
New_AddrCOM
frmMain.lblTitle = "We completed the Address Validation"
'20201214
'GoTo WeAreEndingProgram

'20180618 - we need to hit our Address_Xref_Full
NewFullAddressXrefMade:
Call Address_Xref_Full_Match

'20190116 - make a call to Address_Xref_Full_Match_Single when we do the other call
Call Address_Xref_Full_Match_Single
'20190116 - end

'20180618 - end

'20170731
EndTime3 = Now
StartTime4 = Now
'20170731

Call Address_switching

'20181204 - here's a spot
Call Address_Too_Long

AddressLogicVBAReturnHere:
Call Address_hit_Address_Xref_table

'20180927 - we didnt have ZP4 recs in place for VBA yet, so calling here again
Call Address_Xref_Full_Match
'20190116 - make a call to Address_Xref_Full_Match_Single when we do the other call
Call Address_Xref_Full_Match_Single
'20190116 - end

'20180927 - end

Call frmMain_step_2_done

Call Address_DPV_Count

Call Blank_85_Addr_where_85_is_FA_and_Billing_is_3

Call Keywords_on_Inbound

Call Office_to_name

Call Parsing_Routines
If Len(spErr) > 0 Then GoTo SP_SQL_Error

Call Keywords_on_Inbound

Call Screen_catch_up

'20181012 - we no longer need the Inbound_Reverse_Names since
'we are checking the names against the GOVNPI, but what if
'we cannot find that NPI?  It'll still show b/c not finding is the
'same as not matching.
'Call Inbound_Reverse_Names
'end 20181012
If Len(spErr) > 0 Then GoTo SP_SQL_Error

Call Screen_catch_up2

'we show offices in here
'names get called from in here too
'20181021 - made a new one, to keep our table, and store our recs to look at.
Call ShowKeywords_New
'20181022 - made a new function above to make adjustments.
'Call ShowKeywords
'20181030 - call to get offices that do not have a match to GOVNPI
'20181119 - we have shown office+NPI no match, and 82 Names + NPI that were different than govnpi
Call ShowKeywords_No_GOV_Office
'20181030

'20181029 - we need to set our 82_Type based on our adjustments and matchings now:
'we should go thru and re-apply any x-ref or 82_types from the GOV matching we did
'Call keywords
Call keywords_last
'SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [82_Type]='H' " & _
    "where ([85_Last_Org] LIKE '%Surgery Center%' " & _
    "OR [85_Last_Org] LIKE '%Skilled Nursing%' " & _
    "OR [85_Last_Org] LIKE '%Medical Center%') AND ([82_last_org] IS NULL OR [82_last_org]='' OR [82_last_org]=' ')"
 'x = ExecuteSQL2(SQL, spErr, sqlRow)
'SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [82_Type]='C' " & _
    "where [82_Type] NOT IN('H','R','L','E') " & _
    "AND ([82_first] IS NULL OR [82_first]='' OR [82_first]=' ')"
'x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'20181029 - end

'20180607 - make a call to show Rendering Unmatched to GOVTIN
'Call Form1.Show
'Stop
'names get called from in here too
'20181022 - not going to call this again...
'Call ShowKeywords_NoMatchGOVTIN
'Stop
'20181011 - we commented out the call to show the form, might as well comment out the entire function call
'Call ShowLastCallForNamesWithSpaces
'20181011 - end

'Stop
'20180607 - end
'20180612 - make a call to unconfirmed addresses
'Stop
'we need to do our xref to inbound_edi_providers from Address_Xref_Full

'20180711 - start
'lets check to see if we should be showing the screen
        
'20181211 - we were never resetting our variable, therefore perhaps not getting the chance to correct all addresses we should.
strWeAreDoneWithAddresses = ""
'20181211 - end

'20180925 - if not VBA then do this for addr confirmation
If flgClient_Export_Format <> "VBA" Then
            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
            "ZP4_DPVConfirm = '' " & _
            "WHERE ZP4_DPVConfirm is null "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        
        'If strShowAddressesAgain = "FA" Then
            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
            "ZP4_DPVConfirm_FA = '' " & _
            "WHERE ZP4_DPVConfirm_FA is null "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        'Else
            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
            "ZP4_DPVConfirm = '' " & _
            "WHERE ZP4_DPVConfirm is null "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        'End If
        
'we will make a new address x-ref table to include city
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)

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
                
                 x = ExecuteSQL(mainQry, rscol, rsmodal)
                 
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

'20181129 - we do not want to show addresses if our A1, A2, City, State, Zip are ALL BLANK
    SQL = "update " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          " set [Addr1_in] = ltrim(rtrim([Addr1_in])),[Addr2_in] = ltrim(rtrim([Addr2_in])),[City_in] = ltrim(rtrim([City_in])), [State_in] = ltrim(rtrim([State_in])), [Zip_in] = ltrim(rtrim([Zip_in])) " & _
          "  " & _
          "  "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          " Where " & _
          " [Addr1_in] = '' and [Addr2_in] = '' and [City_in] = '' and [State_in] = '' and [Zip_in] = '' " & _
          "  "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
'20181129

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

'20181018 - if client_billing_street is 3, we wont have billing info in our zp4, only in zp4_fa
If flgClientBilling = "3" And strShowAddressesAgain <> "FA" Then
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
End If

SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified  "
x = ExecuteSQL(SQL, rscol, rsmodal)
If Trim(rscol(0, 0)) = 0 Then
'we do nothing
Else
'20180711 - end

 frmUnconfirmedAddresses.Show 1
 '20181205 - this is what does it
 Call Address_Xref_Full_Match
'20190116 - make a call to Address_Xref_Full_Match_Single when we do the other call
Call Address_Xref_Full_Match_Single
'20190116 - end
 
 
 '20181205 - adding the Address_too_long since we are doing the x-ref table again.
 Call Address_Too_Long
End If 'added end if 20180711
'20180711 - end paste, we originally just had the show line
'20180711 - setting our value to FA so we check
'strShowAddressesAgain = "FAA"
'20180711 - done setting our value
'Stop
'20180612 - end
ShowUnmatchedAddresses:
'20180711 - added strShowAddressesAgain = "FA" to the if statement
If strShowAddressesAgain = "Y" Then
    strShowAddressesAgain = ""
    
'20180711 - build and check our table, if nothing, then we are done
        If strShowAddressesAgain = "FA" Then
            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
            "ZP4_DPVConfirm_FA = '' " & _
            "WHERE ZP4_DPVConfirm_FA is null "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        Else
            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
            "ZP4_DPVConfirm = '' " & _
            "WHERE ZP4_DPVConfirm is null "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
        
'we will make a new address x-ref table to include city
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)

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
                
                 x = ExecuteSQL(mainQry, rscol, rsmodal)
                 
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
'Stop

SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified  "
x = ExecuteSQL(SQL, rscol, rsmodal)
If Trim(rscol(0, 0)) = 0 Then
'we do nothing
Else
    frmUnconfirmedAddresses.Show 1
    GoTo ShowUnmatchedAddresses
End If
'20180711 - done with that logic
    
'    frmUnconfirmedAddresses.Show 1
'    GoTo ShowUnmatchedAddresses
End If

'20180710 - lets do FA_Addresses
'strShowAddressesAgain = "FA"
ShowUnmatchedAddressesFA:
strShowAddressesAgain = "FA"
'If strShowAddressesAgain = "Y" Then
    '20180711 - comment out
    'strShowAddressesAgain = ""
    
'20180711 - build and check our table, if nothing, then we are done
        If strShowAddressesAgain = "FA" Then
            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
            "ZP4_DPVConfirm_FA = '' " & _
            "WHERE ZP4_DPVConfirm_FA is null "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        Else
            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
            "ZP4_DPVConfirm = '' " & _
            "WHERE ZP4_DPVConfirm is null "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
        
'we will make a new address x-ref table to include city
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)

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
                
                 x = ExecuteSQL(mainQry, rscol, rsmodal)
                 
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
'Stop

SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified  "
x = ExecuteSQL(SQL, rscol, rsmodal)
'20180712 - added this to get out of this loop
If strWeAreDoneWithAddresses = "Y" And strShowAddressesAgain = "FA" Then
    'set our return to zero, we said close, we are done.
    rscol(0, 0) = 0
End If
If Trim(rscol(0, 0)) = 0 Then
'we do nothing
Else
    frmUnconfirmedAddresses.Show 1
    GoTo ShowUnmatchedAddressesFA
End If
'    frmUnconfirmedAddresses.Show 1
strShowAddressesAgain = ""
'20180710 - done with FA_Addresses
End If
'20180925 - this end if not VBA clients

'20180925 - if VBA clients lets do this:
'20181105 - and it's not JPFARLEY b/c we dont have SHL table.
If flgClient_Export_Format = "VBA" And UCase(STRCLIENT_CODE) <> "JPFARLEY" Then
'Stop
            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
            "ZP4_DPVConfirm = '' " & _
            "WHERE ZP4_DPVConfirm is null "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
            
'we will make a new address x-ref table to include city
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)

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
                
                 x = ExecuteSQL(mainQry, rscol, rsmodal)
                 
'2018095 - why not just get all unconfirmed addresses?
'but lets use the inbound_edi_providers_SHL table
'billing
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
    "(POS,[85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select bli_key,isnull([BillingOrgName],space(0)), isnull([LocationName],space(0)), " & _
      "left(replace(isnull([RenderingFirstName],space(0)) +' '+ isnull([RenderingMiddleInitial],space(0)) +' '+ isnull([RenderingLastName],space(0)) +' '+ isnull([RenderingSuffix],space(0)),'  ', ' '),75), " & _
      "isnull(ZP4_BillingAddress1,space(0)) , isnull(ZP4_BillingAddress2,space(0)), isnull(ZP4_BillingCity,space(0)), isnull(ZP4_BillingState,space(0)), isnull([ZP4_BillingZip],space(0)), '','','','','','', '', '', '' " & _
      "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL " & _
      "where ((ZP4_BillingDPVConfirm <> 'Y') and (ZP4_BillingDPVConfirm <> 'D') and (ZP4_BillingDPVConfirm <> 'S')) or ZP4_BillingDPVConfirm is null "
'x = ExecuteSQL(SQL, rscol, rsmodal)
x = ExecuteSQL2(SQL, spErr, sqlRow)
'PayTo
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
    "(POS,[85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select bli_key,isnull([BillingOrgName],space(0)), isnull([LocationName],space(0)), " & _
      "left(replace(isnull([RenderingFirstName],space(0)) +' '+ isnull([RenderingMiddleInitial],space(0)) +' '+ isnull([RenderingLastName],space(0)) +' '+ isnull([RenderingSuffix],space(0)),'  ', ' '),75), " & _
      "isnull(ZP4_PayToAddress1,space(0)) , isnull(ZP4_PayToAddress2,space(0)), isnull(ZP4_PayToCity,space(0)), isnull(ZP4_PayToState,space(0)), isnull([ZP4_PayToZip],space(0)), '','','','','','', '', '', '' " & _
      "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL " & _
      "where ((ZP4_PayToDPVConfirm <> 'Y') and (ZP4_PayToDPVConfirm <> 'D') and (ZP4_PayToDPVConfirm <> 'S')) or ZP4_PayToDPVConfirm is null "
'x = ExecuteSQL(SQL, rscol, rsmodal)
x = ExecuteSQL2(SQL, spErr, sqlRow)
'Location
'20201109
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
    "(POS,[85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select bli_key,isnull([BillingOrgName],space(0)), left(isnull([LocationName],space(0)),50), " & _
      "left(replace(isnull([RenderingFirstName],space(0)) +' '+ isnull([RenderingMiddleInitial],space(0)) +' '+ isnull([RenderingLastName],space(0)) +' '+ isnull([RenderingSuffix],space(0)),'  ', ' '),75), " & _
      "isnull(ZP4_LocationAddress1,space(0)) , isnull(ZP4_LocationAddress2,space(0)), isnull(ZP4_LocationCity,space(0)), isnull(ZP4_LocationState,space(0)), isnull([ZP4_LocationZip],space(0)), '','','','','','', '', '', '' " & _
      "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL " & _
      "where ((ZP4_LocationDPVConfirm <> 'Y') and (ZP4_LocationDPVConfirm <> 'D') and (ZP4_LocationDPVConfirm <> 'S')) or ZP4_LocationDPVConfirm is null "
'x = ExecuteSQL(SQL, rscol, rsmodal)
x = ExecuteSQL2(SQL, spErr, sqlRow)

    '20180712 - we'll use this to delete the duplicate entries
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          " Where POS not in ( " & _
          " SELECT min(pos) as pos from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          " group by addr1_in, addr1_in, city_in, state_in, zip_in ) "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
'20181129 - we do not want to show addresses if our A1, A2, City, State, Zip are ALL BLANK
    SQL = "update " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          " set [Addr1_in] = ltrim(rtrim([Addr1_in])),[Addr2_in] = ltrim(rtrim([Addr2_in])),[City_in] = ltrim(rtrim([City_in])), [State_in] = ltrim(rtrim([State_in])), [Zip_in] = ltrim(rtrim([Zip_in])) " & _
          "  " & _
          "  "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          " Where " & _
          " [Addr1_in] = '' and [Addr2_in] = '' and [City_in] = '' and [State_in] = '' and [Zip_in] = '' " & _
          "  "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
'20181129

'20180710 - we need a delete from temp_table_Address_unverified where it's in the x-ref table with always_allow being "Y"
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified t join " & _
          "Address_Xref_Full a " & _
          "on ltrim(rtrim(t.addr1_in)) = ltrim(rtrim(a.addr1_in)) and ltrim(rtrim(t.addr2_in)) = ltrim(rtrim(a.addr2_in)) and ltrim(rtrim(t.city_in)) = ltrim(rtrim(a.city_in)) and ltrim(rtrim(t.state_in)) = ltrim(rtrim(a.state_in)) and ltrim(rtrim(t.zip_in)) = ltrim(rtrim(a.zip_in)) " & _
          "where a.always_allow = 'Y' "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified  "
x = ExecuteSQL(SQL, rscol, rsmodal)
If Trim(rscol(0, 0)) = 0 Then
'we do nothing
Else
'20180711 - end
VBAShowAddrAgain:
 frmUnconfirmedAddresses.Show 1
 'Stop
 'AddressLogicVBAReturnHere - is what we had for recomparison

End If 'added end if 20180711

'we showed our form, we should check for more unmatched and show again if necessary
 If strShowAddressesAgain = "Y" Then
    strShowAddressesAgain = ""
Call Address_Xref_Full_Match

'20190116 - make a call to Address_Xref_Full_Match_Single when we do the other call
Call Address_Xref_Full_Match_Single
'20190116 - end

'we will make a new address x-ref table to include city
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Address_Unverified] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            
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
                x = ExecuteSQL(mainQry, rscol, rsmodal)
'2018095 - why not just get all unconfirmed addresses?
'but lets use the inbound_edi_providers_SHL table
'billing
'20181130 - adding 'S' to not be selected in the invalid addresses, spoke with jason about it

    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
    "(POS,[85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select bli_key,isnull([BillingOrgName],space(0)), isnull([LocationName],space(0)), " & _
      "left(replace(isnull([RenderingFirstName],space(0)) +' '+ isnull([RenderingMiddleInitial],space(0)) +' '+ isnull([RenderingLastName],space(0)) +' '+ isnull([RenderingSuffix],space(0)),'  ', ' '),75), " & _
      "isnull(ZP4_BillingAddress1,space(0)) , isnull(ZP4_BillingAddress2,space(0)), isnull(ZP4_BillingCity,space(0)), isnull(ZP4_BillingState,space(0)), isnull([ZP4_BillingZip],space(0)), '','','','','','', '', '', '' " & _
      "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL " & _
      "where ((ZP4_BillingDPVConfirm <> 'Y') and (ZP4_BillingDPVConfirm <> 'D') and (ZP4_BillingDPVConfirm <> 'S')) or ZP4_BillingDPVConfirm is null "
'x = ExecuteSQL(SQL, rscol, rsmodal)
x = ExecuteSQL2(SQL, spErr, sqlRow)
'PayTo
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
    "(POS,[85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select bli_key,isnull([BillingOrgName],space(0)), isnull([LocationName],space(0)), " & _
      "left(replace(isnull([RenderingFirstName],space(0)) +' '+ isnull([RenderingMiddleInitial],space(0)) +' '+ isnull([RenderingLastName],space(0)) +' '+ isnull([RenderingSuffix],space(0)),'  ', ' '),75), " & _
      "isnull(ZP4_PayToAddress1,space(0)) , isnull(ZP4_PayToAddress2,space(0)), isnull(ZP4_PayToCity,space(0)), isnull(ZP4_PayToState,space(0)), isnull([ZP4_PayToZip],space(0)), '','','','','','', '', '', '' " & _
      "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL " & _
      "where ((ZP4_PayToDPVConfirm <> 'Y') and (ZP4_PayToDPVConfirm <> 'D') and (ZP4_PayToDPVConfirm <> 'S')) or ZP4_PayToDPVConfirm is null "
'x = ExecuteSQL(SQL, rscol, rsmodal)
x = ExecuteSQL2(SQL, spErr, sqlRow)
'Location
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
    "(POS,[85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select bli_key,isnull([BillingOrgName],space(0)), isnull([LocationName],space(0)), " & _
      "left(replace(isnull([RenderingFirstName],space(0)) +' '+ isnull([RenderingMiddleInitial],space(0)) +' '+ isnull([RenderingLastName],space(0)) +' '+ isnull([RenderingSuffix],space(0)),'  ', ' '),75), " & _
      "isnull(ZP4_LocationAddress1,space(0)) , isnull(ZP4_LocationAddress2,space(0)), isnull(ZP4_LocationCity,space(0)), isnull(ZP4_LocationState,space(0)), isnull([ZP4_LocationZip],space(0)), '','','','','','', '', '', '' " & _
      "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL " & _
      "where ((ZP4_LocationDPVConfirm <> 'Y') and (ZP4_LocationDPVConfirm <> 'D') and (ZP4_LocationDPVConfirm <> 'S')) or ZP4_LocationDPVConfirm is null "
'x = ExecuteSQL(SQL, rscol, rsmodal)
x = ExecuteSQL2(SQL, spErr, sqlRow)

    '20180712 - we'll use this to delete the duplicate entries
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          " Where POS not in ( " & _
          " SELECT min(pos) as pos from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          " group by addr1_in, addr1_in, city_in, state_in, zip_in ) "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
'20190306/made live 20190312 - this was not included on the re-creation of the table, so it was showing blank addresses
    SQL = "update " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          " set [Addr1_in] = ltrim(rtrim([Addr1_in])),[Addr2_in] = ltrim(rtrim([Addr2_in])),[City_in] = ltrim(rtrim([City_in])), [State_in] = ltrim(rtrim([State_in])), [Zip_in] = ltrim(rtrim([Zip_in])) " & _
          "  " & _
          "  "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    'number 1
    'number 2
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          " Where " & _
          " [Addr1_in] = '' and [Addr2_in] = '' and [City_in] = '' and [State_in] = '' and [Zip_in] = '' " & _
          "  "
    x = ExecuteSQL2(SQL, spErr, sqlRow)

'20190306/20190312 - end

'20180710 - we need a delete from temp_table_Address_unverified where it's in the x-ref table with always_allow being "Y"
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
          "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified t join " & _
          "Address_Xref_Full a " & _
          "on ltrim(rtrim(t.addr1_in)) = ltrim(rtrim(a.addr1_in)) and ltrim(rtrim(t.addr2_in)) = ltrim(rtrim(a.addr2_in)) and ltrim(rtrim(t.city_in)) = ltrim(rtrim(a.city_in)) and ltrim(rtrim(t.state_in)) = ltrim(rtrim(a.state_in)) and ltrim(rtrim(t.zip_in)) = ltrim(rtrim(a.zip_in)) " & _
          "where a.always_allow = 'Y' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
                
                
    SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified  "
    x = ExecuteSQL(SQL, rscol, rsmodal)
    If Trim(rscol(0, 0)) > 0 Then
    GoTo VBAShowAddrAgain
    End If
 End If
End If
'20180925 - end VBA clients

Call BlankMissingInfoAddresses

'20220728 - added from Advantek program
'20150825 - need to check tins, if not there, then blank the names b/c we are making an office record.
Call Advantek_Is_The_TIN_New
'20150825 - end
'20220728 - end

'20190116
mainQry = "truncate table Address_Xref_Full_single "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
'20190116 - end

'20131120 - moved from above to here
Call Update_85_NPI_with_82_NPI

Call Populate_Specs_on_import
'20131120 - done with the move

Call frmMain_step_3_done

Call Tin_Switch

'20170731
EndTime4 = Now
StartTime5 = Now
'20170731

'20190111 - clean up inbound with removal of hyphens and periods
Call Clean_Inbound_Chars
'20190111 - end

'20210428
Call Billing_Address_POBOX_Keep_Dashes
'20210428 - end

'1st half of degree logic works.
Call DegreeLogic

Call Screen_catch_up

Call flgSkipNames_Logic

'20130613 - added from KYH (will need this at the other Re_Process as well
Call Dup_Office_Name_Logic
'20130613 - end
Re_Process:
        Screen.MousePointer = vbHourglass

'20130613 - added from KYH (will need this at the other Re_Process as well
Call Dup_Logic
'20130613 - end

'20140624 - ACS external lookups
Call ACS_External_Lookups
'20140624 - end ACS external lookups

'20150130
Call Place_of_Service_Lookup_inbound
'20150130 - end place of service lookup

'20170731
EndTime5 = Now
StartTime6 = Now
'20170731

Call CreateBLI
If Len(spErr) > 0 Then GoTo SP_SQL_Error

Call frmMain_Step_5_Done

'20170731
EndTime6 = Now
StartTime7 = Now
'20170731

'20140702 - from ACS prog
'20140220 - we are taking the BCN contract and contract2 from inbound
'where we have a BCN record and a rec that is not on BCN.
'Matching by bli_id only
Call ACS_BCN_Override_License
'20140220 - end
'20140702 - end from ACS prog

'************ ULL018 ****** MAGNACARE *********************************
'20120615 - are we keeping ULL018 logic?
    If STRCLIENT_CODE = "ULL018" Then
        mainQry = "UPDATE Inbound_EDI_Providers SET PPO_Code='' "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
            If Len(spErr) > 0 Then GoTo SP_SQL_Error
        If strNSub_ID_Code40 = "2379" Then
            mainQry = "UPDATE Inbound_EDI_Providers SET lookup_result='Rule A' " & _
                "WHERE rtrim(HCP01)='51'"
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            If Len(spErr) > 0 Then GoTo SP_SQL_Error
        Else
            mainQry = "UPDATE Inbound_EDI_Providers SET lookup_result='Rule B', PPO_Code='MAG3' " & _
                "WHERE rtrim(HCP01)='51'"
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            If Len(spErr) > 0 Then GoTo SP_SQL_Error
        End If

        mainQry = "UPDATE Inbound_EDI_Providers SET lookup_result='Rule D', PPO_Code='MAG1' " & _
                "WHERE rtrim(isnull(HCP01,space(0)))<>'51' AND len(isnull(NM187,space(0)))=0"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        If Len(spErr) > 0 Then GoTo SP_SQL_Error

        mainQry = "UPDATE Inbound_EDI_Providers SET lookup_result='Rule E', PPO_Code='MAG2', Pay_To='10277401' " & _
                "WHERE rtrim(isnull(HCP01,space(0)))<>'51' AND len(isnull(NM187,space(0)))>0"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        If Len(spErr) > 0 Then GoTo SP_SQL_Error
    End If
'**** end ******** ULL018 ****** MAGNACARE ****************************

Call Address_update_where_Same

Call Iroute_logic_inbound_into_reprocess

Call Inbound_PPO_Update_Original_PPO_to_PPO

Call Unmatched_Plan_Check

Call Iroute_Logic

Call Populate_Specs_From_External

'20121011 - if we have Secondary 0, we want to repopulate.
Repopulate_Secondary_if_was_Zero:
Call PopulateSecondary
'20220321 - lets make it in an IF statement
If flgUseSurehitViewer = "Y" Then
    Update_BLI_Providers_Tracking_2
End If
'*************  DJS moved this to compareandupdateclient2 to avoid PK issues with EDI_Providers

'DJS - 20090625 - adding duplicate entry logic for Shasta - based on Dup_PPO in PPO_Xref table
'we need to select all recs from secondary where secondary.Original_PPO join PPO_Xref
'on s.original_ppo = x.inbound_ppo_code and STRCLIENT_CODE = x.client_code
'do it

'this is from compareandupdateclient2 - was commented out from there - 20100201

'20130515 - Gerard says we dont need to call PPO_by_Tin anymore.
'Call PPO_By_Tin_Updating


Call Secondary_prv_match

Call Secondary_insert_Dup_PPO

'20141014 - Pekin place of service lookup
Call Place_of_Service_Lookup
'20141014 - end

If Len(spErr) > 0 Then GoTo SP_SQL_Error

Call frmMain_Step_6_Done

Call Secondary_Iroute_Logic
'Iroute not tested - n/a for cyp053

'20140106
'20131218 - for PSE
Call PPO_Routing_PSE
'20131218

'Call BOG_lookup
'20140106 - end


Call Screen_catch_up2

'20170731
EndTime7 = Now
StartTime8 = Now
'20170731

Call FindDataErrors

'look at re_process here below.
Call Repopulate_Inbound_or_Set_Secondary

Call Screen_Errors_Resolved

'20160614 20160603
Call Client_Special_Error
'20160614 20160603 - end

'20180313 - if we have tin that does not match edi_providers but key does, notify on error report
'--20200925, we may not need this anymore if we are releasing if it's different.
If flgTransposedTin = "Y" Then
    Call FindDifferentTinsSameKey
End If
'20180313 - end new tin of same key logic

'20180313 - if we have tin that does not match edi_providers but key does, notify on error report
'20181008 - we dont have this flag assigned, so hard coding it for now
flgAlertDifferentOfficeSameKey = "YYY"
If flgAlertDifferentOfficeSameKey = "Y" Then
'20150515 - throwing error so commenting out
'Stop

    Call AlertDifferentOfficeSameKey
End If
'20180313 - end new tin of same key logic

'20180530 -
If flgTransposedTinError = "Y" Then
    Call FindDifferentTinsSameKey_Error
    
    '20181023 - commment this one out, copied the above from production
    'Call FindDifferentTinsSameKey
End If
'20180530 - end

'20180416 - call our unverified address logic to report
Call Report_Unconfirmed_Addresses
'20180416 - end

'20170731
EndTime8 = Now
StartTime9 = Now
'20170731

Call Tin_Exception_Logic

Call Name_As_Office_Logic

Call Secondary_Blank_Bad_NPI

Call Apply_82_NPI

Call Secondary_NPI_Out_Of_Range

'20130122 this took 10 secs and only had 176 inbound - time slow down - do we need this???
'gerard says no.
'Call Insert_into_NPI_All

Call Update_bli_in_Chekka

Call Screen_catch_up2

Call Check_Size_of_Secondary

'20121011 - djs - if Secondary is Zero, and we want to go back to population.
If flgSecondaryIsZeroBackToPopulate = "Y" Then
    flgSecondaryIsZeroBackToPopulate = "N"
 GoTo Repopulate_Secondary_if_was_Zero
End If
'end 20121011

'20121017 - testing key file
'Call Create_multiple_keys
'end djs

Call frmMain_Step_7_Done

Call Count_of_EDI_Networks_and_Providers

Call Delete_from_Secondary_Special_Cases

'20120720 - why checking again?  Perhaps for PPO routing...
Call Check_for_unmatched_PPOs

'20170731
EndTime9 = Now
StartTime10 = Now
'20170731

Call UpdateClient
If Len(spErr) > 0 Then GoTo SP_SQL_Error

'20220323 - we need to add our NPIs for the Eldo clients.  We are goig to put the billing npi in the NPI, then the rendering in NPI2.
If UCase(flgClient_Export_Format) = "ELDORADO" Then
    'SQL = "alter table " & STRCLIENT_CODE & ".dbo.Eldorado1 add NPI2 varchar(10) "
    '20220328 - we have created NPI82 and NPI85 fields in outbound already
    'SQL = "alter table " & STRCLIENT_CODE & ".dbo.outbound_edi_providers add NPI2 varchar(10) "
    'x = ExecuteSQL2(SQL, spErr, sqlRow)
    'now we need to populate NPI and NPI to by joining to secondary on the bli_key
    '20220328 - we will do this in the stored procedure
    'SQL = "UPDATE o SET o.NPI = s.[85_NPI], o.npi2 = s.[82_NPI] " & _
    '    "from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers o JOIN " & STRCLIENT_CODE & ".dbo.secondary_edi_providers s ON " & _
    '    "o.bli_key=s.bli_key " & _
    '    " "
    'x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
    
'20220225 - making our next call (this pulls from secondary once we've put in outbound)
'20220321 - lets make it in an IF statement
If flgUseSurehitViewer = "Y" Then
    Update_BLI_Providers_Tracking_3
End If
'20220225 - end

'20180808 - look into the provider frequency recording
Call Update_Provider_Frequency
'20180808
'**********************2007**************************

'***************pse006*********************
Call Update_Chekka

'*************** end pse006*********************

'*********************end 2007***********************

Call frmMain_Step_8_done

'20170731
EndTime10 = Now
StartTime11 = Now
'20170731

Call frmMain_step_9_virtual_done

'20170731
EndTime11 = Now
StartTime12 = Now
'20170731

'Call Check_for_unmatched_PPOs_again
x = Check_for_unmatched_PPOs_again
If x = 1 Then
'eror
'call mesbox w/ desc of where issue occurred.  more than likely this is bad bad.
'and stop
Exit Sub
ElseIf x = 2 Then
'other error
End If

Call Update_Fee_Sched_Xref

Call Update_Claims_Dollars_no_routing

Call frmMain_step_11_specs_done

'20170731
EndTime12 = Now
StartTime13 = Now
'20170731

Call IntoClaim
If Len(spErr) > 0 Then GoTo SP_SQL_Error
'20130107 - if we have an export issue
If strImportFailed = "Y" Then GoTo Import_Failed

Call frmMain_step_12_done


'20170731
EndTime13 = Now
StartTime14 = Now
'20170731

        If STRCLIENT_CODE = "PSE006" Then
            'x = ExecuteSP("Update_In_House_Demo", spErr)
            x = ExecuteSP("Update_In_House_Demo  " & "'" & strDB & "'", spErr)
            If x = 2 Then GoTo SP_SQL_Error


        '20220524 - commented out per Kary's request
        '20140109 - special/unique to PSE for Sue from old program
        'mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers SET spec_code = '' WHERE client_code = 'PSE006' and ppo_code = 'SAG' or client_code = 'PSE006' and ppo_code = 'PPI'"
        'x = ExecuteSQL2(mainQry, spErr, sqlRow)
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error
        '20220524 - end
        
        '20220524 - commented out per Kary's request
        'mainQry = "Delete from " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers WHERE client_code = 'PSE006' and ppo_code in('PHN','NW1','NW2','ASI','CPG')"
        'x = ExecuteSQL2(mainQry, spErr, sqlRow)
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error
        '20220524 - end
        
        '20220524 - commented out per Kary's request
        ' DJS - 20080716 - Deletes from outbound where PPO = PHN
        'mainQry = "Delete from " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers WHERE client_code = 'PSE006' and ppo_code in('PHN','NW1','NW2','ASI','CPG')"
        'x = ExecuteSQL2(mainQry, spErr, sqlRow)
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error
        ' end phn delete
        '20220524 - end
        
        '20220524 - commented out per Kary's request
        ''DJS - 20091022 - Sue doesn't want to see Louie Coulis anymore.  10/8/2009 email says to never see him again.
        ''SQL = "Delete from Outbound_EDI_Providers WHERE BLI_ID = '9612530COULLOUI1414N' "
        ''DJS - 20091204 - Sue doesn't want to see Tax_ID of 391949612.  12/3-4/2009 email says to never see this again.
        'mainQry = "Delete from " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers WHERE [85_SSN_TIN] = '391949612' "
        'x = ExecuteSQL2(mainQry, spErr, sqlRow)
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error
        ''end Louie deletion
        '20220524 - end
        
        '20220524 - commented out per Kary's request
        ''djs - 20120301 - per Sue's email on 20120229 - she does not want to see "" anymore
        'mainQry = "Delete from " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers WHERE [85_SSN_TIN] = '391678306' "
        'x = ExecuteSQL2(mainQry, spErr, sqlRow)
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error
        ''end 20120301
        '20220524 - end
        
        '20130116 - per Sue's email on 2013115 - put it back in!!!
        'djs - 20120713 - per Sue's email on 20120712 - she does not want to see "45-4158203" anymore
        'SQL = "Delete from Outbound_EDI_Providers WHERE [85_SSN_TIN] = '454158203' "
        'x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end 20120713
        '20140109 - end

        End If

'20180529 - this would be for anyone, we will not pass recs with diff hcp04 values if the x-ref'd value has been done
    mainQry = "drop table " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    If spErr Like "*because it does not exist*" Then
                    spErr = ""
    End If
    
'create a temp table
'20201018 - we might need to make an expanded table if enhanced client
If flgEnhancedClient = "Y" Then
mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_EDI_Networks_Xref]( " & _
        "[PrivateKey] [nvarchar](50) NOT NULL, " & _
        "[BLI_ID] [nvarchar](50) NOT NULL, " & _
        "[PPO_Code] [nvarchar](50) NOT NULL, " & _
        "[PPO_Code_XREF] [nvarchar](50) NOT NULL, " & _
        "[In_file] [nvarchar](100) not NULL ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
Else
'20230430 - added
If UCase(STRCLIENT_CODE) = "ACS158" And flgPrePend_PRV = "BLUE_" Then
mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_EDI_Networks_Xref]( " & _
        "[BLI_ID] [nvarchar](50) NOT NULL, " & _
        "[PPO_Code] [nvarchar](50) NOT NULL, " & _
        "[PPO_Code_XREF] [nvarchar](50) NOT NULL, " & _
        "[In_file] [nvarchar](100) not NULL, " & _
        "[eff_Date] [nvarchar](8) not NULL ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
Else
mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_EDI_Networks_Xref]( " & _
        "[BLI_ID] [nvarchar](50) NOT NULL, " & _
        "[PPO_Code] [nvarchar](50) NOT NULL, " & _
        "[PPO_Code_XREF] [nvarchar](50) NOT NULL, " & _
        "[In_file] [nvarchar](100) not NULL ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
End If ' 20230426 end if
'populate that temp table
'20201018 - we need to make an update to the statement if enhanced client
If flgEnhancedClient = "Y" Then
    mainQry = "insert into " & STRCLIENT_CODE & ".[dbo].[Temp_EDI_Networks_Xref] (PrivateKey, BLI_ID, PPO_Code, PPO_Code_Xref, In_file) " & _
          "select PrivateKey, [BLI_ID], [PPO_Code], '', [In_file] from " & STRCLIENT_CODE & ".[dbo].[Edi_networks] " & _
          "where " & STRCLIENT_CODE & ".[dbo].[Edi_networks].[PrivateKey] in (select BLI_Private_Key from " & STRCLIENT_CODE & ".[dbo].[outbound_edi_providers]) "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
Else
'20230426 - we need to differentiate between blue and non-blue
    If UCase(STRCLIENT_CODE) = "ACS158" And flgPrePend_PRV = "BLUE_" Then
    '20230426 - added eff_date
    mainQry = "insert into " & STRCLIENT_CODE & ".[dbo].[Temp_EDI_Networks_Xref] (BLI_ID, PPO_Code, PPO_Code_Xref, In_file, eff_date) " & _
          "select [BLI_ID], [PPO_Code], '', [In_file], effective_date from " & STRCLIENT_CODE & ".[dbo].[Edi_networks_blue] " & _
          "where " & STRCLIENT_CODE & ".[dbo].[Edi_networks_blue].[bli_id] in (select bli_id from " & STRCLIENT_CODE & ".[dbo].[outbound_edi_providers]) "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    Else
    mainQry = "insert into " & STRCLIENT_CODE & ".[dbo].[Temp_EDI_Networks_Xref] (BLI_ID, PPO_Code, PPO_Code_Xref, In_file) " & _
          "select [BLI_ID], [PPO_Code], '', [In_file] from " & STRCLIENT_CODE & ".[dbo].[Edi_networks] " & _
          "where " & STRCLIENT_CODE & ".[dbo].[Edi_networks].[bli_id] in (select bli_id from " & STRCLIENT_CODE & ".[dbo].[outbound_edi_providers]) "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    End If
End If

'set the outbound value in the temp table
mainQry = "UPDATE a SET a.PPO_Code_Xref =  b.outbound_ppo_code " & _
          "from " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref a, Surehit.dbo.PPO_Xref  b " & _
          "Where a.PPO_Code = b.inbound_ppo_code And b.Client_Code = '" & STRCLIENT_CODE & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'delete from outbound where our ppo is in the ppo and the filename is different
'mainQry = " delete from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
          " " & _
          " from " & _
          " " & STRCLIENT_CODE & ".dbo.outbound_edi_providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _
          " on (" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[BLI_ID] = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.BLI_ID " & _
          " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.ppo_code = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.ppo_code_xref " & _
          " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.in_file <> " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.in_file ) "

'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20200409 - we are going to adjust it so it is where our match_net is not 2 - that's what we assigned when we've got a different NPI number.

'select convert(varchar,outbound_EDI_Providers.BLI_Key) + Outbound_EDI_Providers.PPO_Code as MergedOutbound from bpa019.dbo.Outbound_EDI_Providers where convert(varchar,outbound_EDI_Providers.BLI_Key) + Outbound_EDI_Providers.PPO_Code in(
'select convert(varchar,Secondary_EDI_Providers.BLI_Key) + Secondary_EDI_Providers.ppo_code as MergedField from Secondary_EDI_Providers join BPA019.dbo.Temp_EDI_Networks_Xref
'on (BPA019.dbo.secondary_edi_providers.[BLI_ID] = BPA019.dbo.Temp_EDI_Networks_Xref.BLI_ID
'and BPA019.dbo.secondary_edi_providers.ppo_code = BPA019.dbo.Temp_EDI_Networks_Xref.ppo_code_xref
'and BPA019.dbo.secondary_edi_providers.in_file <> BPA019.dbo.Temp_EDI_Networks_Xref.in_file
'and Secondary_EDI_Providers.match_net not in ('2'))


'20200409 - implement this, commenting out for current uha update.
'we want to keep the match_net = 2 because that is where the key is different
'if it's a match_net of 1, that's a new ppo, and we will be checking to see if that x-ref has been sent before.
'we want to keep the match prv = 1 becuase that is a new provider
'so just the match_net = 2 and match_prv = 1 will be excluded.


'20200414 - we need to put in a check to also allow the match_prv = 8 if the flag flgReleaseSpecIfDifferent.
If UCase(flgReleaseSpecIfDifferent) = "Y" Then

'20200416 - if its only there b/c it's a type 1 we will check that and delete if we've sent the x-ref'd value before
'so... its our original query, but we will be checking only where it's a match_net of 1, and match_prv is null or 0 (zero is where it's trans tin, null is not populated/matched/blierr record)
'delete from outbound where our ppo is in the ppo and the filename is different
'20201018 - need to make a new query if enhanced client
If flgEnhancedClient = "Y" Then
    mainQry = " delete from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
          " " & _
          "where convert(varchar," & STRCLIENT_CODE & ".dbo.outbound_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.PPO_Code in( " & _
          "select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.PPO_Code_XREF as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _
          " on (" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[BLI_Private_Key] = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.PrivateKey " & _
          " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.ppo_code = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.ppo_code_xref " & _
          " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.in_file <> " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.in_file " & _
          " ) where " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_net in ('1') " & _
          " and (" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv in ('0') or " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv is null ) " & _
          " " & _
          ") "
'this was my select, but didnt work since we werent getting the x-ref'd value to compare to, they could be different between secondary and outbound
'          "select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.ppo_code as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _

        x = ExecuteSQL2(mainQry, spErr, sqlRow)

Else
    mainQry = " delete from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
          " " & _
          "where convert(varchar," & STRCLIENT_CODE & ".dbo.outbound_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.PPO_Code in( " & _
          "select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.PPO_Code_XREF as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _
          " on (" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[BLI_ID] = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.BLI_ID " & _
          " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.ppo_code = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.ppo_code_xref " & _
          " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.in_file <> " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.in_file " & _
          " ) where " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_net in ('1') " & _
          " and (" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv in ('0') or " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv is null ) " & _
          " " & _
          ") "
'this was my select, but didnt work since we werent getting the x-ref'd value to compare to, they could be different between secondary and outbound
'          "select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.ppo_code as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _

        x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If 'ends the if client is enhanced

'20200416 - end
'20201018 - need to make a new query if enhanced client
    If flgEnhancedClient = "Y" Then
    mainQry = " delete from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
                "where convert(varchar," & STRCLIENT_CODE & ".dbo.outbound_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.PPO_Code in( " & _
                "select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.PPO_Code_XREF as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _
                "on (" & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[BLI_Private_key] = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.PrivateKey " & _
                "and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.ppo_code = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.ppo_code_xref " & _
                "and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.in_file <> " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.in_file " & _
                "and (" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_net not in ('2') " & _
                "    or " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv not in ('1','8') " & _
                ")))"

    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    Else
    mainQry = " delete from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
                "where convert(varchar," & STRCLIENT_CODE & ".dbo.outbound_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.PPO_Code in( " & _
                "select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.PPO_Code_XREF as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _
                "on (" & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[BLI_ID] = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.BLI_ID " & _
                "and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.ppo_code = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.ppo_code_xref " & _
                "and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.in_file <> " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.in_file " & _
                "and (" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_net not in ('2') " & _
                "    or " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv not in ('1','8') " & _
                ")))"

    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    End If
Else

'20200416 - if its only there b/c it's a type 1 we will check that and delete if we've sent the x-ref'd value before
'so... its our original query, but we will be checking only where it's a match_net of 1, and match_prv is null or 0 (zero is where it's trans tin, null is not populated/matched/blierr record)
'delete from outbound where our ppo is in the ppo and the filename is different
'20201018 - need to make a new query if enhanced client
    If flgEnhancedClient = "Y" Then
        mainQry = " delete from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
                  " " & _
                  "where convert(varchar," & STRCLIENT_CODE & ".dbo.outbound_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.PPO_Code in( " & _
                  "select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.PPO_Code_XREF as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _
                  " on (" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[BLI_Private_Key] = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.PrivateKey " & _
                  " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.ppo_code = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.ppo_code_xref " & _
                  " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.in_file <> " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.in_file " & _
                  " ) where " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_net in ('1') " & _
                  " and (" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv in ('0','8') or " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv is null ) " & _
                  " " & _
                  ") "
'this was my select, but didnt work since we werent getting the x-ref'd value to compare to, they could be different between secondary and outbound
'          "select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.ppo_code as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _

        x = ExecuteSQL2(mainQry, spErr, sqlRow)
    Else
    If UCase(STRCLIENT_CODE) = "ACS158" And flgPrePend_PRV = "BLUE_" Then
    '20230501 we will not delete these, it deletes our records with the higher eff date.
    Else
        mainQry = " delete from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
                  " " & _
                  "where convert(varchar," & STRCLIENT_CODE & ".dbo.outbound_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.PPO_Code in( " & _
                  "select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.PPO_Code_XREF as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _
                  " on (" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[BLI_ID] = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.BLI_ID " & _
                  " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.ppo_code = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.ppo_code_xref " & _
                  " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.in_file <> " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.in_file " & _
                  " ) where " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_net in ('1') " & _
                  " and (" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv in ('0','8') or " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv is null ) " & _
                  " " & _
                  ") "
'this was my select, but didnt work since we werent getting the x-ref'd value to compare to, they could be different between secondary and outbound
'          "select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.ppo_code as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _


        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        End If
    End If

'this query here may not ever delete anything since we are addressing it above
'20201018 - need to make a new query if enhanced client
    If flgEnhancedClient = "Y" Then
        mainQry = " delete from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
                "where convert(varchar," & STRCLIENT_CODE & ".dbo.outbound_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.PPO_Code in( " & _
                "select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.PPO_Code_XREF as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _
                "on (" & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[BLI_Private_Key] = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.PrivateKey " & _
                "and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.ppo_code = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.ppo_code_xref " & _
                "and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.in_file <> " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.in_file " & _
                "and (" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_net not in ('2') " & _
                "    or " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv not in ('1') " & _
                ")))"

        x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
    Else
        mainQry = " delete from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
                "where convert(varchar," & STRCLIENT_CODE & ".dbo.outbound_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.PPO_Code in( " & _
                "select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.PPO_Code_XREF as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _
                "on (" & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[BLI_ID] = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.BLI_ID " & _
                "and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.ppo_code = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.ppo_code_xref " & _
                "and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.in_file <> " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.in_file " & _
                "and (" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_net not in ('2') " & _
                "    or " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv not in ('1') " & _
                ")))"

        x = ExecuteSQL2(mainQry, spErr, sqlRow)
    End If
End If

'mainQry = " delete from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
"where convert(varchar," & STRCLIENT_CODE & ".dbo.outbound_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.PPO_Code in( " & _
"select convert(varchar," & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key) + " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.ppo_code as MergedField from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref " & _
"on (" & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[BLI_ID] = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.BLI_ID " & _
"and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.ppo_code = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.ppo_code_xref " & _
"and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.in_file <> " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.in_file " & _
"and (" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_net not in ('2') or " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.match_prv not in ('1'))))"

'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20200409 - end




'20180529 - one final delete statement
'this will delete where the key is in edi_providers, but not edi_networks, and we are trying to send it as nonPAR.
'By being in edi_providers and not edi_networks, would imply that we did not receive a repricing PPO on perhaps a cleanup file.
'maybe create a view, just of the keys

'20201018 - need to make a new query if enhanced client
    If flgEnhancedClient = "Y" Then
        mainQry = " delete from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
                  " " & _
                  " where " & _
                  " " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.BLI_Private_Key in ( " & _
                  " select BLI_Private_Key from " & STRCLIENT_CODE & ".dbo.EDI_Providers where BLI_Private_Key not in " & _
                  "  (select PrivateKey from " & STRCLIENT_CODE & ".dbo.EDI_Networks) )"
        '          " on (" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[BLI_ID] = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.BLI_ID " & _
        '          " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.ppo_code = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.ppo_code_xref " & _
        '          " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.in_file <> " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.in_file ) "
        
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
    Else
        mainQry = " delete from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
                  " " & _
                  " where " & _
                  " " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.bli_id in ( " & _
                  " select bli_id from " & STRCLIENT_CODE & ".dbo.EDI_Providers where bli_id not in " & _
                  "  (select BLI_ID from " & STRCLIENT_CODE & ".dbo.EDI_Networks) )"
        '          " on (" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[BLI_ID] = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.BLI_ID " & _
        '          " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.ppo_code = " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.ppo_code_xref " & _
        '          " and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.in_file <> " & STRCLIENT_CODE & ".dbo.Temp_EDI_Networks_Xref.in_file ) "
        
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
    End If
'Stop
'20180529 - end

'20201213
If flgEnhancedClient = "Y" Then
    If flgReleaseNonParIfPar = "N" Then
        mainQry = "delete a from " & STRCLIENT_CODE & ".dbo.[Outbound_EDI_Providers] a " & _
              " left join " & STRCLIENT_CODE & ".[dbo].[Outbound_EDI_Providers] b " & _
              " on a.bli_private_key = b.bli_private_key " & _
              " where (a.ppo_code = '' and b.ppo_code <> '') "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
    End If
End If
'20201213 - end

'20200415 - lets try de-duping outbound
'    mainQry = "DELETE FROM " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers WHERE [bli_key] NOT IN(" & _
'        "Select min([bli_key]) From " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers Group By [bli_id],ppo_code, [effective_date], [termination_date], npi, spec_code)"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'If UCase(STRCLIENT_CODE) = "BPA019" Then
If UCase(flgReleaseSpecIfDifferent) = "Y" Then
'Dim SQL As String


    mainQry = "drop table " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers_deduped "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    If spErr Like "*because it does not exist*" Then
                    spErr = ""
    End If
    

'SQL = "truncate table " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers_deduped "
'x = ExecuteSQL2(SQL, spErr, sqlRow)


'20200415 - we want to de-dup our outbound table.
'20201018 - need to make a new query if enhanced client
    If flgEnhancedClient = "Y" Then
        mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Outbound_EDI_Providers_deduped](" & _
            "[Sub_Entity_Code] [nvarchar](MAX) NULL, [Sub_Type] [nvarchar](MAX) NULL,[Sub_Name] [nvarchar](MAX) NULL, " & _
            "[Sub_ID_Code_Qual] [nvarchar](MAX) NULL, [Sub_ID_Code] [nvarchar](MAX) NULL, [Sub_Entity_Code40] [nvarchar](MAX) NULL, " & _
            "[Sub_Type40] [nvarchar](MAX) NULL, [Sub_Name40] [nvarchar](MAX) NULL, [Sub_ID_Code_Qual40] [nvarchar](MAX) NULL, " & _
            "[Sub_ID_Code40] [nvarchar](MAX) NULL, [Tel_Number] [nvarchar](10) NULL, [Fax_Number] [nvarchar](10) NULL, " & _
            "[85_Entity_ID_Code] [nvarchar](3) NULL, [85_Type] [nvarchar](50) NULL, [85_Last_org] [nvarchar](50) NULL, " & _
            "[85_First] [nvarchar](50) NULL, [85_Middle] [nvarchar](50) NULL, [85_Prefix] [nvarchar](50) NULL, " & _
            "[85_Suffix] [nvarchar](50) NULL, [85_ID_Code_Qual] [nvarchar](50) NULL, [85_SSN_TIN] [nvarchar](50) NULL, [85_Addr1] [nvarchar](50) NULL, [85_Addr2] [nvarchar](50) NULL, [85_City] [nvarchar](50) NULL, [85_State] [nvarchar](50) NULL, [85_Zip] [nvarchar](50) NULL, [85_Country] [nvarchar](50) NULL, [BLI_ID] [nvarchar](50) NULL, " & _
            "[Claim_Num] [nvarchar](50) NULL, [82_Entity_ID_Code] [nvarchar](50) NULL, [82_Type] [nvarchar](50) NULL, [82_Last_org] [nvarchar](50) NULL, [82_First] [nvarchar](50) NULL, [82_Middle] [nvarchar](50) NULL, [82_Prefix] [nvarchar](50) NULL, [82_Suffix] [nvarchar](50) NULL, [PRV_Degree] [nvarchar](10) NULL, [Spec_Code] [nvarchar](50) NULL, [Medicare_Number] [nvarchar](50) NULL, [Medicaid_Number] [nvarchar](50) NULL, [UPIN_Number] [nvarchar](50) NULL, [Effective_Date] [nvarchar](50) NULL, [Termination_Date] [nvarchar](50) NULL, [PPO_Code] [nvarchar](50) NULL, [FA_Entity_ID_Code] [nvarchar](50) NULL, [FA_Type] [nvarchar](50) NULL, [FA_Last_Org] [nvarchar](50) NULL, [FA_Addr1] [nvarchar](50) NULL, [FA_Addr2] [nvarchar](50) NULL, [FA_City] [nvarchar](50) NULL, [FA_State] [nvarchar](50) NULL, " & _
            "[FA_Zip] [nvarchar](50) NULL, [FA_Country] [nvarchar](50) NULL, [Pos] [int] NULL, [ZP4_Addr1] [nvarchar](80) NULL, [ZP4_City] [nvarchar](25) NULL, [ZP4_State] [nvarchar](2) NULL, [ZP4_Zip] [nvarchar](5) NULL, [ZP4_Zip4] [nvarchar](4) NULL, [ZP4_County] [varchar](20) NULL, [ZP4_leftovers] [nvarchar](50) NULL, [ZP4_DPVConfirm] [nvarchar](1) NULL, [ZP4_Addr2] [nvarchar](50) NULL, [ZP4_Errors] [ntext] NULL, [BLI_Key] [bigint] NULL, [ZP4_Addr1_FA] [nvarchar](80) NULL, " & _
            "[ZP4_City_FA] [nvarchar](25) NULL, [ZP4_State_FA] [nvarchar](2) NULL, [ZP4_Zip_FA] [nvarchar](5) NULL, [ZP4_Zip4_FA] [nvarchar](4) NULL, [ZP4_County_FA] [varchar](20) NULL, [ZP4_leftovers_FA] [nvarchar](50) NULL, [ZP4_DPVConfirm_FA] [nvarchar](1) NULL, " & _
            "[ZP4_Errors_FA] [ntext] NULL, [Client_code] [nvarchar](50) NULL, [In_file] [nvarchar](50) NULL, [Pay_To] [nvarchar](8) NULL, [NPI] [nvarchar](10) NULL, [pricing] [char](1) NULL, " & _
            "[panel] [char](1) NULL, [sched] [varchar](6) NULL, [dtype] [char](1) NULL, [drate] [decimal](7, 3) NULL, [contract] [varchar](7) NULL, [contract2] [varchar](5) NULL, " & _
            "[contract_style] [varchar](1) NULL, [Release_Flag] [varchar](20) NULL, [Not_Xref_PPO] [nvarchar](100) NULL, [Lookup_result] [varchar](20) NULL, [REF_D9] [nvarchar](50) NULL, [BLI_Office_Key] [varchar](50) NULL,[BLI_Private_Key] [varchar](50) NULL)"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
                    
        mainQry = "CREATE UNIQUE NONCLUSTERED INDEX [IX_Outbound_EDI_Providers_deduped] ON " & STRCLIENT_CODE & ".[dbo].[Outbound_EDI_Providers_deduped] " & _
            "( " & _
            "[BLI_Private_Key] ASC, " & _
            "[PPO_Code] ASC, " & _
            "[Effective_Date] ASC, " & _
            "[Termination_Date] ASC, " & _
            "[Spec_Code] ASC, " & _
            "[NPI] Asc " & _
            ")WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, SORT_IN_TEMPDB = OFF, IGNORE_DUP_KEY = ON, DROP_EXISTING = OFF, ONLINE = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) "
        x = ExecuteSQL(mainQry, rscol, rsmodal)
    Else
    '20220706 - we need to do a check to see if we are doing both NPIs, if so, our structure is changed a little bit with the NPI82 and NPI85
    If UCase(flgExportBothNPIs) = "Y" Then
        mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Outbound_EDI_Providers_deduped](" & _
            "[Sub_Entity_Code] [nvarchar](MAX) NULL, [Sub_Type] [nvarchar](MAX) NULL,[Sub_Name] [nvarchar](MAX) NULL, " & _
            "[Sub_ID_Code_Qual] [nvarchar](MAX) NULL, [Sub_ID_Code] [nvarchar](MAX) NULL, [Sub_Entity_Code40] [nvarchar](MAX) NULL, " & _
            "[Sub_Type40] [nvarchar](MAX) NULL, [Sub_Name40] [nvarchar](MAX) NULL, [Sub_ID_Code_Qual40] [nvarchar](MAX) NULL, " & _
            "[Sub_ID_Code40] [nvarchar](MAX) NULL, [Tel_Number] [nvarchar](10) NULL, [Fax_Number] [nvarchar](10) NULL, " & _
            "[85_Entity_ID_Code] [nvarchar](3) NULL, [85_Type] [nvarchar](50) NULL, [85_Last_org] [nvarchar](50) NULL, " & _
            "[85_First] [nvarchar](50) NULL, [85_Middle] [nvarchar](50) NULL, [85_Prefix] [nvarchar](50) NULL, " & _
            "[85_Suffix] [nvarchar](50) NULL, [85_ID_Code_Qual] [nvarchar](50) NULL, [85_SSN_TIN] [nvarchar](50) NULL, [85_Addr1] [nvarchar](50) NULL, [85_Addr2] [nvarchar](50) NULL, [85_City] [nvarchar](50) NULL, [85_State] [nvarchar](50) NULL, [85_Zip] [nvarchar](50) NULL, [85_Country] [nvarchar](50) NULL, [BLI_ID] [nvarchar](50) NULL, " & _
            "[Claim_Num] [nvarchar](50) NULL, [82_Entity_ID_Code] [nvarchar](50) NULL, [82_Type] [nvarchar](50) NULL, [82_Last_org] [nvarchar](50) NULL, [82_First] [nvarchar](50) NULL, [82_Middle] [nvarchar](50) NULL, [82_Prefix] [nvarchar](50) NULL, [82_Suffix] [nvarchar](50) NULL, [PRV_Degree] [nvarchar](10) NULL, [Spec_Code] [nvarchar](50) NULL, [Medicare_Number] [nvarchar](50) NULL, [Medicaid_Number] [nvarchar](50) NULL, [UPIN_Number] [nvarchar](50) NULL, [Effective_Date] [nvarchar](50) NULL, [Termination_Date] [nvarchar](50) NULL, [PPO_Code] [nvarchar](50) NULL, [FA_Entity_ID_Code] [nvarchar](50) NULL, [FA_Type] [nvarchar](50) NULL, [FA_Last_Org] [nvarchar](50) NULL, [FA_Addr1] [nvarchar](50) NULL, [FA_Addr2] [nvarchar](50) NULL, [FA_City] [nvarchar](50) NULL, [FA_State] [nvarchar](50) NULL, " & _
            "[FA_Zip] [nvarchar](50) NULL, [FA_Country] [nvarchar](50) NULL, [Pos] [int] NULL, [ZP4_Addr1] [nvarchar](80) NULL, [ZP4_City] [nvarchar](25) NULL, [ZP4_State] [nvarchar](2) NULL, [ZP4_Zip] [nvarchar](5) NULL, [ZP4_Zip4] [nvarchar](4) NULL, [ZP4_County] [varchar](20) NULL, [ZP4_leftovers] [nvarchar](50) NULL, [ZP4_DPVConfirm] [nvarchar](1) NULL, [ZP4_Addr2] [nvarchar](50) NULL, [ZP4_Errors] [ntext] NULL, [BLI_Key] [bigint] NULL, [ZP4_Addr1_FA] [nvarchar](80) NULL, " & _
            "[ZP4_City_FA] [nvarchar](25) NULL, [ZP4_State_FA] [nvarchar](2) NULL, [ZP4_Zip_FA] [nvarchar](5) NULL, [ZP4_Zip4_FA] [nvarchar](4) NULL, [ZP4_County_FA] [varchar](20) NULL, [ZP4_leftovers_FA] [nvarchar](50) NULL, [ZP4_DPVConfirm_FA] [nvarchar](1) NULL, " & _
            "[ZP4_Errors_FA] [ntext] NULL, [Client_code] [nvarchar](50) NULL, [In_file] [nvarchar](50) NULL, [Pay_To] [nvarchar](8) NULL, [NPI] [nvarchar](10) NULL, [pricing] [char](1) NULL, " & _
            "[panel] [char](1) NULL, [sched] [varchar](6) NULL, [dtype] [char](1) NULL, [drate] [decimal](7, 3) NULL, [contract] [varchar](7) NULL, [contract2] [varchar](5) NULL, " & _
            "[contract_style] [varchar](1) NULL, [Release_Flag] [varchar](20) NULL, [Not_Xref_PPO] [nvarchar](100) NULL, [Lookup_result] [varchar](20) NULL, [REF_D9] [nvarchar](50) NULL, [NPI82] [nvarchar](10) NULL, [NPI85] [nvarchar](10) NULL ) "
        x = ExecuteSQL(mainQry, rscol, rsmodal)
                    
        mainQry = "CREATE UNIQUE NONCLUSTERED INDEX [IX_Outbound_EDI_Providers_deduped] ON " & STRCLIENT_CODE & ".[dbo].[Outbound_EDI_Providers_deduped] " & _
            "( " & _
            "[BLI_ID] ASC, " & _
            "[PPO_Code] ASC, " & _
            "[Effective_Date] ASC, " & _
            "[Termination_Date] ASC, " & _
            "[Spec_Code] ASC, " & _
            "[NPI82] Asc, " & _
            "[NPI85] Asc, " & _
            ")WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, SORT_IN_TEMPDB = OFF, IGNORE_DUP_KEY = ON, DROP_EXISTING = OFF, ONLINE = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) "
        x = ExecuteSQL(mainQry, rscol, rsmodal)
    Else
    
        mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Outbound_EDI_Providers_deduped](" & _
            "[Sub_Entity_Code] [nvarchar](MAX) NULL, [Sub_Type] [nvarchar](MAX) NULL,[Sub_Name] [nvarchar](MAX) NULL, " & _
            "[Sub_ID_Code_Qual] [nvarchar](MAX) NULL, [Sub_ID_Code] [nvarchar](MAX) NULL, [Sub_Entity_Code40] [nvarchar](MAX) NULL, " & _
            "[Sub_Type40] [nvarchar](MAX) NULL, [Sub_Name40] [nvarchar](MAX) NULL, [Sub_ID_Code_Qual40] [nvarchar](MAX) NULL, " & _
            "[Sub_ID_Code40] [nvarchar](MAX) NULL, [Tel_Number] [nvarchar](10) NULL, [Fax_Number] [nvarchar](10) NULL, " & _
            "[85_Entity_ID_Code] [nvarchar](3) NULL, [85_Type] [nvarchar](50) NULL, [85_Last_org] [nvarchar](50) NULL, " & _
            "[85_First] [nvarchar](50) NULL, [85_Middle] [nvarchar](50) NULL, [85_Prefix] [nvarchar](50) NULL, " & _
            "[85_Suffix] [nvarchar](50) NULL, [85_ID_Code_Qual] [nvarchar](50) NULL, [85_SSN_TIN] [nvarchar](50) NULL, [85_Addr1] [nvarchar](50) NULL, [85_Addr2] [nvarchar](50) NULL, [85_City] [nvarchar](50) NULL, [85_State] [nvarchar](50) NULL, [85_Zip] [nvarchar](50) NULL, [85_Country] [nvarchar](50) NULL, [BLI_ID] [nvarchar](50) NULL, " & _
            "[Claim_Num] [nvarchar](50) NULL, [82_Entity_ID_Code] [nvarchar](50) NULL, [82_Type] [nvarchar](50) NULL, [82_Last_org] [nvarchar](50) NULL, [82_First] [nvarchar](50) NULL, [82_Middle] [nvarchar](50) NULL, [82_Prefix] [nvarchar](50) NULL, [82_Suffix] [nvarchar](50) NULL, [PRV_Degree] [nvarchar](10) NULL, [Spec_Code] [nvarchar](50) NULL, [Medicare_Number] [nvarchar](50) NULL, [Medicaid_Number] [nvarchar](50) NULL, [UPIN_Number] [nvarchar](50) NULL, [Effective_Date] [nvarchar](50) NULL, [Termination_Date] [nvarchar](50) NULL, [PPO_Code] [nvarchar](50) NULL, [FA_Entity_ID_Code] [nvarchar](50) NULL, [FA_Type] [nvarchar](50) NULL, [FA_Last_Org] [nvarchar](50) NULL, [FA_Addr1] [nvarchar](50) NULL, [FA_Addr2] [nvarchar](50) NULL, [FA_City] [nvarchar](50) NULL, [FA_State] [nvarchar](50) NULL, " & _
            "[FA_Zip] [nvarchar](50) NULL, [FA_Country] [nvarchar](50) NULL, [Pos] [int] NULL, [ZP4_Addr1] [nvarchar](80) NULL, [ZP4_City] [nvarchar](25) NULL, [ZP4_State] [nvarchar](2) NULL, [ZP4_Zip] [nvarchar](5) NULL, [ZP4_Zip4] [nvarchar](4) NULL, [ZP4_County] [varchar](20) NULL, [ZP4_leftovers] [nvarchar](50) NULL, [ZP4_DPVConfirm] [nvarchar](1) NULL, [ZP4_Addr2] [nvarchar](50) NULL, [ZP4_Errors] [ntext] NULL, [BLI_Key] [bigint] NULL, [ZP4_Addr1_FA] [nvarchar](80) NULL, " & _
            "[ZP4_City_FA] [nvarchar](25) NULL, [ZP4_State_FA] [nvarchar](2) NULL, [ZP4_Zip_FA] [nvarchar](5) NULL, [ZP4_Zip4_FA] [nvarchar](4) NULL, [ZP4_County_FA] [varchar](20) NULL, [ZP4_leftovers_FA] [nvarchar](50) NULL, [ZP4_DPVConfirm_FA] [nvarchar](1) NULL, " & _
            "[ZP4_Errors_FA] [ntext] NULL, [Client_code] [nvarchar](50) NULL, [In_file] [nvarchar](50) NULL, [Pay_To] [nvarchar](8) NULL, [NPI] [nvarchar](10) NULL, [pricing] [char](1) NULL, " & _
            "[panel] [char](1) NULL, [sched] [varchar](6) NULL, [dtype] [char](1) NULL, [drate] [decimal](7, 3) NULL, [contract] [varchar](7) NULL, [contract2] [varchar](5) NULL, " & _
            "[contract_style] [varchar](1) NULL, [Release_Flag] [varchar](20) NULL, [Not_Xref_PPO] [nvarchar](100) NULL, [Lookup_result] [varchar](20) NULL, [REF_D9] [nvarchar](50) NULL ) "
        x = ExecuteSQL(mainQry, rscol, rsmodal)
                    
        mainQry = "CREATE UNIQUE NONCLUSTERED INDEX [IX_Outbound_EDI_Providers_deduped] ON " & STRCLIENT_CODE & ".[dbo].[Outbound_EDI_Providers_deduped] " & _
            "( " & _
            "[BLI_ID] ASC, " & _
            "[PPO_Code] ASC, " & _
            "[Effective_Date] ASC, " & _
            "[Termination_Date] ASC, " & _
            "[Spec_Code] ASC, " & _
            "[NPI] Asc " & _
            ")WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, SORT_IN_TEMPDB = OFF, IGNORE_DUP_KEY = ON, DROP_EXISTING = OFF, ONLINE = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) "
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        End If '20220706 end
    '20200415 - end
    End If

SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers_deduped " & _
            "Select * FROM " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers "
            x = ExecuteSQL2(SQL, spErr, sqlRow)

            '20131115
                If spErr Like "*Duplicate key was ignored*" Then
                spErr = ""
                End If
                
SQL = "truncate table " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers " & _
            "Select * FROM " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers_deduped "
            x = ExecuteSQL2(SQL, spErr, sqlRow)

End If


'20140819 - get the right count
'SQL = "Select count([Prov Id]) FROM " & STRCLIENT_CODE & ".dbo.Luminx1"
'       x = ExecuteSQL(SQL, rscol, rsmodal)
'       cntOutbound = Trim(rscol(0, 0))
'20140819 - end
                                               
'20200415 - end


If UCase(flgClient_Export_Format) <> "LUMINX" Then
    '20170831
'    If UCase(flgUse_BLI_Key_Xref) = "Y" Then
'        mainQry = " update " & STRCLIENT_CODE & ".dbo.Eldorado1 set [Prov ID] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.ident, " & _
'        " [client id] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.sub_tin " & _
'        " from " & _
'        " " & STRCLIENT_CODE & ".dbo.Eldorado1 join " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref on (" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.BLI_ID) "
'        x = ExecuteSQL2(mainQry, spErr, sqlRow)
'
'        mainQry = " update " & STRCLIENT_CODE & ".dbo.Eldorado1 set [Prov ID] = 'BLI' + [Prov ID] "
'        x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    End If
    '20170831 - end
Call ExportPRV
'20220225 - final update call
'20220321 - lets make it in an IF statement
If flgUseSurehitViewer = "Y" Then
    Update_BLI_Providers_Tracking_4
End If
'20220225
Else
Call ExportPRV_Luminx
If UCase(flgCreate_LXBLICPV_file) = "Y" Then
Call Export_LXBLICPV
End If
End If

If Len(spErr) > 0 Then GoTo SP_SQL_Error

Call frmMain_step_13_done

'20170731
EndTime14 = Now
totaltime1 = ""
totaltime2 = ""
totaltime3 = ""
totaltime4 = ""
totaltime5 = ""
totaltime6 = ""
totaltime7 = ""
totaltime8 = ""
totaltime9 = ""
totaltime10 = ""
totaltime11 = ""
totaltime12 = ""
totaltime13 = ""
totaltime14 = ""
If UCase(flgRecordProcessingTime) = "Y" Then
    totaltime1 = EndTime1 - StartTime1
    totaltime2 = EndTime2 - StartTime2
    totaltime3 = EndTime3 - StartTime3
    totaltime4 = EndTime4 - StartTime4
    totaltime5 = EndTime5 - StartTime5
    totaltime6 = EndTime6 - StartTime6
    totaltime7 = EndTime7 - StartTime7
    totaltime8 = EndTime8 - StartTime8
    totaltime9 = EndTime9 - StartTime9
    totaltime10 = EndTime10 - StartTime10
    totaltime11 = EndTime11 - StartTime11
    totaltime12 = EndTime12 - StartTime12
    totaltime13 = EndTime13 - StartTime13
    totaltime14 = EndTime14 - StartTime14
    totaltime1 = Left(CStr(totaltime1), InStr(CStr(totaltime1), ".") + 2)
    totaltime2 = Left(CStr(totaltime2), InStr(CStr(totaltime2), ".") + 2)
    totaltime3 = Left(CStr(totaltime3), InStr(CStr(totaltime3), ".") + 2)
    totaltime4 = Left(CStr(totaltime4), InStr(CStr(totaltime4), ".") + 2)
    totaltime5 = Left(CStr(totaltime5), InStr(CStr(totaltime5), ".") + 2)
    totaltime6 = Left(CStr(totaltime6), InStr(CStr(totaltime6), ".") + 2)
    totaltime7 = Left(CStr(totaltime7), InStr(CStr(totaltime7), ".") + 2)
    totaltime8 = Left(CStr(totaltime8), InStr(CStr(totaltime8), ".") + 2)
    totaltime9 = Left(CStr(totaltime9), InStr(CStr(totaltime9), ".") + 2)
    totaltime10 = Left(CStr(totaltime10), InStr(CStr(totaltime10), ".") + 2)
    totaltime11 = Left(CStr(totaltime11), InStr(CStr(totaltime11), ".") + 2)
    totaltime12 = Left(CStr(totaltime12), InStr(CStr(totaltime12), ".") + 2)
    totaltime13 = Left(CStr(totaltime13), InStr(CStr(totaltime13), ".") + 2)
    totaltime14 = Left(CStr(totaltime14), InStr(CStr(totaltime14), ".") + 2)
'20170731

'20170731 - we need to write our times to the table.
mainQry = "insert into Table_Processing_Time( " & _
          "Client, StartTime1, EndTime1, TotalTime1, StartTime2, EndTime2, TotalTime2, StartTime3, EndTime3, TotalTime3, " & _
          "StartTime4, EndTime4, TotalTime4, StartTime5, EndTime5, TotalTime5, StartTime6, EndTime6, TotalTime6, " & _
          "StartTime7, EndTime7, TotalTime7, StartTime8, EndTime8, TotalTime8, StartTime9, EndTime9, TotalTime9, " & _
          "StartTime10, EndTime10, TotalTime10, StartTime11, EndTime11, TotalTime11, StartTime12, EndTime12, TotalTime12, " & _
          "StartTime13, EndTime13, TotalTime13, StartTime14, EndTime14, TotalTime14, In_File, InCount, Add_Date, User_ID) " & _
          "SELECT '" & STRCLIENT_CODE & "', '" & StartTime1 & "', '" & EndTime1 & "', '" & totaltime1 & "', '" & StartTime2 & "', '" & EndTime2 & "', '" & totaltime2 & "', '" & StartTime3 & "', '" & EndTime3 & "', '" & totaltime3 & "', " & _
          " '" & StartTime4 & "', '" & EndTime4 & "', '" & totaltime4 & "', '" & StartTime5 & "', '" & EndTime5 & "', '" & totaltime5 & "', '" & StartTime6 & "', '" & EndTime6 & "', '" & totaltime6 & "', " & _
          " '" & StartTime7 & "', '" & EndTime7 & "', '" & totaltime7 & "', '" & StartTime8 & "', '" & EndTime8 & "', '" & totaltime8 & "', '" & StartTime9 & "', '" & EndTime9 & "', '" & totaltime9 & "', " & _
          " '" & StartTime10 & "', '" & EndTime10 & "', '" & totaltime10 & "', '" & StartTime11 & "', '" & EndTime11 & "', '" & totaltime11 & "', '" & StartTime12 & "', '" & EndTime12 & "', '" & totaltime12 & "', " & _
          " '" & StartTime13 & "', '" & EndTime13 & "', '" & totaltime13 & "', '" & StartTime14 & "', '" & EndTime14 & "', '" & totaltime14 & "', '" & inputFile & "', '" & cntClaims1 & "',  getdate(), '" & SH_username & "' "
          
          'SH_username
           x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If 'this ends our "flgRecordProcessingTime" logic statement.
'20170731

'20171012
If UCase(flgInitial_Provider_Intro_Tracking) = "Y" Then
'20171005 - time to update Initial_provider_intro table
'BLI_ID VarChar(50)
'in_file VarChar(50)
'Count_First_Day int
'Add_Date    datetime

'SELECT distinct a.BLI_ID, a.In_file, count(a.bli_id) as instances
'                From ccm070.dbo.Inbound_EDI_Providers a
'                group by a.bli_id, a.in_file

'this takes from inbound, and if key not in our initial_provider_intro table, it adds it
'however, this should probabaly be from outbound or eldorado1
'still leaves us with the pickle of being in edi_providers, so do we say where added to edi_providers today?
'if not then we could be adding if provider record is "new" because of new PPO affiliation.
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Initial_provider_intro (BLI_ID, In_file, Count_first_day) " & _
                "SELECT a.BLI_ID, a.In_file, count(a.bli_id) as instances " & _
                "From " & STRCLIENT_CODE & ".dbo.outbound_EDI_Providers a " & _
                " " & _
                "where a.BLI_ID not in (select bli_id from " & STRCLIENT_CODE & ".dbo.Initial_provider_intro) " & _
                "group by a.bli_id, a.in_file "
                x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20171007 - could be easier to do a delete where files in initial_provider_intro
'that have todays date that are not in edi_providers with todays date
'mainQry = "delete from " & STRCLIENT_CODE & ".dbo.Initial_provider_intro " & _
            "where " & STRCLIENT_CODE & ".dbo.Initial_provider_intro.BLI_ID not in (select bli_id from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers " & _
            "where " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.bli_id in (select bli_id from " & _
            "" & STRCLIENT_CODE & ".dbo.edi_providers where convert(varchar," & STRCLIENT_CODE & ".dbo.edi_providers.add_date,23) = CONVERT(VARCHAR, GETDATE(), 23) ) " & _
            "group by bli_id, in_file ) "
'                x = ExecuteSQL2(mainQry, spErr, sqlRow)
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.Initial_provider_intro " & _
            "where " & STRCLIENT_CODE & ".dbo.Initial_provider_intro.BLI_ID not in (select bli_id from " & STRCLIENT_CODE & ".dbo.edi_providers " & _
            "where " & STRCLIENT_CODE & ".dbo.Initial_provider_intro.bli_id in (select bli_id from " & _
            "" & STRCLIENT_CODE & ".dbo.edi_providers where convert(varchar," & STRCLIENT_CODE & ".dbo.edi_providers.add_date,23) = CONVERT(VARCHAR, GETDATE(), 23) ) " & _
            " ) and " & STRCLIENT_CODE & ".dbo.Initial_provider_intro.in_file = '" & inputFile & "' "
            'getting rid of the "group by bli_id, in_file"
                x = ExecuteSQL2(mainQry, spErr, sqlRow)


'this increments our counter of times seen in initial_provider_intro by the number of times its in inbound for
'a different file name, however, we should account for the same day it was initially added.
'but we should use this for the filename being the same increment the total minus 1 since we added our single
'initial 1 record above to get our total from the file we saw the record in the first time.
'this isnt working, so maybe we will do the bottom one with 2 tweaks, which is fine.
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Initial_provider_intro " & _
                "set count_first_day = count_first_day + instances - 1 " & _
                "from " & _
                "SELECT a.BLI_ID, a.In_file, count(a.bli_id) as instances " & _
                "From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
                " " & _
                "where a.in_file = in_file from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers join " & STRCLIENT_CODE & ".dbo.Initial_provider_intro on a.BLI_ID = Bli_id " & _
                " " & _
                "  group by a.bli_id, a.in_file "
'                x = ExecuteSQL2(mainQry, spErr, sqlRow)

'use this for doing the count increment on the full file from inbound when
'the file DOES match the orig filename and date is same
'we do a minus 1 since we got the single listing from outbound above,
'so if there 10 claims, we exported 1, so we do our count on inbound and
'see we have 10 but minus 1 is 9 more to add, totalling 10.
mainQry = "Use " & STRCLIENT_CODE & " ;with [update_the_first_time] as ( " & _
          "select " & _
          "in_file = [inbound_edi_providers].[in_file] " & _
          ", count_to_add = count([inbound_edi_providers].[bli_id]) - 1" & _
          "From " & _
          "[dbo].[inbound_edi_providers] " & _
          "Group By " & _
          "[inbound_edi_providers].[bli_id], [inbound_edi_providers].[in_file]) " & _
          "Update " & _
          "[initial_provider_intro] " & _
          "SET " & _
          "[initial_provider_intro].[count_first_day] = [initial_provider_intro].[count_first_day] + [update_the_first_time].[count_to_add] " & _
          "From " & _
          "[initial_provider_intro]  " & _
          "INNER JOIN [update_the_first_time] ON [initial_provider_intro].[in_file] = [update_the_first_time].[in_file]  " & _
          "and convert(varchar,[initial_provider_intro].add_date,23) = CONVERT(VARCHAR, GETDATE(), 23) "

x = ExecuteSQL2(mainQry, spErr, sqlRow)

'use this for doing the count increment on the full file from inbound when
'the file DOES NOT match the orig filename and date is same
'we do a minus 1 since we got the single listing from outbound above,
'so if there 10 claims, we exported 1, so we do our count on inbound and
'see we have 10 but minus 1 is 9 more to add, totalling 10.
mainQry = "Use " & STRCLIENT_CODE & " ;with [update_the_first_time] as ( " & _
          "select " & _
          "in_file = [inbound_edi_providers].[in_file] " & _
          ", count_to_add = count([inbound_edi_providers].[bli_id]) " & _
          "From " & _
          "[dbo].[inbound_edi_providers] " & _
          "Group By " & _
          "[inbound_edi_providers].[bli_id], [inbound_edi_providers].[in_file]) " & _
          "Update " & _
          "[initial_provider_intro] " & _
          "SET " & _
          "[initial_provider_intro].[count_first_day] = [initial_provider_intro].[count_first_day] + [update_the_first_time].[count_to_add] " & _
          "From " & _
          "[initial_provider_intro]  " & _
          "INNER JOIN [update_the_first_time] ON [initial_provider_intro].[in_file] <> [update_the_first_time].[in_file]  " & _
          "and convert(varchar,[initial_provider_intro].add_date,23) = CONVERT(VARCHAR, GETDATE(), 23) "

x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
        
mainQry = "Use Surehit"
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If
'20171005 - end
'20171012 - end
Call Truncate_tables_for_flgSkipNames


'20121004 - djs - if we skipped the file due to duplicate
SkippedDuplicateFile:
'20130523 - added flgAbort = "S" for when we opt to skip a file.
If flgDuplicateFileDetected = "Y" Then
flgAbort = ""
Call frmMain_file_skipped
Else
Call frmMain_file_done
End If
flgDuplicateFileDetected = ""
spErr = ""
'end 20121004


WriteToClaims_Error:
    End If

NextFile:
If flgAbort = "E" Then
integerOfFileSelected = File1.ListCount
End If
Next
cmdInbound.Visible = True
cmdSecondary.Visible = True
cmdOutbound.Visible = True

'ExitingProgram:
'integerOfFileSelected = File1.ListCount
'Next
'cmdInbound.Visible = True
'cmdSecondary.Visible = True
'cmdOutbound.Visible = True

'20201214
WeAreEndingProgram:
 Exit Sub
Import_Failed:
    strImportFailed = "N"
    x = MsgBox("The import/export of file " & inputFile & " failed.  Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel)
    If x = 1 Then GoTo WriteToClaims_Error
    Exit Sub

Aborted:
    Screen.MousePointer = vbDefault
    mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    If Len(spErr) > 0 Then GoTo SP_SQL_Error

    If flgAbort = "S" Then
        MsgBox ("File " & inputFile & " is being skipped.  It should be backed out and run again later.")
        flgAbort = "N"
        SQL = "TRUNCATE TABLE Chekka"
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        GoTo WriteToClaims_Error
    Else
        If flgAbort = "E" Then
            MsgBox ("Program is ending.  Current file should be backed out.")
            Exit Sub
        End If
    End If


SP_SQL_Error:
    x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Houston, we have a problem... ERROR")
    mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    spErr = ""
    If x = 1 Then GoTo WriteToClaims_Error
End Sub

Private Sub cmdKickoffAlt_Click()
'20150902 - need to set an alternate run location for GrandSlam if the database cannot be accessed.
    flgAltKickoff = "Y"
    Call cmdKickoff_Click
End Sub

Private Sub cmdOutbound_Click()
    viewTable = "Outbound_EDI_Providers"
    frmViewer.Show 1
End Sub

Private Sub cmdSecondary_Click()
    viewTable = "Secondary_EDI_Providers"
    frmViewer.Show 1
End Sub

Private Sub cmdProcRpt_Click()
    frmChooseClient.Show 1
End Sub

Private Sub cmdSelectAll_Click()
'20170403
If UCase(Left(frmMain.txtLocationPath.Text, 3)) = "N:\" Then
    File1.Path = frmMain.txtLocationPath.Text
    '20170427 - adding these to give us a full path
'    Dir1.Path = Right(frmMain.txtLocationPath.Text, Len(frmMain.txtLocationPath.Text) - 3)
    Dir1.Path = File1.Path
    Drive1.Drive = Left(frmMain.txtLocationPath.Text, 2)
    
    'when go normal then hit select all button we have:
    '?drive1.Drive
    'n: [\\BLI-FP01\SureHit]
    '?file1.Path
    'n:\CCM070\inbound\test
    '?dir1.Path
    'n:\CCM070\inbound\test
End If

For x = 0 To File1.ListCount - 1
    File1.Selected(x) = True
Next

End Sub

Private Sub cmdWeb_Click()
Dim x

x = Shell("P:\_Utilities_VB_Processors\Surehit_Front_End\Surehit_Viewer.exe", vbNormalFocus)

'    MsgBox ("The area you are entering is PRODUCTION DATA.  There is no web test area.")
'    frmWeb.Show
End Sub

Private Sub Dir1_Change()
    File1.Path = Dir1.Path
End Sub

Private Sub Drive1_Change()
    Dir1.Path = Drive1.Drive
End Sub

Private Sub Drive2_Change()
    Dir2.Path = Drive2.Drive
End Sub

Private Sub File1_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = 2 Then
        frmMain.PopupMenu mnuTop
    End If
End Sub

Private Sub Form_Load()
    Call GetSecrets
    Call SureHit_Conn
    Drive1.Drive = "N:\"

cmdKickoff.Enabled = False
'20130215 - call the login screen
frmLogin.Show vbModal

End Sub

Private Sub lstFileList_Click()
lstFileList.ToolTipText = lstFileList.Text
End Sub

Private Sub mnuExplore_Click()
Dim x
x = Shell("c:\windows\explorer.exe " & File1.Path & "", vbMaximizedFocus)
End Sub

Private Sub mnuRefresh_Click()
File1.Refresh
End Sub



