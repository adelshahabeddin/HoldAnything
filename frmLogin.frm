VERSION 5.00
Begin VB.Form frmLogin 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Surehit Multi-User Login"
   ClientHeight    =   4965
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   8805
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4965
   ScaleWidth      =   8805
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdWhatsNew 
      Caption         =   "What's New"
      Height          =   615
      Left            =   3960
      TabIndex        =   12
      Top             =   4080
      Width           =   1575
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   735
      Left            =   2040
      TabIndex        =   10
      Top             =   3120
      Width           =   1455
   End
   Begin VB.CommandButton cmdLogin 
      Caption         =   "Login"
      Height          =   735
      Left            =   240
      TabIndex        =   9
      Top             =   3120
      Width           =   1575
   End
   Begin VB.TextBox txtPassword 
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   4920
      TabIndex        =   2
      Text            =   "password"
      Top             =   2040
      Width           =   3495
   End
   Begin VB.TextBox txtUsername 
      Height          =   375
      Left            =   4920
      TabIndex        =   1
      Text            =   "username"
      Top             =   1440
      Width           =   3495
   End
   Begin VB.PictureBox Picture1 
      Height          =   1215
      Left            =   3840
      Picture         =   "frmLogin.frx":0000
      ScaleHeight     =   1155
      ScaleWidth      =   4635
      TabIndex        =   0
      Top             =   2760
      Width           =   4695
   End
   Begin VB.Frame frmWelcom 
      Caption         =   "Welcome - Please sign in "
      Height          =   1695
      Left            =   240
      TabIndex        =   6
      Top             =   1200
      Width           =   3495
      Begin VB.Label lblWelcom2 
         Caption         =   "You can click ""Login"" to proceed, or clicking ""Cancel"" will exit the program."
         Height          =   495
         Left            =   120
         TabIndex        =   8
         Top             =   1080
         Width           =   3255
      End
      Begin VB.Label lblWelcomeWindow 
         Caption         =   "Please use your assigned username and password to log into the Surehit Multi-User environment. "
         Height          =   735
         Left            =   120
         TabIndex        =   7
         Top             =   360
         Width           =   3255
      End
   End
   Begin VB.Label Label1 
      Caption         =   "BLI-SDC-RDS01 version"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   495
      Left            =   360
      TabIndex        =   13
      Top             =   4200
      Width           =   2895
   End
   Begin VB.Label lblVersionInfo 
      Alignment       =   1  'Right Justify
      Caption         =   "           New Universal Enhanced       2025.06.11.1700               "
      Height          =   735
      Left            =   5760
      TabIndex        =   11
      Top             =   4200
      Width           =   2775
   End
   Begin VB.Label lblHeader 
      Caption         =   "Surehit Multi-User"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2160
      TabIndex        =   5
      Top             =   120
      Width           =   3855
   End
   Begin VB.Label lblPassword 
      Caption         =   "Password : "
      Height          =   255
      Left            =   3960
      TabIndex        =   4
      Top             =   2040
      Width           =   855
   End
   Begin VB.Label lblUsername 
      Caption         =   "Username : "
      Height          =   255
      Left            =   3960
      TabIndex        =   3
      Top             =   1440
      Width           =   975
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancel_Click()
Unload frmLogin
Unload frmMain
End Sub

Private Sub cmdLogin_Click()
Dim SystemUserName As String
Dim UserDomain As String
SystemUserName = Environ("USERNAME")

'SH_username = txtUsername.Text
'SH_password = txtPassword.Text

    mainQry = "SELECT isnull(SH_password,space(0)) from SH_Users where SH_username = " & "'" & Trim(txtUsername.Text) & "'"
    x = ExecuteSQL(mainQry, rscol, rsmodal)
    SH_Login = ""
    If x = 1 Then
        'we need a msg box that says invalid user
        MsgBox "You need to enter valid Username.", vbOKOnly, "Intruder Alert"
        '20240524 - #SOCREQ
        SQL = "INSERT INTO surehit.dbo.SH_User_log " & _
            "Select '" & Trim(txtUsername.Text) & "', '" & txtPassword.Text & "', 'N', 'You need to enter valid Username', getdate(), '" & Environ("USERNAME") & "', '" & Trim(frmLogin.lblVersionInfo.Caption) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
        '20240524 - #SOCREQ end
    Else
        If txtPassword.Text = Trim(rscol(0, 0)) Then
            '20231106
                mainQry = "SELECT isnull(SH_Admin,space(0)) from SH_Users where SH_username = " & "'" & Trim(txtUsername.Text) & "' And SH_password = " & " '" & Trim(txtPassword.Text) & "'"
                x = ExecuteSQL(mainQry, rscol, rsmodal)
                If Trim(rscol(0, 0)) = "Y" Then
                    SH_Administrator = "Y"
                End If
            '20231106 - end
            
            SH_username = txtUsername.Text
            SH_password = txtPassword.Text
            SH_Login = "successful_login"
            'MsgBox "Success!  You are now logged in.", vbOKOnly, "Identity Confirmed"
            frmMain.cmdKickoff.Enabled = True
            'now to close.
            '20240524 - #SOCREQ
            SQL = "INSERT INTO surehit.dbo.SH_User_log " & _
            "Select '" & Trim(txtUsername.Text) & "', '" & txtPassword.Text & "', 'Y', 'Successful login', getdate(), '" & Environ("USERNAME") & "', '" & Trim(frmLogin.lblVersionInfo.Caption) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
            '20240524 - #SOCREQ end
        
            Unload frmLogin
        Else
        'we need a msg box that says invalid password
            '20240524 - #SOCREQ
            SQL = "INSERT INTO surehit.dbo.SH_User_log " & _
            "Select '" & Trim(txtUsername.Text) & "', '" & txtPassword.Text & "', 'N', 'The password you entered is incorrect.', getdate(), '" & Environ("USERNAME") & "', '" & Trim(frmLogin.lblVersionInfo.Caption) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
            '20240524 - #SOCREQ end
        MsgBox "The password you entered is incorrect.", vbOKOnly, "Intruder Alert"
        End If
    End If

End Sub

Private Sub cmdWhatsNew_Click()
    frmWhatsNew.Show 1
End Sub

Private Sub txtPassword_GotFocus()
If txtPassword.Text = "password" Then
    txtPassword.Text = ""
    txtPassword.PasswordChar = "*"
Else
    txtPassword.SelStart = 0
    txtPassword.SelLength = Len(txtPassword.Text)
End If

End Sub

Private Sub txtPassword_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call cmdLogin_Click
End If
End Sub

Private Sub txtUsername_GotFocus()
If txtUsername.Text = "username" Then
    txtUsername.Text = ""
Else
    txtUsername.SelStart = 0
    txtUsername.SelLength = Len(txtUsername.Text)
End If
End Sub

Private Sub txtUsername_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call cmdLogin_Click
End If
End Sub
