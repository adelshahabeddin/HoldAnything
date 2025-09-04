VERSION 5.00
Begin VB.Form U 
   Caption         =   "Form1"
   ClientHeight    =   6360
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10305
   LinkTopic       =   "Form1"
   ScaleHeight     =   6360
   ScaleWidth      =   10305
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "Accept Input Values and Resume Processing"
      Enabled         =   0   'False
      Height          =   735
      Left            =   6240
      TabIndex        =   23
      Top             =   4920
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Clear Input Values"
      Height          =   735
      Left            =   2760
      TabIndex        =   22
      Top             =   4920
      Width           =   1935
   End
   Begin VB.Frame Frame1 
      Caption         =   "Please Note"
      Height          =   2655
      Left            =   6120
      TabIndex        =   17
      Top             =   1440
      Width           =   3735
      Begin VB.OptionButton Option2 
         Caption         =   "No"
         Height          =   375
         Left            =   2025
         TabIndex        =   21
         Top             =   1200
         Width           =   615
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Yes"
         Height          =   315
         Left            =   840
         TabIndex        =   20
         Top             =   1185
         Width           =   975
      End
      Begin VB.Label Label10 
         Caption         =   "You will still need to enter in the value for the Client_Code."
         Height          =   495
         Left            =   120
         TabIndex        =   19
         Top             =   1800
         Width           =   3495
      End
      Begin VB.Label Label9 
         Caption         =   "You were just supplied with the Sub_ID and Source values.  Would you like to use this info and the defaults?"
         Height          =   735
         Left            =   120
         TabIndex        =   18
         Top             =   360
         Width           =   3495
      End
   End
   Begin VB.ComboBox PPO_From_HCP 
      Height          =   315
      ItemData        =   "U.frx":0000
      Left            =   480
      List            =   "U.frx":000A
      TabIndex        =   15
      Text            =   "null"
      Top             =   3960
      Width           =   3495
   End
   Begin VB.ComboBox Client_No_82_Names 
      Height          =   315
      ItemData        =   "U.frx":0017
      Left            =   480
      List            =   "U.frx":0021
      TabIndex        =   13
      Text            =   "null"
      Top             =   3600
      Width           =   3495
   End
   Begin VB.TextBox Create_HCP04 
      Height          =   285
      Left            =   480
      TabIndex        =   11
      Text            =   "null"
      Top             =   3240
      Width           =   3495
   End
   Begin VB.TextBox DefaultPPO 
      Height          =   285
      Left            =   480
      TabIndex        =   9
      Text            =   "null"
      Top             =   2880
      Width           =   3495
   End
   Begin VB.ComboBox SpecCode 
      Height          =   315
      ItemData        =   "U.frx":002E
      Left            =   480
      List            =   "U.frx":0038
      TabIndex        =   7
      Text            =   "False"
      Top             =   2520
      Width           =   3495
   End
   Begin VB.TextBox Source 
      Height          =   285
      Left            =   480
      TabIndex        =   5
      Top             =   2160
      Width           =   3495
   End
   Begin VB.TextBox Client_Code 
      Height          =   285
      Left            =   480
      TabIndex        =   3
      Top             =   1800
      Width           =   3495
   End
   Begin VB.TextBox sub_ID 
      Height          =   285
      Left            =   480
      TabIndex        =   1
      Top             =   1440
      Width           =   3495
   End
   Begin VB.Label Label8 
      Caption         =   "PPO_From_HCP"
      Height          =   255
      Left            =   4080
      TabIndex        =   16
      Top             =   3960
      Width           =   1335
   End
   Begin VB.Label Label7 
      Caption         =   "Client_No_82_Names"
      Height          =   255
      Left            =   4080
      TabIndex        =   14
      Top             =   3600
      Width           =   1695
   End
   Begin VB.Label Label6 
      Caption         =   "Create_HCP04"
      Height          =   255
      Left            =   4080
      TabIndex        =   12
      Top             =   3240
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Default PPO"
      Height          =   255
      Left            =   4080
      TabIndex        =   10
      Top             =   2880
      Width           =   975
   End
   Begin VB.Label Label4 
      Caption         =   "SpecCode"
      Height          =   255
      Left            =   4080
      TabIndex        =   8
      Top             =   2520
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Source"
      Height          =   255
      Left            =   4080
      TabIndex        =   6
      Top             =   2160
      Width           =   615
   End
   Begin VB.Label Label2 
      Caption         =   "Client_Code"
      Height          =   255
      Left            =   4080
      TabIndex        =   4
      Top             =   1800
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Sub_ID"
      Height          =   255
      Left            =   4080
      TabIndex        =   2
      Top             =   1440
      Width           =   615
   End
   Begin VB.Label lblTitle 
      Alignment       =   2  'Center
      Caption         =   "Add Client X-Ref Info"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   615
      Left            =   2160
      TabIndex        =   0
      Top             =   240
      Width           =   4935
   End
End
Attribute VB_Name = "U"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Client_Code = ""
Source = ""
sub_ID = ""
SpecCode = "False"
DefaultPPO = "null"
Create_HCP_04 = "null"
Client_No_82_Names = "null"
PPO_From_HCP = "null"
End Sub

Private Sub Command2_Click()
'they have chosen to submit the choices
Dim strQuery As String
Dim strQuery2 As String
Dim strSource, strsub_ID, strSpecCode, strClient, strDefaultPPO As String
Dim strCreate_HCP_04, strClient_No_82, strPPO_from_HCP As String

' set the values in data fields to the strings
strSource = Source.Text
strsub_ID = sub_ID.Text
strSpecCode = SpecCode.Text
strClient = Client_Code.Text
strDefaultPPO = DefaultPPO.Text
strCreate_HCP_04 = Create_HCP04.Text
strClient_No_82 = Client_No_82_Names.Text
strPPO_from_HCP = PPO_From_HCP.Text

'if the data fields say null we mean Null
'If strDefaultPPO = "null" Then
'strDefaultPPO = vbNullString
'strDefaultPPO = Null
'End If
'If strCreate_HCP_04 = "null" Then
'strCreate_HCP_04 = vbNullString
'strCreate_HCP_04 = Null
'End If
'If strClient_No_82 = "null" Then
'strClient_No_82 = vbNullString
'strClient_No_82 = Null
'End If
'If strPPO_from_HCP = "null" Then
'strPPO_from_HCP = vbNullString
'strPPO_from_HCP = Null
'End If

If sub_ID.Text = "" Or sub_ID.Text = " " Or Client_Code.Text = "" Or Client_Code.Text = " " Or Source.Text = "" Or Source.Text = " " Then
MsgBox ("You need to have Sub_ID, Client_Code, and Source populated to continue.")
End If

strQuery = "insert into client_xref(Sub_ID_Code, Client_Code, Source, SpecCode, DefaultPPO, Create_HCP04, Client_No_82_Names, PPO_From_HCP) values ('" & strsub_ID & "','" & strClient & "','" & strSource & "','" & strSpecCode & "'"

If strDefaultPPO = "null" Then
strQuery = strQuery + ",Null,"
Else: strQuery = strQuery + ",'" & strDefaultPPO & "',"
End If
If strCreate_HCP_04 = "null" Then
strQuery = strQuery + "Null,"
Else: strQuery = strQuery + "'" & strCreate_HCP_04 & "',"
End If
If strClient_No_82 = "null" Then
strQuery = strQuery + "Null,"
Else: strQuery = strQuery + "'" & strClient_No_82 & "',"
End If
If strPPO_from_HCP = "null" Then
strQuery = strQuery + "Null)"
Else: strQuery = strQuery + "'" & strPPO_from_HCP & "')"
End If


If strDefaultPPO = "null" And strCreate_HCP_04 = "null" And strClient_No_82 = "null" And strPPO_from_HCP = "null" Then

'strQuery = "insert into client_xref(Sub_ID_Code, Client_Code, Source, SpecCode, DefaultPPO, Create_HCP04, Client_No_82_Names, PPO_From_HCP) " & _
           "values ('" & strsub_ID & "','" & strClient & "','" & strSource & "','" & strSpecCode & "','" & strDefaultPPO & "','" & strCreate_HCP_04 & "','" & strClient_No_82 & "','" & strPPO_from_HCP & "')"

strQuery2 = "insert into client_xref(Sub_ID_Code, Client_Code, Source, SpecCode, DefaultPPO, Create_HCP04, Client_No_82_Names, PPO_From_HCP) " & _
           "values ('" & strsub_ID & "','" & strClient & "','" & strSource & "','" & strSpecCode & "',Null,Null,Null,Null)"
End If

X = ExecuteSQL2(strQuery, spErr, sqlRow)

Unload U
Call CheckData

'End If

End Sub


Private Sub Option1_Click()
'they picked sure
Source = strNSub_ID_Code40
sub_ID = strNSub_ID_Code
If Len(Client_Code) > 3 Then
Command2.Enabled = True
End If
'SpecCode.List
'DefaultPPO = "Ignore"
'Create_HCP_04 = "Ignore"
'Client_No_82_Names.List (0)
'PPO_From_HCP.List (0)

End Sub

Private Sub Option2_Click()
'they picked no
Source = ""
sub_ID = ""
Command2.Enabled = False
'SpecCode.List (0)
'DefaultPPO = ""
'Create_HCP_04 = ""
'Client_No_82_Names.List (0)
'PPO_From_HCP.List (0)
End Sub

