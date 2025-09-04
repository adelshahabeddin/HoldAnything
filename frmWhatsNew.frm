VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmWhatsNew 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "What's New in Surehit"
   ClientHeight    =   7350
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   12765
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7350
   ScaleWidth      =   12765
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Enhancements"
      Height          =   1335
      Left            =   5040
      TabIndex        =   4
      Top             =   5760
      Width           =   5415
      Begin VB.Label Label2 
         Caption         =   $"frmWhatsNew.frx":0000
         Height          =   855
         Left            =   120
         TabIndex        =   5
         Top             =   360
         Width           =   5055
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   4455
      Left            =   720
      TabIndex        =   3
      Top             =   1080
      Width           =   11295
      _ExtentX        =   19923
      _ExtentY        =   7858
      _Version        =   393216
      AllowUpdate     =   0   'False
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
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   735
      Left            =   10800
      TabIndex        =   2
      Top             =   6240
      Width           =   1455
   End
   Begin VB.PictureBox Picture1 
      Height          =   1215
      Left            =   0
      Picture         =   "frmWhatsNew.frx":00C1
      ScaleHeight     =   1155
      ScaleWidth      =   4635
      TabIndex        =   1
      Top             =   6120
      Width           =   4695
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Listing of Latest SureHit Enhancements"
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
      Left            =   2160
      TabIndex        =   0
      Top             =   120
      Width           =   8895
   End
End
Attribute VB_Name = "frmWhatsNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdClose_Click()
    Unload frmWhatsNew
End Sub

Private Sub Form_Load()
Dim x, nRows
Dim SQL As String
If npConn.State = adStateOpen Then npConn.Close

    SQL = "SELECT add_date, Enhancement_Desc from Table_Surehit_Enhancement order by add_date desc " & strSort


    strSort = ""
    Set rsKW = New ADODB.Recordset
    rsKW.Open SQL, shConn, adOpenStatic, adLockOptimistic

    Set DataGrid1.DataSource = rsKW
    
    DataGrid1.Columns(0).Width = 1800   'date
    DataGrid1.Columns(1).Width = 12000   'desc
End Sub

