VERSION 5.00
Begin VB.Form frmTooLong 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Input Too Long"
   ClientHeight    =   3780
   ClientLeft      =   -15
   ClientTop       =   375
   ClientWidth     =   8955
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3780
   ScaleWidth      =   8955
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSwitchA1A2 
      Caption         =   "Switch Addresses"
      Height          =   495
      Left            =   7200
      TabIndex        =   10
      ToolTipText     =   "This will auto switch Address1 and Address2.  It will also add to the Addr_Xref table."
      Top             =   2880
      Width           =   1335
   End
   Begin VB.CommandButton cmdAddToAddressXref 
      Caption         =   "Fix with Xref"
      Height          =   495
      Left            =   5640
      TabIndex        =   8
      ToolTipText     =   "Use this if you need to manipulate the addresses."
      Top             =   2880
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Continue"
      Height          =   495
      Left            =   4080
      TabIndex        =   7
      Top             =   2880
      Width           =   1335
   End
   Begin VB.TextBox Text3 
      Height          =   375
      Left            =   1680
      TabIndex        =   2
      Text            =   "Text3"
      Top             =   2160
      Visible         =   0   'False
      Width           =   6855
   End
   Begin VB.TextBox Text2 
      Height          =   375
      Left            =   1680
      TabIndex        =   1
      Text            =   "Text2"
      Top             =   1440
      Width           =   6855
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   1680
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   720
      Width           =   6855
   End
   Begin VB.Label Label5 
      Caption         =   $"frmTooLong.frx":0000
      Height          =   855
      Left            =   240
      TabIndex        =   9
      Top             =   2760
      Width           =   3495
   End
   Begin VB.Label Label4 
      Caption         =   "Address Line 2"
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   2280
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Label Label3 
      Caption         =   "30+ chars"
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label Label2 
      Caption         =   "First 30 Chars"
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   840
      Width           =   1335
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "over 50 characters"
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
      Left            =   480
      TabIndex        =   3
      Top             =   120
      Width           =   7695
   End
End
Attribute VB_Name = "frmTooLong"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function PlaySound Lib "winmm.dll" Alias "PlaySoundA" _
    (lpData As Any, _
    ByVal hModule As Long, _
    ByVal dwFlags As Long) As Long

Const SND_ASYNC = &H1 'play asynchronously

Private Sub cmdAddToAddressXref_Click()
Error_value_to_fix = strLong1
Error_value_to_fix_a2 = strShort2
'20130128
'20130207 - if address, do the address xref-ing, otherwise do the office xref-ing
If strLongName Like "*Address*" Then
frmAddr_Xref.Show vbModal
Error_value_to_fix = ""
Error_value_to_fix_a2 = ""
Else
frmOffice_Xref.Show vbModal
Error_value_to_fix = ""
Error_value_to_fix_a2 = ""
Unload frmTooLong
End If
'20130226 - commented out, put in the above 2 if statements since we were
'only closing if we fixed the addr.
'Error_value_to_fix = ""
'Error_value_to_fix_a2 = ""

'20130226 - if we marked fixed the address/office then unload the form.
If strAddrFixedOnForm = 1 Then
    Unload frmTooLong
End If
'end 20130226
End Sub

Private Sub cmdSwitchA1A2_Click()
            strQuery = "INSERT INTO surehit.dbo.Address_Xref (Addr1_in, Addr2_in, Addr1_out, Addr2_out, User_add) " & _
            "select '" & strLong1 & "', '" & strShort2 & "', left('" & strShort2 & "',30), left('" & strLong1 & "',30), '" & SH_username & "' "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
            
    If spErr Like "*Duplicate key was ignored*" Then
    spErr = ""
    End If
            Unload frmTooLong
End Sub

Private Sub Command1_Click()
    If Len(Text1.Text) > 50 Then
        MsgBox (strLongName & " is still too long.")
    Else
        strShort1 = Text1.Text
        strShort2 = Text3.Text
        If strShort2 = "Text3" Then strShort2 = ""
        '20130226 - we are going to add into the Address_No_Xref table when we dont
        'add it to the Address_Xref table - to be used for acknowledgements only.
        If strLongName Like "*Address*" And strAddrFixedOnForm = 0 Then
            strQuery = "INSERT INTO surehit.dbo.Address_No_Xref (Addr1_in, Addr2_in, User_add) " & _
            "select '" & strShort1 & "', '" & strShort2 & "', '" & SH_username & "' "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        'ElseIf strLongName Like "*Office*" And strOfficeFixedOnForm = 0 Then
        '    strQuery = "INSERT INTO surehit.dbo.Office_No_xref (Office_In, User_add) " & _
        '    "select '" & strShort1 & "', '" & SH_username & "' "
        '    x = ExecuteSQL2(strQuery, spErr, sqlRow)
        End If
        'end 20130226
        '20130304
        
        If InStr(1, UCase(spErr), "DUPLICATE") = 0 Then
            'myERR = "SP Error on **" & SQL & "**" & vbCrLf & Err.Number & vbCrLf & Err.Description
            'ExecuteSP = 2
            'x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Big Ass ERROR")
            'mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
            'x = ExecuteSQL2(mainQry, spErr, sqlRow)
            'spErr = ""
        Else
            spErr = ""
            'x = 0
            'Err.Number = 0
            'ExecuteSP = 0
            'myERR = ""
        End If
        'end 20130304

        Unload frmTooLong
    End If
End Sub

Private Sub Form_Load()
    Screen.MousePointer = vbDefault
    
'20130226 - need to establish start value for strAddrFixedOnForm
strAddrFixedOnForm = 0
'strOfficeFixedOnForm = 0

'20130613 - taking out the sound
    'PlaySound ByVal "english.wav", 0&, SND_ASYNC
    
    Label1.Caption = strLongName & " " & Label1.Caption

'20130528 -
 If strLongName Like "*Address*" Then
 cmdSwitchA1A2.Visible = True
 Else
 cmdSwitchA1A2.Visible = False
 End If
'20130528 - end
    'Text1.Text = Left(strLong1, 30)
    '20130207
    If strLongName = "Alpha string in Address" Or strLongName = "Alpha string in FA Address" Then
        Text1.Text = strLong1
        Text2.Text = strShort2
    Else
        Text1.Text = Left(strLong1, 30)
        Text2.Text = Mid(strLong1, 31)
    End If
    'end 20130207
    If strLongName = "Address" Then
        Label4.Visible = True
        Text3.Visible = True
        Text3.Text = strShort2
    End If
End Sub
