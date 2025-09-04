VERSION 5.00
Begin VB.Form frmTwoWordFirst2 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   3315
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   5595
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3315
   ScaleWidth      =   5595
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSubmit 
      Caption         =   "Submit"
      Height          =   375
      Left            =   3720
      TabIndex        =   2
      Top             =   2760
      Width           =   1455
   End
   Begin VB.TextBox txtMyAnswer 
      Height          =   285
      Left            =   2040
      TabIndex        =   1
      Top             =   2760
      Width           =   1335
   End
   Begin VB.Label Label3 
      Caption         =   $"frmTwoWordFirst2.frx":0000
      Height          =   735
      Left            =   480
      TabIndex        =   4
      Top             =   1800
      Width           =   4815
   End
   Begin VB.Label Label2 
      Caption         =   $"frmTwoWordFirst2.frx":0092
      Height          =   735
      Left            =   480
      TabIndex        =   3
      Top             =   840
      Width           =   4695
   End
   Begin VB.Label Label1 
      Caption         =   "Confirmation Required"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   495
      Left            =   720
      TabIndex        =   0
      Top             =   120
      Width           =   4095
   End
End
Attribute VB_Name = "frmTwoWordFirst2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdSubmit_Click()
Dim x

'20140813
If UCase(frmTwoWordFirst2.txtMyAnswer.Text) = "OK" Then
    Unload frmTwoWordFirst2
    Unload frmTwoWordFirst
End If
If UCase(frmTwoWordFirst2.txtMyAnswer.Text) = "YES" Then

    'frmTwoWordFirst2.Show 1
    '20150622 - we want to update our record set to the table instead...
    
    '20150622 - end
    
    '20150623 - and where the outbound is different than the inbound
    'strQuery = "INSERT INTO surehit.dbo.Table_First_Name (Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, User_Add, AddDate) " & _
        "select distinct Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, '" & SH_username & "', AddDate " & _
        "from  " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
        "where ltrim(rtrim(" & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name].Outbound_First_Name)) <> '' "
    
    'strQuery = "INSERT INTO surehit.dbo.Table_First_Name (Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, User_Add, AddDate) " & _
        "select distinct Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, '" & SH_username & "', AddDate " & _
        "from  " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
        "where ltrim(rtrim(" & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name].Outbound_First_Name)) <> '' " & _
        "and outbound_first_name <> inbound_first_name "
    'strQuery = "truncate table temp_table_first_name"
    'x = ExecuteSQL2(strQuery, spErr, sqlRow)
    
'    mainQry = "drop table temp_name"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    mainQry = "insert into " & STRCLIENT_CODE & ".dbo.temp_name select * from rsPPOUn2 "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
'    strQuery = "insert into temp_table_first_name (inbound_first_name, outbound_first_name, outbound_middle_init) " & _
               "select rsPPOUN2![inbound_first_name], rsPPOUN2![outbound_first_name], rsPPOUN2![outbound_middle_init] " & _
               "from rsPPOUn2 "
'    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    
'20180515 - we want to put 'BLI' in there
'    strQuery = "INSERT INTO surehit.dbo.Table_First_Name (Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, User_Add, AddDate) " & _
        "select distinct Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, '" & SH_username & "', AddDate " & _
        "from  " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
        "where ltrim(rtrim(" & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name].Outbound_First_Name)) <> '' " & _
        "and outbound_first_name <> inbound_first_name "

'20180515 - lets look at this where we go to insert where its blank, we may want to allow that.
'isnull(field1,space(0))
    strQuery = "INSERT INTO surehit.dbo.Table_First_Name (Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, User_Add, AddDate) " & _
        "select distinct Inbound_First_Name, isnull(Outbound_First_Name,space(0)), isnull(Outbound_Middle_Init,space(0)), 'BLI', AddDate " & _
        "from  " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
        " " & _
        " "
'    strQuery = "INSERT INTO surehit.dbo.Table_First_Name (Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, User_Add, AddDate) " & _
        "select distinct Inbound_First_Name, Outbound_First_Name, Outbound_Middle_Init, 'BLI', AddDate " & _
        "from  " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
        "where ltrim(rtrim(" & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name].Outbound_First_Name)) <> '' " & _
        "and outbound_first_name <> inbound_first_name "
    
    x = ExecuteSQL2(strQuery, spErr, sqlRow)
    If spErr Like "*Duplicate key was ignored*" Then
                spErr = ""
    End If
    
'20180524 - we should still call keywords before loading the visible screen
'Stop
'stopstopstop
'20180524 - end
'20180618 - making call to update the names with cross references again.
x = ExecuteSP("Keyword2_Client_new" & "'" & strDB & "'", spErr)

Unload frmTwoWordFirst2
Unload frmTwoWordFirst
Else
'    Unload frmTwoWordFirst2
End If
End Sub


