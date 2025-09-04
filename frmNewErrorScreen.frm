VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmNewErrorScreen 
   Caption         =   "Form1"
   ClientHeight    =   6345
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12030
   LinkTopic       =   "Form1"
   ScaleHeight     =   6345
   ScaleWidth      =   12030
   StartUpPosition =   3  'Windows Default
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   2415
      Left            =   2400
      TabIndex        =   2
      Top             =   3480
      Width           =   6975
      _ExtentX        =   12303
      _ExtentY        =   4260
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   2175
      Left            =   2400
      TabIndex        =   1
      Top             =   960
      Width           =   8775
      _ExtentX        =   15478
      _ExtentY        =   3836
      _Version        =   393216
      AllowUpdate     =   -1  'True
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
      Caption         =   "Potential Errors"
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
   Begin VB.Label Label1 
      Caption         =   "Potential Data Errors"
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
      Left            =   4320
      TabIndex        =   0
      Top             =   240
      Width           =   2655
   End
End
Attribute VB_Name = "frmNewErrorScreen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Mode As String 'Stores the current operation "add" or "edit"
Dim CON As Connection 'A Connection variable
Dim RS As Recordset 'A RecordSet variable

Public Sub AssignData(argFlexGrid As MSFlexGrid, argRS As Recordset)
'This procedure is used to Assign the Data in the given recordset
'to the given FlexGrid
On Error GoTo ErrHandler
Dim FormatString As String 'Stores the FormatString
Dim i As Long 'Loop Variable
Dim j As Long 'Loop Variable
Dim MaxFldValLen As Long 'Stores the Maximum Field Value Length, Used for Automatic Resizing


'Moving The Recordset to the First
argRS.MoveFirst

'Checking for Empty Recordset
If argRS.RecordCount = 0 Or IsEmpty(argRS) Then Exit Sub

'setting the number of rows
'the total rows of FlexGrid includes the FixedRows also
'So argFlexGrid.Rows=No. Of Records->(argRs.RecordCount) + argrs.FixedRows->(1)
argFlexGrid.Rows = argRS.RecordCount + 1

'Setting the current row
argFlexGrid.Row = 1

'checking for FixedCols
'if FixedCols is 1 then S.No. will be automatically generated
'if FixedCols is 0 then S.No. will Not be generated
If argFlexGrid.FixedCols = 1 Then

'If FlexGrid's FixedCols is 1 then data should be assigned from the second column is that argFlexGrid.col=1
  argFlexGrid.Col = 1

'setting the number of columns
'the total Cols of FlexGrid includes the FixedCols also
'So argFlexGrid.Cols=No. Of Fields->(argRs.Fields.Count) + argrs.FixedCols->(1)
  argFlexGrid.Cols = argRS.Fields.count + 1
  
  
  For i = 1 To argRS.RecordCount 'this loop is for rows
    
    For j = 1 To argRS.Fields.count 'this loop is for Columns
      argFlexGrid.TextMatrix(i, j) = argRS(j - 1)
    Next
    
    argFlexGrid.TextMatrix(i, 0) = i 'i holds the S.No.
    argRS.MoveNext
  Next

  argRS.MoveFirst
  FormatString = "S.No."

'The Following loop is used for resizing the FlexGrid Columns using the FormatString Property
'the MaxFldValLen variable stores the maximum length of a field's value
'and this variable is used to add spaces in the FormatString
'Note: This Resizing Is Not Very Accurate !!!

  For i = 0 To argRS.Fields.count - 1 'this loop is for each Field in the argRS
  MaxFldValLen = 0
    
    For j = 0 To argRS.RecordCount - 1 'this loop is for each Record in the argRS
      If MaxFldValLen <= Len(argRS(i)) Then
        MaxFldValLen = Len(argRS(i))
      End If
      
      argRS.MoveNext
    Next
    
    argRS.MoveFirst
  
    If Len(argRS(i).Name) > MaxFldValLen Then
  'if length of argRS(i).Name>MaxFldValLen(the maximum length of the field's value in a Record) then,
  'add some spaces to the FormatString with the Name of the field, here I added 5 You can change it.
      FormatString = FormatString & "|" & argRS(i).Name & Space(5)
    Else
  'if MaxFldValLen(the maximum length of the field's value in a Record)
  'is greater than the length of argRS(i).Name then,
  'add the excess spaces is that Space(MaxFldValLen - Len(argRS(i).Name) + 15),
  'the value 15 should not be changed for exact output
      FormatString = FormatString & "|" & argRS(i).Name & Space(MaxFldValLen - Len(argRS(i).Name) + 15)
    End If
  
  Next

Else 'if argFlexGrid.FixedCols=0 then - "S.No." will Not be generated

'If FlexGrid's FixedCols is 0 then data should be assigned from the First column is that argFlexGrid.col=0
  argFlexGrid.Col = 0
  
'setting the number of columns
'the total Cols of FlexGrid includes the FixedCols also
'So argFlexGrid.Cols=No. Of Fields->(argRs.Fields.Count) + argrs.FixedCols->(1)
'if FixedCols=0 then argFlexGrid.Cols = argRS.Fields.Count
  argFlexGrid.Cols = argRS.Fields.count
  
  For i = 1 To argRS.RecordCount 'this loop is for rows
  
    For j = 0 To argRS.Fields.count - 1 'this loop is for Columns
      argFlexGrid.TextMatrix(i, j) = argRS(j)
    Next
    
    argRS.MoveNext
  Next
  
  argRS.MoveFirst
  
'The Following loop is used for resizing the FlexGrid Columns using the FormatString Property
'the MaxFldValLen variable stores the maximum length of a field's value
'and this variable is used to add spaces in the FormatString
'Note: This Resizing Is Not Very Accurate !!!
  
  For i = 0 To argRS.Fields.count - 1 'this loop is for each Field in the argRS
  MaxFldValLen = 0
    
    For j = 0 To argRS.RecordCount - 1 'this loop is for each Record in the argRS
      
      If MaxFldValLen <= Len(argRS(i)) Then
        MaxFldValLen = Len(argRS(i))
      End If
      
      argRS.MoveNext
    Next
    
    argRS.MoveFirst
    
    If Len(argRS(i).Name) > MaxFldValLen Then
'if length of argRS(i).Name>MaxFldValLen(the maximum length of the field's value in a Record) then,
'add some spaces to the FormatString with the Name of the field, here I added 5 You can change it.
      If FormatString = "" Then 'if this loop runs for first time then FormatString will be empty
        FormatString = argRS(i).Name & Space(5)
      Else
        FormatString = FormatString & "|" & argRS(i).Name & Space(5)
      End If

    Else
'if MaxFldValLen(the maximum length of the field's value in a Record)
'is greater than the length of argRS(i).Name then,
'add the excess spaces is that Space(MaxFldValLen - Len(argRS(i).Name) + 15),
'the value 15 should not be changed for exact output
      If FormatString = "" Then 'if this loop runs for first time then FormatString will be empty
        FormatString = argRS(i).Name & Space(MaxFldValLen - Len(argRS(i).Name) + 15)
      Else
        FormatString = FormatString & "|" & argRS(i).Name & Space(MaxFldValLen - Len(argRS(i).Name) + 15)
      End If
    End If
    
  Next
  
End If

'Finally assign the FormatString
argFlexGrid.FormatString = FormatString
Exit Sub

ErrHandler:
 MsgBox "An Error has Occured In The AssignData() Procedure" & vbCr & "Report This Error To R_K_T_ASHOKA@RediffMail.com" & vbCr & "Error Details :-" & vbCr & "Error Number : " & Err.Number & vbCr & "Error Description : " & Err.Description, vbYesNo + vbCritical, "FlexGrid Example"
End Sub
Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsPPOUn2 As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

'20150706
On Error GoTo ErrHandler
'Set CON = New Connection
'    strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
CON.Open "Provider=Microsoft.Jet.OLEDB.4.0;" & "server=" & "SQL\Surehit_Clean" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & STRCLIENT_CODE

'CON.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\FlexGridSample.mdb;"
Set RS = New Recordset
RS.Open "Select * from secondary_edi_providers", CON, adOpenStatic, adLockBatchOptimistic
Call AssignData(MSFlexGrid1, RS)
Mode = ""
Exit Sub

ErrHandler:
 MsgBox "An Error has Occured In The Form_Load() Procedure" & vbCr & "Report This Error To R_K_T_ASHOKA@RediffMail.com" & vbCr & "Error Details :-" & vbCr & "Error Number : " & Err.Number & vbCr & "Error Description : " & Err.Description, vbCritical, "FlexGrid Example"
'20150706

'PlaySound ByVal "hgotohell.wav", 0&, SND_ASYNC

ii = 1

strQuery = "select a.Err_Type as Err_Type, a.[85_last_org] as Office, a.[82_Last_org] as Last_Name, a.[82_Middle] as Middle_Init, a.[82_First] as First_Name, a.prv_degree as PRV_Degree, a.PPO_Code as PPO_Code, a.Effective_Date as Effective_Date, a.Termination_Date as Termination_Date, " & _
           "a.ZP4_Addr1 as ZP4_Addr1, a.ZP4_Addr2 as ZP4_Addr2, a.ZP4_City as ZP4_City, a.ZP4_ZIP as ZP4_Zip, a.ZP4_Zip4, a.ZP4_leftovers as ZP4_Addr_Leftovers, " & _
           "a.ZP4_Addr1_FA as ZP4_Addr1_FA, a.ZP4_leftovers_FA as ZP4_leftovers_FA, a.ZP4_City_FA as ZP4_City_FA, a.ZP4_State_FA as ZP4_State_FA, a.ZP4_Zip_FA as ZP4_Zip_FA, a.ZP4_Zip4_FA as ZP4_Zip4_FA " & _
           " from " & STRCLIENT_CODE & ".[dbo].Temp_Error_Records a"

'strQuery = "SELECT DISTINCT a.[85_Last_Org] as Office, a.[82_Last_Org] as Last_Name, a.[82_First] as First_Name " & _
"FROM surehit.dbo.inbound_EDI_Providers a " & _
"WHERE a.[82_First] like '% %' and a.[82_first] not in( " & _
"select outbound_first_name from surehit.dbo.table_first_name) "

frmNewErrorScreen.DataGrid1.Columns(Err_Type).Locked = True
'MSFlexGrid1.Cols = 5
'MSFlexGrid1.FixedCols = 3
rsPPOUn2.Open strQuery, shConn, adOpenStatic, adLockOptimistic


theRows = rsPPOUn2.RecordCount
    
While Not rsPPOUn2.EOF
    
    ii = ii + 1
    rsPPOUn2.MoveNext
Wend
cntPPO = ii - 1

'20150702 - flexgrid info

'20150702 - end flexgrid info

Dim NewcntTemp As Integer
NewcntTemp = 0
'flgSecondaryIsZeroBackToPopulate = "N"
'mainQry = "Select Count(Inbound_First_Name) As Total FROM " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name]"
'x = ExecuteSQL(mainQry, rscol, rsmodal)
'NewcntTemp = Trim(rscol(0, 0))
'If NewcntTemp > 1 Then
'
'mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] "
'            x = ExecuteSQL(mainQry, rscol, rsmodal)
'            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name]( " & _
                "[Inbound_First_Name] [nvarchar](50) NULL, " & _
                "[OutBound_First_Name] [nvarchar](50) NOT NULL CONSTRAINT [DF_Temp_Table_First_Name_OutBound_First_Name]  DEFAULT (space((0))), " & _
                "[AddDate] [datetime] NULL CONSTRAINT [DF_Table_First_Name_AddDate]  DEFAULT (getdate()), " & _
                "[User_add] [varchar](50) NULL ) "
'            x = ExecuteSQL(mainQry, rscol, rsmodal)

            'Dim newKeyword As New ADODB.Recordset
    
'            SQL = "SELECT * FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_First_Name "
'            Set newKeyword = New ADODB.Recordset
'            newKeyword.Open SQL, shConn, adOpenStatic, adLockOptimistic
'
'            Set DataGrid2.DataSource = newKeyword
'            DataGrid2.AllowUpdate = True
'            DataGrid2.AllowAddNew = True
'            DataGrid2.AllowDelete = False
'            DataGrid2.EditActive = True
'            SQL = "SELECT * FROM surehit.dbo.Table_First_Name ORDER BY Inbound_First_Name"

'Set rsKW2 = New ADODB.Recordset
'    rsKW2.Open SQL, shConn, adOpenStatic, adLockOptimistic
'    'txtRecords.Text = rsKW2.RecordCount
'
'    'lblTable.Caption = strKeyTable
'
'    Set DataGrid2.DataSource = rsKW2
'    DataGrid2.AllowUpdate = True
'    DataGrid2.AllowAddNew = True
'    DataGrid2.AllowDelete = True
'    DataGrid2.AllowRowSizing = True

Set DataGrid1.DataSource = rsPPOUn2
    DataGrid1.AllowUpdate = True
    DataGrid1.AllowAddNew = False
    DataGrid1.AllowDelete = False
    DataGrid1.AllowRowSizing = True
    DataGrid1.EditActive = True
    

End Sub


