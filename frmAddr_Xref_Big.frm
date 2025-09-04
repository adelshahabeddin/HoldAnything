VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmAddr_Xref_Big 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   8175
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   15105
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8175
   ScaleWidth      =   15105
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Height          =   1215
      Left            =   0
      Picture         =   "frmAddr_Xref_Big.frx":0000
      ScaleHeight     =   1155
      ScaleWidth      =   4635
      TabIndex        =   11
      Top             =   6960
      Width           =   4695
   End
   Begin VB.CommandButton cmdGoogle 
      Caption         =   "Let Me Google That For You"
      Height          =   735
      Left            =   1320
      TabIndex        =   8
      Top             =   5880
      Width           =   2655
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Height          =   855
      Left            =   960
      TabIndex        =   7
      Top             =   3000
      Width           =   13335
      _ExtentX        =   23521
      _ExtentY        =   1508
      _Version        =   393216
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
   Begin VB.CommandButton cmdRunZP4 
      Caption         =   "Run ZP4"
      Height          =   735
      Left            =   11400
      TabIndex        =   6
      Top             =   5880
      Width           =   2775
   End
   Begin MSDataGridLib.DataGrid DataGrid3 
      Height          =   735
      Left            =   1080
      TabIndex        =   5
      Top             =   4560
      Width           =   13215
      _ExtentX        =   23310
      _ExtentY        =   1296
      _Version        =   393216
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
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   735
      Left            =   960
      TabIndex        =   4
      Top             =   1560
      Width           =   13335
      _ExtentX        =   23521
      _ExtentY        =   1296
      _Version        =   393216
      AllowUpdate     =   -1  'True
      Enabled         =   0   'False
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
   Begin VB.CommandButton command_close 
      Caption         =   "Close Window"
      Height          =   735
      Left            =   10920
      TabIndex        =   2
      Top             =   7080
      Width           =   1815
   End
   Begin VB.CommandButton frmAddr_Xref_confirm 
      Caption         =   "Apply Update"
      Height          =   735
      Left            =   13080
      TabIndex        =   1
      Top             =   7080
      Width           =   1455
   End
   Begin VB.TextBox Addr1_Orig 
      Height          =   375
      Left            =   6120
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   2640
      Visible         =   0   'False
      Width           =   6615
   End
   Begin VB.Frame Frame1 
      Caption         =   "Original Inbound Data - Cannot be altered"
      Height          =   1095
      Left            =   840
      TabIndex        =   9
      Top             =   1320
      Width           =   13575
   End
   Begin VB.Frame Frame2 
      Caption         =   "Editable Inbound Address to try to Validate "
      Height          =   1215
      Left            =   840
      TabIndex        =   10
      Top             =   2760
      Width           =   13575
   End
   Begin VB.Frame Frame3 
      Caption         =   "Notes and Directions"
      Height          =   2175
      Left            =   5040
      TabIndex        =   12
      Top             =   5760
      Width           =   5655
      Begin VB.Label Label2 
         Caption         =   $"frmAddr_Xref_Big.frx":5A3F
         Height          =   1695
         Left            =   240
         TabIndex        =   13
         Top             =   360
         Width           =   5295
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Address X-Ref Window"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   22.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   4920
      TabIndex        =   3
      Top             =   360
      Width           =   5295
   End
   Begin VB.Shape Shape1 
      FillColor       =   &H00E0E0E0&
      FillStyle       =   0  'Solid
      Height          =   975
      Left            =   960
      Top             =   4440
      Width           =   13455
   End
End
Attribute VB_Name = "frmAddr_Xref_Big"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdGoogle_Click()
'we want our search string to be rendering and office:
'https://www.google.com/search?q=gerard+szatkowski+sc
strsearch = "https://www.google.com/search?q="
'20230905 - removed the rendering name, added the strfrmZip_in below.
'strsearch = strsearch & "%22" & Replace(LTrim(RTrim(strfrmRenderingName)), " ", "+")
strsearch = strsearch & "%22" & Replace(LTrim(RTrim(strfrm85Office)), " ", "+")
strsearch = strsearch & "%22+%22" & Replace(LTrim(RTrim(strfrmState_in)), " ", "+") & "%22"
'20230905 - added this.
'20231019 - put a restraint on the zip to make it left 5
strsearch = strsearch & "%22+%22" & Replace(LTrim(RTrim(Left(strfrmZip_in, 5))), " ", "+") & "%22"
'Shell "C:\Program Files\Internet Explorer\IEXPLORE.EXE " & strsearch & " "
'20220309 - changing the launcher to edge instead of explored
 
 'Shell "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe " & strsearch & " "
 '20220615 - changing to chrome - opening second window b/c it will bring it to front.
 Shell "C:\Program Files (x86)\Google\Chrome\Application\chrome.exe --url https://www.google.com/"
 Shell "C:\Program Files (x86)\Google\Chrome\Application\chrome.exe --url " & strsearch & " "
End Sub

Private Sub cmdRunZP4_Click()
Dim x, nRows
Dim SQL As String
Dim mainQry As String
Dim strQuery As String
Dim rscol, rsmodal

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
Dim temp_results_GOV_Values As New ADODB.Recordset
Dim rsDataGrid As New ADODB.Recordset

Dim rsFLEX As ADODB.Recordset


'20220413 - disable teh cmdrunzp4 button when clicked
cmdRunZP4.Enabled = False
'20220413 - make re-enable when middle grid is clicked, changed, updated.


'shConn.Execute "TRUNCATE TABLE " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single"

'x = UCase(frmAddr_Xref_Big.DataGrid2.Columns(5).Value)
addr1_submit = ""
addr2_submit = ""
city_submit = ""
state_submit = ""
zip_submit = ""

'20181024 - jason broke this testing with gerard, so we will use .text instead of value
'broke when removed addr2 for running to address validation.
'the columns(4).value give me <type mismatch> so going with .txt which is blank.
addr1_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(3).Text)
addr2_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(4).Text)
city_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(5).Text)
state_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(6).Text)
zip_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(7).Text)

'addr1_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(3).Value)
'addr2_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(4).Value)
'city_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(5).Value)
'state_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(6).Value)
'zip_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(7).Value)

'    SQL = "SELECT '" & strfrm85Office & "', '" & strfrmFAOffice & "' , '" & strfrmRenderingName & "', '" & strfrmAddr1_in & "', '" & strfrmAddr2_in & "' , '" & strfrmCity_in & "' , '" & strfrmState_in & "', '" & strfrmZip_in & "'"
'    '" & strfrmAddr1_in & "', '" & strfrmAddr2_in & "' , '" & strfrmCity_in & "' , '" & strfrmState_in & "', '" & strfrmZip_in & "'"

addr1_submit_orig = strfrmAddr1_in
addr2_submit_orig = strfrmAddr2_in
city_submit_orig = strfrmCity_in
state_submit_orig = strfrmState_in
zip_submit_orig = strfrmZip_in


mainQry = "update " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single set " & _
          "Addr1_in = '" & addr1_submit & "' , Addr2_in = '" & addr2_submit & "', City_in = '" & city_submit & "', State_in = '" & state_submit & "', Zip_in = '" & zip_submit & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
 
strAddressCorrection = "Y"
'20210111 - commenting out RUN_ZP4_SH and calling NEW_AddrCOM for WinBook logic
'Run_ZP4_SH

'20220802 - emergency bypass
New_AddrCOM
strAddressCorrection = ""

'20180627
frmAddr_Xref_Big.command_close.SetFocus

'we need to refresh our grid
Dim i As Integer
Dim J As Integer

    SQL = "SELECT ZP4_Addr1,ZP4_Leftovers,ZP4_City,ZP4_State,ZP4_Zip,ZP4_Zip4,ZP4_Errors,ZP4_County,ZP4_DPVConfirm from " & STRCLIENT_CODE & ".[dbo].Temp_Table_Address_Unverified_single "
    
    Set rskw3 = New ADODB.Recordset
    rskw3.Open SQL, shConn, adOpenStatic, adLockOptimistic
    Set DataGrid3.DataSource = rskw3
    
    DataGrid3.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid3.Columns(1).Width = 2500   '[82_Last_Org]
    DataGrid3.Columns(2).Width = 1500   '[82_First]
    DataGrid3.Columns(3).Width = 600   '[82_Middle]
    DataGrid3.Columns(4).Width = 1000   '[82_Suffix]
    DataGrid3.Columns(5).Width = 1000
    DataGrid3.Columns(6).Width = 1000
    DataGrid3.Columns(7).Width = 1500
    DataGrid3.Columns(8).Width = 700
    
    'theRows = rskw3.RecordCount
    
    SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single  "
    x = ExecuteSQL(SQL, rscol, rsmodal)
    If Trim(rscol(0, 0)) > 0 Then
    '20190115 - adding "D" to be green as well
        If rskw3(8) = "Y" Or rskw3(8) = "S" Or rskw3(8) = "D" Then
            Shape1.Visible = True
            Shape1.FillColor = vbGreen
        Else
            Shape1.Visible = True
            Shape1.FillColor = vbRed
        End If
    Else
        Shape1.Visible = True
        Shape1.FillColor = vbRed
    End If
    
'20180709 - comment out
'    SQL = "SELECT '' as X, '        ' as Action, [85_Last_Org],[FA_Last_Org],[rendering_name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in], " & _
          "[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified "
'        Set rsFLEX = New ADODB.Recordset
'        rsFLEX.Open SQL, shConn, adOpenStatic, adLockOptimistic

'If Not rsFLEX.EOF Then
'
'        MSFlexGrid1.Rows = rsFLEX.RecordCount + 1
'        MSFlexGrid1.Cols = rsFLEX.Fields.count
        

    
'        For i = 0 To rsFLEX.Fields.count - 1
'            MSFlexGrid1.TextMatrix(0, i) = rsFLEX.Fields(i).Name
'           Next
    
'        i = 1
'        Do While Not rsFLEX.EOF
    
'            For J = 0 To rsFLEX.Fields.count - 1
'                If Not IsNull(rsFLEX.Fields(J).Value) Then
'                    MSFlexGrid1.TextMatrix(i, J) = _
'                       rsFLEX.Fields(J).Value
'                End If
'            Next
'
'        i = i + 1
'        rsFLEX.MoveNext
'        Loop
    
    
'    End If
'20180709 - done commenting
    
    
'MSFlexGrid1.Rows = MSFlexGrid1.Rows + 1
'PopulateFlexGrid = True

'MSFlexGrid1.FixedCols = 1
'MSFlexGrid1.FixedCols = 1


        'DataGrid3.AllowUpdate = True
        DataGrid3.AllowUpdate = True
        DataGrid3.AllowAddNew = False
        DataGrid3.AllowDelete = False
        
'ResizeGrid MSFlexGrid1, Form1
'ResizeGrid DataGrid3, frmAddr_Xref_Big
End Sub

Private Sub command_close_Click()

'20180712 - moved up here to close it before we start dropping the dataset that it was using
'Unload frmAddr_Xref_Big

'addr1_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(3).Value)
'addr2_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(4).Value)
'city_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(5).Value)
'state_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(6).Value)
'zip_submit = UCase(frmAddr_Xref_Big.DataGrid2.Columns(7).Value)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single set " & _
'          "Addr1_in = '" & strfrmAddr1_in & "' , Addr2_in = '" & strfrmAddr2_in & "', City_in = '" & strfrmCity_in & "', State_in = '" & strfrmState_in & "', Zip_in = '" & strfrmZip_in & "' "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "Drop TABLE " & STRCLIENT_CODE & ".dbo.[Temp_Address_Xref] "
'x = ExecuteSQL(mainQry, rscol, rsmodal)

'mainQry = "Drop TABLE " & STRCLIENT_CODE & ".dbo.[Temp_Address_Xref_single] "
'x = ExecuteSQL(mainQry, rscol, rsmodal)

'mainQry = "Drop TABLE " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single "
''x = ExecuteSQL(mainQry, rscol, rsmodal)
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

frmAddr_Xref_Big.DataGrid2.Columns(3).Text = strfrmAddr1_in
frmAddr_Xref_Big.DataGrid2.Columns(4).Text = strfrmAddr2_in
frmAddr_Xref_Big.DataGrid2.Columns(5).Text = strfrmCity_in
frmAddr_Xref_Big.DataGrid2.Columns(6).Text = strfrmState_in
frmAddr_Xref_Big.DataGrid2.Columns(7).Text = strfrmZip_in

If spErr Like "*Cannot drop*" Then
    spErr = ""
End If

    SQL = "SELECT [85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in] " & _
          "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single "
    
    Set rsKW2 = New ADODB.Recordset
    rsKW2.Open SQL, shConn, adOpenStatic, adLockOptimistic
    Set DataGrid2.DataSource = rsKW2
    
DataGrid2.Columns(0).Caption = "85_Office"
DataGrid2.Columns(1).Caption = "FA_Office"
DataGrid2.Columns(2).Caption = "Rendering_Name"
DataGrid2.Columns(3).Caption = "Addr1"
DataGrid2.Columns(4).Caption = "Addr2"
DataGrid2.Columns(5).Caption = "City"
DataGrid2.Columns(6).Caption = "State"
DataGrid2.Columns(7).Caption = "Zip"

    DataGrid2.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid2.Columns(1).Width = 2000   '[82_Last_Org]
    DataGrid2.Columns(2).Width = 2000   '[82_First]
    DataGrid2.Columns(3).Width = 1500   '[82_Middle]
    DataGrid2.Columns(4).Width = 1500   '[82_Suffix]
    DataGrid2.Columns(5).Width = 1200
    DataGrid2.Columns(6).Width = 600
    DataGrid2.Columns(7).Width = 600

    DataGrid2.AllowUpdate = True
    DataGrid2.AllowAddNew = False
    DataGrid2.AllowDelete = False

'rsAddrtoXref.Close

On Error Resume Next
Unload frmAddr_Xref_Big
On Error Resume Next
Unload frmUnconfirmedAddresses
On Error Resume Next
'Unload frmAddr_Xref_Big

End Sub

Private Sub DataGrid2_Click()
'20220413
cmdRunZP4.Enabled = True
End Sub

Private Sub Form_Load()
Dim x, nRows
Dim SQL As String

'Public strfrm85Office, strfrmFAOffice, strfrmRenderingName, strfrmAddr1_in, strfrmAddr2_in, strfrmCity_in, strfrmState_in, strfrmZip_in As String

'20181010
Shape1.Visible = False

    SQL = "SELECT '" & strfrm85Office & "', '" & strfrmFAOffice & "' , '" & strfrmRenderingName & "', '" & strfrmAddr1_in & "', '" & strfrmAddr2_in & "' , '" & strfrmCity_in & "' , '" & strfrmState_in & "', '" & strfrmZip_in & "'"
    Set rsKW = New ADODB.Recordset
    rsKW.Open SQL, shConn, adOpenStatic, adLockOptimistic
    Set DataGrid1.DataSource = rsKW

DataGrid1.Columns(0).Caption = "85_Office"
DataGrid1.Columns(1).Caption = "FA_Office"
DataGrid1.Columns(2).Caption = "Rendering_Name"
DataGrid1.Columns(3).Caption = "Addr1"
DataGrid1.Columns(4).Caption = "Addr2"
DataGrid1.Columns(5).Caption = "City"
DataGrid1.Columns(6).Caption = "State"
DataGrid1.Columns(7).Caption = "Zip"

    DataGrid1.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid1.Columns(1).Width = 2000   '[82_Last_Org]
    DataGrid1.Columns(2).Width = 2000   '[82_First]
    DataGrid1.Columns(3).Width = 1500   '[82_Middle]
    DataGrid1.Columns(4).Width = 1500   '[82_Suffix]
    DataGrid1.Columns(5).Width = 1200
    DataGrid1.Columns(6).Width = 600
    DataGrid1.Columns(7).Width = 600

    DataGrid1.AllowUpdate = False
    DataGrid1.AllowAddNew = False
    DataGrid1.AllowDelete = False
    'DataGrid1.AllowRowSizing = True
    
    'SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single " & _
    "([85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select ltrim(rtrim('" & strfrm85Office & "')), ltrim(rtrim('" & strfrmFAOffice & "')), " & _
      "ltrim(rtrim('" & strfrmRenderingName & "')), " & _
      "ltrim(rtrim('" & strfrmAddr1_in & "')), ltrim(rtrim('" & strfrmAddr2_in & "')), ltrim(rtrim('" & strfrmCity_in & "')), ltrim(rtrim('" & strfrmState_in & "')),ltrim(rtrim('" & strfrmZip_in & "')),  '','','','','','', '', '', '' "

    'SQL = "SELECT '" & strfrm85Office & "', '" & strfrmFAOffice & "' , '" & strfrmRenderingName & "', '" & strfrmAddr1_in & "', '" & strfrmAddr2_in & "' , '" & strfrmCity_in & "' , '" & strfrmState_in & "', '" & strfrmZip_in & "'"
    SQL = "SELECT [85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in] " & _
          "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single "
    
    Set rsKW2 = New ADODB.Recordset
    rsKW2.Open SQL, shConn, adOpenStatic, adLockOptimistic
    Set DataGrid2.DataSource = rsKW2
    
DataGrid2.Columns(0).Caption = "85_Office"
DataGrid2.Columns(1).Caption = "FA_Office"
DataGrid2.Columns(2).Caption = "Rendering_Name"
DataGrid2.Columns(3).Caption = "Addr1"
DataGrid2.Columns(4).Caption = "Addr2"
DataGrid2.Columns(5).Caption = "City"
DataGrid2.Columns(6).Caption = "State"
DataGrid2.Columns(7).Caption = "Zip"

    DataGrid2.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid2.Columns(1).Width = 2000   '[82_Last_Org]
    DataGrid2.Columns(2).Width = 2000   '[82_First]
    DataGrid2.Columns(3).Width = 2000   '[82_Middle]
    DataGrid2.Columns(4).Width = 1500   '[82_Suffix]
    DataGrid2.Columns(5).Width = 1200
    DataGrid2.Columns(6).Width = 600
    DataGrid2.Columns(7).Width = 600

    DataGrid2.AllowUpdate = True
    DataGrid2.AllowAddNew = False
    DataGrid2.AllowDelete = False
    'DataGrid2.AllowRowSizing = True
    
    
    'SQL = "SELECT '" & ZP4_Addr1 & "', '" & ZP4_Leftovers & "' , '" & ZP4_City & "', '" & ZP4_State & "', '" & ZP4_Zip & "' , '" & ZP4_Zip4 & "' , '" & ZP4_Errors & "', '" & ZP4_County & "', '" & ZP4_DPVConfirm & "' "
    SQL = "SELECT ZP4_Addr1,ZP4_Leftovers,ZP4_City,ZP4_State,ZP4_Zip,ZP4_Zip4,ZP4_Errors,ZP4_County,ZP4_DPVConfirm from " & STRCLIENT_CODE & ".[dbo].Temp_Table_Address_Unverified "
    
    Set rskw3 = New ADODB.Recordset
    rskw3.Open SQL, shConn, adOpenStatic, adLockOptimistic
    Set DataGrid3.DataSource = rskw3
    
DataGrid3.Columns(0).Caption = "ZP4_Addr1"
DataGrid3.Columns(1).Caption = "ZP4_Leftovers"
DataGrid3.Columns(2).Caption = "ZP4_City"
DataGrid3.Columns(3).Caption = "ZP4_State"
DataGrid3.Columns(4).Caption = "ZP4_Zip"
DataGrid3.Columns(5).Caption = "ZP4_Zip4"
DataGrid3.Columns(6).Caption = "ZP4_Errors"
DataGrid3.Columns(7).Caption = "ZP4_County"
DataGrid3.Columns(8).Caption = "ZP4_DPVConfirm"

'ZP4_Addr1   varchar(50) Checked
'ZP4_Leftovers   varchar(50) Checked
'ZP4_City    varchar(50) Checked
'ZP4_State   varchar(50) Checked
'ZP4_Zip varchar(50) Checked
'ZP4_Zip4    varchar(4)  Checked
'ZP4_Errors  varchar(50) Checked
'ZP4_County  varchar(50) Checked
'ZP4_DPVConfirm  varchar(50) Checked

    DataGrid3.Columns(0).Width = 1500   '[85_Last_Org]
    DataGrid3.Columns(1).Width = 1500   '[82_Last_Org]
    DataGrid3.Columns(2).Width = 1000   '[82_First]
    DataGrid3.Columns(3).Width = 500   '[82_Middle]
    DataGrid3.Columns(4).Width = 1000   '[82_Suffix]
    DataGrid3.Columns(5).Width = 1000
    DataGrid3.Columns(6).Width = 900
    DataGrid3.Columns(7).Width = 900
    DataGrid3.Columns(8).Width = 600

    DataGrid3.AllowUpdate = True
    DataGrid3.AllowAddNew = False
    DataGrid3.AllowDelete = False
End Sub
Private Sub Form_Load_old()

Dim rsAddrtoXref As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

Dim orig_str_Addr1 As String
Dim orig_str_Addr2 As String
'Dim frmDataErrii As Integer

'20120726 - creating temp table for Address X-ref'ing
mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Address_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

'mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Address_Xref]( " & _
    "[Addr1_In] [nvarchar](100) NULL, " & _
    "[Addr2_In] [nvarchar](100) NULL, " & _
    "[Addr1_Out] [nvarchar](30) NULL, " & _
    "[Addr2_Out] [nvarchar](30) NULL, " & _
    "[Always_Allow] [nvarchar](1) NULL, " & _
    "[Add_Date] [datetime] NOT NULL CONSTRAINT [Temp_DF_Address_Xref_Add_Date]  DEFAULT (getdate())) "
'x = ExecuteSQL(mainQry, rscol, rsmodal)

'ZP4_Addr1   nvarchar(80)    Checked
'ZP4_City    nvarchar(25)    Checked
'ZP4_State   nvarchar(2) Checked
'ZP4_Zip nvarchar(5) Checked
'ZP4_Zip4    nvarchar(4) Checked
'ZP4_County  varchar(20) Checked
'ZP4_leftovers   nvarchar(50)    Checked
mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Address_Xref]( " & _
    "[Record_Number] [int] NULL, " & _
    "[Addr1_In] [nvarchar](80) NULL, " & _
    "[Addr2_In] [nvarchar](50) NULL, " & _
    "[City_In] [nvarchar](25) NULL, " & _
    "[State_In] [nvarchar](2) NULL, " & _
    "[Zip_In] [nvarchar](5) NULL, " & _
    "[Zip4_In] [nvarchar](4) NULL, " & _
    "[Addr1_Out] [nvarchar](80) NULL, " & _
    "[Addr2_Out] [nvarchar](50) NULL, " & _
    "[City_Out] [nvarchar](25) NULL, " & _
    "[State_Out] [nvarchar](2) NULL, " & _
    "[Zip_Out] [nvarchar](5) NULL, " & _
    "[Zip4_Out] [nvarchar](4) NULL " & _
    ") "
x = ExecuteSQL(mainQry, rscol, rsmodal)
   
frmDataErrii = 1
'what does "Addr1_Orig" contain?
    'orig_str_Addr1 = frmDataErr.txtAddr1(Index).Text
    '20121011 - commented out next 2 lines
    'orig_str_Addr1 = frmDataErr.txtAddr1(frmDataErrii).Text
    'Addr1_Orig.Text = orig_str_Addr1
    
    Error_value_to_fix = Error_value_to_fix
    '20121011 - added next 2 lines
    orig_str_Addr1 = Error_value_to_fix
    orig_str_Addr2 = strShort2
    Addr1_Orig.Text = orig_str_Addr1
    
    'strQuery = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Temp_Address_Xref ( " & _
    "Record_Number, Addr1_In, Addr2_In, City_In, State_In, Zip_In, Zip4_In, Addr1_Out, Addr2_Out, City_Out, State_Out, Zip_Out, Zip4_Out ) " & _
        "select POS, ZP4_Addr1, ZP4_Leftovers, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4,  '','','','','','' " & _
        "from " & STRCLIENT_CODE & ".dbo.Inbound_edi_providers "
     '20180706 - right here
     'strfrm85Office, strfrmFAOffice, strfrmRenderingName, strfrmAddr1_in, strfrmAddr2_in, strfrmCity_in, strfrmState_in, strfrmZip_in As String
     strQuery = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Temp_Address_Xref ( " & _
        "Record_Number, Addr1_In, Addr2_In, City_In, State_In, Zip_In, Zip4_In, Addr1_Out, Addr2_Out, City_Out, State_Out, Zip_Out, Zip4_Out ) " & _
        "select '', strfrmZip_inZP4_Addr1, ZP4_Leftovers, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4,  '','','','','','' " & _
        "from " & STRCLIENT_CODE & ".dbo.Inbound_edi_providers "
        
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
    
strQuery = "SELECT Record_Number, Addr1_In, Addr2_In, City_In, State_In, Zip_In, Zip4_In, Addr1_Out, Addr2_Out, City_Out, State_Out, Zip_Out, Zip4_Out " & _
           "FROM " & STRCLIENT_CODE & ".dbo.Temp_Address_Xref "
Set rsAddrtoXref = New ADODB.Recordset
    rsAddrtoXref.Open strQuery, shConn, adOpenStatic, adLockOptimistic

 Set DataGrid_new_xref.DataSource = rsAddrtoXref
    DataGrid_new_xref.AllowUpdate = True
    DataGrid_new_xref.AllowAddNew = True
    DataGrid_new_xref.AllowDelete = False
    DataGrid_new_xref.EditActive = True
    
'DataGrid2.Columns(3).Width = 1500
'rsAddrtoXref.Close

End Sub


Private Sub frmAddr_Xref_confirm_Click()

'20190116 - message box to do global update or update for just this claim:
result = MsgBox("Click 'Yes' if you would like to" & vbCrLf & "add this x-ref to the table and do it everytime." & vbCrLf & vbCrLf & "Click 'No' if you would like to" & vbCrLf & "only make this x-ref for the current file.", vbYesNoCancel + vbQuestion, "Apply to X-Ref Table?")
Select Case result
Case vbYes
    'MsgBox ("You chose Yes")
    'we will carry on as usual, so no code here
Case vbNo
    'MsgBox ("You chose No")
    'we will call logic to add it to our local process only.
         strQuery = "INSERT INTO Address_Xref_full_single ( " & _
        "Addr1_In, Addr2_In, City_In, State_In, Zip_In, Addr1_Out, Addr2_Out, City_Out, State_Out, Zip_Out, Zip4_Out, county_out, ZP4_DPVConfirm, Always_Allow, User_add, Approved_By, Approved_Date ) " & _
        "select '" & strfrmAddr1_in & "' ,'" & strfrmAddr2_in & "', '" & strfrmCity_in & "', '" & strfrmState_in & "', '" & strfrmZip_in & "', " & _
        " '" & frmAddr_Xref_Big.DataGrid3.Columns(0).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(1).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(2).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(3).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(4).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(5).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(7).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(8).Text & "' ,'','" & SH_username & "', '', ''  " & _
        "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single "
        
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        
GoTo WeAreDone

Case vbCancel
   result = MsgBox("           You chose Cancel." & vbCrLf & "           No update made!" & vbCrLf & "Returning to previous screen...", vbOKOnly + vbExclamation, "Cancelling the X-ref")
    GoTo WeHitCancel
'GoTo WeAreDone
End Select
'20190116 - end


'     strQuery = "INSERT INTO Address_Xref_full ( " & _
        "Addr1_In, Addr2_In, City_In, State_In, Zip_In, Addr1_Out, Addr2_Out, City_Out, State_Out, Zip_Out, Zip4_Out, county_out, ZP4_DPVConfirm, Always_Allow, User_add, Approved_By, Approved_Date ) " & _
        "select '" & strfrmAddr1_in & "' ,'" & strfrmAddr2_in & "', '" & strfrmCity_in & "', '" & strfrmState_in & "', '" & strfrmZip_in & "', " & _
        "ZP4_Addr1, ZP4_Leftovers, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_DPVConfirm,'','" & SH_username & "', '', ''  " & _
        "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single "
     
     strQuery = "INSERT INTO Address_Xref_full ( " & _
        "Addr1_In, Addr2_In, City_In, State_In, Zip_In, Addr1_Out, Addr2_Out, City_Out, State_Out, Zip_Out, Zip4_Out, county_out, ZP4_DPVConfirm, Always_Allow, User_add, Approved_By, Approved_Date ) " & _
        "select '" & strfrmAddr1_in & "' ,'" & strfrmAddr2_in & "', '" & strfrmCity_in & "', '" & strfrmState_in & "', '" & strfrmZip_in & "', " & _
        " '" & frmAddr_Xref_Big.DataGrid3.Columns(0).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(1).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(2).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(3).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(4).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(5).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(7).Text & "' , '" & frmAddr_Xref_Big.DataGrid3.Columns(8).Text & "' ,'','" & SH_username & "', '', ''  " & _
        "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single "
        
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
'Stop

WeAreDone:
'20180921 - lets make it do the same thing the close button does
frmAddr_Xref_Big.DataGrid2.Columns(3).Text = strfrmAddr1_in
frmAddr_Xref_Big.DataGrid2.Columns(4).Text = strfrmAddr2_in
frmAddr_Xref_Big.DataGrid2.Columns(5).Text = strfrmCity_in
frmAddr_Xref_Big.DataGrid2.Columns(6).Text = strfrmState_in
frmAddr_Xref_Big.DataGrid2.Columns(7).Text = strfrmZip_in


If spErr Like "*Cannot drop*" Then
    spErr = ""
End If

    SQL = "SELECT [85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in] " & _
          "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single "
    
    Set rsKW2 = New ADODB.Recordset
    rsKW2.Open SQL, shConn, adOpenStatic, adLockOptimistic
    Set DataGrid2.DataSource = rsKW2
    
DataGrid2.Columns(0).Caption = "85_Office"
DataGrid2.Columns(1).Caption = "FA_Office"
DataGrid2.Columns(2).Caption = "Rendering_Name"
DataGrid2.Columns(3).Caption = "Addr1"
DataGrid2.Columns(4).Caption = "Addr2"
DataGrid2.Columns(5).Caption = "City"
DataGrid2.Columns(6).Caption = "State"
DataGrid2.Columns(7).Caption = "Zip"

    DataGrid2.Columns(0).Width = 3000   '[85_Last_Org]
    DataGrid2.Columns(1).Width = 2000   '[82_Last_Org]
    DataGrid2.Columns(2).Width = 2000   '[82_First]
    DataGrid2.Columns(3).Width = 1500   '[82_Middle]
    DataGrid2.Columns(4).Width = 1500   '[82_Suffix]
    DataGrid2.Columns(5).Width = 1200
    DataGrid2.Columns(6).Width = 600
    DataGrid2.Columns(7).Width = 600

    DataGrid2.AllowUpdate = True
    DataGrid2.AllowAddNew = False
    DataGrid2.AllowDelete = False

'rsAddrtoXref.Close

On Error Resume Next
Unload frmAddr_Xref_Big
On Error Resume Next
Unload frmUnconfirmedAddresses
On Error Resume Next
'Unload frmAddr_Xref_Big
'end doing what the close button does
'20180927 - lets call our x-ref here again
'Call Address_Xref_Full_Match
'20180927 - end

'20190116 - cancelled
WeHitCancel:
End Sub
