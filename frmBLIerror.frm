VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmBLIerror 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SureHit Slim - View BLI Errors"
   ClientHeight    =   8145
   ClientLeft      =   -15
   ClientTop       =   375
   ClientWidth     =   12510
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8145
   ScaleWidth      =   12510
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdErrorExcel 
      Caption         =   "Save Errors as Excel"
      Height          =   495
      Left            =   8400
      TabIndex        =   10
      Top             =   7440
      Width           =   1455
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Save to File (PPO errors) "
      Enabled         =   0   'False
      Height          =   495
      Left            =   2880
      TabIndex        =   8
      Top             =   7440
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Save to File"
      Enabled         =   0   'False
      Height          =   495
      Left            =   840
      TabIndex        =   7
      Top             =   7440
      Width           =   1455
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   495
      Left            =   10080
      TabIndex        =   2
      Top             =   7440
      Width           =   1455
   End
   Begin VB.TextBox txtRecords 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6720
      TabIndex        =   1
      Text            =   "0"
      Top             =   7440
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   6255
      Left            =   240
      TabIndex        =   0
      Top             =   1080
      Width           =   11895
      _ExtentX        =   20981
      _ExtentY        =   11033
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
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Error Types:  O=office; A=address; C=city; S=state; Z=zip; T=tin/ssn; N=Name; B=BLI ID"
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   720
      Width           =   11895
   End
   Begin VB.Label lblDate 
      Caption         =   "Date"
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
      Left            =   8640
      TabIndex        =   6
      Top             =   240
      Width           =   2895
   End
   Begin VB.Label lblTable 
      Caption         =   "BLI Key Errors"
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
      Left            =   4200
      TabIndex        =   5
      Top             =   240
      Width           =   3855
   End
   Begin VB.Label lblClient 
      Caption         =   "Client"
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
      Left            =   600
      TabIndex        =   4
      Top             =   240
      Width           =   3015
   End
   Begin VB.Label lblRecords 
      Caption         =   "Total Records"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4440
      TabIndex        =   3
      Top             =   7440
      Width           =   2055
   End
End
Attribute VB_Name = "frmBLIerror"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdClose_Click()
    Unload frmBLIerror
    viewTable = ""
End Sub

Private Sub cmdErrorExcel_Click()
Dim ii, theRows As Integer
Dim rsPPOUn2 As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

ii = 1
'******
'Dim filly, willy As String
'    Dim wdApp As Word.Application
'    Set wdApp = New Word.Application
'    Dim x, nRows
'    Dim SQL, strDate, strCC As String
'    Dim rsBLIerr2 As ADODB.Recordset
'    Dim lrule As String

    strCC = lblClient.Caption
    strDate = Format(lblDate.Caption, "mm/dd/yyyy")
    strDate2 = strDate
    strDate = Replace(strDate, "/", "_")
'******
'strQuery = "SELECT a.[in_file] as [in_file] , a.[client_code] as [client_code], isnull(a.[err_type], space(0)) as [err_type], isnull([a.Alpha_Key],space(0)) as Alpha_Key , a.[Name] as Name , a.Addr_Line_1 as Addr_Line_1, a.Addr_Line_2 as Addr_Line_2, a.City as City, a.State as State , " & _
    "a.Zip_Code as Zip_Code, a.Phone_Num as Phone_Num, a.Fax_Num as Fax_Num, a.Specialty as Specialty, " & _
    "a.Professional_Title as Professional_Title, a.First_Name as First_Name, a.Last_Name as Last_Name, a.Middle_Initial as Middle_Initial, a.Suffix as Suffix, a.NPI_Sub_ID as NPI_Sub_ID, a.NPI_Num as NPI_Num, a.In_file as In_file " & _
"FROM " & STRCLIENT_CODE & ".dbo.Export_History a  " & _
"WHERE (a.Sub_Tin_Seq_Num = 'Z99' and  a.In_file = '" & inputFile & "') and (len(ltrim(rtrim(a.NPI_num))) = 0 or len(ltrim(rtrim(a.Phone_num))) = 0 or len(ltrim(rtrim(a.Specialty))) = 0 or (len(ltrim(rtrim(a.Professional_Title))) = 0  and len(ltrim(rtrim(a.First_Name))) > 0) or (a.NPI_Sub_ID = 1 and len(ltrim(rtrim(a.First_Name))) = 0) or (a.NPI_Sub_ID = 2 and len(ltrim(rtrim(a.First_Name))) > 0)) "


'20161121 - this was original, but we were getting duplicate entries, so re-wrote:
'    strQuery = "Select a.[in_file] as [in_file],a.[client_code] as [client_code],isnull(a.[err_type],space(0)) as [err_type],isnull(a.[claim_num],space(0)) as [claim_num],isnull(a.[bli_error],space(0)) as [bli_error],isnull(a.[ppo],space(0)) as [ppo], " & _
      "isnull(a.[facility],space(0)) as [facility],isnull(a.[fname],space(0)) as [fname],isnull(a.[lname],space(0)) as [lname],isnull(a.[addr1],space(0)) as [addr1],isnull(a.[addr2],space(0)) as [addr2],isnull(a.[city],space(0)) as [city],isnull(a.[state],space(0)) as [state],isnull(a.[zip],space(0)) as [zip],isnull(a.[zip4],space(0)) as [zip4], " & _
      "isnull(a.[FA_addr1],space(0)) as [FA_addr1],isnull(a.[FA_addr2],space(0)) as [FA_addr2],isnull(a.[FA_city],space(0)) as [FA_city],isnull(a.[FA_state],space(0)) as [FA_state],isnull(a.[FA_zip],space(0)) as [FA_zip],isnull(a.[tin],space(0)) as [tin],isnull(a.[eff_date],space(0)) as [eff_date], " & _
      "isnull(a.[trm_date],space(0)) as [trm_date],isnull(a.[add_date],space(0)) as [add_date],isnull(a.[REF_D9],space(0)) as [REF_D9],isnull(a.[telephone],space(0)) as [telephone] " & _
      "from BLIerror a Where " & _
      "a.client_code='" & strCC & "' AND convert(varchar(10),a.add_date,101) = '" & strDate & "' AND a.err_type<>'PPO_error' ORDER BY a.in_file, a.err_type"
    strQuery = "Select a.[in_file] as [in_file],a.[client_code] as [client_code],isnull(a.[err_type],space(0)) as [err_type],isnull(a.[claim_num],space(0)) as [claim_num],isnull(a.[bli_error],space(0)) as [bli_error],isnull(a.[ppo],space(0)) as [ppo], " & _
      "isnull(a.[facility],space(0)) as [facility],isnull(a.[fname],space(0)) as [fname],isnull(a.[lname],space(0)) as [lname],isnull(a.[addr1],space(0)) as [addr1],isnull(a.[addr2],space(0)) as [addr2],isnull(a.[city],space(0)) as [city],isnull(a.[state],space(0)) as [state],isnull(a.[zip],space(0)) as [zip],isnull(a.[zip4],space(0)) as [zip4], " & _
      "isnull(a.[FA_addr1],space(0)) as [FA_addr1],isnull(a.[FA_addr2],space(0)) as [FA_addr2],isnull(a.[FA_city],space(0)) as [FA_city],isnull(a.[FA_state],space(0)) as [FA_state],isnull(a.[FA_zip],space(0)) as [FA_zip],isnull(a.[tin],space(0)) as [tin],isnull(a.[eff_date],space(0)) as [eff_date], " & _
      "isnull(a.[trm_date],space(0)) as [trm_date],isnull(a.[add_date],space(0)) as [add_date],isnull(a.[REF_D9],space(0)) as [REF_D9],isnull(a.[telephone],space(0)) as [telephone],isnull(a.[comments],space(0)) as [comments] " & _
      "from BLIerror a Where " & _
      "a.client_code='" & strCC & "' AND convert(varchar(10),a.add_date,101) = '" & strDate2 & "' AND a.err_type<>'PPO_error' " & _
      "group by a.in_file, a.client_code, a.err_type, a.claim_num, a.bli_error,a.ppo, " & _
      "a.facility, a.fname, a.lname, a.addr1, a.addr2, a.city, a.[state], a.zip, a.zip4, " & _
      "a.fa_addr1, a.fa_addr2, a.fa_city, a.fa_state, a.fa_zip, a.tin, a.eff_date, a.trm_date, " & _
      "a.add_date , a.ref_d9, a.telephone, a.comments " & _
      "ORDER BY a.in_file, a.err_type, a.claim_num, a.client_code, a.bli_error,a.ppo, " & _
      "a.facility, a.fname, a.lname, a.addr1, a.addr2, a.city, a.[state], a.zip, a.zip4, " & _
      "a.fa_addr1, a.fa_addr2, a.fa_city, a.fa_state, a.fa_zip, a.tin, a.eff_date, a.trm_date, " & _
      "a.add_date, a.ref_d9, a.telephone, a.comments "
     
rsPPOUn2.Open strQuery, shConn, adOpenStatic, adLockOptimistic
theRows = rsPPOUn2.RecordCount

'    wdApp.Selection.TypeText Text:="Data Errors for  " & strCC & "  on  " & strDate & vbCrLf
'    wdApp.Selection.TypeText Text:="Error Type: Ofc=office; Addr=address; City=city; State=state; Zip=zip; Tin=tin/ssn; Name=Name; BLI=BLI ID"

strErrorHeader = "Data Errors for  " & strCC & "  on  " & strDate & "."
strErrorDescriptions = "Error Type: Ofc=office; Addr=address; City=city; State=state; Zip=zip; Tin=tin/ssn; Name=Name; BLI=BLI ID"

strExport_PPO = "in_file" & "," & _
         "client_code" & "," & "err_type" & "," & "claim_num" & "," & "bli_error" & "," & "ppo" & "," & _
         "facility" & "," & "fname" & "," & "lname" & "," & "addr1" & "," & "addr2" & "," & _
         "city" & "," & "state" & "," & "zip" & "," & "zip4" & "," & "FA_addr1" & "," & _
         "FA_addr2" & "," & "FA_city" & "," & "FA_state" & "," & "FA_zip" & "," & "TIN" & "," & _
         "eff_date" & "," & "trm_date" & "," & "add_date" & "," & "REF_D9" & "," & "telephone" & "," & "comments"
         
'    Set rsBLIerr2 = New ADODB.Recordset
'    rsBLIerr2.Open SQL, shConn, adOpenStatic, adLockOptimistic

'20161122
'we need to make sure we are getting our client directory
SQL = "SELECT Client_Directory FROM Client where Client_Code = " & "'" & Trim(lblClient.Caption) & "'"
    x = ExecuteSQL(SQL, rscol, rsmodal)
flgClientDir = rscol(0, 0)

Dim strExport_Unmatched_PPO As String
    'rsFiles.Open rsPPOUn2, shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    'strPPOFile = inputPath & "\" & inputFile & "_errors.csv"
    '20161130 - we dont want to list the filename, just date maybe
    'strPPOFile = flgClientDir & "\" & inputFile & "_errors.csv"
    
    '20170124 - EBMS wants the naming convention changed from this to this:
    'BLCLMRPT20170118_errors.csv instead of rpt_01_18_2017_errors.csv
    'strPPOFile = flgClientDir & "\rpt_" & strDate & "_errors.csv"
    'strJulian = Format$(strDate, "yy") & Right("000" & Format$(strDate, "y"), 3)
    'strDate = Format(Client_Report_Date.Start_Date.Text, "mm/dd/yyyy")
    converted_strDate = Format(strDate2, "YYYYMMDD")
    strPPOFile = flgClientDir & "\RptErr_" & converted_strDate & "_errors.csv"
    
    Set objFS = fs.OpenTextFile(strPPOFile, ForWriting, True, 0)
    Call objFS.WriteLine(strErrorHeader)
    Call objFS.WriteLine(strErrorDescriptions)
    Call objFS.WriteLine("")
    Call objFS.WriteLine(strExport_PPO)
    Do Until rsPPOUn2.EOF
    'While Not rsPPOUn2.EOF
    
    ii = ii + 1
    
    cntPPO = ii - 1
'    If UCase(Left(rsPPOUn2!bli_error, 4)) <> "BLIE" And UCase(Left(rsPPOUn2!bli_error, 5)) <> "IBLIE" Then
'        strExport_PPO = strExport_PPO & Chr$(34) & "'" & rsPPOUn2!in_file & Chr$(34) & ","
'    Else
'        strExport_PPO = strExport_PPO & Chr$(34) & rsPPOUn2!in_file & Chr$(34) & ","
'    End If
'
'    If IsNumeric(rsPPOUn2!in_file) = "1" Then rsPPOUn2!in_file = "'" & rsPPOUn2!in_file
'    If IsNumeric(rsPPOUn2!Client_Code) = "1" Then rsPPOUn2!Client_Code = "'" & rsPPOUn2!Client_Code
'    If IsNumeric(rsPPOUn2!err_type) = "1" Then rsPPOUn2!err_type = "'" & rsPPOUn2!err_type
'    If IsNumeric(rsPPOUn2!Claim_Num) = "1" Then rsPPOUn2!Claim_Num = "'" & rsPPOUn2!Claim_Num
'    If IsNumeric(rsPPOUn2!PPO) = "1" Then rsPPOUn2!PPO = "'" & rsPPOUn2!PPO
'    If IsNumeric(rsPPOUn2!Facility) = "1" Then rsPPOUn2!Facility = "'" & rsPPOUn2!Facility
'    If IsNumeric(rsPPOUn2!FName) = "1" Then rsPPOUn2!FName = "'" & rsPPOUn2!FName
'    If IsNumeric(rsPPOUn2!lname) = "1" Then rsPPOUn2!lname = "'" & rsPPOUn2!lname
'    If IsNumeric(rsPPOUn2!Addr1) = "1" Then rsPPOUn2!Addr1 = "'" & rsPPOUn2!Addr1
'    If IsNumeric(rsPPOUn2!Addr2) = "1" Then rsPPOUn2!Addr2 = "'" & rsPPOUn2!Addr2
'    If IsNumeric(rsPPOUn2!city) = "1" Then rsPPOUn2!city = "'" & rsPPOUn2!city
'    If IsNumeric(rsPPOUn2!State) = "1" Then rsPPOUn2!State = "'" & rsPPOUn2!State
'    If IsNumeric(rsPPOUn2!Zip) = "1" Then rsPPOUn2!Zip = "'" + rsPPOUn2!Zip
'    If IsNumeric(rsPPOUn2!zip4) = "1" Then rsPPOUn2!zip4 = "'" & rsPPOUn2!zip4
'    If IsNumeric(rsPPOUn2!FA_Addr1) = "1" Then rsPPOUn2!FA_Addr1 = "'" & rsPPOUn2!FA_Addr1
'    If IsNumeric(rsPPOUn2!FA_Addr2) = "1" Then rsPPOUn2!FA_Addr2 = "'" & rsPPOUn2!FA_Addr2
'    If IsNumeric(rsPPOUn2!FA_City) = "1" Then rsPPOUn2!FA_City = "'" & rsPPOUn2!FA_City
'    If IsNumeric(rsPPOUn2!FA_State) = "1" Then rsPPOUn2!FA_State = "'" & rsPPOUn2!FA_State
'    If IsNumeric(rsPPOUn2!FA_Zip) = "1" Then rsPPOUn2!FA_Zip = "'" & rsPPOUn2!FA_Zip
'    If IsNumeric(rsPPOUn2!TIN) = "1" Then rsPPOUn2!TIN = "'" & rsPPOUn2!TIN
'    If IsNumeric(rsPPOUn2!eff_date) = "1" Then rsPPOUn2!eff_date = "'" & rsPPOUn2!eff_date
'    If IsNumeric(rsPPOUn2!trm_date) = "1" Then rsPPOUn2!trm_date = "'" & rsPPOUn2!trm_date
'    If IsNumeric(rsPPOUn2!Add_Date) = "1" Then rsPPOUn2!Add_Date = "'" & rsPPOUn2!Add_Date
'    If IsNumeric(rsPPOUn2!REF_D9) = "1" Then rsPPOUn2!REF_D9 = "'" & rsPPOUn2!REF_D9
'    If IsNumeric(rsPPOUn2!telephone) = "1" Then rsPPOUn2!telephone = "'" & rsPPOUn2!telephone
'    If IsNumeric(rsPPOUn2!Comments) = "1" Then rsPPOUn2!Comments = "'" & rsPPOUn2!Comments
    
    
    
    
    '20181011 - we do not want to show real keys on report...
    If UCase(Left(rsPPOUn2!bli_error, 4)) <> "BLIE" And UCase(Left(rsPPOUn2!bli_error, 5)) <> "IBLIE" Then
    'rsPPOUn2!bli_error(ii) = "-----"
    
        strExport_PPO = Chr$(34) & rsPPOUn2!in_file & Chr$(34) & "," & _
         Chr$(34) & rsPPOUn2!Client_Code & Chr$(34) & "," & Chr$(34) & rsPPOUn2!err_type & Chr$(34) & "," & Chr$(34) & rsPPOUn2!Claim_Num & Chr$(34) & "," & _
         Chr$(34) & "- - - - -" & Chr$(34) & "," & Chr$(34) & rsPPOUn2!PPO & Chr$(34) & "," & Chr$(34) & rsPPOUn2!Facility & Chr$(34) & "," & _
         Chr$(34) & rsPPOUn2!FName & Chr$(34) & "," & Chr$(34) & rsPPOUn2!lname & Chr$(34) & "," & Chr$(34) & rsPPOUn2!Addr1 & Chr$(34) & "," & _
         Chr$(34) & rsPPOUn2!Addr2 & Chr$(34) & "," & Chr$(34) & rsPPOUn2!city & Chr$(34) & "," & Chr$(34) & rsPPOUn2!State & Chr$(34) & "," & _
         Chr$(34) & rsPPOUn2!Zip & Chr$(34) & "," & Chr$(34) & rsPPOUn2!Zip4 & Chr$(34) & "," & Chr$(34) & rsPPOUn2!FA_addr1 & Chr$(34) & "," & _
         Chr$(34) & rsPPOUn2!FA_addr2 & Chr$(34) & "," & Chr$(34) & rsPPOUn2!FA_City & Chr$(34) & "," & Chr$(34) & rsPPOUn2!FA_State & Chr$(34) & "," & _
         Chr$(34) & rsPPOUn2!FA_Zip & Chr$(34) & "," & Chr$(34) & rsPPOUn2!TIN & Chr$(34) & "," & Chr$(34) & rsPPOUn2!eff_date & Chr$(34) & "," & _
         Chr$(34) & rsPPOUn2!trm_date & Chr$(34) & "," & Chr$(34) & rsPPOUn2!Add_Date & Chr$(34) & "," & Chr$(34) & rsPPOUn2!REF_D9 & Chr$(34) & "," & _
         Chr$(34) & rsPPOUn2!telephone & Chr$(34) & "," & Chr$(34) & rsPPOUn2!Comments & Chr$(34)
    
'        strExport_PPO = Chr$(34) & rsPPOUn2!in_file & Chr$(34) & "," & _
'         Chr$(34) & CStr(rsPPOUn2!Client_Code) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!err_type) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!Claim_Num) & Chr$(34) & "," & _
'         Chr$(34) & " - ----" & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!PPO) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!Facility) & Chr$(34) & "," & _
'         Chr$(34) & CStr(rsPPOUn2!FName) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!lname) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!Addr1) & Chr$(34) & "," & _
'         Chr$(34) & CStr(rsPPOUn2!Addr2) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!city) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!State) & Chr$(34) & "," & _
'         Chr$(34) & CStr(rsPPOUn2!Zip) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!zip4) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!FA_Addr1) & Chr$(34) & "," & _
'         Chr$(34) & CStr(rsPPOUn2!FA_Addr2) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!FA_City) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!FA_State) & Chr$(34) & "," & _
'         Chr$(34) & CStr(rsPPOUn2!FA_Zip) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!TIN) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!eff_date) & Chr$(34) & "," & _
'         Chr$(34) & CStr(rsPPOUn2!trm_date) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!Add_Date) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!REF_D9) & Chr$(34) & "," & _
'         Chr$(34) & CStr(rsPPOUn2!telephone) & Chr$(34) & "," & Chr$(34) & CStr(rsPPOUn2!Comments) & Chr$(34)
    Else
        strExport_PPO = rsPPOUn2!in_file & "," & _
         rsPPOUn2!Client_Code & "," & rsPPOUn2!err_type & "," & rsPPOUn2!Claim_Num & "," & _
         rsPPOUn2!bli_error & "," & rsPPOUn2!PPO & "," & rsPPOUn2!Facility & "," & _
         rsPPOUn2!FName & "," & rsPPOUn2!lname & "," & rsPPOUn2!Addr1 & "," & _
         rsPPOUn2!Addr2 & "," & rsPPOUn2!city & "," & rsPPOUn2!State & "," & _
         rsPPOUn2!Zip & "," & rsPPOUn2!Zip4 & "," & rsPPOUn2!FA_addr1 & "," & _
         rsPPOUn2!FA_addr2 & "," & rsPPOUn2!FA_City & "," & rsPPOUn2!FA_State & "," & _
         rsPPOUn2!FA_Zip & "," & rsPPOUn2!TIN & "," & rsPPOUn2!eff_date & "," & _
         rsPPOUn2!trm_date & "," & rsPPOUn2!Add_Date & "," & rsPPOUn2!REF_D9 & "," & _
         rsPPOUn2!telephone & "," & rsPPOUn2!Comments
         
'If UCase(Left(rsPPOUn2!bli_error, 4)) <> "BLIE" And UCase(Left(rsPPOUn2!bli_error, 5)) <> "IBLIE" Then
'        strExport_PPO = rsPPOUn2!in_file & "," & _
'         rsPPOUn2!Client_Code & "," & rsPPOUn2!err_type & "," & rsPPOUn2!Claim_Num & "," & _
'         "- - - - -" & "," & rsPPOUn2!PPO & "," & rsPPOUn2!Facility & "," & _
'         rsPPOUn2!FName & "," & rsPPOUn2!lname & "," & rsPPOUn2!Addr1 & "," & _
'         rsPPOUn2!Addr2 & "," & rsPPOUn2!city & "," & rsPPOUn2!State & "," & _
'         rsPPOUn2!Zip & "," & rsPPOUn2!zip4 & "," & rsPPOUn2!FA_Addr1 & "," & _
'         rsPPOUn2!FA_Addr2 & "," & rsPPOUn2!FA_City & "," & rsPPOUn2!FA_State & "," & _
'         rsPPOUn2!FA_Zip & "," & rsPPOUn2!TIN & "," & rsPPOUn2!eff_date & "," & _
'         rsPPOUn2!trm_date & "," & rsPPOUn2!Add_Date & "," & rsPPOUn2!REF_D9 & "," & _
'         rsPPOUn2!telephone & "," & rsPPOUn2!Comments
'    Else
'        strExport_PPO = rsPPOUn2!in_file & "," & _
'         rsPPOUn2!Client_Code & "," & rsPPOUn2!err_type & "," & rsPPOUn2!Claim_Num & "," & _
'         rsPPOUn2!bli_error & "," & rsPPOUn2!PPO & "," & rsPPOUn2!Facility & "," & _
'         rsPPOUn2!FName & "," & rsPPOUn2!lname & "," & rsPPOUn2!Addr1 & "," & _
'         rsPPOUn2!Addr2 & "," & rsPPOUn2!city & "," & rsPPOUn2!State & "," & _
'         rsPPOUn2!Zip & "," & rsPPOUn2!zip4 & "," & rsPPOUn2!FA_Addr1 & "," & _
'         rsPPOUn2!FA_Addr2 & "," & rsPPOUn2!FA_City & "," & rsPPOUn2!FA_State & "," & _
'         rsPPOUn2!FA_Zip & "," & rsPPOUn2!TIN & "," & rsPPOUn2!eff_date & "," & _
'         rsPPOUn2!trm_date & "," & rsPPOUn2!Add_Date & "," & rsPPOUn2!REF_D9 & "," & _
'         rsPPOUn2!telephone & "," & rsPPOUn2!Comments
'end if
    End If
    '20181011 - end
    
    'strExport_PPO = rsPPOUn2!in_file & "," & _
         rsPPOUn2!Client_Code & "," & rsPPOUn2!err_type & "," & rsPPOUn2!Claim_Num & "," & _
         rsPPOUn2!bli_error & "," & rsPPOUn2!PPO & "," & rsPPOUn2!Facility & "," & _
         rsPPOUn2!FName & "," & rsPPOUn2!lname & "," & rsPPOUn2!Addr1 & "," & _
         rsPPOUn2!Addr2 & "," & rsPPOUn2!City & "," & rsPPOUn2!State & "," & _
         rsPPOUn2!Zip & "," & rsPPOUn2!zip4 & "," & rsPPOUn2!FA_Addr1 & "," & _
         rsPPOUn2!FA_Addr2 & "," & rsPPOUn2!FA_City & "," & rsPPOUn2!FA_State & "," & _
         rsPPOUn2!FA_Zip & "," & rsPPOUn2!TIN & "," & rsPPOUn2!eff_date & "," & _
         rsPPOUn2!trm_date & "," & rsPPOUn2!Add_Date & "," & rsPPOUn2!REF_D9 & "," & _
         rsPPOUn2!telephone & "," & rsPPOUn2!Comments

        Call objFS.WriteLine(strExport_PPO)
        'Screen_Message rsFiles!Fee_Convert_Sched & " " & rsFiles!Fee_Schedule_CPT_Code
        rsPPOUn2.MoveNext
    Loop
    cntPPO = ii - 1
    rsPPOUn2.Close
    objFS.Close
    
    '******* to end, dont need
'    If rsBLIerr2.RecordCount > 0 Then
'    '20160526 20160503 - if client_billing_street = 3, then we are sending both addresses, and we will
'    'need to send that on the error report.
'    SQL = "SELECT isnull(client_billing_street,space(0)) FROM Client where Client_Code = " & "'" & Trim(lblClient.Caption) & "'"
'    x = ExecuteSQL(SQL, rscol, rsmodal)
'    strBillingType = rscol(0, 0)'
'
'    '20160503 - end
'
'    SQL = "SELECT Client_Directory FROM Client where Client_Code = " & "'" & Trim(lblClient.Caption) & "'"
'    x = ExecuteSQL(SQL, rscol, rsmodal)
'    willy = rscol(0, 0)
End Sub

Private Sub Command1_Click()
    Dim filly, willy As String
    Dim wdApp As Word.Application
    Set wdApp = New Word.Application
    Dim x, nRows
    Dim SQL, strDate, strCC As String
    Dim rsBLIerr2 As ADODB.Recordset
    Dim lrule As String

    strCC = lblClient.Caption
    strDate = Format(lblDate.Caption, "mm/dd/yyyy")


    '20160526 - making it live soon
    '20160504 - we are changing our select * statement to acutally get the field names
    'SQL = "SELECT * FROM BLIerror WHERE " & _

      
    Set rsBLIerr2 = New ADODB.Recordset
    '20181008 - new, from excel reporting select
    strQuery = "Select a.[in_file] as [in_file],a.[client_code] as [client_code],isnull(a.[err_type],space(0)) as [err_type],isnull(a.[claim_num],space(0)) as [claim_num],isnull(a.[bli_error],space(0)) as [bli_error],isnull(a.[ppo],space(0)) as [ppo], " & _
      "isnull(a.[facility],space(0)) as [facility],isnull(a.[fname],space(0)) as [fname],isnull(a.[lname],space(0)) as [lname],isnull(a.[addr1],space(0)) as [addr1],isnull(a.[addr2],space(0)) as [addr2],isnull(a.[city],space(0)) as [city],isnull(a.[state],space(0)) as [state],isnull(a.[zip],space(0)) as [zip],isnull(a.[zip4],space(0)) as [zip4], " & _
      "isnull(a.[FA_addr1],space(0)) as [FA_addr1],isnull(a.[FA_addr2],space(0)) as [FA_addr2],isnull(a.[FA_city],space(0)) as [FA_city],isnull(a.[FA_state],space(0)) as [FA_state],isnull(a.[FA_zip],space(0)) as [FA_zip],isnull(a.[tin],space(0)) as [tin],isnull(a.[eff_date],space(0)) as [eff_date], " & _
      "isnull(a.[trm_date],space(0)) as [trm_date],isnull(a.[add_date],space(0)) as [add_date],isnull(a.[REF_D9],space(0)) as [REF_D9],isnull(a.[telephone],space(0)) as [telephone],isnull(a.[comments],space(0)) as [comments] " & _
      "from BLIerror a Where " & _
      "a.client_code='" & strCC & "' AND convert(varchar(10),a.add_date,101) = '" & strDate & "' AND a.err_type<>'PPO_error' " & _
      "group by a.in_file, a.client_code, a.err_type, a.claim_num, a.bli_error,a.ppo, " & _
      "a.facility, a.fname, a.lname, a.addr1, a.addr2, a.city, a.[state], a.zip, a.zip4, " & _
      "a.fa_addr1, a.fa_addr2, a.fa_city, a.fa_state, a.fa_zip, a.tin, a.eff_date, a.trm_date, " & _
      "a.add_date , a.ref_d9, a.telephone, a.comments " & _
      "ORDER BY a.in_file, a.err_type, a.claim_num, a.client_code, a.bli_error,a.ppo, " & _
      "a.facility, a.fname, a.lname, a.addr1, a.addr2, a.city, a.[state], a.zip, a.zip4, " & _
      "a.fa_addr1, a.fa_addr2, a.fa_city, a.fa_state, a.fa_zip, a.tin, a.eff_date, a.trm_date, " & _
      "a.add_date, a.ref_d9, a.telephone, a.comments "
    
    '20170705 - we will get the distinct entries, no ppo, no eff_date, no trm_date
    'If UCase(Trim(lblClient.Caption)) = "PSE006" Then
    '  SQL = "Select distinct [in_file],[client_code],isnull([err_type],space(0)),isnull([claim_num],space(0)),isnull([bli_error],space(0)), " & _
      "isnull([facility],space(0)),isnull([fname],space(0)),isnull([lname],space(0)),isnull([addr1],space(0)),isnull([addr2],space(0)),isnull([city],space(0)),isnull([state],space(0)),isnull([zip],space(0)),isnull([zip4],space(0)), " & _
      "isnull([FA_addr1],space(0)),isnull([FA_addr2],space(0)),isnull([FA_city],space(0)),isnull([FA_state],space(0)),isnull([FA_zip],space(0)),isnull([tin],space(0)), " & _
      "isnull([add_date],space(0)),isnull([REF_D9],space(0)),isnull([telephone],space(0)), isnull([comments],space(0)) " & _
      "from BLIerror Where " & _
      "client_code='" & strCC & "' AND convert(varchar(10),add_date,101) = '" & strDate & "' AND err_type<>'PPO_error' group BY in_file, [client_code],err_type, [claim_num],[bli_error],[facility],[fname],[lname],[addr1],[addr2],[city],[state],[zip],[zip4],[FA_addr1],[FA_addr2],[FA_city],[FA_state],[FA_zip],[tin], [add_date],[REF_D9],[telephone], comments "
    'Else
    '  SQL = "Select [in_file],[client_code],isnull([err_type],space(0)),isnull([claim_num],space(0)),isnull([bli_error],space(0)),isnull([ppo],space(0)), " & _
      "isnull([facility],space(0)),isnull([fname],space(0)),isnull([lname],space(0)),isnull([addr1],space(0)),isnull([addr2],space(0)),isnull([city],space(0)),isnull([state],space(0)),isnull([zip],space(0)),isnull([zip4],space(0)), " & _
      "isnull([FA_addr1],space(0)),isnull([FA_addr2],space(0)),isnull([FA_city],space(0)),isnull([FA_state],space(0)),isnull([FA_zip],space(0)),isnull([tin],space(0)),isnull([eff_date],space(0)), " & _
      "isnull([trm_date],space(0)),isnull([add_date],space(0)),isnull([REF_D9],space(0)),isnull([telephone],space(0)),isnull([comments],space(0)), isnull([payto_addr1],space(0)), isnull([payto_addr2],space(0)), isnull([payto_city],space(0)), isnull([payto_state],space(0)), isnull([payto_zip],space(0)) " & _
      "from BLIerror Where " & _
      "client_code='" & strCC & "' AND convert(varchar(10),add_date,101) = '" & strDate & "' AND err_type<>'PPO_error' ORDER BY in_file, err_type"
    ''Set rsBLIerr2 = New ADODB.Recordset
    'End If
    'rsBLIerr2.Open SQL, shConn, adOpenStatic, adLockOptimistic
    rsBLIerr2.Open strQuery, shConn, adOpenStatic, adLockOptimistic
    
    If rsBLIerr2.RecordCount > 0 Then

    '20160526 20160503 - if client_billing_street = 3, then we are sending both addresses, and we will
    'need to send that on the error report.
    SQL = "SELECT isnull(client_billing_street,space(0)) FROM Client where Client_Code = " & "'" & Trim(lblClient.Caption) & "'"
    x = ExecuteSQL(SQL, rscol, rsmodal)
    strBillingType = rscol(0, 0)

    '20160503 - end
    
    SQL = "SELECT Client_Directory FROM Client where Client_Code = " & "'" & Trim(lblClient.Caption) & "'"
    x = ExecuteSQL(SQL, rscol, rsmodal)
    willy = rscol(0, 0)
    
    wdApp.Documents.Add
    wdApp.Documents(1).Select
    '20130111
    wdApp.Documents(1).Paragraphs.LineSpacingRule = wdLineSpaceSingle
    lrule = wdApp.Selection.Paragraphs.LineSpacingRule
    wdApp.Selection.ParagraphFormat.LineSpacing = 12
    'Para1.Format.SpaceAfter = 24
    wdApp.Selection.Paragraphs.SpaceAfter = 1
    'ActiveDocument.Paragraphs(1).LineSpacingRule = wdLineSpaceSingle
        
    'wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
    'end 20130111
    
    wdApp.Selection.Font.Bold = wdToggle
    'wdApp.Selection.TypeText Text:="Data Errors for  " & strCC & "  on  " & strDate
    wdApp.Selection.TypeText Text:="Data Errors for  " & strCC & "  on  " & strDate & vbCrLf
    'Chr(13) = vbCrLf (return)
    'wdApp.Selection.TypeParagraph
    wdApp.Selection.Font.Bold = wdToggle
    wdApp.Selection.TypeText Text:="Error Type: Ofc=office; Addr=address; City=city; State=state; Zip=zip; Tin=tin/ssn; Name=Name; BLI=BLI ID"
    wdApp.Selection.TypeParagraph
    wdApp.Selection.TypeParagraph
    
    '20160526 20160419 - made headings different, added Telephone.
    While Not rsBLIerr2.EOF
    
    '20160526 20160504
    'we don't want to just send blank info if we can help it.
    'If (rsBLIerr2(9) = "") And (rsBLIerr2(11) = "") Then
    '    Set rsBLIerr2(9) = "DATA NOT PROVIDED"
    'End If
    'If (rsBLIerr2(15) = "") And (rsBLIerr2(17) = "") Then
    '    rsBLIerr2(15) = "DATA NOT PROVIDED"
    'End If
    '20160504
    
        wdApp.Selection.TypeText Text:="File:" & vbTab & vbTab & vbTab & vbTab & rsBLIerr2(0)
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeText Text:="Claim#:" & vbTab & vbTab & vbTab & vbTab & rsBLIerr2(3)
        wdApp.Selection.TypeParagraph
        '20170706
        If UCase(Trim(lblClient.Caption)) = "PSE006" Then
            wdApp.Selection.TypeText Text:="REF*D9:" & vbTab & vbTab & vbTab & rsBLIerr2(21)
            wdApp.Selection.TypeParagraph
            wdApp.Selection.TypeText Text:="Telephone:" & vbTab & vbTab & vbTab & rsBLIerr2(22)
            wdApp.Selection.TypeParagraph
        Else
            wdApp.Selection.TypeText Text:="REF*D9:" & vbTab & vbTab & vbTab & rsBLIerr2(24)
            wdApp.Selection.TypeParagraph
            wdApp.Selection.TypeText Text:="Telephone:" & vbTab & vbTab & vbTab & rsBLIerr2(25)
            wdApp.Selection.TypeParagraph
        End If
        
        wdApp.Selection.TypeText Text:="Error Type:" & vbTab & vbTab & vbTab
        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeText Text:=rsBLIerr2(2)
        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeParagraph
        
        
        '20180313 - lets put the comments in if it's an error type of "Transposed Tin"
If UCase(rsBLIerr2(2)) = "TRANSPOSED_TIN" Then
        wdApp.Selection.TypeText Text:="Tin Alert:" & vbTab & vbTab & vbTab
        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeText Text:=Left(rsBLIerr2(26), 35) '"26" is where we have the comments field.
'        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & Left(Right(rsBLIerr2(26), Len(rsBLIerr2(26)) - 35), 36)  '"26" is where we have the comments field.
'        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & Right(rsBLIerr2(26), Len(rsBLIerr2(26)) - 71) '"26" is where we have the comments field.
        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeParagraph

End If
'20180313 - end

'20180412 - Lets add unconfirmed Address notification:
'Unconfirmed_Addr
If UCase(rsBLIerr2(2)) = "UNCONFIRMED_ADDR" Then
        wdApp.Selection.TypeText Text:="Addr Alert:" & vbTab & vbTab & vbTab
        wdApp.Selection.Font.Bold = wdToggle
        If UCase(Trim(lblClient.Caption)) = "PSE006" Then
        wdApp.Selection.TypeText Text:=rsBLIerr2(23) '"23" is where we have the comments field.
'        wdApp.Selection.Font.Bold = wdToggle
        'wdApp.Selection.TypeParagraph
        'wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(23)  '"23" is where we have the comments field.
'        wdApp.Selection.Font.Bold = wdToggle
        'wdApp.Selection.TypeParagraph
        'wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & Right(rsBLIerr2(23), Len(rsBLIerr2(23)) - 34) '"26" is where we have the comments field.
        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeParagraph
        Else
        wdApp.Selection.TypeText Text:=Left(rsBLIerr2(26), 35) '"26" is where we have the comments field.
'        wdApp.Selection.Font.Bold = wdToggle
        'wdApp.Selection.TypeParagraph
        'wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & Left(Right(rsBLIerr2(26), Len(rsBLIerr2(26)) - 35), 36)  '"26" is where we have the comments field.
'        wdApp.Selection.Font.Bold = wdToggle
        'wdApp.Selection.TypeParagraph
        'wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & Right(rsBLIerr2(26), Len(rsBLIerr2(26)) - 71) '"26" is where we have the comments field.
        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeParagraph
        End If
End If
'20180412 - end
        
    If Left(rsBLIerr2(2), 3) = "Bad" Then
        wdApp.Selection.TypeParagraph
        '20170706
        If UCase(Trim(lblClient.Caption)) = "PSE006" Then
            wdApp.Selection.TypeText Text:="Problem with tag ""NM1*85*1*" & rsBLIerr2(8) & "*" & rsBLIerr2(6) & "*...""."
        Else
            wdApp.Selection.TypeText Text:="Problem with tag ""NM1*85*1*" & rsBLIerr2(8) & "*" & rsBLIerr2(7) & "*...""."
        End If
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeText Text:="Possibly due to organization being entered in individual format."
        wdApp.Selection.TypeParagraph
        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeText Text:="No action needed to process claim.  Contact provider to correct going forward."
        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeParagraph
    Else
    '20160504
    'we don't want to just send blank info if we can help it.
    'If (rsBLIerr2(9) = "" Or rsBLIerr2(9) Is Null) And (rsBLIerr2(11) = "" Or rsBLIerr2(11) Is Null) Then
    '    rsBLIerr2(9) = "DATA NOT PROVIDED"
    'End If
    'If (rsBLIerr2(15) = "" Or rsBLIerr2(15) Is Null) And (rsBLIerr2(17) = "" Or rsBLIerr2(17) Is Null) Then
    '    rsBLIerr2(9) = "DATA NOT PROVIDED"
    'End If
    '20160504
    
        '20181011 - we do not want to show real keys on report...
    If UCase(Left(rsBLIerr2(4), 4)) <> "BLIE" And UCase(Left(rsBLIerr2(4), 5)) <> "IBLIE" Then
        wdApp.Selection.TypeText Text:="Error ID:" & vbTab & vbTab & vbTab & "- - - - -"
    Else
        wdApp.Selection.TypeText Text:="Error ID:" & vbTab & vbTab & vbTab & rsBLIerr2(4)
    End If
        wdApp.Selection.TypeParagraph
        '20170706
        If UCase(Trim(lblClient.Caption)) = "PSE006" Then
            wdApp.Selection.TypeText Text:="TIN/SSN:" & vbTab & vbTab & vbTab & rsBLIerr2(19)
        Else
            wdApp.Selection.TypeText Text:="TIN/SSN:" & vbTab & vbTab & vbTab & rsBLIerr2(20)
        End If
        wdApp.Selection.TypeParagraph
        '20170706
        If UCase(Trim(lblClient.Caption)) = "PSE006" Then
            wdApp.Selection.TypeText Text:="Billing Facility:" & vbTab & vbTab & vbTab & rsBLIerr2(5)
        Else
            wdApp.Selection.TypeText Text:="Billing Facility:" & vbTab & vbTab & vbTab & rsBLIerr2(6)
        End If
        wdApp.Selection.TypeParagraph
        '20170706
        If UCase(Trim(lblClient.Caption)) = "PSE006" Then
            wdApp.Selection.TypeText Text:="Rendering Provider:" & vbTab & vbTab & rsBLIerr2(6) & " " & rsBLIerr2(7)
        Else
            wdApp.Selection.TypeText Text:="Rendering Provider:" & vbTab & vbTab & rsBLIerr2(7) & " " & rsBLIerr2(8)
        End If
        wdApp.Selection.TypeParagraph
        '20160504
    'we don't want to just send blank info if we can help it.
    '20160509 - jason says it seems ok to leave blank in the cases we dont have it
    'for export type 3, we wipe it out either if its the same, or we didnt receive it.
    'If (rsBLIerr2(9) = "") And (rsBLIerr2(11) = "") Then
    '    wdApp.Selection.TypeText Text:="Billing Address:" & vbTab & vbTab & vbTab & "DATA NOT PROVIDED"
    '    wdApp.Selection.TypeParagraph
    '    'wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(11) & ", " & rsBLIerr2(12) & "  " & rsBLIerr2(13)
    '    wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab
    '    wdApp.Selection.TypeParagraph
    '    '20160503 - we dont want to put this on the sheet if we are not using it, so if
    '    'billing type is other than 3, we wont put it on the word doc.
    '    'If strBillingType = 3 Then
    '        '20130111 - djs - addition
    'Else
    
        '20170706
        If UCase(Trim(lblClient.Caption)) = "PSE006" Then
            wdApp.Selection.TypeText Text:="Billing Address:" & vbTab & vbTab & vbTab & rsBLIerr2(8)
        Else
            '20180417 - added this if
            If UCase(rsBLIerr2(2)) = "UNCONFIRMED_ADDR" And Len(LTrim(RTrim(rsBLIerr2(9)))) = 0 Then
            Else
            wdApp.Selection.TypeText Text:="Billing Address:" & vbTab & vbTab & vbTab & rsBLIerr2(9)
            End If
        End If
        wdApp.Selection.TypeParagraph




    
        '20170706
        If UCase(Trim(lblClient.Caption)) = "PSE006" Then
            If Len(Trim(rsBLIerr2(9))) > 0 Then
                wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(9)
                wdApp.Selection.TypeParagraph
            End If
        Else
            If Len(Trim(rsBLIerr2(10))) > 0 Then
                wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(10)
                wdApp.Selection.TypeParagraph
            End If
        End If
        
        '20170706
        If UCase(Trim(lblClient.Caption)) = "PSE006" Then
            wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(10) & ", " & rsBLIerr2(11) & "  " & rsBLIerr2(12)
            wdApp.Selection.TypeParagraph
        Else
            '20180417 - added this if
            If UCase(rsBLIerr2(2)) = "UNCONFIRMED_ADDR" And Len(LTrim(RTrim(rsBLIerr2(9)))) = 0 Then
            Else
            wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(11) & ", " & rsBLIerr2(12) & "  " & rsBLIerr2(13)
            wdApp.Selection.TypeParagraph
            End If
        End If
        '20160503 - we dont want to put this on the sheet if we are not using it, so if
        'billing type is other than 3, we wont put it on the word doc.
        'If strBillingType = 3 Then
            '20130111 - djs - addition
    'End If
    'If (rsBLIerr2(15) = "") And (rsBLIerr2(17) = "") Then
    '        wdApp.Selection.TypeText Text:="Service Location Address:" & vbTab & "DATA NOT PROVIDED"
    '        'wdApp.Selection.InsertBreak
    '        wdApp.Selection.TypeParagraph
    '        wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
    '        If Len(Trim(rsBLIerr2(16))) > 0 Then
    '            'wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(16)
    '            wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(16)
    '            wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
    '            wdApp.Selection.TypeParagraph
    '            'wdApp.Selection.InsertBreak
    '        End If
    '        wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab
    '        'wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(17) & ", " & rsBLIerr2(18) & "  " & rsBLIerr2(19)
    '        'wdApp.Selection.TypeParagraph
    'Else
    
        '20170706
        If UCase(Trim(lblClient.Caption)) = "PSE006" Then
            wdApp.Selection.TypeText Text:="Service Location Address:" & vbTab & rsBLIerr2(14)
            'wdApp.Selection.InsertBreak
            wdApp.Selection.TypeParagraph
            wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
            If Len(Trim(rsBLIerr2(15))) > 0 Then
                wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(15)
                wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
                wdApp.Selection.TypeParagraph
                'wdApp.Selection.InsertBreak
            End If
            wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(16) & ", " & rsBLIerr2(17) & "  " & rsBLIerr2(18)
            'wdApp.Selection.TypeParagraph
    'End If
            wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
            '20130111 - djs - addition
        'End If '20160503 end
        Else
            '20180417 - added this if
            If UCase(rsBLIerr2(2)) = "UNCONFIRMED_ADDR" And Len(LTrim(RTrim(rsBLIerr2(15)))) = 0 Then
            Else
            wdApp.Selection.TypeText Text:="Service Location Address:" & vbTab & rsBLIerr2(15)
            End If
            'wdApp.Selection.InsertBreak
            wdApp.Selection.TypeParagraph
            wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
            If Len(Trim(rsBLIerr2(16))) > 0 Then
                wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(16)
                wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
                wdApp.Selection.TypeParagraph
                'wdApp.Selection.InsertBreak
            End If
            '20180417 - added this if
            If UCase(rsBLIerr2(2)) = "UNCONFIRMED_ADDR" And Len(LTrim(RTrim(rsBLIerr2(15)))) = 0 Then
            Else
            wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(17) & ", " & rsBLIerr2(18) & "  " & rsBLIerr2(19)
            End If
            'wdApp.Selection.TypeParagraph
            '20180416 - if a vba client, but we wont know if we exit out, so we will have to go off client name
            'paragon, IBA, Allegeant, Perf Health, BAC, JP Farley
            If UCase(Trim(lblClient.Caption)) = "ALLEGEANT" Or UCase(Trim(lblClient.Caption)) = "BAC" Or UCase(Trim(lblClient.Caption)) = "PARAGON" Or UCase(Trim(lblClient.Caption)) = "JPFARLEY" Or UCase(Trim(lblClient.Caption)) = "PERFHEALTH" Then
            wdApp.Selection.TypeParagraph
            '20180417 - added this if
            If UCase(rsBLIerr2(2)) = "UNCONFIRMED_ADDR" And Len(LTrim(RTrim(rsBLIerr2(27)))) = 0 Then
                Else
                wdApp.Selection.TypeText Text:="PayTo Location Address:" & vbTab & rsBLIerr2(27)
                'wdApp.Selection.InsertBreak
                wdApp.Selection.TypeParagraph
                wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
                If Len(Trim(rsBLIerr2(28))) > 0 Then
                    wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(28)
                    wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
                    wdApp.Selection.TypeParagraph
                    'wdApp.Selection.InsertBreak
                End If
                wdApp.Selection.TypeText Text:=vbTab & vbTab & vbTab & vbTab & rsBLIerr2(29) & ", " & rsBLIerr2(30) & "  " & rsBLIerr2(31)
            End If
            End If
            '20180416 - end
    'End If
            wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
            '20130111 - djs - addition
        'End If '20160503 end
        End If
    End If
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeParagraph
        rsBLIerr2.MoveNext
    Wend
'20160526 - commenting out original that was above within while/wend
'    While Not rsBLIerr2.EOF
'        wdApp.Selection.TypeText Text:="File:" & vbTab & vbTab & rsBLIerr2(0)
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.TypeText Text:="Claim#:" & vbTab & vbTab & rsBLIerr2(3)
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.TypeText Text:="REF*D9:" & vbTab & rsBLIerr2(24)
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.TypeText Text:="Error Type:" & vbTab
'        wdApp.Selection.Font.Bold = wdToggle
'        wdApp.Selection.TypeText Text:=rsBLIerr2(2)
'        wdApp.Selection.Font.Bold = wdToggle
'        wdApp.Selection.TypeParagraph
'    If Left(rsBLIerr2(2), 3) = "Bad" Then
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.TypeText Text:="Problem with tag ""NM1*85*1*" & rsBLIerr2(8) & "*" & rsBLIerr2(7) & "*...""."
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.TypeText Text:="Possibly due to organization being entered in individual format."
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.Font.Bold = wdToggle
'        wdApp.Selection.TypeText Text:="No action needed to process claim.  Contact provider to correct going forward."
'        wdApp.Selection.Font.Bold = wdToggle
'        wdApp.Selection.TypeParagraph
'    Else
'        wdApp.Selection.TypeText Text:="Error ID:" & vbTab & rsBLIerr2(4)
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.TypeText Text:="TIN/SSN:" & vbTab & rsBLIerr2(20)
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.TypeText Text:="Facility:" & vbTab & vbTab & rsBLIerr2(6)
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.TypeText Text:="Provider:" & vbTab & rsBLIerr2(7) & " " & rsBLIerr2(8)
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.TypeText Text:="Address:" & vbTab & rsBLIerr2(9)
'        wdApp.Selection.TypeParagraph
'        If Len(Trim(rsBLIerr2(10))) > 0 Then
'            wdApp.Selection.TypeText Text:=vbTab & vbTab & rsBLIerr2(10)
'        wdApp.Selection.TypeParagraph
'        End If
'        wdApp.Selection.TypeText Text:=vbTab & vbTab & rsBLIerr2(11) & ", " & rsBLIerr2(12) & "  " & rsBLIerr2(13)
'        wdApp.Selection.TypeParagraph
'        '20130111 - djs - addition
'        wdApp.Selection.TypeText Text:="FA_Address:" & vbTab & rsBLIerr2(15)
'        'wdApp.Selection.InsertBreak
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
'        If Len(Trim(rsBLIerr2(16))) > 0 Then
'            wdApp.Selection.TypeText Text:=vbTab & vbTab & rsBLIerr2(16)
'            wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
'            wdApp.Selection.TypeParagraph
'            'wdApp.Selection.InsertBreak
'        End If
'        wdApp.Selection.TypeText Text:=vbTab & vbTab & rsBLIerr2(17) & ", " & rsBLIerr2(18) & "  " & rsBLIerr2(19)
'        'wdApp.Selection.TypeParagraph
'        wdApp.Selection.Paragraphs.LineSpacingRule = wdLineSpaceSingle
'        '20130111 - djs - addition
'    End If
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.TypeParagraph
'        wdApp.Selection.TypeParagraph
'        rsBLIerr2.MoveNext
'    Wend
''20160526 - end commenting out original

    strDate = Replace(strDate, "/", "_")
    filly = willy & "\RptErr_" & strCC & "_" & strDate & ".doc"
    wdApp.Documents(1).SaveAs (filly)
    wdApp.Documents(1).Close
    wdApp.Quit
    Else
        MsgBox ("No errors to save for " & strCC & " on " & strDate)
    End If
    rsBLIerr2.Close
End Sub

Private Sub Command2_Click()
    Dim filly, willy As String
    Dim wdApp As Word.Application
    Set wdApp = New Word.Application
    Dim x, nRows
    Dim SQL, strDate, strCC As String
    Dim rsBLIerr2 As ADODB.Recordset

    strCC = lblClient.Caption
    strDate = Format(lblDate.Caption, "mm/dd/yyyy")


    SQL = "SELECT * FROM BLIerror WHERE " & _
        "client_code='" & strCC & "' AND convert(varchar(10),add_date,101) = '" & strDate & "' AND err_type='PPO_error' ORDER BY in_file, err_type"
    Set rsBLIerr2 = New ADODB.Recordset
    rsBLIerr2.Open SQL, shConn, adOpenStatic, adLockOptimistic
    
    If rsBLIerr2.RecordCount > 0 Then

    SQL = "SELECT Client_Directory FROM Client where Client_Code = " & "'" & Trim(lblClient.Caption) & "'"
    x = ExecuteSQL(SQL, rscol, rsmodal)
    willy = rscol(0, 0)
    
    wdApp.Documents.Add
    wdApp.Documents(1).Select
    
    wdApp.Selection.Font.Bold = wdToggle
    wdApp.Selection.TypeText Text:="PPO Errors for  " & strCC & "  on  " & strDate
    wdApp.Selection.TypeParagraph
    wdApp.Selection.TypeParagraph
    wdApp.Selection.Font.Bold = wdToggle
    
    While Not rsBLIerr2.EOF
        wdApp.Selection.TypeText Text:="File:" & vbTab & vbTab & rsBLIerr2(0)
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeText Text:="Claim#:" & vbTab & rsBLIerr2(3)
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeText Text:="REF*D9:" & vbTab & rsBLIerr2(19)
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeText Text:="PPO Code:" & vbTab
        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeText Text:=rsBLIerr2(5)
        wdApp.Selection.Font.Bold = wdToggle
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeText Text:="BLI Key:" & vbTab & rsBLIerr2(4)
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeText Text:="TIN/SSN:" & vbTab & rsBLIerr2(15)
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeText Text:="Facility:" & vbTab & rsBLIerr2(6)
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeText Text:="Provider:" & vbTab & rsBLIerr2(7) & " " & rsBLIerr2(8)
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeText Text:="Address:" & vbTab & rsBLIerr2(9)
        wdApp.Selection.TypeParagraph
        If Len(rsBLIerr2(10)) > 0 Then
            wdApp.Selection.TypeText Text:=vbTab & vbTab & rsBLIerr2(10)
            wdApp.Selection.TypeParagraph
        End If
        wdApp.Selection.TypeText Text:=vbTab & vbTab & rsBLIerr2(11) & ", " & rsBLIerr2(12) & "  " & rsBLIerr2(13)
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeParagraph
        wdApp.Selection.TypeParagraph
        rsBLIerr2.MoveNext
    Wend
    strDate = Replace(strDate, "/", "-")
    filly = willy & "\RptPPOErr_" & strCC & "_" & strDate & ".doc"
    wdApp.Documents(1).SaveAs (filly)
    wdApp.Documents(1).Close
    wdApp.Quit
    Else
        MsgBox ("No errors to save for " & strCC & " on " & strDate)
    End If
    rsBLIerr2.Close
End Sub

Private Sub Form_Load()
Dim x, nRows
Dim SQL, strDate, strCC As String
Dim rsBLIerr As ADODB.Recordset

strCC = frmReport.lblRptData(1).Caption
strDate = Format(frmReport.lblRptData(2).Caption, "mm/dd/yyyy")


    SQL = "SELECT * FROM BLIerror WHERE " & _
        "client_code='" & strCC & "' AND convert(varchar(10),add_date,101) = '" & strDate & "' ORDER BY in_file"
    Set rsBLIerr = New ADODB.Recordset
    rsBLIerr.Open SQL, shConn, adOpenStatic, adLockOptimistic
    txtRecords.Text = rsBLIerr.RecordCount
    lblClient.Caption = strCC
    lblDate.Caption = strDate
    Set DataGrid1.DataSource = rsBLIerr
    DataGrid1.AllowUpdate = False
    DataGrid1.AllowAddNew = False
    DataGrid1.AllowDelete = False
End Sub
