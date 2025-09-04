VERSION 5.00
Begin VB.Form frmListing 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Input File Listing"
   ClientHeight    =   10845
   ClientLeft      =   -15
   ClientTop       =   375
   ClientWidth     =   9210
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10845
   ScaleWidth      =   9210
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExcelReport 
      Caption         =   "Save Report as Excel"
      Height          =   615
      Left            =   7920
      TabIndex        =   14
      Top             =   3480
      Width           =   1095
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   8160
      TabIndex        =   11
      Text            =   "Text1"
      Top             =   1680
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Save to File"
      Height          =   495
      Left            =   7920
      TabIndex        =   10
      Top             =   2880
      Width           =   1095
   End
   Begin VB.CommandButton cmdCloseMe 
      Caption         =   "Close"
      Height          =   495
      Left            =   7920
      TabIndex        =   3
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton cmdPrintMe 
      Caption         =   "Print"
      Height          =   495
      Left            =   7920
      TabIndex        =   2
      Top             =   840
      Width           =   1095
   End
   Begin VB.Label lblLabel2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   615
      Left            =   240
      TabIndex        =   13
      Top             =   9000
      Visible         =   0   'False
      Width           =   7575
   End
   Begin VB.Label lblLabel1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Label2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   495
      Left            =   240
      TabIndex        =   12
      Top             =   8280
      Visible         =   0   'False
      Width           =   7575
   End
   Begin VB.Label lblTotal 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   495
      Left            =   240
      TabIndex        =   9
      Top             =   7560
      Visible         =   0   'False
      Width           =   7575
   End
   Begin VB.Label lblOutPct 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Out %"
      Height          =   255
      Index           =   0
      Left            =   6600
      TabIndex        =   8
      Top             =   720
      Width           =   960
   End
   Begin VB.Label lblInbound 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Inbound"
      Height          =   255
      Index           =   0
      Left            =   3720
      TabIndex        =   7
      Top             =   720
      Width           =   960
   End
   Begin VB.Label lblSecondary 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Secondary"
      Height          =   255
      Index           =   0
      Left            =   4680
      TabIndex        =   6
      Top             =   720
      Width           =   960
   End
   Begin VB.Label lblOutbound 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Outbound"
      Height          =   255
      Index           =   0
      Left            =   5640
      TabIndex        =   5
      Top             =   720
      Width           =   960
   End
   Begin VB.Label lblFile 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "File Name"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   4
      Top             =   720
      Width           =   3495
   End
   Begin VB.Label lblDate 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Date"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3960
      TabIndex        =   1
      Top             =   120
      Width           =   3015
   End
   Begin VB.Label lblClient 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Client"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   840
      TabIndex        =   0
      Top             =   120
      Width           =   2775
   End
End
Attribute VB_Name = "frmListing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCloseMe_Click()
    Unload frmListing
End Sub

Private Sub cmdExcelReport_Click()
Dim ii, theRows As Integer
Dim rsPPOUn2 As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

ii = 1

    strCC = lblClient.Caption
    strDate = Format(lblDate.Caption, "mm/dd/yyyy")
    strDate2 = strDate
    strDate = Replace(strDate, "/", "_")

    strQuery = "Select a.[in_file] as [in_file],a.[client_code] as [client_code],a.add_date as [add_date], " & _
      "a.import as [inbound], a.outbound as [outbound]" & _
      "from Process_Report a Where " & _
      "a.client_code='" & strCC & "' AND convert(varchar(10),a.add_date,101) = '" & strDate2 & "' " & _
      "group by a.in_file, a.client_code, a.add_date , a.import, a.outbound "
     
rsPPOUn2.Open strQuery, shConn, adOpenStatic, adLockOptimistic
theRows = rsPPOUn2.RecordCount

strErrorHeader = "Provider counts for  " & strCC & "  on  " & strDate & "."
'strErrorDescriptions = "Error Type: Ofc=office; Addr=address; City=city; State=state; Zip=zip; Tin=tin/ssn; Name=Name; BLI=BLI ID"

strErrorDescriptions = ""

strExport_PPO = "File Name" & "," & _
         "Inbound" & "," & "Outbound" & "," & "Out Percent"
 
SQL = "SELECT Client_Directory FROM Client where Client_Code = " & "'" & Trim(lblClient.Caption) & "'"
    x = ExecuteSQL(SQL, rscol, rsmodal)
flgClientDir = rscol(0, 0)

Dim strExport_Unmatched_PPO As String
Set fs = CreateObject("Scripting.FileSystemObject")

    converted_strDate = Format(strDate2, "YYYYMMDD")
    strPPOFile = flgClientDir & "\Internal_Report_" & converted_strDate & ".csv"
    
    Set objFS = fs.OpenTextFile(strPPOFile, ForWriting, True, 0)
    Call objFS.WriteLine(strErrorHeader)
    Call objFS.WriteLine(strErrorDescriptions)
    Call objFS.WriteLine("")
    Call objFS.WriteLine(strExport_PPO)
    Do Until rsPPOUn2.EOF

ii = ii + 1
    
    cntPPO = ii - 1
    totalcount = Val(totalcount) + Val(rsPPOUn2!inbound)
    totalout = Val(totalout) + Val(rsPPOUn2!outbound)
    Percent = (rsPPOUn2!outbound / rsPPOUn2!inbound)
    Percent = Round((rsPPOUn2!outbound / rsPPOUn2!inbound) * 100, 2)
    'Round(Y+0.05, 2)
    'Fix((Number * 1.05) * 100) /100
    strExport_PPO = rsPPOUn2!in_file & "," & _
         rsPPOUn2!inbound & "," & rsPPOUn2!outbound & "," & Percent
         
        Call objFS.WriteLine(strExport_PPO)
        'Screen_Message rsFiles!Fee_Convert_Sched & " " & rsFiles!Fee_Schedule_CPT_Code
        rsPPOUn2.MoveNext
    Loop
    cntPPO = ii - 1
    
Call objFS.WriteLine("")

strErrorFooter = totalcount & " claims in ** " & totalcount & " claims out."
Call objFS.WriteLine(strErrorFooter)
strErrorFooter = totalout & " providers to be loaded."
Call objFS.WriteLine(strErrorFooter)
TOTALPercent = Round((Val(totalout) / Val(totalcount)) * 100, 2)
strErrorFooter = TOTALPercent & " % records output     (" & totalcount & " records in  ** " & totalout & " records out). "
Call objFS.WriteLine(strErrorFooter)
'    75 claims in  **  75 claims out
'54 providers to be loaded
'72%  records output    (75 records in  **  54 records out)

    rsPPOUn2.Close
    objFS.Close
    
'20190913 - making a seperate report to go to the client
ii = 1
'20190916 - need to blank these out so the counts dont get doubled.
totalcount = 0
totalout = 0

    strCC = lblClient.Caption
    strDate = Format(lblDate.Caption, "mm/dd/yyyy")
    strDate2 = strDate
    strDate = Replace(strDate, "/", "_")

    strQuery = "Select a.[in_file] as [in_file],a.[client_code] as [client_code],a.add_date as [add_date], " & _
      "a.import as [inbound], a.outbound as [outbound]" & _
      "from Process_Report a Where " & _
      "a.client_code='" & strCC & "' AND convert(varchar(10),a.add_date,101) = '" & strDate2 & "' " & _
      "group by a.in_file, a.client_code, a.add_date , a.import, a.outbound "
     
rsPPOUn2.Open strQuery, shConn, adOpenStatic, adLockOptimistic
theRows = rsPPOUn2.RecordCount

strErrorHeader = "Provider counts for  " & strCC & "  on  " & strDate & "."
'strErrorDescriptions = "Error Type: Ofc=office; Addr=address; City=city; State=state; Zip=zip; Tin=tin/ssn; Name=Name; BLI=BLI ID"

strErrorDescriptions = ""

'20190913 - changing our header
'strExport_PPO = "File Name" & "," & _
         "Inbound" & "," & "Outbound" & "," & "Out Percent"
strExport_PPO = "File Name" & "," & "Number of Claims"
 
 
SQL = "SELECT Client_Directory FROM Client where Client_Code = " & "'" & Trim(lblClient.Caption) & "'"
    x = ExecuteSQL(SQL, rscol, rsmodal)
flgClientDir = rscol(0, 0)

'Dim strExport_Unmatched_PPO As String
Set fs = CreateObject("Scripting.FileSystemObject")

    converted_strDate = Format(strDate2, "YYYYMMDD")
    strPPOFile = flgClientDir & "\Report_Client_" & converted_strDate & ".csv"
    
    Set objFS = fs.OpenTextFile(strPPOFile, ForWriting, True, 0)
    Call objFS.WriteLine(strErrorHeader)
    Call objFS.WriteLine(strErrorDescriptions)
    Call objFS.WriteLine("")
    Call objFS.WriteLine(strExport_PPO)
    Do Until rsPPOUn2.EOF

ii = ii + 1
    
    cntPPO = ii - 1
    totalcount = Val(totalcount) + Val(rsPPOUn2!inbound)
    totalout = Val(totalout) + Val(rsPPOUn2!outbound)
    'Percent = (rsPPOUn2!outbound / rsPPOUn2!inbound)
    'Percent = Round((rsPPOUn2!outbound / rsPPOUn2!inbound) * 100, 2)
    'Round(Y+0.05, 2)
    'Fix((Number * 1.05) * 100) /100
    
    '20190913 - changing our columns
    'strExport_PPO = rsPPOUn2!in_file & "," & _
         rsPPOUn2!inbound & "," & rsPPOUn2!outbound & "," & Percent
    strExport_PPO = rsPPOUn2!in_file & "," & rsPPOUn2!inbound
         
         
        Call objFS.WriteLine(strExport_PPO)
        'Screen_Message rsFiles!Fee_Convert_Sched & " " & rsFiles!Fee_Schedule_CPT_Code
        rsPPOUn2.MoveNext
    Loop
    cntPPO = ii - 1
    
Call objFS.WriteLine("")

strErrorFooter = totalcount & " claims in ** " & totalcount & " claims out."
Call objFS.WriteLine(strErrorFooter)
'strErrorFooter = totalout & " providers to be loaded."
'Call objFS.WriteLine(strErrorFooter)
'TOTALPercent = Round((Val(totalout) / Val(totalcount)) * 100, 2)
'strErrorFooter = TOTALPercent & " % records output     (" & totalcount & " records in  ** " & totalout & " records out). "
'Call objFS.WriteLine(strErrorFooter)
'    75 claims in  **  75 claims out
'54 providers to be loaded
'72%  records output    (75 records in  **  54 records out)

    rsPPOUn2.Close
    objFS.Close
'20190913 - end of new report
    
End Sub

Private Sub cmdPrintMe_Click()
    frmListing.PrintForm
End Sub
Private Sub cmdACS_Split_File_Click()
Dim ii, theRows As Integer
Dim rsPPOUn2 As New ADODB.Recordset
Dim strSQL1, strSQL2, strSQL3, strSQL4, strSQL5, strQuery  As String

ii = 1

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
    
    'Process_Report_Split_File
    'in_file
    'Client_Code
    'add_date
    'unwrap
    'Import
    'outbound
    'orig_file

    strQuery = "Select a.[in_file] as [in_file],a.[client_code] as [client_code], isnull(a.[add_date],space(0)) as [add_date], " & _
               "isnull(a.[unwrap],space(0)) as [unwrap], isnull(a.[Import],space(0)) as [Import], isnull(a.[outbound],space(0)) as [outbound], " & _
               "isnull(a.[orig_file],space(0)) as [orig_file]" & _
      "from Process_Report_Split_File a Where " & _
      "a.client_code='" & strCC & "' AND convert(varchar(10),a.add_date,101) = '" & strDate2 & "' " & _
      "ORDER BY a.in_file "
     
rsPPOUn2.Open strQuery, shConn, adOpenStatic, adLockOptimistic
theRows = rsPPOUn2.RecordCount

'20171017
If theRows > 0 Then

'    wdApp.Selection.TypeText Text:="Data Errors for  " & strCC & "  on  " & strDate & vbCrLf
'    wdApp.Selection.TypeText Text:="Error Type: Ofc=office; Addr=address; City=city; State=state; Zip=zip; Tin=tin/ssn; Name=Name; BLI=BLI ID"

strErrorHeader = "Split file report for  " & strCC & "  on  " & strDate & "."
'strErrorDescriptions = "Error Type: Ofc=office; Addr=address; City=city; State=state; Zip=zip; Tin=tin/ssn; Name=Name; BLI=BLI ID"

strExport_PPO = "in_file" & "," & _
         "client_code" & "," & "add_date" & "," & "import" & "," & "outbound" & "," & "orig_file"
         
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

    converted_strDate = Format(strDate2, "YYYYMMDD")
    strPPOFile = flgClientDir & "\Report_Split_" & converted_strDate & ".csv"
    
    Set objFS = fs.OpenTextFile(strPPOFile, ForWriting, True, 0)
    Call objFS.WriteLine(strErrorHeader)
    'Call objFS.WriteLine(strErrorDescriptions)
    Call objFS.WriteLine("")
    Call objFS.WriteLine(strExport_PPO)
    Do Until rsPPOUn2.EOF
    'While Not rsPPOUn2.EOF
    
    ii = ii + 1
    
    cntPPO = ii - 1
    
'strExport_PPO = "in_file" & "," & _
         "client_code" & "," & "add_date" & "," & "unwrap" & "," & "import" & "," & "outbound" & "," & "orig_file"
    
    strExport_PPO = rsPPOUn2!in_file & "," & _
         rsPPOUn2!Client_Code & "," & rsPPOUn2!Add_Date & "," & _
         rsPPOUn2!Import & "," & rsPPOUn2!outbound & "," & rsPPOUn2!orig_file & ""

        Call objFS.WriteLine(strExport_PPO)
        'Screen_Message rsFiles!Fee_Convert_Sched & " " & rsFiles!Fee_Schedule_CPT_Code
        rsPPOUn2.MoveNext
    Loop
    cntPPO = ii - 1
    rsPPOUn2.Close
    objFS.Close
    
End If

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

'20171016 - if ACS, lets create the report for the split file
'If UCase(Trim(lblClient.Caption)) = "ACS158" Then
'Call cmdACS_Split_File_Click
'End If

End Sub


'this was the original "save" button
Private Sub Command1_Click()
    Dim fcnt As Integer
    Dim filly, willy As String
    Dim wdApp As Word.Application
    Set wdApp = New Word.Application

    SQL = "SELECT Client_Directory FROM Client where Client_Code = " & "'" & Trim(lblClient.Caption) & "'"
    x = ExecuteSQL(SQL, rscol, rsmodal)
    willy = rscol(0, 0)

    wdApp.Documents.Add
    wdApp.Documents(1).Select
    '20140414
    wdApp.Documents(1).Paragraphs.LineSpacingRule = wdLineSpaceSingle
    lrule = wdApp.Selection.Paragraphs.LineSpacingRule
    wdApp.Selection.ParagraphFormat.LineSpacing = 12
    wdApp.Selection.Paragraphs.SpaceAfter = 1
    '20140414 - end
    
    wdApp.Selection.Font.Bold = wdToggle
    wdApp.Selection.TypeText Text:=lblClient.Caption
    wdApp.Selection.TypeParagraph
    wdApp.Selection.TypeText Text:=lblDate.Caption
    wdApp.Selection.TypeParagraph
    wdApp.Selection.Font.Bold = wdToggle
    
    fcnt = 0
    While fcnt <= frmListing.Text1
        wdApp.Selection.TypeText Text:=frmListing.lblFile(fcnt).Caption & vbTab & _
            frmListing.lblInbound(fcnt).Caption & vbTab & _
            frmListing.lblSecondary(fcnt).Caption & vbTab & _
            frmListing.lblOutbound(fcnt).Caption & vbTab & _
            frmListing.lblOutPct(fcnt).Caption
        wdApp.Selection.TypeParagraph
        fcnt = fcnt + 1
    Wend
    wdApp.Selection.WholeStory
    wdApp.Selection.ConvertToTable Separator:=wdSeparateByTabs, AutoFit:=True
    wdApp.Selection.EndKey Unit:=wdStory
    wdApp.Selection.TypeParagraph
    wdApp.Selection.Font.Bold = wdToggle
    wdApp.Selection.Font.Color = wdColorRed
    wdApp.Selection.TypeParagraph
    wdApp.Selection.TypeText Text:=frmListing.lblTotal.Caption
    wdApp.Selection.TypeParagraph
    wdApp.Selection.TypeText Text:=frmListing.lblLabel1.Caption
    wdApp.Selection.TypeParagraph
    wdApp.Selection.TypeText Text:=frmListing.lblLabel2.Caption
    '20140106 - we now have 3 lines in red at the bottom explaining counts
    
    wdApp.Selection.Document.Tables(1).Columns(1).SetWidth ColumnWidth:=190, rulerstyle:=wdAdjustProportional
    wdApp.Selection.Document.Tables(1).Split (3)
    wdApp.Selection.Document.Tables(1).ConvertToText (" ")
    filly = willy & "\Rpt_" & frmListing.lblClient.Caption & "_" & Replace(frmListing.lblDate.Caption, "/", "-") & ".doc"
    wdApp.Documents(1).SaveAs (filly)
    wdApp.Documents(1).Close
    wdApp.Quit
    
    '20150410 - making new report
    Set wdApp = New Word.Application
    SQL = "SELECT Client_Directory FROM Client where Client_Code = " & "'" & Trim(lblClient.Caption) & "'"
    x = ExecuteSQL(SQL, rscol, rsmodal)
    willy = rscol(0, 0)

    wdApp.Documents.Add
    wdApp.Documents(1).Select
    '20140414
    wdApp.Documents(1).Paragraphs.LineSpacingRule = wdLineSpaceSingle
    lrule = wdApp.Selection.Paragraphs.LineSpacingRule
    wdApp.Selection.ParagraphFormat.LineSpacing = 12
    wdApp.Selection.Paragraphs.SpaceAfter = 1
    '20140414 - end
    
    wdApp.Selection.Font.Bold = wdToggle
    wdApp.Selection.TypeText Text:=lblClient.Caption
    wdApp.Selection.TypeParagraph
    wdApp.Selection.TypeText Text:=lblDate.Caption
    wdApp.Selection.TypeParagraph
    wdApp.Selection.Font.Bold = wdToggle
    
    fcnt = 0
    While fcnt <= frmListing.Text1
        wdApp.Selection.TypeText Text:=frmListing.lblFile(fcnt).Caption & vbTab & _
            frmListing.lblInbound(fcnt).Caption & vbTab & _
            frmListing.lblOutbound(fcnt).Caption & vbTab & _
            frmListing.lblOutPct(fcnt).Caption
        wdApp.Selection.TypeParagraph
        fcnt = fcnt + 1
    Wend
    wdApp.Selection.WholeStory
    wdApp.Selection.ConvertToTable Separator:=wdSeparateByTabs, AutoFit:=True
    wdApp.Selection.EndKey Unit:=wdStory
    wdApp.Selection.TypeParagraph
    wdApp.Selection.Font.Bold = wdToggle
    wdApp.Selection.Font.Color = wdColorRed
    wdApp.Selection.TypeParagraph
    wdApp.Selection.TypeText Text:=frmListing.lblTotal.Caption
    wdApp.Selection.TypeParagraph
    wdApp.Selection.TypeText Text:=frmListing.lblLabel1.Caption
    wdApp.Selection.TypeParagraph
    wdApp.Selection.TypeText Text:=frmListing.lblLabel2.Caption
    '20140106 - we now have 3 lines in red at the bottom explaining counts
    
    wdApp.Selection.Document.Tables(1).Columns(1).SetWidth ColumnWidth:=190, rulerstyle:=wdAdjustProportional
    wdApp.Selection.Document.Tables(1).Split (3)
    wdApp.Selection.Document.Tables(1).ConvertToText (" ")
    filly = willy & "\Report_" & frmListing.lblClient.Caption & "_" & Replace(frmListing.lblDate.Caption, "/", "-") & ".doc"
    wdApp.Documents(1).SaveAs (filly)
    wdApp.Documents(1).Close
    '20150410 - end new report
    wdApp.Quit
    
'20171016 - if ACS, lets create the report for the split file
If UCase(Trim(lblClient.Caption)) = "ACS158" Then
Call cmdACS_Split_File_Click
End If

End Sub

'20130724 this was the new "save" button
Private Sub Command1_Click_new()
    Dim fcnt As Integer
    Dim filly, willy As String
    Dim wdApp As Word.Application
    Set wdApp = New Word.Application

    SQL = "SELECT Client_Directory FROM Client where Client_Code = " & "'" & Trim(lblClient.Caption) & "'"
    x = ExecuteSQL(SQL, rscol, rsmodal)
    willy = rscol(0, 0)

    wdApp.Documents.Add
    wdApp.Documents(1).Select
    
    wdApp.Selection.Font.Bold = wdToggle
    wdApp.Selection.TypeText Text:=lblClient.Caption
    wdApp.Selection.TypeParagraph
    wdApp.Selection.TypeText Text:=lblDate.Caption
    wdApp.Selection.TypeParagraph
    wdApp.Selection.Font.Bold = wdToggle
    
    fcnt = 0
    While fcnt <= frmListing.Text1
        wdApp.Selection.TypeText Text:=totIn
        wdApp.Selection.TypeParagraph
        fcnt = fcnt + 1
    Wend
    wdApp.Selection.WholeStory
    wdApp.Selection.ConvertToTable Separator:=wdSeparateByTabs, AutoFit:=True
    wdApp.Selection.EndKey Unit:=wdStory
    wdApp.Selection.TypeParagraph
    wdApp.Selection.Font.Bold = wdToggle
    wdApp.Selection.Font.Color = wdColorRed
    wdApp.Selection.TypeParagraph
    wdApp.Selection.TypeText Text:=frmListing.lblTotal.Caption
    
    wdApp.Selection.Document.Tables(1).Columns(1).SetWidth ColumnWidth:=190, rulerstyle:=wdAdjustProportional
    wdApp.Selection.Document.Tables(1).Split (3)
    wdApp.Selection.Document.Tables(1).ConvertToText (" ")
    filly = willy & "\Rpt_" & frmListing.lblClient.Caption & "_" & Replace(frmListing.lblDate.Caption, "/", "-") & ".doc"
    wdApp.Documents(1).SaveAs (filly)
    wdApp.Documents(1).Close
    wdApp.Quit
End Sub

Private Sub Form_Load()
Dim ii, theRows As Integer
Dim rsData As New ADODB.Recordset
Dim strQuery, strDate, strCC  As String
Dim totIn, totOut As Integer

totIn = 0
totput = 0
strCC = frmReport.lblRptData(1).Caption
strDate = Format(frmReport.lblRptData(2).Caption, "mm/dd/yyyy")

ii = 1

strQuery = "SELECT in_file, import, secondary, outbound, convert(varchar(10),add_date,101) FROM Process_Report WHERE " & _
    "client_code='" & strCC & "' AND convert(varchar(10),add_date,101) = '" & strDate & "' ORDER BY in_file"
rsData.Open strQuery, shConn, adOpenStatic, adLockOptimistic

theRows = rsData.RecordCount
Text1.Text = theRows

lblClient.Caption = strCC
lblDate.Caption = rsData(4)

While Not rsData.EOF

    Load lblFile(ii)
    With lblFile(ii)
        .Top = lblFile(ii - 1).Top + 1.3 * lblFile(0).Height
        .Left = lblFile(0).Left
        .Caption = "" & rsData(0)
        .Visible = True
    End With

    
    Load lblInbound(ii)
    With lblInbound(ii)
        .Top = lblInbound(ii - 1).Top + 1.3 * lblInbound(0).Height
        .Left = lblInbound(0).Left
        .Caption = "" & rsData(1)
        .Visible = True
    End With
    
    Load lblSecondary(ii)
    With lblSecondary(ii)
        .Top = lblSecondary(ii - 1).Top + 1.3 * lblSecondary(0).Height
        .Left = lblSecondary(0).Left
        .Caption = "" & rsData(2)
        .Visible = True
    End With
    
    Load lblOutbound(ii)
    With lblOutbound(ii)
        .Top = lblOutbound(ii - 1).Top + 1.3 * lblOutbound(0).Height
        .Left = lblOutbound(0).Left
        .Caption = "" & rsData(3)
        .Visible = True
    End With
    
    Load lblOutPct(ii)
    If lblOutbound(ii).Caption <> "" And lblOutbound(ii).Caption <> "" Then
        lblOutPct(ii).Caption = "" & Round(((CInt(lblOutbound(ii).Caption) / CInt(lblInbound(ii).Caption)) * 100), 0) & "%"
    Else
        lblOutPct(ii).Caption = ""
    End If
    With lblOutPct(ii)
        .Top = lblOutPct(ii - 1).Top + 1.3 * lblOutPct(0).Height
        .Left = lblOutPct(0).Left
        .Visible = True
    End With
    
    If lblInbound(ii).Caption <> "" Then
        totIn = totIn + CInt(lblInbound(ii).Caption)
    End If
    If lblOutbound(ii).Caption <> "" Then
        totOut = totOut + CInt(lblOutbound(ii).Caption)
    End If

    ii = ii + 1
    rsData.MoveNext
Wend

lblFile(0).BorderStyle = 0
lblFile(0).FontUnderline = True
lblInbound(0).BorderStyle = 0
lblInbound(0).FontUnderline = True
lblSecondary(0).BorderStyle = 0
lblSecondary(0).FontUnderline = True
lblOutbound(0).BorderStyle = 0
lblOutbound(0).FontUnderline = True
lblOutPct(0).BorderStyle = 0
lblOutPct(0).FontUnderline = True

lblTotal.Visible = True
lblTotal.Top = lblOutPct(ii - 1).Top + 2 * lblOutPct(0).Height
'lblTotal.Caption = Round((totOut / totIn) * 100, 1) & _
    "%  records output    (" & totIn & " records in  **  " & totOut & " records out)"
lblTotal.Caption = "" & totIn & " claims in  **  " & totIn & " claims out"


lblLabel1.Visible = True
lblLabel1.Top = lblTotal.Top + 375
lblLabel1.Caption = "" & totOut & " providers to be loaded "
    
lblLabel2.Visible = True
lblLabel2.Top = lblLabel1.Top + 375
lblLabel2.Caption = Round((totOut / totIn) * 100, 1) & _
    "%  records output    (" & totIn & " records in  **  " & totOut & " records out)"

End Sub


