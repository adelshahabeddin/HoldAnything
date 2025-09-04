Attribute VB_Name = "ZP4Mod"
Option Base 1

      Private Declare Function FindWindow Lib "user32" _
         Alias "FindWindowA" _
         (ByVal lpClassName As String, _
         ByVal lpWindowName As String) As Long


Private Sub Init_ZP4()
Dim hWindow As Long

On Error Resume Next ' so we can use "If Err Then"

hWindow = FindWindow(vbNullString, "ZP4")
If hWindow = 0 Then
    lable1.LinkTopic = "ZP4|Addresses"
    lable1.LinkMode = 2

    If Err Then ' ZP4 is probably not running
        Err = 0
    'Shell "M:\ZP4\ZP4.exe", 1   '* LM Need to minimize ZP4 App
    'Shell "C:\ZP4\ZP4.exe", 1   '* LM Need to minimize ZP4 App
    'Shell "\\192.168.1.7\C$\ZP4\ZP4.exe", 1
        Shell prgZP4, 6
    'Shell "ZP4.exe", 1
        If Err Then
            MsgBox "Can't link to ZP4!" & Chr(13) & "(" & Error & ")" & Chr(13) & "ZP4 is probably not running." & Chr(13) & "Start ZP4 before using this database."
            End ' give up
        End If
'    lable1.LinkTopic = "ZP4|Addresses"
'    lable1.LinkMode = 2

    End If
End If
End Sub '* Init_ZP4()

Public Sub CleanCurrent(PRV_Addr1, PRV_Addr2, PRV_City, PRV_State, PRV_Zip, UpdateType)

On Error GoTo Err_Handler

'MsgBox "Exchanging data with ZP4..." ' provide some on-screen feedback

atab$ = Chr$(9) ' define a tab character for upcoming concatenation

' concatenate the current fields together in the other promised by the
' "InputOrder" message sent to ZP4 by Call_ZP4

'* LM datalist$ = "Data" & atab$ & Company & atab$ & Address & " " & PRV_Addr2 & atab$ & City & atab$ & State & atab$ & Zip
Select Case UpdateType
Case "Append"
    datalist$ = "Data" & atab$ & PRV_Addr1 & " " & PRV_Addr2 & atab$ & PRV_City & atab$ & PRV_State & atab$ & PRV_Zip
Case "Check_A1_Only"
   datalist$ = "Data" & atab$ & PRV_Addr1 & atab$ & PRV_City & atab$ & PRV_State & atab$ & PRV_Zip
Case "Alternate"
   datalist$ = "Data" & atab$ & PRV_Addr1 & atab$ & PRV_Addr2 & atab$ & PRV_City & atab$ & PRV_State & atab$ & PRV_Zip
Case "AppendBackwards"
   datalist$ = "Data" & atab$ & PRV_Addr2 & " " & PRV_Addr1 & atab$ & PRV_City & atab$ & PRV_State & atab$ & PRV_Zip
End Select

 frmMain.txtInput.LinkItem = datalist$
 frmMain.txtInput.LinkRequest
 
 answer$ = frmMain.txtInput.Text
 
Call findtabs(answer$)  ' find all the tab positions in answer$

ZP4_Addr1 = copytabbedfield(answer$, 1) '* 03-19-03 LM Only one field here
ZP4_City = copytabbedfield(answer$, 2)
ZP4_State = copytabbedfield(answer$, 3)
ZP4_Zip = copytabbedfield(answer$, 4)
ZP4_Zip4 = copytabbedfield(answer$, 5)
ZP4_County = copytabbedfield(answer$, 6)
ZP4_Leftovers = copytabbedfield(answer$, 7)
ZP4_DPVConfirm = copytabbedfield(answer$, 9)

' also get the "Errors (binary)" result we requested from ZP4
binaryerrors$ = copytabbedfield(answer$, 8) ' a long string of 0's and 1's

errorlist$ = "" ' will grow to be a list of error messages
For i% = 1 To Len(binaryerrors$) ' check each character in binaryerrors$
    If Mid$(binaryerrors$, i%, 1) = "1" Then ' found a "1"
        ' if we have a least one message, append a carriage return and line
        ' feed before appending the next message
        If errorlist$ <> "" Then errorlist$ = errorlist$ & Chr$(13) & Chr$(10)
        errorlist$ = errorlist$ & errormessage(i%) ' append the message
    End If
Next i%

ZP4_Errors = errorlist$
Exit Sub
Err_Handler:
  MsgBox "You have received " & vbCrLf & Err.Source & vbCrLf & Err.Description & vbCrLf & "~" & "CleanCurrent"
  Resume Next

End Sub

Public Sub Correct_File(UpdateType)
  Dim strCnn As String
  Dim cnn As ADODB.Connection
  Dim cmdclient As ADODB.Command
  Dim rstClient As ADODB.Recordset
  Dim strsql As String
  Dim ncount As Integer
  Dim i As Integer
  Dim cmdppo As ADODB.Command
   
  On Error GoTo Err_Handler
  
  Set cnn = New ADODB.Connection
'  strCnn = "Provider=sqloledb;" & _
  "Data Source=BSERVER\FEE_SCHEDULE;Initial Catalog=SureHit;User Id=sa;Password=global; "
  strCnn = "Provider=sqloledb;Data Source=" & prgDB & ";Initial Catalog=SureHit;User Id=" & prgUser & ";Password=" & prgPass & "; "
  
  cnn.CursorLocation = adUseServer
  cnn.Open strCnn
  
  
 Select Case UpdateType
 Case "Append"
 strsql = "Select [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " _
        & " ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm,BLI_Key" _
        & " from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers "
 
  'strsql = "select * from Inbound_EDI_Providers_MK"
  Case "Check_A1_Only"
  strsql = "Select [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " _
        & " ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm,BLI_key" _
        & " from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers  where ZP4_DPVConfirm is null OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y')"
        
   Case "AppendBackwards"
    strsql = "Select [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " _
        & " ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm,BLI_Key" _
        & " from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers  where ZP4_DPVConfirm is null OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y') and [85_Addr2] is not null and [85_Addr2] not in ('', ' ')"
        
  Case "Alternate"
     strsql = "Select [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " _
        & " ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm,BLI_key" _
        & " from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers where ZP4_DPVConfirm is null OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y') and [85_Addr2] is not null and [85_Addr2] not in ('', ' ')"
  
 End Select
  Set rstClient = New ADODB.Recordset
  rstClient.CursorLocation = adUseClient '// but bugs with duplicate working
  'rstClient.CursorLocation = adUseServer
  rstClient.Open strsql, cnn, adOpenDynamic, adLockOptimistic
  'rstClient.Open strsql, cnn, adOpenKeyset, adLockOptimistic
  
  ncount = rstClient.RecordCount
  
  frmMain.txtInput.LinkExecute "Freeze"
  frmMain.txtInput.LinkExecute "StartCASS"
  
  If (ncount > 0) Then
     rstClient.MoveFirst
     
     Set cmdppo = New ADODB.Command
     For i = 0 To ncount - 1
     
        PRV_Addr1 = rstClient![85_Addr1]
        PRV_Addr2 = rstClient![85_Addr2]
        PRV_City = rstClient![85_City]
        PRV_State = rstClient![85_State]
        PRV_Zip = rstClient![85_Zip]
        
        Call CleanCurrent(PRV_Addr1, PRV_Addr2, PRV_City, PRV_State, PRV_Zip, UpdateType)
        
        'rstClient.EditMode
        ''rstClient![ZP4_Addr1] = ZP4_Addr1  '* 03-19-03 LM Need to separate Addr1 and Addr2
    
        ''rstClient![ZP4_City] = ZP4_City
        ''rstClient![ZP4_State] = ZP4_State
       '' rstClient![ZP4_Zip] = ZP4_Zip
       '' rstClient![ZP4_Zip4] = ZP4_Zip4
       '' rstClient![ZP4_Leftovers] = ZP4_Leftovers
        ''rstClient![ZP4_Errors] = ZP4_Errors
       '' rstClient![ZP4_DPVConfirm] = ZP4_DPVConfirm
    
       'If (ZP4_DPVConfirm <> "N") And (ZP4_DPVConfirm <> " ") Then
        '  rstClient.Fields("ZP4_Step") = strStep
       'End If
      'rstClient.CursorLocation = adUseServer
      '''rstClient.Update
      Dim UZP4_Addr1, UZP4_City, UZP4_State, UZP4_Zip, UZP4_Zip4, UZP4_County, UZP4_Leftovers, UZP4_Errors, UZP4_DPVConfirm, strSQL2 As String
      
      UZP4_Addr1 = ZP4_Addr1
      UZP4_City = ZP4_City
      UZP4_State = ZP4_State
      UZP4_Zip = ZP4_Zip
      UZP4_Zip4 = ZP4_Zip4
      UZP4_County = UCase(ZP4_County)
      UZP4_Leftovers = ZP4_Leftovers
      UZP4_Errors = ZP4_Errors
      UZP4_DPVConfirm = ZP4_DPVConfirm
      UBLI_Key = rstClient![BLI_Key]
 If UZP4_DPVConfirm = "D" Or UZP4_DPVConfirm = "S" Or UZP4_DPVConfirm = "N" Or UZP4_DPVConfirm = "Y" Then
'Or UpdateType = "Alternate"
'   If Not (UZP4_DPVConfirm = "D" Or UZP4_DPVConfirm = "S" Or UZP4_DPVConfirm = "N" Or UZP4_DPVConfirm = "Y") Or IsNull(UZP4_DPVConfirm) = True Then
'        UZP4_Leftovers = PRV_Addr2
'   End If
      strSQL2 = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set ZP4_Addr1 =" & "'" & UZP4_Addr1 & "'"
      strSQL2 = strSQL2 + ",ZP4_City= " & "'" & UZP4_City & "'"
      strSQL2 = strSQL2 + ", ZP4_State = " & "'" & UZP4_State & "'"
      strSQL2 = strSQL2 + " ,ZP4_Zip=" & "'" & UZP4_Zip & "'"
      strSQL2 = strSQL2 + " ,ZP4_Zip4= " & "'" & UZP4_Zip4 & "'"
      strSQL2 = strSQL2 + ",ZP4_Leftovers =" & "'" & UZP4_Leftovers & "'"
      strSQL2 = strSQL2 + ", ZP4_Errors= " & "'" & UZP4_Errors & "'"
      strSQL2 = strSQL2 + ", [ZP4_County]= " & "'" & Left(UZP4_County, 20) & "'"
      strSQL2 = strSQL2 + " , ZP4_DPVConfirm =" & "'" & UZP4_DPVConfirm & "'"
      strSQL2 = strSQL2 + " where BLI_Key =" & "'" & UBLI_Key & "'"
'      cmdppo.CommandText = strSQL2
'      cmdppo.CommandType = adCmdText
'      Set cmdppo.ActiveConnection = cnn
'      cmdppo.Execute
      x = ExecuteSQL2(strSQL2, spErr, sqlRow)
End If
      rstClient.MoveNext
    Next i
        
  End If
 rstClient.Close
 cnn.Close
 
 
 'txtInput.LinkItem = "StopCASS"
 'txtInput.LinkPoke
 
 Exit Sub
Err_Handler:
  MsgBox "You have received " & vbCrLf & Err.Source & vbCrLf & Err.Description & vbCrLf & "~" & "Correct_File"
  Resume Next
  
End Sub

Public Sub Correct_File_FA(UpdateType)
  Dim strCnn As String
  Dim cnn As ADODB.Connection
  Dim cmdclient As ADODB.Command
  Dim rstClient As ADODB.Recordset
  Dim strsql As String
  Dim ncount As Integer
  Dim i As Integer
  Dim cmdppo As ADODB.Command
   
  On Error GoTo Err_Handler
  
  Set cnn = New ADODB.Connection
'  strCnn = "Provider=sqloledb;" & _
  "Data Source=BSERVER\FEE_SCHEDULE;Initial Catalog=SureHit;User Id=sa;Password=global; "
  strCnn = "Provider=sqloledb;Data Source=" & prgDB & ";Initial Catalog=SureHit;User Id=" & prgUser & ";Password=" & prgPass & "; "
  cnn.CursorLocation = adUseServer
  cnn.Open strCnn
  
  
 Select Case UpdateType
 Case "Append"
 strsql = "Select [FA_Addr1], [FA_Addr2], [FA_City], [FA_State], [FA_Zip], " _
        & " ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_Leftovers_FA, ZP4_Errors_FA, ZP4_DPVConfirm_FA,BLI_Key" _
        & " from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers "
 
  'strsql = "select * from Inbound_EDI_Providers_MK"
  Case "Check_A1_Only"
  strsql = "Select [FA_Addr1], [FA_Addr2], [FA_City], [FA_State], [FA_Zip], " _
        & " ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_Leftovers_FA, ZP4_Errors_FA, ZP4_DPVConfirm_FA,BLI_key" _
        & " from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers  where ZP4_DPVConfirm_FA is null OR ZP4_DPVConfirm_FA NOT IN( 'D','N','S','Y')"
        
   Case "AppendBackwards"
    strsql = "Select [FA_Addr1], [FA_Addr2], [FA_City], [FA_State], [FA_Zip], " _
        & " ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_Leftovers_FA, ZP4_Errors_FA, ZP4_DPVConfirm_FA,BLI_Key" _
        & " from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers where ZP4_DPVConfirm_FA is null OR ZP4_DPVConfirm_FA NOT IN( 'D','N','S','Y') and [FA_Addr2] is not null and [FA_Addr2] not in ('', ' ')"
        
  Case "Alternate"
     strsql = "Select [FA_Addr1], [FA_Addr2], [FA_City], [FA_State], [FA_Zip], " _
        & " ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_Leftovers_FA, ZP4_Errors_FA, ZP4_DPVConfirm_FA,BLI_key" _
        & " from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers where ZP4_DPVConfirm_FA is null OR ZP4_DPVConfirm_FA NOT IN( 'D','N','S','Y') and [FA_Addr2] is not null and [FA_Addr2] not in ('', ' ')"
  
 End Select
  Set rstClient = New ADODB.Recordset
  rstClient.CursorLocation = adUseClient '// but bugs with duplicate working
  'rstClient.CursorLocation = adUseServer
  rstClient.Open strsql, cnn, adOpenDynamic, adLockOptimistic
  'rstClient.Open strsql, cnn, adOpenKeyset, adLockOptimistic
  
  ncount = rstClient.RecordCount
  
  frmMain.txtInput.LinkExecute "Freeze"
  frmMain.txtInput.LinkExecute "StartCASS"
  
  If (ncount > 0) Then
     rstClient.MoveFirst
     
     Set cmdppo = New ADODB.Command
     For i = 0 To ncount - 1
     
        PRV_Addr1 = rstClient![FA_Addr1]
        PRV_Addr2 = rstClient![FA_Addr2]
        PRV_City = rstClient![FA_City]
        PRV_State = rstClient![FA_State]
        PRV_Zip = rstClient![FA_Zip]
        
        
        Call CleanCurrent(PRV_Addr1, PRV_Addr2, PRV_City, PRV_State, PRV_Zip, UpdateType)
        
        'rstClient.EditMode
        ''rstClient![ZP4_Addr1] = ZP4_Addr1  '* 03-19-03 LM Need to separate Addr1 and Addr2
    
        ''rstClient![ZP4_City] = ZP4_City
        ''rstClient![ZP4_State] = ZP4_State
       '' rstClient![ZP4_Zip] = ZP4_Zip
       '' rstClient![ZP4_Zip4] = ZP4_Zip4
       '' rstClient![ZP4_Leftovers] = ZP4_Leftovers
        ''rstClient![ZP4_Errors] = ZP4_Errors
       '' rstClient![ZP4_DPVConfirm] = ZP4_DPVConfirm
    
       'If (ZP4_DPVConfirm <> "N") And (ZP4_DPVConfirm <> " ") Then
        '  rstClient.Fields("ZP4_Step") = strStep
       'End If
      'rstClient.CursorLocation = adUseServer
      '''rstClient.Update
      Dim UZP4_Addr1, UZP4_City, UZP4_State, UZP4_Zip, UZP4_Zip4, UZP4_County, UZP4_Leftovers, UZP4_Errors, UZP4_DPVConfirm, strSQL2 As String
      
      UZP4_Addr1 = ZP4_Addr1
      UZP4_City = ZP4_City
      UZP4_State = ZP4_State
      UZP4_Zip = ZP4_Zip
      UZP4_Zip4 = ZP4_Zip4
      UZP4_County = UCase(ZP4_County)
      UZP4_Leftovers = ZP4_Leftovers
      UZP4_Errors = ZP4_Errors
      UZP4_DPVConfirm = ZP4_DPVConfirm
      UBLI_Key = rstClient![BLI_Key]
 If UZP4_DPVConfirm = "D" Or UZP4_DPVConfirm = "S" Or UZP4_DPVConfirm = "N" Or UZP4_DPVConfirm = "Y" Then
'Or UpdateType = "Alternate"
'   If Not (UZP4_DPVConfirm = "D" Or UZP4_DPVConfirm = "S" Or UZP4_DPVConfirm = "N" Or UZP4_DPVConfirm = "Y") Or IsNull(UZP4_DPVConfirm) = True Then
'        UZP4_Leftovers = PRV_Addr2
'   End If
      strSQL2 = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set ZP4_Addr1_FA =" & "'" & UZP4_Addr1 & "'"
      strSQL2 = strSQL2 + ",ZP4_City_FA= " & "'" & UZP4_City & "'"
      strSQL2 = strSQL2 + ", ZP4_State_FA = " & "'" & UZP4_State & "'"
      strSQL2 = strSQL2 + " ,ZP4_Zip_FA=" & "'" & UZP4_Zip & "'"
      strSQL2 = strSQL2 + " ,ZP4_Zip4_FA= " & "'" & UZP4_Zip4 & "'"
      strSQL2 = strSQL2 + ", ZP4_County_FA= " & "'" & Left(UZP4_County, 20) & "'"
      strSQL2 = strSQL2 + ",ZP4_Leftovers_FA =" & "'" & UZP4_Leftovers & "'"
      strSQL2 = strSQL2 + ", ZP4_Errors_FA= " & "'" & UZP4_Errors & "'"
      strSQL2 = strSQL2 + " , ZP4_DPVConfirm_FA =" & "'" & UZP4_DPVConfirm & "'"
      strSQL2 = strSQL2 + " where BLI_Key =" & "'" & UBLI_Key & "'"

'      cmdppo.CommandText = strSQL2
'      cmdppo.CommandType = adCmdText
'      Set cmdppo.ActiveConnection = cnn
'      cmdppo.Execute
      x = ExecuteSQL2(strSQL2, spErr, sqlRow)
 End If
      rstClient.MoveNext
    Next i
        
  End If
 rstClient.Close
 cnn.Close
 
 
 'txtInput.LinkItem = "StopCASS"
 'txtInput.LinkPoke
 
 Exit Sub
Err_Handler:
  MsgBox "You have received " & vbCrLf & Err.Source & vbCrLf & Err.Description & vbCrLf & "~" & "Correct_File_FA"
  Resume Next
  
End Sub

Public Sub Define_IO(UpdateType)
Dim atab$

On Error GoTo Err_Handler

atab$ = Chr(9)
Select Case UpdateType
 Case "Append"
 strStep = "1"
 ourinputs$ = "Address" & atab$ & "City" & atab$ & "State" & atab$ & "ZIP"
 
 Case "Check_A1_Only"
  strStep = "2"
  ourinputs$ = "Address" & atab$ & "City" & atab$ & "State" & atab$ & "ZIP"
  
  
Case "AppendBackwards"
 strStep = "3"
 ourinputs$ = "Address" & atab$ & "City" & atab$ & "State" & atab$ & "ZIP"
  
 Case "Alternate"
  strStep = "4"
 ourinputs$ = "Address" & atab$ & "Alternate Address" & atab$ & "City" & atab$ & "State" & atab$ & "ZIP"
   
  
End Select
 
 frmMain.txtInput.LinkTopic = "ZP4|Addresses"
 frmMain.txtInput.LinkItem = "InputOrder"
 frmMain.txtInput.LinkMode = vbLinkManual
 frmMain.txtInput.Text = ourinputs$
 frmMain.txtInput.LinkPoke
frmMain.txtInput.LinkTimeout = -1
 
 requestedoutputs$ = "Address (final)" & atab$ & "City (preferred)" & atab$ & "State (final)" & atab$ & "ZIP (five-digit)" & atab$ & "ZIP (four-digit add-on)" & atab$ & "County name" & atab$ & "Address leftovers" & atab$ & "Errors (binary)" & atab$ & "DPV confirm"
 'DDEPoke channel, "OutputOrder", requestedoutputs$
 frmMain.txtInput.LinkItem = "OutputOrder"
frmMain.txtInput.Text = requestedoutputs$
 frmMain.txtInput.LinkPoke
 frmMain.txtInput.LinkItem = "ErrorMessages"
 frmMain.txtInput.LinkRequest
 
 tabbederrormessages$ = frmMain.txtInput.Text
 
Call findtabs(tabbederrormessages$)  ' find the tabs in the list of messages
totalmessages% = currenttabcount + 1 ' compute the number of messages
' redimension our global array to hold the list of messages
ReDim errormessage(totalmessages%)
For i% = 1 To totalmessages% ' save each message in the errormessage array
    errormessage(i%) = copytabbedfield(tabbederrormessages$, i%)
Next i%
Exit Sub
Err_Handler:
  MsgBox "You have received " & vbCrLf & Err.Source & vbCrLf & Err.Description & vbCrLf & "~" & "Define_IO"
  Resume Next


End Sub
Public Sub Define_IO_FA(UpdateType)
Dim atab$

On Error GoTo Err_Handler

atab$ = Chr(9)
Select Case UpdateType
 Case "Append"
 strStep = "1"
 ourinputs$ = "Address" & atab$ & "City" & atab$ & "State" & atab$ & "ZIP"
 
 Case "Check_A1_Only"
  strStep = "2"
  ourinputs$ = "Address" & atab$ & "City" & atab$ & "State" & atab$ & "ZIP"
  
  
Case "AppendBackwards"
 strStep = "3"
 ourinputs$ = "Address" & atab$ & "City" & atab$ & "State" & atab$ & "ZIP"
  
 Case "Alternate"
  strStep = "4"
 ourinputs$ = "Address" & atab$ & "Alternate Address" & atab$ & "City" & atab$ & "State" & atab$ & "ZIP"
   
  
End Select

 frmMain.txtInput.LinkTopic = "ZP4|Addresses"
 frmMain.txtInput.LinkItem = "InputOrder"
 frmMain.txtInput.LinkMode = vbLinkManual
 frmMain.txtInput.Text = ourinputs$
 frmMain.txtInput.LinkPoke
frmMain.txtInput.LinkTimeout = -1
 
 requestedoutputs$ = "Address (final)" & atab$ & "City (preferred)" & atab$ & "State (final)" & atab$ & "ZIP (five-digit)" & atab$ & "ZIP (four-digit add-on)" & atab$ & "County name" & atab$ & "Address leftovers" & atab$ & "Errors (binary)" & atab$ & "DPV confirm"
 'DDEPoke channel, "OutputOrder", requestedoutputs$
 frmMain.txtInput.LinkItem = "OutputOrder"
  frmMain.txtInput.Text = requestedoutputs$
 frmMain.txtInput.LinkPoke
 
 frmMain.txtInput.LinkItem = "ErrorMessages"
 frmMain.txtInput.LinkRequest
 
 tabbederrormessages$ = frmMain.txtInput.Text
 
Call findtabs(tabbederrormessages$)  ' find the tabs in the list of messages
totalmessages% = currenttabcount + 1 ' compute the number of messages
' redimension our global array to hold the list of messages
ReDim errormessage(totalmessages%)
For i% = 1 To totalmessages% ' save each message in the errormessage array
    errormessage(i%) = copytabbedfield(tabbederrormessages$, i%)
Next i%
Exit Sub
Err_Handler:
  MsgBox "You have received " & vbCrLf & Err.Source & vbCrLf & Err.Description & vbCrLf & "~" & "Define_IO_FA"
  Resume Next

End Sub

Sub ZP4LeftOver()
'    x = ExecuteStored("ZPLeftOver")
'    If x <> 0 Then GoTo ZP4LeftOver_Error
x = ExecuteSP("ZPLeftOver" & "'" & strDB & "'", spErr)
    
ZP4LeftOver_Exit:
    Exit Sub

ZP4LeftOver_Error:
    x = Error_Message("ZP4 Leftovers Failed")
    GoTo ZP4LeftOver_Exit

End Sub


Public Sub findtabs(s As String)
currenttabcount = 0 ' no tabs found yet
Dim ppp As Integer

For i% = 1 To Len(s) ' check each position for a tab
    If (Mid$(s, i%, 1) = Chr(9)) And (currenttabcount < MAXTABS%) Then ' tab found
        currenttabcount = currenttabcount + 1 ' ok since we haven't reached MAXTABS yet
        tabposition(currenttabcount) = i% ' remember tab position for use by copytabbedfield
    End If
Next i%

End Sub
Public Function copytabbedfield(s As String, n As Integer) As String

If n > (currenttabcount + 1) Then ' not enough tabs
    copytabbedfield = "" ' so return a null string
Else
    If n = 1 Then startcol% = 1 Else startcol% = tabposition(n - 1) + 1
    If n > currenttabcount Then endcol% = Len(s) + 1 Else endcol% = tabposition(n)
    copytabbedfield = Mid$(s, startcol%, endcol% - startcol%) ' return the desired field
End If

End Function

Sub RunZP4()
        Call Init_ZP4
        Call Define_IO("Append")
        Call Correct_File("Append")
        Call Define_IO("Check_A1_Only")
        Call Correct_File("Check_A1_Only")
        Call Define_IO("AppendBackwards")
        Call Correct_File("AppendBackwards")
        Call Define_IO("Alternate")
        Call Correct_File("Alternate")
        Call Define_IO_FA("Append")
        Call Correct_File_FA("Append")
        Call Define_IO_FA("Check_A1_Only")
        Call Correct_File_FA("Check_A1_Only")
        Call Define_IO_FA("AppendBackwards")
        Call Correct_File_FA("AppendBackwards")
        Call Define_IO_FA("Alternate")
        Call Correct_File_FA("Alternate")
End Sub

