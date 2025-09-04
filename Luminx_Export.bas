Attribute VB_Name = "Luminx_Export"
Function Export_EldoradoPac()


Dim objFS
Dim fs As New FileSystemObject
Dim rsfiles As New ADODB.Recordset
Dim SelectKeyQuery
Dim cnteldorado1recs As Integer

'20150723

'20240402 - 20220328 - we need a check around this encrypted key (which is different than our identity key
If flgEncryptedKey = "YYYY" Then
'20150727 - lets make a dictionary
Dim Dict1 As Dictionary

'The next step is to create the dictionary and populate it with keys and items.
' Create a dictionary instance.
Set Dict1 = New Dictionary

With Dict1
  'set compare mode
  .CompareMode = BinaryCompare
  ' Add items to the dictionary.
     .Add "A", "G"
     .Add "B", "1"
     .Add "C", "O"
     .Add "D", "2"
     .Add "E", "4"
     .Add "F", "Z"
     .Add "G", "M"
     .Add "H", "0"
     .Add "I", "K"
     .Add "J", "P"
     .Add "K", "B"
     .Add "L", "8"
     .Add "M", "I"
     .Add "N", "9"
     .Add "O", "U"
     .Add "P", "V"
     .Add "Q", "J"
     .Add "R", "6"
     .Add "S", "N"
     .Add "T", "3"
     .Add "U", "C"
     .Add "V", "L"
     .Add "W", "7"
     .Add "X", "H"
     .Add "Y", "Q"
     .Add "Z", "5"
     .Add "0", "X"
     .Add "1", "W"
     .Add "2", "E"
     .Add "3", "R"
     .Add "4", "T"
     .Add "5", "Y"
     .Add "6", "A"
     .Add "7", "S"
     .Add "8", "D"
     .Add "9", "F"

End With

'If you wish to get the item of a specific key, use the Items method, which has the following syntax:
Dim vItemValue As Variant
'vItemValue = Dict1.Item(3)

'20150727 - end


            SQL = "alter table " & STRCLIENT_CODE & ".dbo.Eldorado1 add New_Key varchar(30) "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
            
            'x = ExecuteSP("CompareandUpdateClient2_NCAS " & strDB, spErr)

Dim rsKeysToEncrypt As New ADODB.Recordset
Dim rsEncryptionGuide As New ADODB.Recordset

'new
SelectKeyQuery = "select [Prov ID] from " & STRCLIENT_CODE & ".dbo.Eldorado1 "

'20150729 - forgot to close
If rsKeysToEncrypt.State = 1 Then
    rsKeysToEncrypt.Close
End If

rsKeysToEncrypt.Open SelectKeyQuery, shConn, adOpenDynamic, adLockOptimistic
'k = -1
While Not rsKeysToEncrypt.EOF
'k = k + 1

'strQuery = "select * from Surehit.dbo.Table_Encryption where letter_in = '" & strnew & "' "
        'x = ExecuteSQL2(strQuery, spErr, sqlRow)
        'rsEncryptionGuide.Open strQuery, shConn, adOpenDynamic, adLockOptimistic

'20150727 - make dictionary call here.
    For i = 1 To Len(rsKeysToEncrypt(0))
        strnew = Mid(rsKeysToEncrypt(0), i, 1)
        
        vItemValue = Dict1.Item(strnew)
'        strQuery = "select * from Surehit.dbo.Table_Encryption where letter_in = '" & strnew & "' "
'        'x = ExecuteSQL2(strQuery, spErr, sqlRow)
'        rsEncryptionGuide.Open strQuery, shConn, adOpenDynamic, adLockOptimistic
'        strnew = rsEncryptionGuide(1)
'        strnewkey = strnewkey + strnew
        strnewkey = strnewkey + vItemValue
        'strNew = x
'        rsEncryptionGuide.Close
        'Stop
    Next
    
    
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set Eldorado1.New_Key = '" & strnewkey & "' where [prov id] = '" & rsKeysToEncrypt(0) & "' "
    'x = ExecuteSQL(SQL, rscol, rsmodal)
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    strnewkey = ""
    
rsKeysToEncrypt.MoveNext

Wend
'Stop
'stopstopstop
'end new
            

'SQL = "Select count([Prov Id]) FROM " & STRCLIENT_CODE & ".dbo.Eldorado1"
'       x = ExecuteSQL(SQL, rscol, rsmodal)
'       cnteldorado1recs = Trim(rscol(0, 0))



'Public rsSBRoverHCP As New ADODB.Recordset


'    SelectKeyQuery = "select [Prov ID] from " & STRCLIENT_CODE & ".dbo.Eldorado1 "
'    rsKeysToEncrypt.Open SelectKeyQuery, shConn, adOpenDynamic, adLockOptimistic
    
    
'k = -1

'For r = 1 To cnteldorado1recs

'While Not rsSpecUn.EOF
'    strQuery = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Temp_Spec_Xref (Spec_Client, Spec_PPO_Code, Spec_PPO_Spec, " & _
        "Spec_Convert_Spec, Spec_OCN_Matrix, Spec_Creation_Date, Spec_Misc1, Spec_OLD_Convert_Spec, " & _
        "Spec_OLD_Creation_Date, [PRV_Off/Hos], Spec_Provider_Type) " & _
        "select '" & tempclient & "', '" & rsSpecUn(2) & "', '" & rsSpecUn(0) & "','','','','','','','',''"
'    x = ExecuteSQL2(strQuery, spErr, sqlRow)

'    rsSpecUn.MoveNext
'Wend

    'If rsKeysToEncrypt.EOF = False Then
'    While Not rsKeysToEncrypt.EOF
'    k = k + 1
    
'    For i = 1 To Len(rsKeysToEncrypt(k))
'        strnew = Mid(rsKeysToEncrypt(k), i, 1)
'        strQuery = "select * from Surehit.dbo.Table_Encryption where letter_in = '" & strnew & "' "
'        'x = ExecuteSQL2(strQuery, spErr, sqlRow)
'        rsEncryptionGuide.Open strQuery, shConn, adOpenDynamic, adLockOptimistic
'        strnew = rsEncryptionGuide(1)
'        strnewkey = strnewkey + strnew
'        'strNew = x
'        rsEncryptionGuide.Close
'        'Stop
'    Next
'    mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set Eldorado1.New_Key = '" & strnewkey & "' where [prov id] = '" & rsKeysToEncrypt(k) & "' "
'    'x = ExecuteSQL(SQL, rscol, rsmodal)
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    'set our update statement here
'    'End If
'    Stop
'    Wend
    
'rsKeysToEncrypt.MoveNext
'Next
'update key
'End If
'rsKeysToEncrypt.Close


'SBRquery = "select client_code, inbound_sbr_code, outbound_ppo_code, creation_date from sbr_xref where (client_code = '" & STRCLIENT_CODE & "') and (inbound_sbr_code = '" & strSBRPPO & "')"
'rsSBRoverHCP.Open SBRquery, shConn, adOpenDynamic, adLockOptimistic

'If rsSBRoverHCP.EOF = False Then
'strSBRPPO = rsSBRoverHCP!outbound_ppo_code
'iSBRoverHCP = 1    ' set flag'

'End If
'rsSBRoverHCP.Close
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set Eldorado1.[prov id] = Eldorado1.New_Key "
    'x = ExecuteSQL(SQL, rscol, rsmodal)
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
 SQL = "alter table " & STRCLIENT_CODE & ".dbo.Eldorado1 Drop column New_Key"
            x = ExecuteSQL2(SQL, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = " & _
'          "Replace(Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'A', 'G'), 'B', '1'), 'C', 'O'), 'D', '2'), 'E', '4'), 'F', 'Z'), 'G', 'M'), 'H', '0'), 'I', 'K'), 'J', 'P'), 'K', 'B')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'A', 'G'), 'B', '1'), 'C', 'O'), 'D', '2'), 'E', '4'), 'F', 'Z'), 'G', 'M'), 'H', '0'), 'I', 'K'), 'J', 'P'), 'K', 'B'), 'L', '8'), 'M', 'I'), 'N', '9'), 'O', 'U'), 'P', 'V'), 'Q', 'J'), 'R', '6'), 'S', 'N'), 'T', '3'), 'U', 'C'), 'V', 'L'), 'W', '7'), 'X', 'H'), 'Y', 'Q'), 'Z', '5'), '0', 'X'), '1', 'W'), '2', 'E'), '3', 'R'), '4', 'T'), '5', 'Y'), '6', 'A'), '7', 'S'), '8', 'D'), '9', 'F')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'Stop
'stopstopstop


'20240402 - 20220328 - end if
End If


'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'A', 'G')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'B', '1')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'C', 'O')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'D', '2')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'E', '4')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'F', 'Z')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'G', 'M')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'H', '0')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'I', 'K')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'J', 'P')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'K', 'B')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'L', '8')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'M', 'I')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'N', '9')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'O', 'U')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'P', 'V')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'Q', 'J')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'R', '6')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'S', 'N')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'T', '3')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'U', 'C')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'V', 'L')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'W', '7')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'X', 'H')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'Y', 'Q')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'Z', '5')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '0', 'X')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '1', 'W')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '2', 'E')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '3', 'R')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '4', 'T')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '5', 'Y')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '6', 'A')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '7', 'S')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '8', 'D')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '9', 'F')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20150723


    Dim strExport As String
    rsfiles.Open "" & STRCLIENT_CODE & ".dbo.Eldorado1", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set objFS = fs.OpenTextFile(strFILE, ForWriting, True, 0)
    Do Until rsfiles.EOF
    'start here
    ' I don't know if we need office_sent or FAC_NAME
    'Left(rsfiles!Office_Sent & Space(30), 30) & _

'        oConnection.ConnectionProperties("Column Names") = "Fac_Name,Last Name,First Name,
'   Middle Init,Suffix,Title,Degree,Addr1,Addr2,City,State,Zip,Zip+4,County,
'Phone,Spec1,Spec2,Spec3,TIN,1099s,Prov Type,Status,Off/Hos,Comment1,Input,Output,
'Medicare,Prov Id,PPO,Eff Date,Trm Date,Pricing,Procedure Panel,Fee Schedule,Dis Type,Dis Rate,
'PCP Status,Referreal Status,Witthold Type,Witthoild Amt,PPO ID,Auto Exception,OCN Matrix,Client Id,
'Bill Seq,Bill Name,Bill Addr1,Bill Addr2,Bill City,Bill State,Bill Zip,Location,Contract,
'Contract Style,AKA,HCRA NY,HCRA NY Eff Date,HCRA MA,HCRA MA Eff Date,MIsc13 (Contract part 2)"
'        oConnection.ConnectionProperties("Column Lengths") = "40,15,15,1,6,5,5,30,30,25,2,5,4,20,10,
'3,3,3,9,1,1,1,1,60,1,1,
'12,20,5,8,8,1,1,6,1,7,1,1,1,8,20,1,5,3,
'2,40,30,30,15,2,10,3,7,1,40,1,8,1,8,5"

strExport = Left(rsfiles!Fac_Name & Space(40), 40) & _
            Left(rsfiles![Last Name] & Space(15), 15) & _
            Left(rsfiles![First Name] & Space(15), 15) & _
            Left(rsfiles![Middle Init] & Space(1), 1) & _
            Left(rsfiles![Suffix] & Space(6), 6) & _
            Left(rsfiles![Title] & Space(5), 5) & _
            Left(rsfiles!Degree & Space(5), 5) & _
            Left(rsfiles!Addr1 & Space(30), 30) & _
            Left(rsfiles!Addr2 & Space(30), 30) & _
            Left(rsfiles!city & Space(25), 25) & _
            Left(rsfiles!State & Space(2), 2) & _
            Left(rsfiles!Zip & Space(5), 5) & _
            Left(rsfiles![Zip+4] & Space(4), 4) & _
            Left(rsfiles!County & Space(20), 20) & _
            Left(rsfiles!Phone & Space(10), 10) & _
            Left(rsfiles!Spec1 & Space(3), 3) & _
            Left(rsfiles!Spec2 & Space(3), 3) & _
            Left(rsfiles!Spec3 & Space(3), 3) & _
            Left(rsfiles![TIN] & Space(9), 9) & _
            Left(rsfiles![1099s] & Space(1), 1) & _
            Left(rsfiles![Prov Type] & Space(1), 1) & _
            Left(rsfiles!Status & Space(1), 1) & _
            Left(rsfiles![Off/Hos] & Space(1), 1) & _
            Left(rsfiles!Comment1 & Space(60), 60) & _
            Left(rsfiles!input & Space(1), 1)

        'djs - 20090827 took out "Left(rsfiles!Alch_Table & Space(6), 6) & _"
        'which was directly below [Fee Schedule]
        'end djs - 20090827

        strExport = strExport & Left(rsfiles![output] & Space(1), 1) & _
            Left(rsfiles!Medicare & Space(12), 12) & _
            Left(rsfiles![Prov Id] & Space(20), 20) & _
            Left(rsfiles!PPO & Space(5), 5) & _
            Left(rsfiles![Eff Date] & Space(8), 8) & _
            Left(rsfiles![Trm Date] & Space(8), 8) & _
            Left(rsfiles!Pricing & Space(1), 1) & _
            Left(rsfiles![Procedure Panel] & Space(1), 1) & _
            Left(rsfiles![Fee Schedule] & Space(6), 6) & _
            Left(rsfiles![Dis Type] & Space(1), 1) & _
            Left(rsfiles![Dis Rate] & Space(7), 7) & _
            Left(rsfiles![PCP Status] & Space(1), 1) & _
            Left(rsfiles![Referreal Status] & Space(1), 1) & _
            Left(rsfiles![Witthold Type] & Space(1), 1) & _
            Left(rsfiles![Witthoild Amt] & Space(8), 8) & _
            Left(rsfiles![PPO ID] & Space(20), 20) & _
            Left(rsfiles![Auto Exception] & Space(1), 1) & _
            Left(rsfiles![OCN Matrix] & Space(5), 5) & _
            Left(rsfiles![Client Id] & Space(3), 3) & _
            Left(rsfiles![Bill Seq] & Space(2), 2) & _
            Left(rsfiles![Bill Name] & Space(40), 40) & _
            Left(rsfiles![Bill Addr1] & Space(30), 30) & _
            Left(rsfiles![Bill Addr2] & Space(30), 30) & _
            Left(rsfiles![Bill City] & Space(15), 15)


        strExport = strExport & Left(rsfiles![Bill State] & Space(2), 2) & _
            Left(rsfiles![Bill Zip] & Space(10), 10) & _
            Left(rsfiles!Location & Space(3), 3) & _
            Left(rsfiles!Contract & Space(7), 7) & _
            Left(rsfiles![Contract Style] & Space(1), 1)

        strExport = strExport & Left(rsfiles![AKA] & Space(40), 40) & _
            Left(rsfiles![HCRA NY] & Space(1), 1) & _
            Left(rsfiles![HCRA NY Eff Date] & Space(8), 8) & _
            Left(rsfiles![HCRA MA] & Space(1), 1) & _
            Left(rsfiles![HCRA MA Eff Date] & Space(8), 8) & _
            Left(rsfiles![MIsc13 (Contract part 2)] & Space(5), 5) & _
            Left(rsfiles!Pay_To & Space(8), 8) & _
            Left(rsfiles!NPI & Space(10), 10)
            

            'Right(Space(11) & Format(rsfiles!Fee_Schedule_CPT_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Prof_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Tech_Amount, "0.000"), 11) & _
            'Space(60) & Space(71)
        'stop here
        Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close
    Set objFS = Nothing
    'MsgBox "Finished Exporting " & Dir1.Path & "\feecap_085_BEE.txt", vbExclamation
    'Screen_Message "Done"
End Function
Function Export_EldoradoPac_NPI2()


Dim objFS
Dim fs As New FileSystemObject
Dim rsfiles As New ADODB.Recordset
Dim SelectKeyQuery
Dim cnteldorado1recs As Integer

'20150723

'20220328 - we need a check around this encrypted key (which is different than our identity key
If flgEncryptedKey = "YYYY" Then
'20150727 - lets make a dictionary
Dim Dict1 As Dictionary

'The next step is to create the dictionary and populate it with keys and items.
' Create a dictionary instance.
Set Dict1 = New Dictionary

With Dict1
  'set compare mode
  .CompareMode = BinaryCompare
  ' Add items to the dictionary.
     .Add "A", "G"
     .Add "B", "1"
     .Add "C", "O"
     .Add "D", "2"
     .Add "E", "4"
     .Add "F", "Z"
     .Add "G", "M"
     .Add "H", "0"
     .Add "I", "K"
     .Add "J", "P"
     .Add "K", "B"
     .Add "L", "8"
     .Add "M", "I"
     .Add "N", "9"
     .Add "O", "U"
     .Add "P", "V"
     .Add "Q", "J"
     .Add "R", "6"
     .Add "S", "N"
     .Add "T", "3"
     .Add "U", "C"
     .Add "V", "L"
     .Add "W", "7"
     .Add "X", "H"
     .Add "Y", "Q"
     .Add "Z", "5"
     .Add "0", "X"
     .Add "1", "W"
     .Add "2", "E"
     .Add "3", "R"
     .Add "4", "T"
     .Add "5", "Y"
     .Add "6", "A"
     .Add "7", "S"
     .Add "8", "D"
     .Add "9", "F"

End With

'If you wish to get the item of a specific key, use the Items method, which has the following syntax:
Dim vItemValue As Variant
'vItemValue = Dict1.Item(3)

'20150727 - end


            SQL = "alter table " & STRCLIENT_CODE & ".dbo.Eldorado1 add New_Key varchar(30) "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
            
            'x = ExecuteSP("CompareandUpdateClient2_NCAS " & strDB, spErr)

Dim rsKeysToEncrypt As New ADODB.Recordset
Dim rsEncryptionGuide As New ADODB.Recordset

'new
SelectKeyQuery = "select [Prov ID] from " & STRCLIENT_CODE & ".dbo.Eldorado1 "

'20150729 - forgot to close
If rsKeysToEncrypt.State = 1 Then
    rsKeysToEncrypt.Close
End If

rsKeysToEncrypt.Open SelectKeyQuery, shConn, adOpenDynamic, adLockOptimistic
'k = -1
While Not rsKeysToEncrypt.EOF
'k = k + 1

'strQuery = "select * from Surehit.dbo.Table_Encryption where letter_in = '" & strnew & "' "
        'x = ExecuteSQL2(strQuery, spErr, sqlRow)
        'rsEncryptionGuide.Open strQuery, shConn, adOpenDynamic, adLockOptimistic

'20150727 - make dictionary call here.
    For i = 1 To Len(rsKeysToEncrypt(0))
        strnew = Mid(rsKeysToEncrypt(0), i, 1)
        
        vItemValue = Dict1.Item(strnew)
'        strQuery = "select * from Surehit.dbo.Table_Encryption where letter_in = '" & strnew & "' "
'        'x = ExecuteSQL2(strQuery, spErr, sqlRow)
'        rsEncryptionGuide.Open strQuery, shConn, adOpenDynamic, adLockOptimistic
'        strnew = rsEncryptionGuide(1)
'        strnewkey = strnewkey + strnew
        strnewkey = strnewkey + vItemValue
        'strNew = x
'        rsEncryptionGuide.Close
        'Stop
    Next
    
    
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set Eldorado1.New_Key = '" & strnewkey & "' where [prov id] = '" & rsKeysToEncrypt(0) & "' "
    'x = ExecuteSQL(SQL, rscol, rsmodal)
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    strnewkey = ""
    
rsKeysToEncrypt.MoveNext

Wend
'Stop
'stopstopstop
'end new
            

'SQL = "Select count([Prov Id]) FROM " & STRCLIENT_CODE & ".dbo.Eldorado1"
'       x = ExecuteSQL(SQL, rscol, rsmodal)
'       cnteldorado1recs = Trim(rscol(0, 0))



'Public rsSBRoverHCP As New ADODB.Recordset


'    SelectKeyQuery = "select [Prov ID] from " & STRCLIENT_CODE & ".dbo.Eldorado1 "
'    rsKeysToEncrypt.Open SelectKeyQuery, shConn, adOpenDynamic, adLockOptimistic
    
    
'k = -1

'For r = 1 To cnteldorado1recs

'While Not rsSpecUn.EOF
'    strQuery = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Temp_Spec_Xref (Spec_Client, Spec_PPO_Code, Spec_PPO_Spec, " & _
        "Spec_Convert_Spec, Spec_OCN_Matrix, Spec_Creation_Date, Spec_Misc1, Spec_OLD_Convert_Spec, " & _
        "Spec_OLD_Creation_Date, [PRV_Off/Hos], Spec_Provider_Type) " & _
        "select '" & tempclient & "', '" & rsSpecUn(2) & "', '" & rsSpecUn(0) & "','','','','','','','',''"
'    x = ExecuteSQL2(strQuery, spErr, sqlRow)

'    rsSpecUn.MoveNext
'Wend

    'If rsKeysToEncrypt.EOF = False Then
'    While Not rsKeysToEncrypt.EOF
'    k = k + 1
    
'    For i = 1 To Len(rsKeysToEncrypt(k))
'        strnew = Mid(rsKeysToEncrypt(k), i, 1)
'        strQuery = "select * from Surehit.dbo.Table_Encryption where letter_in = '" & strnew & "' "
'        'x = ExecuteSQL2(strQuery, spErr, sqlRow)
'        rsEncryptionGuide.Open strQuery, shConn, adOpenDynamic, adLockOptimistic
'        strnew = rsEncryptionGuide(1)
'        strnewkey = strnewkey + strnew
'        'strNew = x
'        rsEncryptionGuide.Close
'        'Stop
'    Next
'    mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set Eldorado1.New_Key = '" & strnewkey & "' where [prov id] = '" & rsKeysToEncrypt(k) & "' "
'    'x = ExecuteSQL(SQL, rscol, rsmodal)
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    'set our update statement here
'    'End If
'    Stop
'    Wend
    
'rsKeysToEncrypt.MoveNext
'Next
'update key
'End If
'rsKeysToEncrypt.Close


'SBRquery = "select client_code, inbound_sbr_code, outbound_ppo_code, creation_date from sbr_xref where (client_code = '" & STRCLIENT_CODE & "') and (inbound_sbr_code = '" & strSBRPPO & "')"
'rsSBRoverHCP.Open SBRquery, shConn, adOpenDynamic, adLockOptimistic

'If rsSBRoverHCP.EOF = False Then
'strSBRPPO = rsSBRoverHCP!outbound_ppo_code
'iSBRoverHCP = 1    ' set flag'

'End If
'rsSBRoverHCP.Close
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set Eldorado1.[prov id] = Eldorado1.New_Key "
    'x = ExecuteSQL(SQL, rscol, rsmodal)
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
 SQL = "alter table " & STRCLIENT_CODE & ".dbo.Eldorado1 Drop column New_Key"
            x = ExecuteSQL2(SQL, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = " & _
'          "Replace(Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'A', 'G'), 'B', '1'), 'C', 'O'), 'D', '2'), 'E', '4'), 'F', 'Z'), 'G', 'M'), 'H', '0'), 'I', 'K'), 'J', 'P'), 'K', 'B')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'A', 'G'), 'B', '1'), 'C', 'O'), 'D', '2'), 'E', '4'), 'F', 'Z'), 'G', 'M'), 'H', '0'), 'I', 'K'), 'J', 'P'), 'K', 'B'), 'L', '8'), 'M', 'I'), 'N', '9'), 'O', 'U'), 'P', 'V'), 'Q', 'J'), 'R', '6'), 'S', 'N'), 'T', '3'), 'U', 'C'), 'V', 'L'), 'W', '7'), 'X', 'H'), 'Y', 'Q'), 'Z', '5'), '0', 'X'), '1', 'W'), '2', 'E'), '3', 'R'), '4', 'T'), '5', 'Y'), '6', 'A'), '7', 'S'), '8', 'D'), '9', 'F')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'Stop
'stopstopstop




End If
'20220328

'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'A', 'G')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'B', '1')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'C', 'O')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'D', '2')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'E', '4')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'F', 'Z')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'G', 'M')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'H', '0')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'I', 'K')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'J', 'P')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'K', 'B')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'L', '8')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'M', 'I')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'N', '9')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'O', 'U')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'P', 'V')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'Q', 'J')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'R', '6')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'S', 'N')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'T', '3')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'U', 'C')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'V', 'L')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'W', '7')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'X', 'H')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'Y', 'Q')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], 'Z', '5')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '0', 'X')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '1', 'W')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '2', 'E')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '3', 'R')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '4', 'T')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '5', 'Y')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '6', 'A')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '7', 'S')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '8', 'D')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Eldorado1 set " & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID] = Replace(" & STRCLIENT_CODE & ".dbo.Eldorado1.[Prov ID], '9', 'F')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20150723

'20220322 - add the NPI2, which is the rendering
    'SQL = "alter table " & STRCLIENT_CODE & ".dbo.Eldorado1 add NPI2 varchar(10) "
    'x = ExecuteSQL2(SQL, spErr, sqlRow)

    Dim strExport As String
    rsfiles.Open "" & STRCLIENT_CODE & ".dbo.Eldorado1", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set objFS = fs.OpenTextFile(strFILE, ForWriting, True, 0)
    Do Until rsfiles.EOF
    'start here
    ' I don't know if we need office_sent or FAC_NAME
    'Left(rsfiles!Office_Sent & Space(30), 30) & _

'        oConnection.ConnectionProperties("Column Names") = "Fac_Name,Last Name,First Name,
'   Middle Init,Suffix,Title,Degree,Addr1,Addr2,City,State,Zip,Zip+4,County,
'Phone,Spec1,Spec2,Spec3,TIN,1099s,Prov Type,Status,Off/Hos,Comment1,Input,Output,
'Medicare,Prov Id,PPO,Eff Date,Trm Date,Pricing,Procedure Panel,Fee Schedule,Dis Type,Dis Rate,
'PCP Status,Referreal Status,Witthold Type,Witthoild Amt,PPO ID,Auto Exception,OCN Matrix,Client Id,
'Bill Seq,Bill Name,Bill Addr1,Bill Addr2,Bill City,Bill State,Bill Zip,Location,Contract,
'Contract Style,AKA,HCRA NY,HCRA NY Eff Date,HCRA MA,HCRA MA Eff Date,MIsc13 (Contract part 2)"
'        oConnection.ConnectionProperties("Column Lengths") = "40,15,15,1,6,5,5,30,30,25,2,5,4,20,10,
'3,3,3,9,1,1,1,1,60,1,1,
'12,20,5,8,8,1,1,6,1,7,1,1,1,8,20,1,5,3,
'2,40,30,30,15,2,10,3,7,1,40,1,8,1,8,5"

strExport = Left(rsfiles!Fac_Name & Space(40), 40) & _
            Left(rsfiles![Last Name] & Space(15), 15) & _
            Left(rsfiles![First Name] & Space(15), 15) & _
            Left(rsfiles![Middle Init] & Space(1), 1) & _
            Left(rsfiles![Suffix] & Space(6), 6) & _
            Left(rsfiles![Title] & Space(5), 5) & _
            Left(rsfiles!Degree & Space(5), 5) & _
            Left(rsfiles!Addr1 & Space(30), 30) & _
            Left(rsfiles!Addr2 & Space(30), 30) & _
            Left(rsfiles!city & Space(25), 25) & _
            Left(rsfiles!State & Space(2), 2) & _
            Left(rsfiles!Zip & Space(5), 5) & _
            Left(rsfiles![Zip+4] & Space(4), 4) & _
            Left(rsfiles!County & Space(20), 20) & _
            Left(rsfiles!Phone & Space(10), 10) & _
            Left(rsfiles!Spec1 & Space(3), 3) & _
            Left(rsfiles!Spec2 & Space(3), 3) & _
            Left(rsfiles!Spec3 & Space(3), 3) & _
            Left(rsfiles![TIN] & Space(9), 9) & _
            Left(rsfiles![1099s] & Space(1), 1) & _
            Left(rsfiles![Prov Type] & Space(1), 1) & _
            Left(rsfiles!Status & Space(1), 1) & _
            Left(rsfiles![Off/Hos] & Space(1), 1) & _
            Left(rsfiles!Comment1 & Space(60), 60) & _
            Left(rsfiles!input & Space(1), 1)

        'djs - 20090827 took out "Left(rsfiles!Alch_Table & Space(6), 6) & _"
        'which was directly below [Fee Schedule]
        'end djs - 20090827

        strExport = strExport & Left(rsfiles![output] & Space(1), 1) & _
            Left(rsfiles!Medicare & Space(12), 12) & _
            Left(rsfiles![Prov Id] & Space(20), 20) & _
            Left(rsfiles!PPO & Space(5), 5) & _
            Left(rsfiles![Eff Date] & Space(8), 8) & _
            Left(rsfiles![Trm Date] & Space(8), 8) & _
            Left(rsfiles!Pricing & Space(1), 1) & _
            Left(rsfiles![Procedure Panel] & Space(1), 1) & _
            Left(rsfiles![Fee Schedule] & Space(6), 6) & _
            Left(rsfiles![Dis Type] & Space(1), 1) & _
            Left(rsfiles![Dis Rate] & Space(7), 7) & _
            Left(rsfiles![PCP Status] & Space(1), 1) & _
            Left(rsfiles![Referreal Status] & Space(1), 1) & _
            Left(rsfiles![Witthold Type] & Space(1), 1) & _
            Left(rsfiles![Witthoild Amt] & Space(8), 8) & _
            Left(rsfiles![PPO ID] & Space(20), 20) & _
            Left(rsfiles![Auto Exception] & Space(1), 1) & _
            Left(rsfiles![OCN Matrix] & Space(5), 5) & _
            Left(rsfiles![Client Id] & Space(3), 3) & _
            Left(rsfiles![Bill Seq] & Space(2), 2) & _
            Left(rsfiles![Bill Name] & Space(40), 40) & _
            Left(rsfiles![Bill Addr1] & Space(30), 30) & _
            Left(rsfiles![Bill Addr2] & Space(30), 30) & _
            Left(rsfiles![Bill City] & Space(15), 15)


        strExport = strExport & Left(rsfiles![Bill State] & Space(2), 2) & _
            Left(rsfiles![Bill Zip] & Space(10), 10) & _
            Left(rsfiles!Location & Space(3), 3) & _
            Left(rsfiles!Contract & Space(7), 7) & _
            Left(rsfiles![Contract Style] & Space(1), 1)

        strExport = strExport & Left(rsfiles![AKA] & Space(40), 40) & _
            Left(rsfiles![HCRA NY] & Space(1), 1) & _
            Left(rsfiles![HCRA NY Eff Date] & Space(8), 8) & _
            Left(rsfiles![HCRA MA] & Space(1), 1) & _
            Left(rsfiles![HCRA MA Eff Date] & Space(8), 8) & _
            Left(rsfiles![MIsc13 (Contract part 2)] & Space(5), 5) & _
            Left(rsfiles!Pay_To & Space(8), 8) & _
            Left(rsfiles!NPI & Space(10), 10)
            
        '20220323 - adding our second NPI
        strExport = strExport & Left(rsfiles!NPI2 & Space(10), 10)

            'Right(Space(11) & Format(rsfiles!Fee_Schedule_CPT_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Prof_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Tech_Amount, "0.000"), 11) & _
            'Space(60) & Space(71)
        'stop here
        Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close
    Set objFS = Nothing
    
    '20220328 - we are keeping this column in there
    'SQL = "alter table " & STRCLIENT_CODE & ".dbo.Eldorado1 drop column NPI2 "
    'x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    'MsgBox "Finished Exporting " & Dir1.Path & "\feecap_085_BEE.txt", vbExclamation
    'Screen_Message "Done"
End Function


Function Export_Luminx()
Dim objFS
Dim fs As New FileSystemObject
Dim rsfiles As New ADODB.Recordset
    Dim strExport As String
    rsfiles.Open "" & STRCLIENT_CODE & ".dbo.Luminx1", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set objFS = fs.OpenTextFile(strFILE, ForWriting, True, 0)
    Do Until rsfiles.EOF
    'start here
    ' I don't know if we need office_sent or FAC_NAME
    'Left(rsfiles!Office_Sent & Space(30), 30) & _

        strExport = Left(rsfiles!PPO & Space(8), 8) & _
            Left(rsfiles!TIN & Space(9), 9) & _
            Left(rsfiles!Tax_Type & Space(1), 1) & _
            Left(rsfiles![Eff Date] & Space(8), 8) & _
            Left(rsfiles![Trm Date] & Space(8), 8) & _
            Left(rsfiles!Fac_Name & Space(30), 30) & _
            Left(rsfiles!Addr1 & Space(30), 30) & _
            Left(rsfiles!Addr2 & Space(30), 30) & _
            Left(rsfiles!city & Space(20), 20) & _
            Left(rsfiles!State & Space(2), 2) & _
            Left(rsfiles!Zip & Space(5), 5) & _
            Left(rsfiles![Zip+4] & Space(4), 4) & _
            Left(rsfiles!County & Space(12), 12) & _
            Left(rsfiles!PTE_Contact & Space(30), 30) & _
            Left(rsfiles!Phone & Space(17), 17) & _
            Left(rsfiles!pte_type & Space(2), 2) & _
            Left(rsfiles!Spec1 & Space(2), 2) & _
            Left(rsfiles![Prov Id] & Space(20), 20) & _
            Left(rsfiles!TNN_Flg & Space(1), 1) & _
            Left(rsfiles!XAddr1 & Space(30), 30) & _
            Left(rsfiles!XAddr2 & Space(30), 30) & _
            Left(rsfiles!XCity & Space(20), 20) & _
            Left(rsfiles!XState & Space(2), 2) & _
            Left(rsfiles!XZP4 & Space(5), 5)

        'djs - 20090827 took out "Left(rsfiles!Alch_Table & Space(6), 6) & _"
        'which was directly below [Fee Schedule]
        'end djs - 20090827

        strExport = strExport & Left(rsfiles![XZP4+4] & Space(4), 4) & _
            Left(rsfiles!XPhone & Space(17), 17) & _
            Left(rsfiles!XName1 & Space(40), 40) & _
            Left(rsfiles!XName2 & Space(40), 40) & _
            Left(rsfiles!pay_grp & Space(1), 1) & _
            Left(rsfiles!pay_grp_id & Space(9), 9) & _
            Left(rsfiles!pay_grp_lc & Space(3), 3) & _
            Left(rsfiles!upd_py_grp & Space(1), 1) & _
            Left(rsfiles!Conschek & Space(1), 1) & _
            Left(rsfiles!Alt_Table & Space(1), 1) & _
            Left(rsfiles!Meth_Code & Space(2), 2) & _
            Left(rsfiles![Fee Schedule] & Space(6), 6) & _
            Left(rsfiles!Alch_TBPR & Space(3), 3) & _
            Left(rsfiles!Cvfactab & Space(6), 6) & _
            Left(rsfiles!Pay_Code & Space(16), 16) & _
            Left(rsfiles!Assoc_Val & Space(104), 104) & _
            Left(rsfiles!PL_Serv & Space(8), 8) & _
            Left(rsfiles![First Name] & Space(25), 25) & _
            Left(rsfiles![Last Name] & Space(35), 35) & _
            Left(rsfiles![Middle Init] & Space(25), 25) & _
            Left(rsfiles!Lock_FL & Space(1), 1) & _
            Left(rsfiles!OV_Stat & Space(2), 2) & _
            Left(rsfiles!manadj & Space(1), 1) & _
            Left(rsfiles!alrtcd & Space(2), 2)


        strExport = strExport & Left(rsfiles![Office_Sent] & Space(30), 30) & _
            Left(rsfiles!Prc_Zip & Space(5), 5) & _
            Left(rsfiles!Npinum & Space(10), 10) & _
            Left(rsfiles!Npitrm & Space(8), 8)


            'Right(Space(11) & Format(rsfiles!Fee_Schedule_CPT_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Prof_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Tech_Amount, "0.000"), 11) & _
            'Space(60) & Space(71)
        'stop here
        Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close
    Set objFS = Nothing
    'MsgBox "Finished Exporting " & Dir1.Path & "\feecap_085_BEE.txt", vbExclamation
    'Screen_Message "Done"
End Function
Function Export_Luminx_Expanded()
Dim objFS
Dim fs As New FileSystemObject
Dim rsfiles As New ADODB.Recordset
    Dim strExport As String
    Dim SQL As String
    '20140513 - updated from this:
    'rsfiles.Open "Luminx1", shConn, adOpenStatic, adLockOptimistic

'20150427
'20230203 - added Lucent_TN to this
'20230203 - removed Lucent_TN from this
If UCase(STRCLIENT_CODE) = "ALX_CYP053" Or UCase(STRCLIENT_CODE) = "ACS158" Then 'Or UCase(STRCLIENT_CODE) = "LUCENT_TN" Then
SQL = "Update " & STRCLIENT_CODE & ".dbo.Luminx1 set Office_Sent = Fac_Name where (Fac_Name is not null and len(ltrim(rtrim(Fac_Name))) > 0)"
x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20150427 end

'20140710 - need to dedup Luminx1, then copy back
If UCase(STRCLIENT_CODE) = "ACS158" Then
'Dim SQL As String

SQL = "truncate table " & STRCLIENT_CODE & ".dbo.Luminx_deduped "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Luminx_deduped " & _
            "Select * FROM " & STRCLIENT_CODE & ".dbo.Luminx1 "
            x = ExecuteSQL2(SQL, spErr, sqlRow)

            '20131115
                If spErr Like "*Duplicate key was ignored*" Then
                spErr = ""
                End If

SQL = "truncate table " & STRCLIENT_CODE & ".dbo.Luminx1 "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Luminx1 " & _
            "Select * FROM " & STRCLIENT_CODE & ".dbo.Luminx_deduped "
            x = ExecuteSQL2(SQL, spErr, sqlRow)

End If

'20140819 - get the right count
SQL = "Select count([Prov Id]) FROM " & STRCLIENT_CODE & ".dbo.Luminx1"
       x = ExecuteSQL(SQL, rscol, rsmodal)
       cntOutbound = Trim(rscol(0, 0))
'20140819 - end

    rsfiles.Open "" & STRCLIENT_CODE & ".dbo.Luminx1", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set objFS = fs.OpenTextFile(strFILE, ForWriting, True, 0)
    Do Until rsfiles.EOF
    'start here
    ' I don't know if we need office_sent or FAC_NAME
    'Left(rsfiles!Office_Sent & Space(30), 30) & _

'20150324 - testing the % sign in A1
'Left(rsfiles!Addr1 & Space(30), 30) & _
'Left(rsfiles!Addr2 & Space(30), 30) &

        strExport = Left(rsfiles!PPO & Space(8), 8) & _
            Left(rsfiles!TIN & Space(9), 9) & _
            Left(rsfiles!Tax_Type & Space(1), 1) & _
            Left(rsfiles![Eff Date] & Space(8), 8) & _
            Left(rsfiles![Trm Date] & Space(8), 8) & _
            Left(rsfiles!Office_Sent & Space(30), 30) & _
            Left(rsfiles!Addr1 & Space(26), 26) & _
            Left("%" & Space(4), 4) & _
            Left(rsfiles!Addr2 & Space(30), 30) & _
            Left(rsfiles!city & Space(20), 20) & _
            Left(rsfiles!State & Space(2), 2) & _
            Left(rsfiles!Zip & Space(5), 5) & _
            Left(rsfiles![Zip+4] & Space(4), 4) & _
            Left(rsfiles!County & Space(12), 12) & _
            Left(rsfiles!PTE_Contact & Space(30), 30) & _
            Left(rsfiles!Phone & Space(17), 17) & _
            Left(rsfiles!pte_type & Space(2), 2) & _
            Left(rsfiles!Spec1 & Space(2), 2) & _
            Left(rsfiles![Prov Id] & Space(20), 20) & _
            Left(rsfiles!TNN_Flg & Space(1), 1) & _
            Left(rsfiles!XAddr1 & Space(30), 30) & _
            Left(rsfiles!XAddr2 & Space(30), 30) & _
            Left(rsfiles!XCity & Space(20), 20) & _
            Left(rsfiles!XState & Space(2), 2) & _
            Left(rsfiles!XZP4 & Space(5), 5)

        'djs - 20090827 took out "Left(rsfiles!Alch_Table & Space(6), 6) & _"
        'which was directly below [Fee Schedule]
        'end djs - 20090827

        strExport = strExport & Left(rsfiles![XZP4+4] & Space(4), 4) & _
            Left(rsfiles!XPhone & Space(17), 17) & _
            Left(rsfiles!XName1 & Space(40), 40) & _
            Left(rsfiles!XName2 & Space(40), 40) & _
            Left(rsfiles!pay_grp & Space(1), 1) & _
            Left(rsfiles!pay_grp_id & Space(9), 9) & _
            Left(rsfiles!pay_grp_lc & Space(3), 3) & _
            Left(rsfiles!upd_py_grp & Space(1), 1) & _
            Left(rsfiles!Conschek & Space(1), 1) & _
            Left(rsfiles!Alt_Table & Space(1), 1) & _
            Left(rsfiles!Meth_Code & Space(2), 2) & _
            Left(rsfiles![Fee Schedule] & Space(6), 6) & _
            Left(rsfiles!Alch_TBPR & Space(3), 3) & _
            Left(rsfiles!Cvfactab & Space(6), 6) & _
            Left(rsfiles!Pay_Code & Space(16), 16) & _
            Left(rsfiles!Assoc_Val & Space(104), 104) & _
            Left(rsfiles!PL_Serv & Space(8), 8) & _
            Left(rsfiles![First Name] & Space(25), 25) & _
            Left(rsfiles![Last Name] & Space(35), 35) & _
            Left(rsfiles![Middle Init] & Space(25), 25) & _
            Left(rsfiles!Lock_FL & Space(1), 1) & _
            Left(rsfiles!OV_Stat & Space(2), 2) & _
            Left(rsfiles!manadj & Space(1), 1) & _
            Left(rsfiles!alrtcd & Space(2), 2)


        strExport = strExport & Left(rsfiles![Fac_Nam] & Space(30), 30) & _
            Left(rsfiles!Prc_Zip & Space(5), 5) & _
            Left(rsfiles!Npinum & Space(10), 10) & _
            Left(rsfiles!Npitrm & Space(8), 8) & _
            Left(rsfiles!PTEWHFLAG & Space(1), 1) & _
            Left(rsfiles!PTEWHPERC & Space(5), 5) & _
            Left(rsfiles!PTEWHFDE & Space(6), 6) & _
            Left(rsfiles!PTEWHGLAC & Space(12), 12) & _
            Left(rsfiles!PTESPPROV & Space(12), 12) & _
            Left(rsfiles!PTEWHBASE & Space(1), 1) & _
            Left(rsfiles!PTELICNST & Space(2), 2) & _
            Left(rsfiles!PTELICNBR & Space(15), 15)



            'Right(Space(11) & Format(rsfiles!Fee_Schedule_CPT_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Prof_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Tech_Amount, "0.000"), 11) & _
            'Space(60) & Space(71)
        'stop here
        Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close
    Set objFS = Nothing
    'MsgBox "Finished Exporting " & Dir1.Path & "\feecap_085_BEE.txt", vbExclamation
    'Screen_Message "Done"
End Function

Function Export_Luminx_Expanded_2()
Dim objFS
Dim fs As New FileSystemObject
Dim rsfiles As New ADODB.Recordset
    Dim strExport As String
    '20140513 - updated from this:
    'rsfiles.Open "Luminx1", shConn, adOpenStatic, adLockOptimistic

    rsfiles.Open "" & STRCLIENT_CODE & ".dbo.Luminx1", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set objFS = fs.OpenTextFile(strFILE, ForWriting, True, 0)
    Do Until rsfiles.EOF
    'start here
    ' I don't know if we need office_sent or FAC_NAME
    'Left(rsfiles!Office_Sent & Space(30), 30) & _

        strExport = Left(rsfiles!PPO & Space(8), 8) & _
            Left(rsfiles!TIN & Space(9), 9) & _
            Left(rsfiles!Tax_Type & Space(1), 1) & _
            Left(rsfiles![Eff Date] & Space(8), 8) & _
            Left(rsfiles![Trm Date] & Space(8), 8) & _
            Left(rsfiles!Fac_Name & Space(30), 30) & _
            Left(rsfiles!Addr1 & Space(26), 26) & _
            Left("%" & Space(4), 4) & _
            Left(rsfiles!Addr2 & Space(30), 30) & _
            Left(rsfiles!city & Space(20), 20) & _
            Left(rsfiles!State & Space(2), 2) & _
            Left(rsfiles!Zip & Space(5), 5) & _
            Left(rsfiles![Zip+4] & Space(4), 4) & _
            Left(rsfiles!County & Space(12), 12) & _
            Left(rsfiles!PTE_Contact & Space(30), 30) & _
            Left(rsfiles!Phone & Space(17), 17) & _
            Left(rsfiles!pte_type & Space(2), 2) & _
            Left(rsfiles!Spec1 & Space(2), 2) & _
            Left(rsfiles![Prov Id] & Space(20), 20) & _
            Left(rsfiles!TNN_Flg & Space(1), 1) & _
            Left(rsfiles!XAddr1 & Space(30), 30) & _
            Left(rsfiles!XAddr2 & Space(30), 30) & _
            Left(rsfiles!XCity & Space(20), 20) & _
            Left(rsfiles!XState & Space(2), 2) & _
            Left(rsfiles!XZP4 & Space(5), 5)

        'djs - 20090827 took out "Left(rsfiles!Alch_Table & Space(6), 6) & _"
        'which was directly below [Fee Schedule]
        'end djs - 20090827

        strExport = strExport & Left(rsfiles![XZP4+4] & Space(4), 4) & _
            Left(rsfiles!XPhone & Space(17), 17) & _
            Left(rsfiles!XName1 & Space(40), 40) & _
            Left(rsfiles!XName2 & Space(40), 40) & _
            Left(rsfiles!pay_grp & Space(1), 1) & _
            Left(rsfiles!pay_grp_id & Space(9), 9) & _
            Left(rsfiles!pay_grp_lc & Space(3), 3) & _
            Left(rsfiles!upd_py_grp & Space(1), 1) & _
            Left(rsfiles!Conschek & Space(1), 1) & _
            Left(rsfiles!Alt_Table & Space(1), 1) & _
            Left(rsfiles!Meth_Code & Space(2), 2) & _
            Left(rsfiles![Fee Schedule] & Space(6), 6) & _
            Left(rsfiles!Alch_TBPR & Space(3), 3) & _
            Left(rsfiles!Cvfactab & Space(6), 6) & _
            Left(rsfiles!Pay_Code & Space(16), 16) & _
            Left(rsfiles!Assoc_Val & Space(104), 104) & _
            Left(rsfiles!PL_Serv & Space(8), 8) & _
            Left(rsfiles![First Name] & Space(25), 25) & _
            Left(rsfiles![Last Name] & Space(35), 35) & _
            Left(rsfiles![Middle Init] & Space(25), 25) & _
            Left(rsfiles!Lock_FL & Space(1), 1) & _
            Left(rsfiles!OV_Stat & Space(2), 2) & _
            Left(rsfiles!manadj & Space(1), 1) & _
            Left(rsfiles!alrtcd & Space(2), 2)


        strExport = strExport & Left(rsfiles![Fac_Nam] & Space(30), 30) & _
            Left(rsfiles!Prc_Zip & Space(5), 5) & _
            Left(rsfiles!Npinum & Space(10), 10) & _
            Left(rsfiles!Npitrm & Space(8), 8) & _
            Left(rsfiles!PTEWHFLAG & Space(1), 1) & _
            Left(rsfiles!PTEWHPERC & Space(5), 5) & _
            Left(rsfiles!PTEWHFDE & Space(6), 6) & _
            Left(rsfiles!PTEWHGLAC & Space(12), 12) & _
            Left(rsfiles!PTESPPROV & Space(12), 12) & _
            Left(rsfiles!PTEWHBASE & Space(1), 1)

        '20140514 - adding in 6 additional fields
        'PTESMEFLG 1
        'PTESRCHST 2
        'PTESRCHRG 5
        'PTERPTTYP 1
        'PTPLHSERV 16
        'PTEFILLER 50
        'we dont have values for these, nor variables set, so just setting as spaces
        strExport = strExport & Left(Space(1), 1) & _
            Left(Space(2), 2) & _
            Left(Space(5), 5) & _
            Left(Space(1), 1) & _
            Left(Space(50), 50)
        '20140514 - end

        strExport = strExport & Left(rsfiles!PTELICNST & Space(2), 2) & _
            Left(rsfiles!PTELICNBR & Space(15), 15)

        '20140514 - need 2 additional fields (currently needed for Allegiance)
        'PTEALLTYP 1
        'PTEDEGREE 6
        strExport = strExport & Left(rsfiles!PTEALLTYP & Space(1), 1) & _
            Left(rsfiles!Degree & Space(6), 6) & _
            Left(Space(16), 16)





            'Right(Space(11) & Format(rsfiles!Fee_Schedule_CPT_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Prof_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Tech_Amount, "0.000"), 11) & _
            'Space(60) & Space(71)
        'stop here
        Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close
    Set objFS = Nothing
    'MsgBox "Finished Exporting " & Dir1.Path & "\feecap_085_BEE.txt", vbExclamation
    'Screen_Message "Done"
End Function
Function Export_Luminx_V4R1()
Dim objFS
Dim fs As New FileSystemObject
Dim rsfiles As New ADODB.Recordset
    Dim strExport As String
    '20140513 - updated from this:
    'rsfiles.Open "Luminx1", shConn, adOpenStatic, adLockOptimistic

'20150922
'20150916
'20150427

If UCase(STRCLIENT_CODE) = "ALX_CYP053" Or UCase(STRCLIENT_CODE) = "ACS158" Then
SQL = "Update " & STRCLIENT_CODE & ".dbo.Luminx1 set Office_Sent = Fac_Name where (Fac_Name is not null and len(ltrim(rtrim(Fac_Name))) > 0)"
x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20150427 end
'20150925

If UCase(STRCLIENT_CODE) = "ALX_CYP053" Then
SQL = "Update " & STRCLIENT_CODE & ".dbo.Luminx1 set Fac_Name = Office_Sent where (Office_Sent is not null and len(ltrim(rtrim(Office_Sent))) > 0)"
x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20230208 - adding Lucent_TN to this.
If UCase(STRCLIENT_CODE) = "LUCENT_TN" Or UCase(STRCLIENT_CODE) = "LUCENT_TN_TEST" Then
SQL = "Update " & STRCLIENT_CODE & ".dbo.Luminx1 set Fac_Nam = Office_Sent where (Office_Sent is not null and len(ltrim(rtrim(Office_Sent))) > 0)"
x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20150925

'20190128 - need to dedup Luminx1, then copy back
If UCase(STRCLIENT_CODE) = "NCAS142" Then
'Dim SQL As String

SQL = "truncate table " & STRCLIENT_CODE & ".dbo.Luminx1_deduped "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Luminx1_deduped " & _
            "Select * FROM " & STRCLIENT_CODE & ".dbo.Luminx1 "
            x = ExecuteSQL2(SQL, spErr, sqlRow)

            '20131115
                If spErr Like "*Duplicate key was ignored*" Then
                spErr = ""
                End If

SQL = "truncate table " & STRCLIENT_CODE & ".dbo.Luminx1 "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Luminx1 " & _
            "Select * FROM " & STRCLIENT_CODE & ".dbo.Luminx1_deduped "
            x = ExecuteSQL2(SQL, spErr, sqlRow)

End If


'20140819 - get the right count
SQL = "Select count([Prov Id]) FROM " & STRCLIENT_CODE & ".dbo.Luminx1"
       x = ExecuteSQL(SQL, rscol, rsmodal)
       cntOutbound = Trim(rscol(0, 0))
'20140819 - end

'20150916
'20150922

'20161025
'20160607 20160509 - we will want to do the Export_History here instead, this gets called after the other export.
strinfile = inputFile

'20190530 - start bli_key_xref logic
'            If UCase(flgUse_BLI_Key_Xref) = "Y" Then
'                mainQry = " update " & STRCLIENT_CODE & ".dbo.Luminx1 set [Prov ID] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.ident, " & _
'                " [client id] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.sub_tin " & _
'                " from " & _
'                " " & STRCLIENT_CODE & ".dbo.Luminx1 join " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref on (" & STRCLIENT_CODE & ".dbo.Luminx1.[Prov ID] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.BLI_ID) "
'            x = ExecuteSQL2(mainQry, spErr, sqlRow)
'
'            End If
'            '20190124 - added right 8 to the next line
'            'strkeyidentity = Right("00000000" & strkeyidentity, 8)
'            mainQry = " update " & STRCLIENT_CODE & ".dbo.Luminx1 set [Prov ID] = 'BLI' + right('00000000' + [Prov ID],8) where len([Prov ID]) < 9"
'            'mainQry = " update " & STRCLIENT_CODE & ".dbo.Eldorado1 set [Prov ID] = 'BLI' + [Prov ID] "
'            x = ExecuteSQL2(mainQry, spErr, sqlRow)
'            End If
'20190530 - end

'20200821 - we want a flag that says to not send effective and terms on nonPar entries
'flgNonParNoEffNoTerm
If flgNonParNoEffNoTerm = "Y" Then
    mainQry = "update " & STRCLIENT_CODE & ".[dbo].Luminx1 set " & _
              "[Eff Date] = '', [Trm Date] = '' where ltrim(rtrim(PPO)) = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20200821 - end

'20200827 - start get our x-ref value
'20170831 - flgUse_BLI_Key_Xref logic

'20230213 - need special Lucent_TN export that does thorough key match
If UCase(STRCLIENT_CODE) = "LUCENT_TN" Or UCase(STRCLIENT_CODE) = "LUCENT_TN_TEST" Or UCase(STRCLIENT_CODE) = "ARRAYHEALTH" Then
'    mainQry = "update a set [prov id] = x.ident from " & STRCLIENT_CODE & ".dbo.Luminx1 a " & _
'          "join " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref x on a.[prov id] = x.bli_id "
'        If flgNewRecsWithDifferentTinGetIdentityKey = "Y" Then
'            mainQry = mainQry + " and a.[TIN] = x.[85_SSN_TIN] "
'        End If
'                If flgNewRecsWithDifferentNPIGetIdentityKey = "Y" Then
'            '20220725
'            If UCase(flgOnly82NPIOnPhys) = "Y" Then
'                mainQry = mainQry + " and a.[85_NPI] = x.[NPI] "
'            Else
'                mainQry = mainQry + " and a.[NPInum] = x.[NPI] "
'            End If
'        End If
'
'        If flgNewRecsWithDifferentOfficeGetIdentityKey = "Y" Then
'            mainQry = mainQry + " and a.[Fac_Nam] = x.[BLI_Office_Key] "
'        End If
'
'        If flgExportBothNPIs = "Y" Then
'            mainQry = mainQry + " and a.[82_NPI] = x.[NPI2] "
'        End If
'        '20220612 - end if
'
'        x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
    '20230301 - had the len set as 8 instead of 9
        mainQry = " update " & STRCLIENT_CODE & ".dbo.Luminx1 set [Prov ID] = 'BLI' + right('000000000' + [BLI_Private_key],9) where len([BLI_Private_key]) < 10"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
Else
            If UCase(flgUse_BLI_Key_Xref) = "Y" Or flg_New_Keys_Get_Xref = "Y" Then
            mainQry = " update " & STRCLIENT_CODE & ".dbo.Luminx1 set [Prov ID] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.ident, " & _
            " [client id] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.sub_tin " & _
            " from " & _
            " " & STRCLIENT_CODE & ".dbo.Luminx1 join " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref on (" & STRCLIENT_CODE & ".dbo.Luminx1.[Prov ID] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.BLI_ID) where " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.in_file <> 'pre_existing_record'"
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
            '20200520 - we need to allow Shasta Admin to go out with BLI plus 9 numbers
            'If UCase(STRCLIENT_CODE) = "SHASTAADMIN" Then
            '    mainQry = " update " & STRCLIENT_CODE & ".dbo.Eldorado1 set [Prov ID] = 'BLI' + right('000000000' + [Prov ID],9) "
            'Else
                'mainQry = " update " & STRCLIENT_CODE & ".dbo.Eldorado1 set [Prov ID] = 'BLI' + [Prov ID] "
                mainQry = " update " & STRCLIENT_CODE & ".dbo.Luminx1 set [Prov ID] = 'BLI' + right('00000000' + [Prov ID],8) where len([Prov ID]) < 9"

            'End If
            
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
            '20170831 - flgUse_BLI_Key_Xref logic end

'20200827 - end
'20200826 - are we getting our x-ref'd key value?
End If
'20230213 - ending if

mainQry = "insert into " & STRCLIENT_CODE & ".[dbo].[Export_History]( " & _
          "Fac_Name,[Last Name],[First Name],[Middle Init],Degree,Addr1,Addr2,City,State,Zip,[Zip+4],County,Phone,Spec1,TIN,[Prov Type],[Off/Hos],Medicare,[Prov Id],PPO,[Eff Date],[Trm Date],Pricing,[Procedure Panel]," & _
          "[Fee Schedule],[Dis Type],[Dis Rate],[PCP Status],[Referreal Status],[Witthold Type],[Witthoild Amt],[PPO ID],[Auto Exception],[OCN Matrix],[Client Id],[Bill Seq],[Bill Name],[Bill Addr1],[Bill Addr2],[Bill City]," & _
          "[Bill State],[Bill Zip],Location,Contract,[Contract Style],AKA,[HCRA NY],[HCRA NY Eff Date],[HCRA MA],[HCRA MA Eff Date],[MIsc13 (Contract part 2)],NPI,Tax_Type,PTE_Type,PTE_Contact,TNN_Flg,XAddr1,XAddr2,XCity, " & _
          "XState,XZP4,[XZP4+4],XPhone,XName1,XName2,Pay_Grp,Pay_Grp_Id,Pay_Grp_Lc,Upd_PY_Grp,Conschek,Alt_Table,Meth_Code,Alch_Table,Alch_TBPR,Cvfactab,Pay_Code,Assoc_Val,PL_Serv,Lock_FL,OV_Stat,Manadj,Alrtcd,Fac_Nam,Prc_Zip, " & _
          "Npinum , Npitrm, Office_Sent, Spec_Match_Step, PTEWHFLAG, PTEWHPERC, PTEWHFDE, PTEWHGLAC, PTESPPROV, PTEWHBASE, PTELICNST, PTELICNBR, PTEALLTYP, PTETAXONM, in_file, Add_Date )" & _
          "Select Fac_Name,[Last Name],[First Name],[Middle Init],Degree,Addr1,Addr2,City,State,Zip,[Zip+4],County,Phone,Spec1,TIN,[Prov Type],[Off/Hos],Medicare,[Prov Id],PPO,[Eff Date],[Trm Date],Pricing,[Procedure Panel]," & _
          "[Fee Schedule],[Dis Type],[Dis Rate],[PCP Status],[Referreal Status],[Witthold Type],[Witthoild Amt],[PPO ID],[Auto Exception],[OCN Matrix],[Client Id],[Bill Seq],[Bill Name],[Bill Addr1],[Bill Addr2],[Bill City]," & _
          "[Bill State],[Bill Zip],Location,Contract,[Contract Style],AKA,[HCRA NY],[HCRA NY Eff Date],[HCRA MA],[HCRA MA Eff Date],[MIsc13 (Contract part 2)],NPI,Tax_Type,PTE_Type,PTE_Contact,TNN_Flg,XAddr1,XAddr2,XCity, " & _
          "XState,XZP4,[XZP4+4],XPhone,XName1,XName2,Pay_Grp,Pay_Grp_Id,Pay_Grp_Lc,Upd_PY_Grp,Conschek,Alt_Table,Meth_Code,Alch_Table,Alch_TBPR,Cvfactab,Pay_Code,Assoc_Val,PL_Serv,Lock_FL,OV_Stat,Manadj,Alrtcd,Fac_Nam,Prc_Zip, " & _
          "Npinum , Npitrm, Office_Sent, Spec_Match_Step, PTEWHFLAG, PTEWHPERC, PTEWHFDE, PTEWHGLAC, PTESPPROV, PTEWHBASE, PTELICNST, PTELICNBR, PTEALLTYP, PTETAXONM, '" & strinfile & "', getdate() " & _
          "from " & STRCLIENT_CODE & ".[dbo].Luminx1 "
          
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20160607 20160509 - end Export_History here instead, this gets called after the other export.

'20161025

'20150601 - from Export_Luminx_Expanded_3 for Advantek
If UCase(STRCLIENT_CODE) = "ADVANTEK" Then

'we will update these fields
'shConn.Execute "CREATE VIEW [dbo].[View_edi_providers_" & STRCLIENT_CODE & "] AS " & _
            "SELECT [85_SSN_TIN] as TIN " & _
            "From " & STRCLIENT_CODE & ".[dbo].EDI_Providers " & _
            "GROUP BY [85_SSN_TIN] "
            
'20150418 - commenting out the C TIN 001 logic for Advantek.
'mainQry = "update " & STRCLIENT_CODE & ".dbo.luminx1 " & _
          "set Pay_Grp = 'C', " & _
          "Pay_Grp_Id = TIN, " & _
          "Pay_Grp_Lc = '001', Spec1 = 'VN', PTE_Type = 'VN', ALRTCD = 'G2', MANADJ = 'Y' " & _
          "where TIN not in (select isnull(tin,space(0)) from " & STRCLIENT_CODE & ".dbo.Advantek_TIN) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20150418 - end commenting out.

            'Left(rsfiles!Pay_Grp & Space(1), 1) & _
            'Left(rsfiles!Pay_Grp_Id & Space(9), 9) & _
            'Left(rsfiles!Pay_Grp_Lc & Space(3), 3)

'20150413 - copy new tins into table Export_Advantek_Tin
mainQry = "truncate table " & STRCLIENT_CODE & ".dbo.Export_Advantek_TIN "
          x = ExecuteSQL2(mainQry, spErr, sqlRow)
          
mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Export_Advantek_TIN " & _
          "select distinct(TIN) from " & STRCLIENT_CODE & ".dbo.luminx1 " & _
          "where TIN not in (select isnull(tin,space(0)) from " & STRCLIENT_CODE & ".dbo.Advantek_TIN) "

          x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20150413 - end
shConn.Execute "DROP VIEW [dbo].[View_edi_providers_" & STRCLIENT_CODE & "]"

End If
'20150601 - end
    rsfiles.Open "" & STRCLIENT_CODE & ".dbo.Luminx1", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set objFS = fs.OpenTextFile(strFILE, ForWriting, True, 0)
    Do Until rsfiles.EOF
    'start here
    ' I don't know if we need office_sent or FAC_NAME
    'Left(rsfiles!Office_Sent & Space(30), 30) & _

'20220729 - added from Advantek program:
'20150803: do the default settings here
'20150803: if advantek:
    If UCase(STRCLIENT_CODE) = "ADVANTEK" Then

        SQLppo = "SELECT TIN from " & STRCLIENT_CODE & ".dbo.Advantek_TIN where TIN = '" & rsfiles!TIN & "'  "
        'SQLppo = "SELECT Client_code, specCode, DefaultPPO, isnull(Client_No_82_Names,space(0)), isnull(PPO_from_HCP,space(0)), isnull(CN1_PPO,space(0)), isnull(PPO_from_SBR,space(0)), isnull(PPO_Routing,space(0)), isnull(Name_as_Office,space(0)), isnull(Create_Dup_Office_Rec,space(0)), isnull(Tin_No_Master_Rec,space(0)), isnull(Provider_Spec_Split,space(0)), isnull(Create_999,space(0)), isnull([999_IK5],space(0)), isnull(Beg_Of_Key,space(0)), isnull(No_1099,space(0)), isnull(Beg_Of_Key_PPO,space(0)), isnull(Tin_Xref,space(0)),                            isnull(Prepend_PRV,space(0)), isnull(Prepend_BLI,space(0)), isnull(Place_Of_Service_Lookup,space(0)) from Client_Xref where SOURCE = " & "'" & Trim(strNSub_ID_Code40) & "'" & " AND Sub_ID_Code = " & "'" & Trim(strNSub_ID_Code) & "'"

        checkret = ExecuteSQL(SQLppo, rscol, rsmodal)
        'If checkret = 1 And rsfiles![First Name] = "" Then
        'Stop
        If checkret = 1 And rsfiles![First Name] = "" Then
        '20200609
        'If rsfiles!TIN <> "770465765" And rsfiles!TIN <> "951691313" Then
        SQLppo = "SELECT TIN from " & STRCLIENT_CODE & ".dbo.Tins_no_alter_on_export where TIN = '" & rsfiles!TIN & "'  "
        checkret = ExecuteSQL(SQLppo, rscol, rsmodal)
        If checkret = 1 Then
            'If strThisTin not in (select TIN from " & STRCLIENT_CODE & ".dbo.Tins_no_alter_on_export) Then
            'what do we care, we have the tins already
            rsfiles!pay_grp = "C"
            rsfiles!pay_grp_id = rsfiles!TIN
            rsfiles!pay_grp_lc = "001"
        End If
        '20160126 - we only want to assign VNVN on recs that are not UB
        'per Raquel Tanes email on 20160125.
    
        If Left(Right(GS_8, 5), 3) <> "223" And Left(Right(GS_8, 5), 3) <> "096" Then
            rsfiles!Spec1 = "VN"
            rsfiles!pte_type = "VN"
        End If
        rsfiles!alrtcd = "G2"
        rsfiles!manadj = "Y"
        '20160128 - we want to remove the G2 and and manadj to be N for Hospital (UB) claims only
        'per Raquel Tanes email on 20160127
        If Left(Right(GS_8, 5), 3) = "223" Or Left(Right(GS_8, 5), 3) = "096" Then
            rsfiles!alrtcd = "  " 'going with double space to ensure spacing.
            rsfiles!manadj = "N"
        End If
        'end 20160128
        '20150811 - need to update the pay group for 001 recs
        rsfiles!upd_py_grp = "Y"
    
        '20220801
        'mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Advantek_TIN " & _
            "select isnull(TIN,space(0)) from " & STRCLIENT_CODE & ".[dbo].[luminx1] where ltrim(rtrim([prov id])) = ltrim(rtrim('" & rsfiles![Prov ID] & "' )) "
        mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Advantek_TIN (" & _
               "TIN, in_file, add_date ) " & _
               "select isnull(TIN,space(0)), '" & inputFile & "', getdate() " & _
               "from " & STRCLIENT_CODE & ".[dbo].[luminx1] where ltrim(rtrim([prov id])) = ltrim(rtrim('" & rsfiles![Prov Id] & "' )) "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
          
    End If
End If
'20150803: end

'20200611 - if we are setting upd_py_grp to a "Y" for 001's then we need to do this since we have our special logic in our new tables:
    '20150811 - need to update the pay group for 001 recs
    If rsfiles!pay_grp_lc = "001" Then
        rsfiles!upd_py_grp = "Y"
    End If
'2020611

'20150916
'20220729 - done adding from Advantek program.

        strExport = Left(rsfiles!PPO & Space(8), 8) & _
            Left(rsfiles!TIN & Space(9), 9) & _
            Left(rsfiles!Tax_Type & Space(1), 1) & _
            Left(rsfiles![Eff Date] & Space(8), 8) & _
            Left(rsfiles![Trm Date] & Space(8), 8) & _
            Left(rsfiles!Fac_Name & Space(30), 30) & _
            Left(rsfiles!Addr1 & Space(26), 26) & _
            Left("%" & Space(4), 4) & _
            Left(rsfiles!Addr2 & Space(30), 30) & _
            Left(rsfiles!city & Space(20), 20) & _
            Left(rsfiles!State & Space(2), 2) & _
            Left(rsfiles!Zip & Space(5), 5) & _
            Left(rsfiles![Zip+4] & Space(4), 4) & _
            Left(rsfiles!County & Space(12), 12) & _
            Left(rsfiles!PTE_Contact & Space(30), 30) & _
            Left(rsfiles!Phone & Space(17), 17) & _
            Left(rsfiles!pte_type & Space(2), 2) & _
            Left(rsfiles!Spec1 & Space(2), 2) & _
            Left(rsfiles![Prov Id] & Space(20), 20) & _
            Left(rsfiles!TNN_Flg & Space(1), 1) & _
            Left(rsfiles!XAddr1 & Space(30), 30) & _
            Left(rsfiles!XAddr2 & Space(30), 30) & _
            Left(rsfiles!XCity & Space(20), 20) & _
            Left(rsfiles!XState & Space(2), 2) & _
            Left(rsfiles!XZP4 & Space(5), 5)

        'djs - 20090827 took out "Left(rsfiles!Alch_Table & Space(6), 6) & _"
        'which was directly below [Fee Schedule]
        'end djs - 20090827

        strExport = strExport & Left(rsfiles![XZP4+4] & Space(4), 4) & _
            Left(rsfiles!XPhone & Space(17), 17) & _
            Left(rsfiles!XName1 & Space(40), 40) & _
            Left(rsfiles!XName2 & Space(40), 40) & _
            Left(rsfiles!pay_grp & Space(1), 1) & _
            Left(rsfiles!pay_grp_id & Space(9), 9) & _
            Left(rsfiles!pay_grp_lc & Space(3), 3) & _
            Left(rsfiles!upd_py_grp & Space(1), 1) & _
            Left(rsfiles!Conschek & Space(1), 1) & _
            Left(rsfiles!Alt_Table & Space(1), 1) & _
            Left(rsfiles!Meth_Code & Space(2), 2) & _
            Left(rsfiles![Fee Schedule] & Space(6), 6) & _
            Left(rsfiles!Alch_TBPR & Space(3), 3) & _
            Left(rsfiles!Cvfactab & Space(6), 6) & _
            Left(rsfiles!Pay_Code & Space(16), 16) & _
            Left(rsfiles!Assoc_Val & Space(104), 104) & _
            Left(rsfiles!PL_Serv & Space(16), 16) & _
            Left(rsfiles![First Name] & Space(25), 25) & _
            Left(rsfiles![Last Name] & Space(35), 35) & _
            Left(rsfiles![Middle Init] & Space(25), 25) & _
            Left(rsfiles!Lock_FL & Space(1), 1) & _
            Left(rsfiles!OV_Stat & Space(2), 2) & _
            Left(rsfiles!manadj & Space(1), 1) & _
            Left(rsfiles!alrtcd & Space(2), 2)


        strExport = strExport & Left(rsfiles![Fac_Nam] & Space(30), 30) & _
            Left(rsfiles!Prc_Zip & Space(5), 5) & _
            Left(rsfiles!Npinum & Space(10), 10) & _
            Left(rsfiles!Npitrm & Space(8), 8) & _
            Left(rsfiles!PTEWHFLAG & Space(1), 1) & _
            Left(rsfiles!PTEWHPERC & Space(5), 5) & _
            Left(rsfiles!PTEWHFDE & Space(6), 6) & _
            Left(rsfiles!PTEWHGLAC & Space(12), 12) & _
            Left(rsfiles!PTESPPROV & Space(12), 12) & _
            Left(rsfiles!PTEWHBASE & Space(1), 1)

        '20140514 - adding in 6 additional fields
        'PTESMEFLG 1
        'PTESRCHST 2
        'PTESRCHRG 5
        'PTERPTTYP 1
        'PTPLHSERV 16
        'PTEFILLER 50
        'we dont have values for these, nor variables set, so just setting as spaces
        strExport = strExport & Left(Space(1), 1) & _
            Left(Space(2), 2) & _
            Left(Space(5), 5) & _
            Left(Space(1), 1) & _
            Left(rsfiles!PTETAXONM & Space(50), 50)
        '20140514 - end

        strExport = strExport & Left(rsfiles!PTELICNST & Space(2), 2) & _
            Left(rsfiles!PTELICNBR & Space(15), 15)

        '20140514 - need 2 additional fields (currently needed for Allegiance)
        'PTEALLTYP 1
        'PTEDEGREE 6
        strExport = strExport & Left(rsfiles!PTEALLTYP & Space(1), 1) & _
            Left(rsfiles!Degree & Space(6), 6) & _
            Left(Space(16), 16)

            'Right(Space(11) & Format(rsfiles!Fee_Schedule_CPT_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Prof_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Tech_Amount, "0.000"), 11) & _
            'Space(60) & Space(71)
        'stop here
        Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close
    Set objFS = Nothing
    'MsgBox "Finished Exporting " & Dir1.Path & "\feecap_085_BEE.txt", vbExclamation
    'Screen_Message "Done"
End Function

Function Export_Luminx_Expanded_3()
Dim objFS
Dim fs As New FileSystemObject
Dim rsfiles As New ADODB.Recordset
    Dim strExport As String
    '20140513 - updated from this:
    'rsfiles.Open "Luminx1", shConn, adOpenStatic, adLockOptimistic

'20150325
If UCase(STRCLIENT_CODE) = "ADVANTEK" Then

'we will update these fields
'shConn.Execute "CREATE VIEW [dbo].[View_edi_providers_" & STRCLIENT_CODE & "] AS " & _
            "SELECT [85_SSN_TIN] as TIN " & _
            "From " & STRCLIENT_CODE & ".[dbo].EDI_Providers " & _
            "GROUP BY [85_SSN_TIN] "
            
'20150418 - commenting out the C TIN 001 logic for Advantek.
'mainQry = "update " & STRCLIENT_CODE & ".dbo.luminx1 " & _
          "set Pay_Grp = 'C', " & _
          "Pay_Grp_Id = TIN, " & _
          "Pay_Grp_Lc = '001' " & _
          "where TIN not in (select isnull(tin,space(0)) from " & STRCLIENT_CODE & ".dbo.Advantek_TIN) "
          
          '20220729 - commenting this out b/c we have it commented out in the Advantek program
'mainQry = "update " & STRCLIENT_CODE & ".dbo.luminx1 " & _
          "set Pay_Grp = 'C', " & _
          "Pay_Grp_Id = TIN, " & _
          "Pay_Grp_Lc = '001', Spec1 = 'VN', PTE_Type = 'VN', ALRTCD = 'G2', MANADJ = 'Y' " & _
          "where TIN not in (select isnull(tin,space(0)) from " & STRCLIENT_CODE & ".dbo.Advantek_TIN) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20150418 - end commenting out.
'20220729 - end commenting out

            'Left(rsfiles!Pay_Grp & Space(1), 1) & _
            'Left(rsfiles!Pay_Grp_Id & Space(9), 9) & _
            'Left(rsfiles!Pay_Grp_Lc & Space(3), 3)

'20150413 - copy new tins into table Export_Advantek_Tin
mainQry = "truncate table " & STRCLIENT_CODE & ".dbo.Export_Advantek_TIN "
          x = ExecuteSQL2(mainQry, spErr, sqlRow)
          
mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Export_Advantek_TIN " & _
          "select distinct(TIN) from " & STRCLIENT_CODE & ".dbo.luminx1 " & _
          "where TIN not in (select isnull(tin,space(0)) from " & STRCLIENT_CODE & ".dbo.Advantek_TIN) "

          x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20150413 - end
shConn.Execute "DROP VIEW [dbo].[View_edi_providers_" & STRCLIENT_CODE & "]"

'20150608 - so we can keep a history of Luminx1 for when we have to re-export for V4R1
mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Luminx1_history " & _
          "select * from " & STRCLIENT_CODE & ".dbo.luminx1 "
          'x = ExecuteSQL2(mainQry, spErr, sqlRow)
          
mainQry = "insert into " & STRCLIENT_CODE & ".dbo.luminx1_history " & _
"([Fac_Name],[Last Name],[First Name],[Middle Init],[Degree],[Addr1],[Addr2],[City] ,[State],[Zip],[Zip+4],[County],[Phone],[Spec1],[TIN] ,[Prov Type],[Off/Hos], " & _
    "[Medicare],[Prov Id],[PPO] ,[Eff Date],[Trm Date],[Pricing],[Procedure Panel],[Fee Schedule],[Dis Type],[Dis Rate],[PCP Status],[Referreal Status],[Witthold Type],[Witthoild Amt],[PPO ID],[Auto Exception],[OCN Matrix], " & _
    "[Client Id],[Bill Seq] ,[Bill Name],[Bill Addr1],[Bill Addr2],[Bill City],[Bill State],[Bill Zip],[Location],[Contract] ,[Contract Style] ,[AKA], " & _
    "[HCRA NY],[HCRA NY Eff Date],[HCRA MA] ,[HCRA MA Eff Date],[MIsc13 (Contract part 2)] ,[NPI] ,[Tax_Type] ,[PTE_Type],[PTE_Contact],[TNN_Flg],[XAddr1],[XAddr2] ,[XCity] ,[XState] ,[XZP4],[XZP4+4] ,[XPhone] ,[XName1],[XName2] ,[Pay_Grp] ,[Pay_Grp_Id],[Pay_Grp_Lc],[Upd_PY_Grp] ,[Conschek], " & _
    "[Alt_Table],[Meth_Code],[Alch_Table] ,[Alch_TBPR] ,[Cvfactab] ,[Pay_Code] ,[Assoc_Val],[PL_Serv] ,[Lock_FL],[OV_Stat],[Manadj] ,[Alrtcd] ,[Fac_Nam],[Prc_Zip],[Npinum],[Npitrm], " & _
    "[Office_Sent] ,[Spec_Match_Step],[PTEWHFLAG],[PTEWHPERC] ,[PTEWHFDE] ,[PTEWHGLAC] ,[PTESPPROV],[PTEWHBASE] ,[PTELICNST],[PTELICNBR], [PTEALLTYP] , [PTETAXONM]) " & _
        "select [Fac_Name],[Last Name],[First Name],[Middle Init],[Degree],[Addr1],[Addr2],[City] ,[State],[Zip],[Zip+4],[County],[Phone],[Spec1],[TIN] ,[Prov Type],[Off/Hos], " & _
    "[Medicare],[Prov Id],[PPO] ,[Eff Date],[Trm Date],[Pricing],[Procedure Panel],[Fee Schedule],[Dis Type],[Dis Rate],[PCP Status],[Referreal Status],[Witthold Type],[Witthoild Amt],[PPO ID],[Auto Exception],[OCN Matrix], " & _
    "[Client Id],[Bill Seq] ,[Bill Name],[Bill Addr1],[Bill Addr2],[Bill City],[Bill State],[Bill Zip],[Location],[Contract] ,[Contract Style] ,[AKA], " & _
    "[HCRA NY],[HCRA NY Eff Date],[HCRA MA] ,[HCRA MA Eff Date],[MIsc13 (Contract part 2)] ,[NPI] ,[Tax_Type] ,[PTE_Type],[PTE_Contact],[TNN_Flg],[XAddr1],[XAddr2] ,[XCity] ,[XState] ,[XZP4],[XZP4+4] ,[XPhone] ,[XName1],[XName2] ,[Pay_Grp] ,[Pay_Grp_Id],[Pay_Grp_Lc],[Upd_PY_Grp] ,[Conschek], " & _
    "[Alt_Table],[Meth_Code],[Alch_Table] ,[Alch_TBPR] ,[Cvfactab] ,[Pay_Code] ,[Assoc_Val],[PL_Serv] ,[Lock_FL],[OV_Stat],[Manadj] ,[Alrtcd] ,[Fac_Nam],[Prc_Zip],[Npinum],[Npitrm], " & _
    "[Office_Sent] ,[Spec_Match_Step],[PTEWHFLAG],[PTEWHPERC] ,[PTEWHFDE] ,[PTEWHGLAC] ,[PTESPPROV],[PTEWHBASE] ,[PTELICNST],[PTELICNBR], [PTEALLTYP] , [PTETAXONM] from " & STRCLIENT_CODE & ".dbo.luminx1"
 x = ExecuteSQL2(mainQry, spErr, sqlRow)
 
mainQry = "update " & STRCLIENT_CODE & ".dbo.Luminx1_history " & _
          "set bli_in_file = '" & inputFile & "' , bli_add_date = getdate() where bli_add_date is null "
          x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If
'End If
'20150325

    rsfiles.Open "" & STRCLIENT_CODE & ".dbo.Luminx1", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set objFS = fs.OpenTextFile(strFILE, ForWriting, True, 0)
    Do Until rsfiles.EOF
    'start here
    ' I don't know if we need office_sent or FAC_NAME
    'Left(rsfiles!Office_Sent & Space(30), 30) & _

'20220729 - copying over from advantek
'20150803: do the default settings here
'20150803: if advantek:
If UCase(STRCLIENT_CODE) = "ADVANTEK" Then

     SQLppo = "SELECT TIN from " & STRCLIENT_CODE & ".dbo.Advantek_TIN where TIN = '" & rsfiles!TIN & "'  "
'    SQLppo = "SELECT Client_code, specCode, DefaultPPO, isnull(Client_No_82_Names,space(0)), isnull(PPO_from_HCP,space(0)), isnull(CN1_PPO,space(0)), isnull(PPO_from_SBR,space(0)), isnull(PPO_Routing,space(0)), isnull(Name_as_Office,space(0)), isnull(Create_Dup_Office_Rec,space(0)), isnull(Tin_No_Master_Rec,space(0)), isnull(Provider_Spec_Split,space(0)), isnull(Create_999,space(0)), isnull([999_IK5],space(0)), isnull(Beg_Of_Key,space(0)), isnull(No_1099,space(0)), isnull(Beg_Of_Key_PPO,space(0)), isnull(Tin_Xref,space(0)),                            isnull(Prepend_PRV,space(0)), isnull(Prepend_BLI,space(0)), isnull(Place_Of_Service_Lookup,space(0)) from Client_Xref where SOURCE = " & "'" & Trim(strNSub_ID_Code40) & "'" & " AND Sub_ID_Code = " & "'" & Trim(strNSub_ID_Code) & "'"

    checkret = ExecuteSQL(SQLppo, rscol, rsmodal)
    
    
    If checkret = 1 And rsfiles![First Name] = "" Then
    'Stop
    rsfiles!pay_grp = "C"
    rsfiles!pay_grp_id = rsfiles!TIN
    rsfiles!pay_grp_lc = "001"
    rsfiles!Spec1 = "VN"
    rsfiles!pte_type = "VN"
    rsfiles!alrtcd = "G2"
    rsfiles!manadj = "Y"
    '20150811 - need to update the pay group for 001 recs
    rsfiles!upd_py_grp = "Y"
    
    '20220801
    'mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Advantek_TIN " & _
          "select isnull(TIN,space(0)) from " & STRCLIENT_CODE & ".[dbo].[luminx1] where ltrim(rtrim([prov id])) = ltrim(rtrim('" & rsfiles![Prov ID] & "' )) "
        mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Advantek_TIN (" & _
               "TIN, in_file, add_date ) " & _
               "select isnull([85_ssn_tin],space(0)), '" & inputFile & "', getdate() " & _
               "from " & STRCLIENT_CODE & ".[dbo].[luminx1] where ltrim(rtrim([prov id])) = ltrim(rtrim('" & rsfiles![Prov Id] & "' )) "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
    End If
End If
'20150803: end
'strThisTin = LTrim(RTrim(rsfiles!tin))

'mainQry = "update " & STRCLIENT_CODE & ".dbo.luminx1 " & _
          "set Pay_Grp = 'C', " & _
          "Pay_Grp_Id = TIN, " & _
          "Pay_Grp_Lc = '001', Spec1 = 'VN', PTE_Type = 'VN', ALRTCD = 'G2', MANADJ = 'Y' " & _
          "where TIN not in (select isnull(tin,space(0)) from " & STRCLIENT_CODE & ".dbo.Advantek_TIN) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'If strThisTin in (select TIN from " & STRCLIENT_CODE & ".dbo.Advantek_TIN) Then
'Stop
'End If
'20220729 - done copying over from advantek

        strExport = Left(rsfiles!PPO & Space(8), 8) & _
            Left(rsfiles!TIN & Space(9), 9) & _
            Left(rsfiles!Tax_Type & Space(1), 1) & _
            Left(rsfiles![Eff Date] & Space(8), 8) & _
            Left(rsfiles![Trm Date] & Space(8), 8) & _
            Left(rsfiles!Fac_Name & Space(30), 30) & _
            Left(rsfiles!Addr1 & Space(26), 26) & _
            Left("%" & Space(4), 4) & _
            Left(rsfiles!Addr2 & Space(30), 30) & _
            Left(rsfiles!city & Space(20), 20) & _
            Left(rsfiles!State & Space(2), 2) & _
            Left(rsfiles!Zip & Space(5), 5) & _
            Left(rsfiles![Zip+4] & Space(4), 4) & _
            Left(rsfiles!County & Space(12), 12) & _
            Left(rsfiles!PTE_Contact & Space(30), 30) & _
            Left(rsfiles!Phone & Space(17), 17) & _
            Left(rsfiles!pte_type & Space(2), 2) & _
            Left(rsfiles!Spec1 & Space(2), 2) & _
            Left(rsfiles![Prov Id] & Space(20), 20) & _
            Left(rsfiles!TNN_Flg & Space(1), 1) & _
            Left(rsfiles!XAddr1 & Space(30), 30) & _
            Left(rsfiles!XAddr2 & Space(30), 30) & _
            Left(rsfiles!XCity & Space(20), 20) & _
            Left(rsfiles!XState & Space(2), 2) & _
            Left(rsfiles!XZP4 & Space(5), 5)
        
        'djs - 20090827 took out "Left(rsfiles!Alch_Table & Space(6), 6) & _"
        'which was directly below [Fee Schedule]
        'end djs - 20090827
        
        strExport = strExport & Left(rsfiles![XZP4+4] & Space(4), 4) & _
            Left(rsfiles!XPhone & Space(17), 17) & _
            Left(rsfiles!XName1 & Space(40), 40) & _
            Left(rsfiles!XName2 & Space(40), 40) & _
            Left(rsfiles!pay_grp & Space(1), 1) & _
            Left(rsfiles!pay_grp_id & Space(9), 9) & _
            Left(rsfiles!pay_grp_lc & Space(3), 3) & _
            Left(rsfiles!upd_py_grp & Space(1), 1) & _
            Left(rsfiles!Conschek & Space(1), 1) & _
            Left(rsfiles!Alt_Table & Space(1), 1) & _
            Left(rsfiles!Meth_Code & Space(2), 2) & _
            Left(rsfiles![Fee Schedule] & Space(6), 6) & _
            Left(rsfiles!Alch_TBPR & Space(3), 3) & _
            Left(rsfiles!Cvfactab & Space(6), 6) & _
            Left(rsfiles!Pay_Code & Space(16), 16) & _
            Left(rsfiles!Assoc_Val & Space(104), 104) & _
            Left(rsfiles!PL_Serv & Space(8), 8) & _
            Left(rsfiles![First Name] & Space(25), 25) & _
            Left(rsfiles![Last Name] & Space(35), 35) & _
            Left(rsfiles![Middle Init] & Space(25), 25) & _
            Left(rsfiles!Lock_FL & Space(1), 1) & _
            Left(rsfiles!OV_Stat & Space(2), 2) & _
            Left(rsfiles!manadj & Space(1), 1) & _
            Left(rsfiles!alrtcd & Space(2), 2)
        
        
        strExport = strExport & Left(rsfiles![Office_Sent] & Space(30), 30) & _
            Left(rsfiles!Prc_Zip & Space(5), 5) & _
            Left(rsfiles!Npinum & Space(10), 10) & _
            Left(rsfiles!Npitrm & Space(8), 8) & _
            Left(rsfiles!PTEWHFLAG & Space(1), 1) & _
            Left(rsfiles!PTEWHPERC & Space(5), 5) & _
            Left(rsfiles!PTEWHFDE & Space(6), 6) & _
            Left(rsfiles!PTEWHGLAC & Space(12), 12) & _
            Left(rsfiles!PTESPPROV & Space(12), 12) & _
            Left(rsfiles!PTEWHBASE & Space(1), 1)
        
        '20140514 - adding in 6 additional fields
        'PTESMEFLG 1
        'PTESRCHST 2
        'PTESRCHRG 5
        'PTERPTTYP 1
        'PTPLHSERV 16
        'PTEFILLER 50
        'we dont have values for these, nor variables set, so just setting as spaces
        strExport = strExport & Left(Space(1), 1) & _
            Left(Space(2), 2) & _
            Left(Space(5), 5) & _
            Left(Space(1), 1) & _
            Left(Space(50), 50)
        '20140514 - end
        
        strExport = strExport & Left(rsfiles!PTELICNST & Space(2), 2) & _
            Left(rsfiles!PTELICNBR & Space(15), 15)
    
        '20140514 - need 2 additional fields (currently needed for Allegiance)
        'PTEALLTYP 1
        'PTEDEGREE 6
        strExport = strExport & Left(rsfiles!PTEALLTYP & Space(1), 1) & _
            Left(rsfiles!Degree & Space(6), 6) & _
            Left(Space(16), 16)
        
        


            
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_CPT_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Prof_Amount, "0.000"), 11) & _
            'Right(Space(11) & Format(rsfiles!Fee_Schedule_Tech_Amount, "0.000"), 11) & _
            'Space(60) & Space(71)
        'stop here
        Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close
    Set objFS = Nothing
    'MsgBox "Finished Exporting " & Dir1.Path & "\feecap_085_BEE.txt", vbExclamation
    'Screen_Message "Done"
End Function
Function Export_Advantek_Tin_file()
Dim objFS
Dim fs As New FileSystemObject
Dim rsfiles As New ADODB.Recordset
    Dim strExport As String
    '20140513 - updated from this:
    'rsfiles.Open "Luminx1", shConn, adOpenStatic, adLockOptimistic


    rsfiles.Open "" & STRCLIENT_CODE & ".dbo.Export_Advantek_TIN", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set objFS = fs.OpenTextFile(strTIN_FILE, ForWriting, True, 0)
    Do Until rsfiles.EOF
    'start here
    ' I don't know if we need office_sent or FAC_NAME
    'Left(rsfiles!Office_Sent & Space(30), 30) & _

        strExport = Left(rsfiles!TIN & Space(9), 9)
        Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close
    Set objFS = Nothing
    'MsgBox "Finished Exporting " & Dir1.Path & "\feecap_085_BEE.txt", vbExclamation
    'Screen_Message "Done"
End Function

