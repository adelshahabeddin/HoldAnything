Attribute VB_Name = "VBA_Export"
Function Export_VBA_Claim_Key()
'we will encrypt the key
'20190530 - added the and flgUse_BLI_Key_Xref <> "Y" to this
If flgEncryptedKey = "Y" And flgUse_BLI_Key_Xref <> "Y" Then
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

    'we need to modify our table to hold this extra key
    'SQL = "alter table " & STRCLIENT_CODE & ".dbo.VBA1 add New_Key varchar(30) "
    'x = ExecuteSQL2(SQL, spErr, sqlRow)

Dim rsKeysToEncrypt As New ADODB.Recordset
Dim rsEncryptionGuide As New ADODB.Recordset

    SQL = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL set [Create_New_BLIKey_Joined_PARAGON] = '' where [Create_New_BLIKey_Joined_PARAGON] is null "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
SelectKeyQuery = "select [Create_New_BLIKey_Joined_PARAGON] from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL "

'20150729 - forgot to close
If rsKeysToEncrypt.State = 1 Then
    rsKeysToEncrypt.Close
End If

rsKeysToEncrypt.Open SelectKeyQuery, shConn, adOpenDynamic, adLockOptimistic

While Not rsKeysToEncrypt.EOF

    For i = 1 To Len(rsKeysToEncrypt(0))
        strnew = Mid(rsKeysToEncrypt(0), i, 1)
        vItemValue = Dict1.Item(strnew)
        strnewkey = strnewkey + vItemValue
    Next
    
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL set Inbound_EDI_Providers_SHL.Joined_Key_Encrypted = '" & strnewkey & "' where [Create_New_BLIKey_Joined_PARAGON] = '" & rsKeysToEncrypt(0) & "' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    strnewkey = ""
    
rsKeysToEncrypt.MoveNext

Wend
'20190530
End If

'20190530
If flgUse_BLI_Key_Xref = "Y" Then

            mainQry = " update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL set Inbound_EDI_Providers_SHL.Joined_Key_Encrypted = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.ident " & _
            "  " & _
            " from " & _
            " " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL join " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref on (" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL.Create_New_BLIKey_Joined_PARAGON = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.BLI_ID) "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
            
            mainQry = " update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL set joined_key_encrypted = 'BLI' + right('00000000' + Joined_Key_Encrypted,8) " & _
            " where isnumeric(joined_key_encrypted) = 1 "

            x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20190530 - end
'20161025
'20160607 20160511 - lets import into Claim_History
strinfile = inputFile
mainQry = "insert into " & STRCLIENT_CODE & ".[dbo].[Claim_History]( " & _
          "Claim_Number, BLI_Key, In_file, Add_Date)" & _
          "Select ltrim(rtrim([ClaimID])) , ltrim(rtrim([Joined_Key_Encrypted])) , '" & strinfile & "', getdate()" & _
          "from " & STRCLIENT_CODE & ".[dbo].Inbound_EDI_Providers_SHL "

x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20160607 20160511 - end
'20161025

    Dim strExport As String
    rsfiles.Open " " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    claim_strfile = flgClientDir & "\claim_" & inputFile
    'strFILE_999 = flgClientDir & "claim_" & inputFile
    Set objFS = fs.OpenTextFile(claim_strfile, ForWriting, True, 0)
    
    Do Until rsfiles.EOF

         strExport = Trim(rsfiles![ClaimID]) & vbTab & _
         Trim(rsfiles![Joined_Key_Encrypted])

    Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop
    
    rsfiles.Close
    objFS.Close

End Function
Function Export_VBA()

'Public shConn As New ADODB.Connection
'Public rsFiles As New ADODB.Recordset

'20150728
'If flgEncryptedKey = "Y" Then
'20190327 - added the and flgUse_BLI_Key_Xref <> "Y" to this
If flgEncryptedKey = "Y" And flgUse_BLI_Key_Xref <> "Y" Then
'we will encrypt the key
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

    'we need to modify our table to hold this extra key
    SQL = "alter table " & STRCLIENT_CODE & ".dbo.VBA1 add New_Key varchar(30) "
    x = ExecuteSQL2(SQL, spErr, sqlRow)

Dim rsKeysToEncrypt As New ADODB.Recordset
Dim rsEncryptionGuide As New ADODB.Recordset

'we've got 3 keys to do here
'   * Location_Key
'   * Bill_Key
'   * Joined_Key

'1 of 3 - Location_Key
SelectKeyQuery = "select [Location_Key] from " & STRCLIENT_CODE & ".dbo.VBA1 "

'20150729 - forgot to close
If rsKeysToEncrypt.State = 1 Then
    rsKeysToEncrypt.Close
End If

rsKeysToEncrypt.Open SelectKeyQuery, shConn, adOpenDynamic, adLockOptimistic

While Not rsKeysToEncrypt.EOF

    For i = 1 To Len(rsKeysToEncrypt(0))
        strnew = Mid(rsKeysToEncrypt(0), i, 1)
        vItemValue = Dict1.Item(strnew)
        strnewkey = strnewkey + vItemValue
    Next
    
    mainQry = "update " & STRCLIENT_CODE & ".dbo.VBA1 set VBA1.New_Key = '" & strnewkey & "' where [Location_Key] = '" & rsKeysToEncrypt(0) & "' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    strnewkey = ""
    
rsKeysToEncrypt.MoveNext

Wend

    mainQry = "update " & STRCLIENT_CODE & ".dbo.VBA1 set VBA1.[Location_Key] = VBA1.New_Key, VBA1.New_Key = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'1 of 3 - end
'2 of 3 - Bill_Key
SelectKeyQuery = "select [Bill_Key] from " & STRCLIENT_CODE & ".dbo.VBA1 "
'20150729 - forgot to close
If rsKeysToEncrypt.State = 1 Then
    rsKeysToEncrypt.Close
End If

rsKeysToEncrypt.Open SelectKeyQuery, shConn, adOpenDynamic, adLockOptimistic

While Not rsKeysToEncrypt.EOF

    For i = 1 To Len(rsKeysToEncrypt(0))
        strnew = Mid(rsKeysToEncrypt(0), i, 1)
        vItemValue = Dict1.Item(strnew)
        strnewkey = strnewkey + vItemValue
    Next
    
    mainQry = "update " & STRCLIENT_CODE & ".dbo.VBA1 set VBA1.New_Key = '" & strnewkey & "' where [Bill_Key] = '" & rsKeysToEncrypt(0) & "' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    strnewkey = ""
    
rsKeysToEncrypt.MoveNext

Wend

    mainQry = "update " & STRCLIENT_CODE & ".dbo.VBA1 set VBA1.[Bill_Key] = VBA1.New_Key, VBA1.New_Key = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'2 of 3 - end
'3 of 3 - Joined_Key
SelectKeyQuery = "select [Joined_Key] from " & STRCLIENT_CODE & ".dbo.VBA1 "

'20150729 - forgot to close
If rsKeysToEncrypt.State = 1 Then
    rsKeysToEncrypt.Close
End If

rsKeysToEncrypt.Open SelectKeyQuery, shConn, adOpenDynamic, adLockOptimistic

While Not rsKeysToEncrypt.EOF

    For i = 1 To Len(rsKeysToEncrypt(0))
        strnew = Mid(rsKeysToEncrypt(0), i, 1)
        vItemValue = Dict1.Item(strnew)
        strnewkey = strnewkey + vItemValue
    Next
    
    mainQry = "update " & STRCLIENT_CODE & ".dbo.VBA1 set VBA1.New_Key = '" & strnewkey & "' where [Joined_Key] = '" & rsKeysToEncrypt(0) & "' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    strnewkey = ""
    
rsKeysToEncrypt.MoveNext

Wend

    mainQry = "update " & STRCLIENT_CODE & ".dbo.VBA1 set VBA1.[Joined_Key] = VBA1.New_Key, VBA1.New_Key = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'3 of 3 - end

 SQL = "alter table " & STRCLIENT_CODE & ".dbo.VBA1 Drop column New_Key"
            x = ExecuteSQL2(SQL, spErr, sqlRow)
    
End If
'20150728
    
'20161025
'20160607 20160510 - this is where we will do the VBA export_history - we just did key encryption and are ready to write.
strinfile = inputFile

'20180202 - do our NPI update here
If flgVBABillNPInoRenderingInfo = "Y" Then
SQL = "update " & STRCLIENT_CODE & ".dbo.vba1 set [82_NPI] = " & STRCLIENT_CODE & ".dbo.vba1.[85_NPI] " & _
      "where len(ltrim(rtrim(" & STRCLIENT_CODE & ".dbo.vba1.[82_NPI]))) = 0 and " & _
      "len(ltrim(rtrim(" & STRCLIENT_CODE & ".dbo.vba1.[Last Name]))) = 0 and " & _
      "len(ltrim(rtrim(" & STRCLIENT_CODE & ".dbo.vba1.[First Name]))) = 0 "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
End If
'20180202 - end NPI udate here

'20190530
'do we want to store all keys in the same table?
'Stop
'lets insert our keys
If UCase(flgUse_BLI_Key_Xref) = "Y" Then
                SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref (BLI_ID, in_file) " & _
                "SELECT a.location_key, '" & strinfile & "' " & _
                "From " & STRCLIENT_CODE & ".dbo.VBA1 a where a.location_key not like '%blier%'"
                x = ExecuteSQL2(SQL, spErr, sqlRow)
        
                If spErr Like "*Duplicate key was ignored*" Then
                    spErr = ""
                End If
                
                SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref (BLI_ID, in_file) " & _
                "SELECT a.bill_key, '" & strinfile & "' " & _
                "From " & STRCLIENT_CODE & ".dbo.VBA1 a where a.bill_key not like '%blier%'"
                x = ExecuteSQL2(SQL, spErr, sqlRow)
        
                If spErr Like "*Duplicate key was ignored*" Then
                    spErr = ""
                End If
                
                SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref (BLI_ID, in_file) " & _
                "SELECT a.joined_key, '" & strinfile & "' " & _
                "From " & STRCLIENT_CODE & ".dbo.VBA1 a where a.joined_key not like '%blier%'"
                x = ExecuteSQL2(SQL, spErr, sqlRow)
        
                If spErr Like "*Duplicate key was ignored*" Then
                    spErr = ""
                End If
End If
'Stop
If UCase(flgUse_BLI_Key_Xref) = "Y" Then
            'joined key
            mainQry = " update " & STRCLIENT_CODE & ".dbo.VBA1 set joined_key = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.ident " & _
            "  " & _
            " from " & _
            " " & STRCLIENT_CODE & ".dbo.VBA1 join " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref on (" & STRCLIENT_CODE & ".dbo.VBA1.joined_key = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.BLI_ID) "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
            '20190124 - added right 8 to the next line
            'strkeyidentity = Right("00000000" & strkeyidentity, 8)
            '20190326 - right here, we only want the ones that we have matches for...
            mainQry = " update " & STRCLIENT_CODE & ".dbo.VBA1 set joined_key = 'BLI' + right('00000000' + joined_key,8) " & _
            " where isnumeric(joined_key) = 1 "

            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
            'location key
            mainQry = " update " & STRCLIENT_CODE & ".dbo.VBA1 set location_key = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.ident " & _
            "  " & _
            " from " & _
            " " & STRCLIENT_CODE & ".dbo.VBA1 join " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref on (" & STRCLIENT_CODE & ".dbo.VBA1.location_key = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.BLI_ID) "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
            '20190124 - added right 8 to the next line
            'strkeyidentity = Right("00000000" & strkeyidentity, 8)
            '20190326 - right here, we only want the ones that we have matches for...
            mainQry = " update " & STRCLIENT_CODE & ".dbo.VBA1 set location_key = 'PRV' + right('00000000' + location_key,8) " & _
            " where isnumeric(location_key) = 1 "

            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
            
            'Bill key
            mainQry = " update " & STRCLIENT_CODE & ".dbo.VBA1 set bill_key = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.ident " & _
            "  " & _
            " from " & _
            " " & STRCLIENT_CODE & ".dbo.VBA1 join " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref on (" & STRCLIENT_CODE & ".dbo.VBA1.bill_key = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.BLI_ID) "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
            '20190124 - added right 8 to the next line
            'strkeyidentity = Right("00000000" & strkeyidentity, 8)
            '20190326 - right here, we only want the ones that we have matches for...
            mainQry = " update " & STRCLIENT_CODE & ".dbo.VBA1 set bill_key = 'PAY' + right('00000000' + bill_key,8) " & _
            " where isnumeric(bill_key) = 1 "

            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
            End If
            
'20170725 - adding ALLEGEANT to this as well
'If UCase(STRCLIENT_CODE) = "PARAGON" Or UCase(STRCLIENT_CODE) = "BAC" Or UCase(STRCLIENT_CODE) = "PERFORMANCEHEALTH" Then
'20171018 - adding IBA182_VBA to this as well
If UCase(STRCLIENT_CODE) = "PARAGON" Or UCase(STRCLIENT_CODE) = "BAC" Or UCase(STRCLIENT_CODE) = "PERFORMANCEHEALTH" Or UCase(STRCLIENT_CODE) = "ALLEGEANT" Or UCase(STRCLIENT_CODE) = "IBA182_VBA" Then
mainQry = "insert into " & STRCLIENT_CODE & ".[dbo].[Export_History]( " & _
          "[82_NPI],[85_SSN_TIN],Alternate_ID,[Last Name],[First Name],[Middle Init],Suffix,[82_last_org]," & _
          "[Bill Addr1],[Bill Addr2],[Bill City],[Bill State],[Bill Zip],[Bill County],Country_Code," & _
          "Phone , Fax, Email, Provider_Type, Spec1, Location_Key, [85_NPI], Fac_Name, Title, Addr1, Addr2, " & _
          "City,State,Zip,Bill_Key,[prov id],Payee_ID,[Eff Date],[Trm Date],Joined_Key,In_file, Add_Date, PayTo_Address, PayTo_Address2, PayTo_City, PayTo_state, PayTo_zip) " & _
          "Select [82_NPI],[85_SSN_TIN],Alternate_ID,[Last Name],[First Name],[Middle Init],Suffix,[82_last_org], " & _
          "[Bill Addr1] , [Bill Addr2], [Bill City], [Bill State], [Bill Zip], [Bill County], Country_Code, " & _
          "Phone , Fax, Email, Provider_Type, Spec1, Location_Key, [85_NPI], Fac_Name, Title, Addr1, Addr2, " & _
          "City , State, Zip, Bill_Key, Provider_ID, Payee_ID, [Eff Date], [Trm Date], Joined_Key, '" & strinfile & "', getdate(), PayTo_Address, PayTo_Address2, PayTo_City, PayTo_state, PayTo_zip   " & _
          "from " & STRCLIENT_CODE & ".[dbo].VBA1 "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
Else
mainQry = "insert into " & STRCLIENT_CODE & ".[dbo].[Export_History]( " & _
          "[82_NPI],[85_SSN_TIN],Alternate_ID,[Last Name],[First Name],[Middle Init],Suffix,[82_last_org]," & _
          "[Bill Addr1],[Bill Addr2],[Bill City],[Bill State],[Bill Zip],[Bill County],Country_Code," & _
          "Phone , Fax, Email, Provider_Type, Spec1, Location_Key, [85_NPI], Fac_Name, Title, Addr1, Addr2, " & _
          "City,State,Zip,Bill_Key,[prov ID],Payee_ID,[Eff Date],[Trm Date],Joined_Key,In_file, Add_Date) " & _
          "Select [82_NPI],[85_SSN_TIN],Alternate_ID,[Last Name],[First Name],[Middle Init],Suffix,[82_last_org], " & _
          "[Bill Addr1] , [Bill Addr2], [Bill City], [Bill State], [Bill Zip], [Bill County], Country_Code, " & _
          "Phone , Fax, Email, Provider_Type, Spec1, Location_Key, [85_NPI], Fac_Name, Title, Addr1, Addr2, " & _
          "City , State, Zip, Bill_Key, Provider_ID, Payee_ID, [Eff Date], [Trm Date], Joined_Key, '" & strinfile & "', getdate() " & _
          "from " & STRCLIENT_CODE & ".[dbo].VBA1 "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20160607 20160510 - end
'20161025

    Dim strExport As String
    rsfiles.Open " " & STRCLIENT_CODE & ".dbo.VBA1", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set objFS = fs.OpenTextFile(strFILE, ForWriting, True, 0)
    
    '20160825 - paragon logic
    '20160712 - if Paragon, we are going to do a longer export
    '20170227 / 20161227 - adding BAC to this as well
    ''20170316 - Adding PERFORMANCEHEALTH to this as well
'20170725 - Adding ALLEGEANT to this as well
'If UCase(STRCLIENT_CODE) = "PARAGON" Or UCase(STRCLIENT_CODE) = "BAC" Or UCase(STRCLIENT_CODE) = "PERFORMANCEHEALTH" Then
'20171018 - adding IBA182_VBA to this as well
If UCase(STRCLIENT_CODE) = "PARAGON" Or UCase(STRCLIENT_CODE) = "BAC" Or UCase(STRCLIENT_CODE) = "PERFORMANCEHEALTH" Or UCase(STRCLIENT_CODE) = "ALLEGEANT" Or UCase(STRCLIENT_CODE) = "IBA182_VBA" Then

'If UCase(STRCLIENT_CODE) = "PARAGON" Then

'20160805 - We need to update edi_providers with the Bill and Location keys that we just made
'Stop
        mainQry = "UPDATE e SET e.BLI_ID_Bill = v.Bill_Key, e.BLI_ID_Location = v.Location_Key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.edi_providers e JOIN " & STRCLIENT_CODE & ".dbo.VBA1 v ON e.bli_id = v.Joined_Key where e.in_file = '" & inputFile & "' and len(ltrim(rtrim(e.BLI_ID_Bill))) = 0  and len(ltrim(rtrim(e.BLI_ID_Location))) = 0 "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20160805

'20160801 - address population adjustment on export
'20160803 - comment this out - what happens
'Stop
    'mainQry = "Update " & STRCLIENT_CODE & ".dbo.VBA1 set " & STRCLIENT_CODE & ".dbo.VBA1.[fac_name] = " & STRCLIENT_CODE & ".dbo.VBA1.[82_last_org] "
    'x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
'20160803 - this might be the issue.
'    mainQry = "Update " & STRCLIENT_CODE & ".dbo.VBA1 set " & STRCLIENT_CODE & ".dbo.VBA1.[82_last_org] = '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
'20160803 - taking out the locationname update to the 82_last_org:
'mainQry = "UPDATE v SET v.[82_last_org] = s.[LocationName], "
    mainQry = "UPDATE v SET " & _
        "v.[Bill County] = s.ZP4_LocationCounty  " & _
        "FROM " & STRCLIENT_CODE & ".dbo.VBA1 v JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL s ON v.Joined_Key =s.Create_New_BLIKey_Joined_Paragon " & _
        "where len(ltrim(rtrim(s.LocationName))) > 0 "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
    '20160804 - took out:  , [FAC_Name] = [82_last_org]
    'mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.VBA1 SET [Bill Addr1] = [Addr1], [Bill Addr2] = [Bill Addr2], [Bill City] = [City], [Bill Zip] = [zip], " & _
        "[Addr1] = [Bill Addr1], [Addr2] = [Bill Addr2] , [City] = [Bill City], [zip] = [Bill Zip], [FAC_Name] = [82_last_org], [82_last_org] = [FAC_Name]  "
    
    '20170926 - added state, as we were not swapping state.
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.VBA1 SET [Bill Addr1] = [Addr1], [Bill Addr2] = [Addr2], [Bill City] = [City], [Bill State] = [State], [STATE] = [Bill State], [Bill Zip] = [zip], " & _
        "[Addr1] = [Bill Addr1], [Addr2] = [Bill Addr2] , [City] = [Bill City], [zip] = [Bill Zip], [FAC_Name] = [82_last_org], [82_last_org] = [FAC_Name]  "

    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20160801 - end

    Do Until rsfiles.EOF

         strExport = Trim(rsfiles![82_NPI]) & vbTab & _
         Trim(rsfiles![85_SSN_TIN]) & vbTab

        '20160801 - orig:
        strExport = strExport & _
         Trim(rsfiles!Alternate_ID) & vbTab & _
         Trim(rsfiles![Last Name]) & vbTab & _
         Trim(rsfiles![First Name]) & vbTab & _
         Trim(rsfiles![Middle Init]) & vbTab & _
         Trim(rsfiles![Suffix]) & vbTab & _
         Trim(rsfiles![82_last_org]) & vbTab & _
         Trim(rsfiles![Bill Addr1]) & vbTab & _
         Trim(rsfiles![Bill Addr2]) & vbTab & _
         Trim(rsfiles![Bill City]) & vbTab & _
         Trim(rsfiles![Bill State]) & vbTab & _
         Trim(rsfiles![Bill Zip]) & vbTab & _
         Trim(rsfiles![Bill County]) & vbTab & _
         Trim(rsfiles![Country_Code]) & vbTab & _
         Trim(rsfiles![Phone]) & vbTab & _
         Trim(rsfiles![Fax]) & vbTab & _
         Trim(rsfiles![Email]) & vbTab & _
         Trim(rsfiles![Provider_Type]) & vbTab & _
         Trim(rsfiles![Spec1]) & vbTab

         strExport = strExport & _
         Trim(rsfiles![location_key]) & vbTab & _
         Trim(rsfiles![85_NPI]) & vbTab & _
         Trim(rsfiles![Fac_Name]) & vbTab & _
         Trim(rsfiles![Addr1]) & vbTab & _
         Trim(rsfiles![Addr2]) & vbTab & _
         Trim(rsfiles![city]) & vbTab & _
         Trim(rsfiles![State]) & vbTab & _
         Trim(rsfiles![Zip]) & vbTab & _
         Trim(rsfiles![Bill_Key]) & vbTab & _
         Trim(rsfiles![Provider_ID]) & vbTab & _
         Trim(rsfiles![Payee_ID]) & vbTab & _
         Trim(rsfiles![Eff Date]) & vbTab & _
         Trim(rsfiles![Trm Date]) & vbTab & _
         Trim(rsfiles![Joined_Key]) & vbTab
         
         strExport = strExport & _
         Trim(rsfiles![PayTo_Address]) & vbTab & _
         Trim(rsfiles![PayTo_Address2]) & vbTab & _
         Trim(rsfiles![PayTo_City]) & vbTab & _
         Trim(rsfiles![PayTo_State]) & vbTab & _
         Trim(rsfiles![PayTo_Zip])
         
        Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop
         
Else

    Do Until rsfiles.EOF

         strExport = Trim(rsfiles![82_NPI]) & vbTab & _
         Trim(rsfiles![85_SSN_TIN]) & vbTab

         strExport = strExport & _
         Trim(rsfiles!Alternate_ID) & vbTab & _
         Trim(rsfiles![Last Name]) & vbTab & _
         Trim(rsfiles![First Name]) & vbTab & _
         Trim(rsfiles![Middle Init]) & vbTab & _
         Trim(rsfiles![Suffix]) & vbTab & _
         Trim(rsfiles![82_last_org]) & vbTab & _
         Trim(rsfiles![Bill Addr1]) & vbTab & _
         Trim(rsfiles![Bill Addr2]) & vbTab & _
         Trim(rsfiles![Bill City]) & vbTab & _
         Trim(rsfiles![Bill State]) & vbTab & _
         Trim(rsfiles![Bill Zip]) & vbTab & _
         Trim(rsfiles![Bill County]) & vbTab & _
         Trim(rsfiles![Country_Code]) & vbTab & _
         Trim(rsfiles![Phone]) & vbTab & _
         Trim(rsfiles![Fax]) & vbTab & _
         Trim(rsfiles![Email]) & vbTab & _
         Trim(rsfiles![Provider_Type]) & vbTab & _
         Trim(rsfiles![Spec1]) & vbTab

         strExport = strExport & _
         Trim(rsfiles![location_key]) & vbTab & _
         Trim(rsfiles![85_NPI]) & vbTab & _
         Trim(rsfiles![Fac_Name]) & vbTab & _
         Trim(rsfiles![Addr1]) & vbTab & _
         Trim(rsfiles![Addr2]) & vbTab & _
         Trim(rsfiles![city]) & vbTab & _
         Trim(rsfiles![State]) & vbTab & _
         Trim(rsfiles![Zip]) & vbTab & _
         Trim(rsfiles![Bill_Key]) & vbTab & _
         Trim(rsfiles![Provider_ID]) & vbTab & _
         Trim(rsfiles![Payee_ID]) & vbTab & _
         Trim(rsfiles![Eff Date]) & vbTab & _
         Trim(rsfiles![Trm Date]) & vbTab & _
         Trim(rsfiles![Joined_Key])


        Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop

End If 'end if for end of if paragon or not check

    rsfiles.Close
    objFS.Close


End Function

Function Export_RetePay()
'20140910 - created

'Public shConn As New ADODB.Connection
'Public rsFiles As New ADODB.Recordset

'20140917 - need to assign client as JPF if JPFarely
Dim STRCLIENT_CODE_RP As String
If UCase(STRCLIENT_CODE) = "JPFARLEY" Then
    STRCLIENT_CODE_RP = "JPF"
End If
'20140917 - end

'20140915 - need to import into RetePay_Providers
'orig
'strQuery = " INSERT INTO " & STRCLIENT_CODE & ".[dbo].[RetePay_Providers] " & _
           "([82_NPI],[85_SSN_TIN],[Alternate_ID],[Last Name],[First Name],[Middle Init], " & _
           "[Suffix],[82_last_org],[Bill Addr1],[Bill Addr2],[Bill City],[Bill State], " & _
           "[Bill Zip],[Bill County],[Country_Code],[Phone],[Fax],[Email],[Provider_Type], " & _
           "[Spec1],[Location_Key],[85_NPI],[Fac_Name],[Title],[Addr1],[Addr2],[City], " & _
           "[State],[Zip],[Bill_Key],[Provider_ID],[Payee_ID],[Eff Date],[Trm Date],[Joined_Key],[In_File])" & _
           "select a.[82_NPI],a.[85_SSN_TIN],a.[Alternate_ID],a.[Last Name],a.[First Name],a.[Middle Init], " & _
           "a.[Suffix],a.[82_last_org],a.[Bill Addr1],a.[Bill Addr2],a.[Bill City],a.[Bill State], " & _
           "a.[Bill Zip],a.[Bill County],a.[Country_Code],a.[Phone],a.[Fax],a.[Email],a.[Provider_Type], " & _
           "a.[Spec1],a.[Location_Key],a.[85_NPI],a.[Fac_Name],a.[Title],a.[Addr1],a.[Addr2],a.[City], " & _
           "a.[State],a.[Zip],a.[Bill_Key],a.[Provider_ID],a.[Payee_ID],a.[Eff Date],a.[Trm Date],a.[Joined_Key], '" & inputFile & "' " & _
           "from " & STRCLIENT_CODE & ".dbo.VBA1 a where [bill_key] not in (select [bill_key] from " & STRCLIENT_CODE & ".[dbo].[RetePay_Providers]) "

'20140916 - changed to join, this will make it faster in the long run.
strQuery = " INSERT INTO " & STRCLIENT_CODE & ".[dbo].[RetePay_Providers] " & _
           "([82_NPI],[85_SSN_TIN],[Alternate_ID],[Last Name],[First Name],[Middle Init], " & _
           "[Suffix],[82_last_org],[Bill Addr1],[Bill Addr2],[Bill City],[Bill State], " & _
           "[Bill Zip],[Bill County],[Country_Code],[Phone],[Fax],[Email],[Provider_Type], " & _
           "[Spec1],[Location_Key],[85_NPI],[Fac_Name],[Title],[Addr1],[Addr2],[City], " & _
           "[State],[Zip],[Bill_Key],[Provider_ID],[Payee_ID],[Eff Date],[Trm Date],[Joined_Key],[In_File])" & _
           "select a.[82_NPI],a.[85_SSN_TIN],a.[Alternate_ID],a.[Last Name],a.[First Name],a.[Middle Init], " & _
           "a.[Suffix],a.[82_last_org],a.[Bill Addr1],a.[Bill Addr2],a.[Bill City],a.[Bill State], " & _
           "a.[Bill Zip],a.[Bill County],a.[Country_Code],a.[Phone],a.[Fax],a.[Email],a.[Provider_Type], " & _
           "a.[Spec1],a.[Location_Key],a.[85_NPI],a.[Fac_Name],a.[Title],a.[Addr1],a.[Addr2],a.[City], " & _
           "a.[State],a.[Zip],a.[Bill_Key],a.[Provider_ID],a.[Payee_ID],a.[Eff Date],a.[Trm Date],a.[Joined_Key], '" & inputFile & "' " & _
           "from " & STRCLIENT_CODE & ".dbo.VBA1 a left join " & STRCLIENT_CODE & ".[dbo].[RetePay_Providers] on a.[Bill_Key] = " & STRCLIENT_CODE & ".[dbo].[RetePay_Providers].Bill_key where " & STRCLIENT_CODE & ".[dbo].[RetePay_Providers].Bill_key is null "

    x = ExecuteSQL2(strQuery, spErr, sqlRow)

If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If

'20140915 - end

'strFILE_RP = flgClientDir & "\RP_" & strInfile

'20140917 - we want to blank the names from other than the 85*1
'orig
strQuery = "Update " & STRCLIENT_CODE & ".dbo.retepay_providers " & _
           "set " & STRCLIENT_CODE & ".dbo.retepay_providers.[first name] = '', " & _
           "" & STRCLIENT_CODE & ".dbo.retepay_providers.[middle init] = '', " & _
           "" & STRCLIENT_CODE & ".dbo.retepay_providers.suffix = '', " & _
           "" & STRCLIENT_CODE & ".dbo.retepay_providers.[last name] = '' " & _
           "From " & STRCLIENT_CODE & ".dbo.retepay_providers " & _
           "inner join " & STRCLIENT_CODE & ".[dbo].[outbound_edi_Providers] on " & _
           "" & STRCLIENT_CODE & ".dbo.retepay_providers.[joined_Key] = outbound_edi_providers.bli_id " & _
           "where (" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[85_entity_id_code] <> '85' and " & _
           "" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[85_type] <> '1') or [82_entity_id_code] = '82' "
'strQuery = "Update " & STRCLIENT_CODE & ".dbo.retepay_providers " & _
           "set " & STRCLIENT_CODE & ".dbo.retepay_providers.[first name] = '', " & _
           "" & STRCLIENT_CODE & ".dbo.retepay_providers.[middle init] = '', " & _
           "" & STRCLIENT_CODE & ".dbo.retepay_providers.suffix = '', " & _
           "" & STRCLIENT_CODE & ".dbo.retepay_providers.[last name] = '' " & _
           "From " & STRCLIENT_CODE & ".dbo.retepay_providers " & _
           "inner join " & STRCLIENT_CODE & ".[dbo].[outbound_edi_Providers] on " & _
           "" & STRCLIENT_CODE & ".dbo.retepay_providers.[joined_Key] = outbound_edi_providers.bli_id " & _
           "where (" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[85_type] <> '1') "

x = ExecuteSQL2(strQuery, spErr, sqlRow)
'20140917 - end

'20140918 - we need the 85 Name info:
'20200629 - setting the middle init to the first char...  = left(o.[85_Middle],1)
strQuery = "Update " & STRCLIENT_CODE & ".dbo.retepay_providers " & _
           "set " & STRCLIENT_CODE & ".dbo.retepay_providers.[first name] = o.[85_first], " & _
           "" & STRCLIENT_CODE & ".dbo.retepay_providers.[middle init] = left(o.[85_Middle],1), " & _
           "" & STRCLIENT_CODE & ".dbo.retepay_providers.suffix = left(o.[85_suffix],6), " & _
           "" & STRCLIENT_CODE & ".dbo.retepay_providers.[last name] = o.[sub_name] " & _
           "From " & STRCLIENT_CODE & ".dbo.retepay_providers " & _
           "inner join " & STRCLIENT_CODE & ".[dbo].[outbound_edi_Providers] o on " & _
           "" & STRCLIENT_CODE & ".dbo.retepay_providers.[joined_Key] = o.bli_id " & _
           "where o.[85_type] = '1' "
x = ExecuteSQL2(strQuery, spErr, sqlRow)

'20140918 - end

    Dim strExport As String
    rsfiles.Open " select * from " & STRCLIENT_CODE & ".dbo.RetePay_Providers where in_file = '" & inputFile & "' ", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set objFS = fs.OpenTextFile(strFILE_RP, ForWriting, True, 0)
    Do Until rsfiles.EOF

'this is the RetePay export
strExport = Left("H", 1) & "|" & _
            Left("0001", 4) & "|" & _
            Left(STRCLIENT_CODE_RP, 25) & "|" & _
            Left(rsfiles!Bill_Key, 50) & "|" & _
            Left(rsfiles![85_NPI], 10) & "|" & _
            Left(rsfiles![85_SSN_TIN], 10) & "|" & _
            Left("", 50) & "|" & _
            Left(rsfiles![First Name], 150) & "|" & _
            Left(rsfiles![Middle Init], 1) & "|" & _
            Left(rsfiles![Last Name], 150) & "|" & _
            Left(rsfiles!Fac_Name, 150) & "|" & _
            Left("", 150) & "|" & _
            LTrim(RTrim(Left(rsfiles![Addr1], 250))) & "|" & _
            LTrim(RTrim(Left(rsfiles![Addr2], 250))) & "|" & _
            Left(rsfiles![city], 50) & "|" & _
            Left(rsfiles![State], 2) & "|" & _
            Left(rsfiles![Zip], 5) & "|" & _
            Left(rsfiles![Phone], 15) & "|" & _
            Left(rsfiles![Fax], 15) & "|" & _
            Left("", 150) & "|" & _
            Left("", 10)

        Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close

End Function
Function Export_Unified()

'mainQry = "insert into " & STRCLIENT_CODE & ".[dbo].[Eldorado1_Exporting] select * from " & STRCLIENT_CODE & ".[dbo].[Eldorado1]"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Eldorado1_Exporting] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

If Len(Err.Description) > 0 Then
        If InStr(1, UCase(Err.Description), "exist") = 0 Then
            'nothing
        Else
            spErr = ""
        End If
End If

'mainQry = "select * into " & STRCLIENT_CODE & ".[dbo].[Eldorado1_Exporting] from " & STRCLIENT_CODE & ".dbo.Eldorado1"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "alter table " & STRCLIENT_CODE & ".dbo.Eldorado1_Exporting add LOC varchar(30) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
'mainQry = "alter table " & STRCLIENT_CODE & ".dbo.Eldorado1_Exporting add PRV varchar(30) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
    
'       SQL = "Update i " & _
       "set i.loc = s.Rendering_Key " & _
       "from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_snapshot s on i.pos = s.pos " & _
       "  "
'       x = ExecuteSQL2(SQL, spErr, sqlRow)
          
'       SQL = "Update i " & _
       "set i.prv = s.Rendering_key " & _
       "from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_snapshot s on i.pos = s.pos " & _
       "  "
'       x = ExecuteSQL2(SQL, spErr, sqlRow)
          
'20170918
SQL = "Update " & STRCLIENT_CODE & ".[dbo].[Eldorado1] " & _
"set [Addr1] = [Addr1] + ' ' + [Addr2], Addr2 = '' " & _
"where len([Addr1]) + len([Addr2]) < 55 "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20170918

    Dim strExport As String
    rsfiles.Open " select * from " & STRCLIENT_CODE & ".dbo.Eldorado1 ", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    'Set objFS = fs.OpenTextFile(strFILE_RP, ForWriting, True, 0)
    Set objFS = fs.OpenTextFile(strFILE, ForWriting, True, 0)
    Do Until rsfiles.EOF

strExport = Left(rsfiles![Addr1], 55) & "|" & _
            Left(rsfiles![Addr2], 55) & "|" & _
            Left(rsfiles![city], 30) & "|" & _
            Left(rsfiles![State], 2) & "|" & _
            Left(rsfiles![Zip], 5) & "|"
'If Len(rsfiles![Bill Zip]) = 9 Then
            strExport = strExport & (rsfiles![Zip+4]) & "|"
'Else
'            strExport = strExport & "|"
'End If
            strExport = strExport & "LOC" & Right("00000000" & rsfiles![Loc], 8) & "|"

If Len(LTrim(RTrim(rsfiles![First Name]))) > 0 Then
            strExport = strExport & Right(rsfiles![Last Name], 55) & "|" & _
            Left(rsfiles![First Name], 35) & "|" & _
            Left(rsfiles![Middle Init], 25) & "|" & _
            Left(rsfiles![Suffix], 20) & "|"
Else
            strExport = strExport & Right(rsfiles![Fac_Name], 55) & "|" & "|" & "|" & "|"
End If

            '20170905 - need to add FAX to Eldorado1
            strExport = strExport & Right(rsfiles![NPI], 15) & "|" & _
            Right(rsfiles![Phone], 15) & "|" & _
            Right(rsfiles![Fax], 15) & "|"
            
            strExport = strExport & "PRV" & Right("00000000" & rsfiles![PRV], 8) & "|" & _
            Left(rsfiles![TIN], 20) & "|"
            strExport = strExport & "BLI" & Right("00000000" & rsfiles![Prov Id], 8) '+ left("00000000" & , 8)
            

'Location Address_1
'Location Address_2
'Location City
'Location State_ID
'Location Zip_1
'Location Zip_2
'Location Location_ID
'Location Location_BLI_ID
'Provider Provider_Name
'Provider Provider_First_Name
'Provider Middle_Initial
'Provider Name_Suffix
'Provider Provider_NPI
'Provider Phone
'Provider Fax
'Provider Provider_ID
'Provider Provider_BLI_ID
'TIN Provider_TIN
'Matrix Matrix_ID

        Call objFS.WriteLine(strExport)
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close
    
End Function



